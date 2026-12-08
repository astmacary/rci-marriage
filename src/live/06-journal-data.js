  async function loadJournal() {
    delete state.errors.reveals;
    state.journal = null; state.shared = []; state.notes = [];
    const couple = profile();
    if (!couple?.journalItemId) return;
    try {
      const [folder, items] = await Promise.all([
        graph(`${base("reveals")}/items/${encodeURIComponent(couple.journalItemId)}?$expand=fields`), rows("reveals")]);
      state.journal = folder; state.shared = D.shared(items, couple); state.notes = D.notes(items, couple);
    } catch (error) { state.errors.reveals = notice(error); return; }
    // Moving old notes needs a separate SharePoint token, which can take seconds on phones.
    // It runs in the background, once per app session, so no page waits for it.
    if (!state.notesMoveTried) { state.notesMoveTried = true; moveLegacyNotes(couple).then(moved => { if (moved && ["journal", "orchard"].includes(state.view)) render(); }); }
  }
  // Each journal note is its own item inside the couple's private journal folder, so it keeps the folder's
  // couple-only permissions and the folder's single text field never fills up.
  const journalList = () => `web/lists/getbytitle('${C.lists.reveals.replace(/'/g, "''")}')`;
  async function addJournalNote(entry, couple, silent = false) {
    const folder = await sp(`${journalList()}/items(${Number(couple.journalItemId)})/Folder?$select=ServerRelativeUrl`, { silent });
    if (!folder?.ServerRelativeUrl) throw new Error("Your journal folder couldn’t be found. Refresh and try again.");
    const result = await sp(`${journalList()}/AddValidateUpdateItemUsingPath`, { method: "POST", body: JSON.stringify({
      listItemCreateInfo: { FolderPath: { DecodedUrl: folder.ServerRelativeUrl }, UnderlyingObjectType: 0 },
      formValues: [{ FieldName: "Title", FieldValue: "note:" + entry.id }, { FieldName: "AppData", FieldValue: JSON.stringify({ ...entry, coupleKey: String(couple.coupleKey || "") }) }],
      bNewDocumentUpdate: false }), silent });
    if (!Array.isArray(result?.value) || result.value.some(field => field.HasException)) throw new Error("The note couldn’t be saved. Please try again.");
  }
  // One-time move of notes saved inside the folder's own field (the old format) into their own items.
  // The old copies are removed only after every note is confirmed as an item; until then both are shown once.
  async function moveLegacyNotes(couple) {
    const legacy = D.parse(state.journal).entries;
    if (!Array.isArray(legacy) || !legacy.length || state.movingNotes) return false;
    state.movingNotes = true;
    try {
      const idOf = entry => String(entry.id || entry.date || "");
      for (const entry of legacy) {
        if (!state.notes.some(note => note.id === idOf(entry)))
          await addJournalNote({ version: 1, kind: "journal-entry", id: idOf(entry), date: String(entry.date || ""), text: String(entry.text || "") }, couple, true);
      }
      const moved = D.notes(await rows("reveals"), couple);
      state.notes = moved;
      if (legacy.every(entry => moved.some(note => note.id === idOf(entry)))) await updateJournal({ entries: [] });
      return true;
    } catch { return false; /* Old notes stay where they are and are tried again next session. */ }
    finally { state.movingNotes = false; }
  }
  // Both answers side by side, the signed-in spouse first.
  function pair(entry) {
    const mine = D.side(profile(), state.account?.username, oid());
    const [me, them] = mine === "spouse2" ? [entry.spouse2, entry.spouse1] : [entry.spouse1, entry.spouse2];
    const col = (label, text) => `<div style="flex:1 1 220px;background:var(--fig-soft);border-radius:12px;padding:12px"><p class="label" style="margin:0 0 6px">${label}</p><p style="white-space:pre-wrap;margin:0">${esc(text) || '<span class="sub">Nothing shared.</span>'}</p></div>`;
    return `<article style="border-top:1px solid var(--line);padding-top:12px"><p class="sub" style="margin:0 0 4px">${esc(entry.date)}</p>${entry.title && entry.kind === "reveal" ? `<p style="margin:0 0 8px"><b>${esc(entry.title)}</b></p>` : ""}<div style="display:flex;gap:10px;flex-wrap:wrap">${col(mine ? "You" : "Spouse 1", me)}${col(mine ? "Your spouse" : "Spouse 2", them)}</div></article>`;
  }
  function sharedList(kind, limit, none) {
    if (state.errors.reveals) return empty(state.errors.reveals);
    if (!state.journal) return empty("Your couple profile has not been linked to its private journal folder yet. Ask a ministry administrator to finish setup.");
    const list = state.shared.filter(entry => entry.kind === kind).slice(0, limit);
    return list.map(pair).join("") || empty(none);
  }
  async function save(key, logicalKey, data) {
    D.validate(data);
    const prior = own(key).find(item => item.fields.Title === logicalKey);
    const fields = { Title: logicalKey, ...(key === "pilotIntake" ? { AppData: JSON.stringify(data) } : D.columns(data, profile()?.coupleKey)) };
    if (prior) await graph(`${base(key)}/items/${prior.id}/fields`, { method: "PATCH", headers: { "If-Match": prior.eTag || "*" }, body: JSON.stringify(fields) });
    else await graph(`${base(key)}/items`, { method: "POST", body: JSON.stringify({ fields }) });
    await load(key);
  }
