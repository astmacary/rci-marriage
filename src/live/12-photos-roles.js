  // Profile: photos and preferences, saved to the couple's row in the Couples list.
  const photos = new Map();
  // Forget loaded photos and release their memory.
  function clearPhotos() { for (const p of photos.values()) p.then(url => url && URL.revokeObjectURL(url)); photos.clear(); }
  function photoUrl(raw) {
    const path = D.assetPath(raw, C.sitePath);
    const userEmail = /^user:[^\s/]+@[^\s/]+$/.test(String(raw)) ? String(raw).slice(5) : "";
    const key = path || (raw === "me" ? "me" : userEmail ? raw : "");
    if (!key) return Promise.resolve(null);
    if (!photos.has(key)) photos.set(key, (async () => {
      try {
        if (userEmail) {
          // Another person's Microsoft profile photo, used when they haven't uploaded one in the app.
          const { accessToken } = await auth.acquireTokenSilent({ scopes: ["User.ReadBasic.All"], account: state.account });
          const r = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userEmail)}/photo/$value`, { headers: { Authorization: `Bearer ${accessToken}` }, signal: AbortSignal.timeout(15000) });
          if (!r.ok) return null;
          return URL.createObjectURL(await r.blob());
        }
        const res = key === "me" ? await graph("me/photo/$value", { raw: true })
          : await graph(`sites/${state.site.id}/lists/${encodeURIComponent("Site Assets")}/drive/root:/${path.split("/").map(encodeURIComponent).join("/")}:/content`, { raw: true });
        return URL.createObjectURL(await res.blob());
      } catch { return null; }
    })());
    return photos.get(key);
  }
  function hydratePhotos() {
    document.querySelectorAll("img[data-photo]").forEach(img => {
      const chain = img.dataset.photo.split("|").filter(Boolean);
      (async () => { for (const raw of chain) { const url = await photoUrl(raw); if (url) { img.src = url; img.hidden = false; img.nextElementSibling?.setAttribute("hidden", ""); return; } } })();
    });
  }
  const PENCIL = '<svg aria-hidden="true" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/></svg>';
  const initialsOf = name => String(name || "").trim().split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0].toUpperCase()).join("") || "?";
  const face = (raws, name, size) => `<span class="face" style="width:${size}px;height:${size}px;font-size:${Math.round(size / 2.8)}px"><img alt="" data-photo="${esc(raws)}" hidden><b>${esc(initialsOf(name))}</b></span>`;
  function myPhotoChain() { const c = profile(); return [c ? (mySide() === "spouse2" ? c.photo2 : c.photo1) : "", "me"].filter(Boolean).join("|"); }
  function myName() { const c = profile(); return (c ? (mySide() === "spouse2" ? c.spouse2Name : c.spouse1Name) : "") || state.account?.name || ""; }
  // Mentor couples are marked in each couple's AppData (isMentor); assignment uses the MentorCouple column (mentor emails).
  const allCouples = () => (state.rows.couples || []).map(item => ({ ...D.read("couples", item), app: D.parse(item), title: item.fields?.Title || "" }))
    .filter(c => c.kind === "couple" && c.active !== false);
  const isMentor = c => !!c?.app?.isMentor;
  const isLeader = () => (C.leaderIds || []).includes(String(oid() || ""));
  const leaderCouple = (list = allCouples()) => list.find(c => (c.app?.members || []).some(m => (C.leaderIds || []).includes(String(m.objectId))));
  const emailsOf = c => (c?.memberEmails || []).map(e => String(e).toLowerCase());
  const mentorOf = (c, list = allCouples()) => { if (isMentor(c)) { const lc = leaderCouple(list); return lc && lc.itemId !== c.itemId ? lc : null; } const want = String(c?.mentorCouple || "").toLowerCase().split(/[;,\s]+/).filter(Boolean);
    return want.length ? list.find(m => m.itemId !== c.itemId && emailsOf(m).some(e => want.includes(e))) || null : null; };
  const menteesOf = (m, list = allCouples()) => list.filter(c => c.itemId !== m.itemId && mentorOf(c, list)?.itemId === m.itemId);
  const pairNameOf = c => [c?.spouse1Name, c?.spouse2Name].map(n => String(n || "").trim().split(/\s+/)[0]).filter(Boolean).join(" & ") || c?.title || "Couple";
  // A person's photo: their SharePoint photo, else their Microsoft photo when it's the signed-in person.
  const personChain = (raw, email) => { const e = String(email || "").toLowerCase(); return [raw, !e ? "" : e === String(state.account?.username || "").toLowerCase() ? "me" : "user:" + e].filter(Boolean).join("|"); };
  // Gives (or removes) a mentor couple's read access to the lists behind their dashboard numbers.
  // Uses the SharePoint permission already approved for this app registration (AllSites.FullControl), as RCI Productions does.
  // SharePoint access level for a call. "write" (items only) is all couples ever use;
  // "manage" (Full Control) is only for leaders changing mentor couples' list permissions.
  const SP_SCOPES = { write: "AllSites.Write", manage: "AllSites.FullControl" };
  // silent: never open a sign-in pop-up (for work the person didn't tap to start).
  async function spToken(level, silent = false) {
    const request = { scopes: [`https://${C.siteHost}/${SP_SCOPES[level]}`], account: state.account };
    try { return (await auth.acquireTokenSilent(request)).accessToken; }
    catch (error) { if (silent) throw error; return (await auth.acquireTokenPopup(request)).accessToken; }
  }
  async function sp(path, { silent = false, ...opts } = {}, level = "write") {
    const url = new URL(`https://${C.siteHost}${C.sitePath}/_api/${path}`);
    if (url.hostname !== C.siteHost) throw new Error("Unexpected data destination");
    const res = await fetch(url, { ...opts, headers: { Authorization: "Bearer " + await spToken(level, silent), Accept: "application/json;odata=nometadata", "Content-Type": "application/json;odata=nometadata", ...(opts.headers || {}) } });
    if (!res.ok) { const body = await res.json().catch(() => null); const e = new Error(body?.["odata.error"]?.message?.value || `SharePoint returned ${res.status}.`); e.status = res.status; throw e; }
    return res.status === 204 ? null : res.json().catch(() => null);
  }
  async function mentorAccess(c, on) {
    const READ = 1073741826, CONTRIBUTE = 1073741827;
    for (const email of emailsOf(c)) {
      const user = await sp("web/ensureuser", { method: "POST", body: JSON.stringify({ logonName: `i:0#.f|membership|${email}` }) }, "manage");
      for (const key of ["participation", "rsvps", "mentorRequests"]) {
        const list = `web/lists/getbytitle('${C.lists[key].replace(/'/g, "''")}')`;
        const info = await sp(`${list}?$select=HasUniqueRoleAssignments`, {}, "manage");
        if (!info?.HasUniqueRoleAssignments) continue; // already inherits site access
        if (on) await sp(`${list}/roleassignments/addroleassignment(principalid=${user.Id},roledefid=${READ})`, { method: "POST" }, "manage");
        else await sp(`${list}/roleassignments/removeroleassignment(principalid=${user.Id},roledefid=${READ})`, { method: "POST" }, "manage").catch(() => null);
      }
      // Branch leaders can add (and remove) their Branch's dates on the Gatherings calendar.
      const content = `web/lists/getbytitle('${C.lists.content.replace(/'/g, "''")}')`;
      if ((await sp(`${content}?$select=HasUniqueRoleAssignments`, {}, "manage"))?.HasUniqueRoleAssignments) {
        if (on) await sp(`${content}/roleassignments/addroleassignment(principalid=${user.Id},roledefid=${CONTRIBUTE})`, { method: "POST" }, "manage");
        else await sp(`${content}/roleassignments/removeroleassignment(principalid=${user.Id},roledefid=${CONTRIBUTE})`, { method: "POST" }, "manage").catch(() => null);
      }
    }
  }
