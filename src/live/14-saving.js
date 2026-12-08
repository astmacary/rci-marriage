  async function updateJournal(changes) {
    const item = state.journal;
    if (!item?.eTag) throw new Error("Refresh the journal before saving");
    const body = JSON.stringify({ ...D.parse(item), ...changes, version: 1 });
    if (body.length > 60000) throw new Error("Journal capacity reached");
    await graph(`${base("reveals")}/items/${item.id}/fields`, {
      method: "PATCH", headers: { "If-Match": item.eTag }, body: JSON.stringify({ AppData: body })
    });
    await loadJournal();
  }
  async function sealNote(text) {
    const config = sealedConfig();
    const month = day().slice(0, 7);
    const releaseAt = D.monthlyRelease(month);
    if (!text || text.length > 2000 || !config?.publicKey || day() < D.seasonDates.sealedOpens ||
      !(Date.now() < releaseAt) ||
      own("pilotIntake").some(item => item.fields?.Title === `sealed:${month}`)) throw new Error("Sealing is unavailable");
    const publicKey = await crypto.subtle.importKey("jwk", config.publicKey, { name: "RSA-OAEP", hash: "SHA-256" }, false, ["wrapKey"]);
    const key = await crypto.subtle.generateKey({ name: "AES-GCM", length: 256 }, true, ["encrypt"]);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const bytes = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, new TextEncoder().encode(text));
    const wrapped = await crypto.subtle.wrapKey("raw", key, publicKey, { name: "RSA-OAEP" });
    const encode = value => btoa(String.fromCharCode(...new Uint8Array(value)));
    await save("pilotIntake", `sealed:${month}`, { version: 1, kind: "sealed-note", season: SEASON, month,
      iv: encode(iv), ciphertext: encode(bytes), wrappedKey: encode(wrapped) });
  }
  function coupleOnboarding() {
    if (!state.lists.onboarding || state.errors.onboarding) return "";
    const requests = own("onboarding").map(item => ({ ...D.parse(item), id: Number(item.id) }))
      .filter(request => request.kind === "couple-onboarding").sort((a, b) => b.id - a.id).slice(0, 6);
    const statusLabel = { queued: "Queued", processing: "Setting up access", ready: "Ready", blocked: "Needs administrator review" };
    const status = requests.length ? panel("Recent onboarding requests", requests.map(request =>
      `<div class="row"><strong>${esc(request.coupleName)}</strong><span class="pill">${esc(statusLabel[request.status] || "Queued")}</span></div>`).join("")
      + button("couple-onboard-refresh", "Refresh onboarding status")) : "";
    if (!state.addCouple) return status;
    const person = (key, name) => `<fieldset style="border:0;margin:0;padding:0;display:grid;gap:7px"><legend>${name}</legend>
      <label for="new-${key}-name">Full name</label><input id="new-${key}-name" name="${key}Name" required maxlength="120" autocomplete="off">
      <label for="new-${key}-email">Microsoft sign-in email</label><input id="new-${key}-email" name="${key}Email" type="email" required maxlength="200" autocomplete="off"></fieldset>`;
    return `<form class="card" data-form="couple-onboarding" style="gap:12px"><h2 style="margin:0">Add a couple</h2>
      <p class="sub">Use the two existing Microsoft accounts they’ll sign in with. The couple name will be used for their private journal folder.</p>
      <label for="new-couple-name">Couple name</label><input id="new-couple-name" name="coupleName" required maxlength="120" autocomplete="off">
      ${person("husband", "Husband")}${person("wife", "Wife")}
      <div class="row"><button class="btn" type="submit">Save couple</button>${button("couple-onboard-close", "Cancel")}</div><p role="status" class="form-status sub"></p></form>` + status;
  }
  async function queueCouple(values) {
    const clean = key => String(values.get(key) || "").trim();
    const coupleName = clean("coupleName");
    const spouses = ["husband", "wife"].map(key => ({ name: clean(key + "Name"), email: clean(key + "Email").toLowerCase() }));
    if (!coupleName || coupleName.length > 120 || /[\\/:*?"<>|#%\u0000-\u001f]/.test(coupleName) || /[. ]$/.test(coupleName))
      throw new Error("Enter a couple name without folder punctuation or a trailing period.");
    if (spouses.some(spouse => !spouse.name || spouse.name.length > 120 || spouse.email.length > 200 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(spouse.email)) || spouses[0].email === spouses[1].email)
      throw new Error("Enter a full name and a different Microsoft sign-in email for each spouse.");
    const roster = (state.rows.couples || []).flatMap(item => D.read("couples", item).memberEmails || []).map(email => String(email).toLowerCase());
    if (spouses.some(spouse => roster.includes(spouse.email))) throw new Error("One of these accounts is already on the marriage roster.");
    const signature = new TextEncoder().encode(spouses.map(spouse => spouse.email).sort().join("\n"));
    const bytes = new Uint8Array(await crypto.subtle.digest("SHA-256", signature));
    const Title = "onboard:" + Array.from(bytes, byte => byte.toString(16).padStart(2, "0")).join("");
    if (own("onboarding").some(item => item.fields?.Title === Title)) throw new Error("This couple already has an onboarding request.");
    const fields = { Title, AppData: JSON.stringify({ kind: "couple-onboarding", version: 1, coupleName, spouses, status: "queued" }) };
    await graph(`${base("onboarding")}/items`, { method: "POST", body: JSON.stringify({ fields }) });
    await load("onboarding");
  }
