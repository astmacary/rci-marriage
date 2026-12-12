  function leaderControls(c) {
    if (!state.leaderMode || !isLeader()) return "";
    const mentors = allCouples().filter(m => isMentor(m) && m.itemId !== c.itemId), cur = mentorOf(c);
    return `<section class="card" style="gap:10px">${label("Leader tools")}
      <button type="button" class="btn ghost" data-live="name-order" data-id="${esc(c.itemId)}" style="align-self:flex-start">Show ${esc(String((spouse2First(c) ? c.spouse1Name : c.spouse2Name) || "the other spouse").split(/\s+/)[0])} first</button>
      <button type="button" class="btn ghost" data-live="toggle-mentor" data-id="${esc(c.itemId)}" style="align-self:flex-start">${isMentor(c) ? "Mentor couple · Remove" : "Mark as mentor couple"}</button>
      ${isMentor(c) ? `<label for="mentor-branch">Branch name</label><div class="row" style="gap:8px"><input type="text" id="mentor-branch" maxlength="60" value="${esc(c.branch || "")}" placeholder="e.g. Olive" style="flex:1"><button type="button" class="btn small-btn" data-live="mentor-branch" data-id="${esc(c.itemId)}">Save</button></div>
        <p class="sub" style="font-size:13px">Saving also moves every couple assigned to them into this Branch.</p>` : `<label for="assign-mentor">Mentor couple</label><div class="row" style="gap:8px"><select id="assign-mentor" style="flex:1">
        <option value="">Not assigned</option>${mentors.map(m => `<option value="${esc(m.itemId)}"${cur?.itemId === m.itemId ? " selected" : ""}>${esc(pairNameOf(m))}${m.branch ? " · " + esc(m.branch) : ""}</option>`).join("")}</select>
        <button type="button" class="btn small-btn" data-live="assign-mentor" data-id="${esc(c.itemId)}">Save</button></div>
        ${mentors.length ? "" : `<p class="sub" style="font-size:13px">Mark a couple as a mentor couple first.</p>`}`}</section>`;
  }
  function coupleView() {
    const c = allCouples().find(x => x.itemId === String(state.coupleId));
    const from = state.coupleFrom || "branch";
    const back = `<button type="button" class="linkbtn" data-view="${from}" style="min-height:32px">‹ Back to ${from === "leaders" ? "Leader dashboard" : from === "mentor" ? "Mentor dashboard" : "Branch"}</button>`;
    if (!c) return back + card("Couple", empty("This couple isn’t available."));
    return back + `<section class="card profile-card">
        <div class="cover-wrap">${c.couplePhoto ? `<img alt="Couples photo" data-photo="${esc(c.couplePhoto)}" hidden class="cover"><div class="cover cover-empty">Loading photo…</div>` : `<div class="cover cover-empty">No couples photo yet</div>`}</div>
        <div class="pair">
          ${sides(c).map(n => `<div class="person">${face(personChain(c["photo" + n], c["email" + n] || c.memberEmails?.[n - 1]), c["spouse" + n + "Name"], 92)}<b>${esc(c["spouse" + n + "Name"] || "—")}</b></div>`).join("")}
        </div>
        ${(() => { const full = allCouples().find(x => x.itemId === c.itemId); const viewerMentor = full && mentorOf(full)?.itemId === myCouple()?.itemId;
          const icons = (isLeader() || viewerMentor) && (c.contact || c.gathering) ? `<div class="pref-icons">${c.contact ? `<span title="Preferred contact method">${c.contact === "Call" ? "📞" : c.contact === "Email" ? "✉️" : "💬"} ${esc(c.contact)}</span>` : ""}${c.gathering ? `<span title="Preferred gathering method">${c.gathering === "Virtual" ? "💻" : "🤝"} ${esc(c.gathering)}</span>` : ""}</div>` : "";
          // Phones and emails only for leaders and this couple's mentor couple (who can read their roster row).
          const contact = isLeader() || viewerMentor ? contactOf(c.itemId) : null;
          const people = contact ? [[contact.spouse1Name, contact.email1, contact.phone1], [contact.spouse2Name, contact.email2, contact.phone2]].filter(([, email, phone]) => email || phone) : [];
          const details = people.length ? `<div class="contact-list" style="display:grid;gap:6px">${people.map(([name, email, phone]) => `<p class="sub" style="margin:0;text-align:center"><b>${esc(String(name || "").split(/\s+/)[0])}</b>${email ? ` · <a href="mailto:${esc(email)}">${esc(email)}</a>` : ""}${phone ? ` · <a href="tel:${esc(phone.replace(/[^\d+]/g, ""))}">${esc(phone)}</a>` : ""}</p>`).join("")}</div>` : "";
          const mentor = full && !isMentor(full) ? mentorOf(full) : null;
          const role = isMentor(full) ? `<p style="text-align:center;margin:0;font-weight:700;color:var(--fig)">Mentor couple${c.branch ? ` of the ${esc(c.branch)} Branch` : ""}</p>`
            : mentor ? `<p style="text-align:center;margin:0;color:var(--muted)">Mentor couple: <b style="color:var(--fig)">${esc(pairNameOf(mentor))}</b></p>` : "";
          const food = sides(c).map(n => [c["spouse" + n + "Name"], allergiesOf(full || c, n)]).filter(([, a]) => a);
          const foodHtml = food.length ? `<div style="display:grid;gap:4px">${food.map(([name, a]) => `<p class="sub" style="margin:0;text-align:center">🍽️ <b>${esc(String(name || "").split(/\s+/)[0])}</b> · Food allergies: ${esc(a)}</p>`).join("")}</div>` : "";
          return role + icons + details + foodHtml; })()}
        <p class="sub" style="text-align:center;margin:0">${c.anniversary ? `💍 Anniversary: ${esc(longDate(c.anniversary).replace(/, \d{4}$/, ""))}` : "Anniversary not added yet"}</p>
      </section>` + leaderControls(allCouples().find(x => x.itemId === c.itemId) || c);
  }
  function profileView() {
    const c = profile();
    if (state.errors.couples) return card("Profile", empty(state.errors.couples));
    if (!c) return card("Profile", empty("Your couple profile hasn’t been set up yet. Ask a ministry administrator to add you to the Couples list."));
    const two = mySide() === "spouse2", sp = spouseOf(), mine = two ? "Spouse2Photo" : "Spouse1Photo";
    const myPhone = two ? c.phone2 : c.phone1, myBday = two ? c.birthday2 : c.birthday1;
    const pills = (name, value, opts) => `<div class="pills">${opts.map(o => `<label class="pill-check"><input type="radio" name="${name}" value="${o}" ${value === o ? "checked" : ""} ${state.profileEdit ? "" : "disabled"}><span>${o}</span></label>`).join("")}</div>`;
    const cover = c.couplePhoto ? `<img alt="Your couples photo" data-photo="${esc(c.couplePhoto)}" hidden class="cover"><div class="cover cover-empty">Loading photo…</div>`
      : `<div class="cover cover-empty">Add a couples photo</div>`;
    return `<section class="card profile-card">
        <div class="cover-wrap">${cover}<label class="edit-btn cover-edit" for="pf-couple" aria-label="${c.couplePhoto ? "Change couples photo" : "Add couples photo"}">${PENCIL}</label><input id="pf-couple" type="file" accept="image/*" data-field="CouplePhoto" hidden></div>
        <div class="pair">
          <div class="person"><span class="face-wrap">${face(myPhotoChain(), myName(), 92)}<label class="edit-btn face-edit" for="pf-photo" aria-label="Change your photo">${PENCIL}</label></span><b>${esc(myName())}</b><span class="sub">You</span>
            <input id="pf-photo" type="file" accept="image/*" data-field="${mine}" hidden></div>
          <div class="person">${face(personChain(sp?.photo || "", sp?.email), sp?.name, 92)}<b>${esc(sp?.name || "Not added yet")}</b><span class="sub">Your spouse</span></div>
        </div>
        ${c.anniversary ? `<p class="sub" style="text-align:center;margin:0">💍 Married ${esc(longDate(c.anniversary))}</p>` : ""}
      </section>
      <form data-form="profile" class="card" style="gap:12px;position:relative">${label("About me")}
        <span class="form-icons"><button class="icon-round${state.profileEdit ? " on" : ""}" type="button" data-live="profile-edit" aria-pressed="${state.profileEdit ? "true" : "false"}" aria-label="${state.profileEdit ? "Stop editing" : "Edit profile"}" title="Edit">${PENCIL}</button><button class="icon-round" type="submit" aria-label="Save profile" title="Save" ${state.profileEdit ? "" : "disabled"}><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/></svg></button></span>
        <span style="font-size:16px;word-break:break-all;color:var(--muted)">${esc(state.account?.username || "")}</span>
        <label for="pf-phone">Phone number</label><input id="pf-phone" type="tel" name="phone" maxlength="40" ${state.profileEdit ? "" : "disabled"} value="${esc(myPhone || "")}" placeholder="(555) 555-5555" autocomplete="tel">
        <label for="pf-bday">Birthday</label><input id="pf-bday" type="date" name="birthday" ${state.profileEdit ? "" : "disabled"} value="${esc(myBday || "")}">
        <label for="pf-allergy">Food allergies</label><input id="pf-allergy" type="text" name="allergies" maxlength="200" ${state.profileEdit ? "" : "disabled"} value="${esc(allergiesOf(c, two ? 2 : 1))}" placeholder="e.g. Peanuts, shellfish (or None)">
        <p class="sub" style="font-size:13px;margin:-4px 0 0">Your Branch can see this, so meals and gatherings can plan around it.</p>
        ${label("About us", ";margin-top:6px")}
        <label for="pf-anniv">Anniversary date</label><input id="pf-anniv" type="date" name="anniversary" ${state.profileEdit ? "" : "disabled"} value="${esc(c.anniversary || "")}">
        <span style="font-weight:600">Preferred contact method</span>${pills("contact", c.contact, ["Text", "Call", "Email"])}
        <span style="font-weight:600">Preferred gathering method</span>${pills("gathering", c.gathering, ["In person", "Virtual"])}
        <p class="form-status sub" role="status" style="margin:0"></p></form>
      ${notificationSettings()}
      ${card("Load timings", `<p class="sub" style="margin:0">Shows how long each page and request takes, to help track down slowness.</p>${button("timing-toggle", timingOn() ? "Turn off load timings" : "Turn on load timings")}`)}
      <button class="btn ghost" type="button" data-live="signout">Sign out</button>`;
  }
  const HEIC_MESSAGE = "HEIC photos can’t be uploaded. Please choose a JPG or PNG. On iPhone, go to Settings → Camera → Formats and pick “Most Compatible,” or take a screenshot of the photo and upload that.";
  function photoError(text) { const error = new Error(text); error.userMessage = text; return error; }
  function isHeic(file) {
    const type = String(file?.type || "").toLowerCase(), name = String(file?.name || "").toLowerCase();
    return /^image\/hei[cf](-sequence)?$/.test(type) || /\.hei[cf]$/.test(name);
  }
  async function resizeImage(file, max = 800) {
    const unreadable = "We couldn’t read that photo. Please choose a JPG or PNG photo and try again.";
    const src = URL.createObjectURL(file);
    try {
      const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(photoError(unreadable)); i.src = src; });
      const k = Math.min(1, max / Math.max(img.width, img.height));
      const cv = document.createElement("canvas"); cv.width = Math.round(img.width * k); cv.height = Math.round(img.height * k);
      cv.getContext("2d").drawImage(img, 0, 0, cv.width, cv.height);
      const blob = await new Promise(r => cv.toBlob(r, "image/jpeg", 0.86));
      if (!blob) throw photoError(unreadable);
      return blob;
    } finally { URL.revokeObjectURL(src); }
  }
  // Saves columns on a couple's row (the signed-in couple unless another is given).
  async function updateCouple(fields, c = profile()) {
    if (!c?.itemId) throw new Error("No couple profile");
    await graph(`${base("couples")}/items/${encodeURIComponent(c.itemId)}/fields`, { method: "PATCH", body: JSON.stringify(fields) });
    await load("couples");
  }
  async function uploadPhoto(field, file) {
    const c = profile(); if (!c?.itemId || !["Spouse1Photo", "Spouse2Photo", "CouplePhoto"].includes(field)) throw new Error("Invalid photo");
    if (field !== "CouplePhoto" && field !== (mySide() === "spouse2" ? "Spouse2Photo" : "Spouse1Photo")) throw new Error("Invalid photo");
    if (isHeic(file)) throw photoError(HEIC_MESSAGE);
    const blob = await resizeImage(file, field === "CouplePhoto" ? 1400 : 800);
    const fileName = `couple_${c.itemId}_${field}_${Date.now()}.jpg`;
    const up = await graph(`sites/${state.site.id}/lists/${encodeURIComponent("Site Assets")}/drive/root:/Lists/${encodeURIComponent(state.lists.couples)}/${fileName}:/content`,
      { method: "PUT", headers: { "Content-Type": "image/jpeg" }, body: blob });
    const u = new URL(up.webUrl);
    await updateCouple({ [field]: JSON.stringify({ type: "thumbnail", fileName, serverUrl: u.origin, serverRelativeUrl: decodeURIComponent(u.pathname) }) });
  }
  // Signed-in photo next to the light/dark button; opens the profile.
  function headerPhoto() {
    const bar = document.querySelector("#brandbar > div"); if (!bar) return;
    let slot = document.getElementById("me-slot");
    const toggle = document.getElementById("theme-toggle");
    if (!slot && toggle) { slot = document.createElement("span"); slot.id = "me-slot"; slot.style.cssText = "display:flex;align-items:center;gap:8px"; toggle.replaceWith(slot); slot.append(toggle); }
    if (!slot) return;
    slot.querySelector(".me-btn")?.remove();
    if (!state.account) return;
    const btn = document.createElement("button"); btn.type = "button"; btn.className = "me-btn"; btn.dataset.view = "profile"; btn.setAttribute("aria-label", "My profile");
    const alerts = leaderAlerts(); btn.style.position = "relative";
    if (alerts) btn.setAttribute("aria-label", `My profile, ${alerts} open request${alerts === 1 ? "" : "s"}`);
    btn.innerHTML = face(myPhotoChain(), myName(), 44) + alertDot(alerts); slot.append(btn);
  }
