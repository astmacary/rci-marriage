  // Buttons with data-live="name": one action each. An action returns early when it does not apply.
  const ACTIONS = {
    "watch-leader-video": async target => { await startLeaderVideo(target); },
    "upload-leader-video": async target => {
      if (!(state.view === "leaders" && !state.videoUploading)) return;
      const link = typeof prompt === "function" ? prompt(`Paste the Dropbox share link for the ${target.dataset.month} leader video`) : "";
      if (!link) return;
      state.videoUploading = true; state.message = "Saving the video link…"; render();
      try { await addLeaderVideo(target.dataset.month, link); state.message = "Leader video added."; }
      catch (error) { state.message = error.status ? "Couldn’t save the video link. " + notice(error) : error.message; }
      finally { state.videoUploading = false; render(); }
      return;
    },
    "signin": async target => { clearStuck(); await auth.loginRedirect({ scopes, redirectUri: C.redirectUri }); },
    "timing-toggle": async target => {
      try { if (timingOn()) localStorage.removeItem(timingKey); else localStorage.setItem(timingKey, "1"); } catch { /* Storage unavailable. */ }
      timings.length = 0; render();
    },
    "push-on": async target => { await changePush(true); },
    "push-off": async target => {
      await changePush(false);
      try { localStorage.removeItem(pushDoneKey); } catch { /* Storage can be unavailable. */ }
      render();
    },
    "couple-onboard-open": async target => {
      if (!(state.view === "leaders" && state.lists.onboarding && !state.errors.onboarding)) return;
      state.addCouple = true; render(); document.getElementById("new-couple-name")?.focus();
    },
    "couple-onboard-close": async target => { state.addCouple = false; render(); },
    "couple-onboard-refresh": async target => { if (!(state.view === "leaders")) return; await load("onboarding"); await load("couples"); render(); },
    "profile-edit": async target => { state.profileEdit = !state.profileEdit; render(); },
    "gathering-edit-open": async target => {
      const g = gatherings().find(x => x.itemId === target.dataset.id);
      if (!g || !canRemoveGathering(g)) return;
      state.gEditId = g.itemId; state.gaOpen = true; render();
      document.querySelector('[data-form="gathering-edit"]')?.scrollIntoView({ behavior: "smooth", block: "center" }); return;
    },
    "gathering-cancel": async target => { state.gEditId = ""; state.gaOpen = false; render(); },
    "gathering-del": async target => {
      const g = gatherings().find(x => x.itemId === target.dataset.id);
      if (!g || !canRemoveGathering(g) || !confirm(`Remove “${g.text}” from the calendar?`)) return;
      target.disabled = true;
      try {
        const fields = D.parse((state.rows.content || []).find(row => String(row.id) === g.itemId));
        await graph(`${base("content")}/items/${encodeURIComponent(g.itemId)}`, { method: "DELETE" });
        if (fields.flyerItemId) { try { await graph(`sites/${state.site.id}/lists/${encodeURIComponent("Site Assets")}/drive/items/${encodeURIComponent(fields.flyerItemId)}`, { method: "DELETE" }); } catch { /* Calendar item was removed; stale file can be cleaned up later. */ } }
        await load("content");
      } catch (error) { state.message = notice(error); }
      render(); return;
    },
    "name-order": async target => {
      if (!(state.leaderMode && isLeader())) return;
      const c = allCouples().find(x => x.itemId === target.dataset.id); if (!c) return;
      target.disabled = true;
      await updateCouple({ AppData: JSON.stringify({ ...c.app, nameOrder: spouse2First(c) ? "" : "21" }) }, c);
      render();
    },
    "toggle-mentor": async target => {
      if (!(state.leaderMode && isLeader())) return;
      const c = allCouples().find(x => x.itemId === target.dataset.id); if (!c) return;
      target.disabled = true;
      const on = !isMentor(c);
      await updateCouple({ AppData: JSON.stringify({ ...c.app, isMentor: on }) }, c);
      try { await mentorAccess(c, on); state.message = on ? "Marked as a mentor couple. They can now see their Branch numbers." : "Mentor couple removed, and their dashboard access was taken away."; }
      catch (error) { state.message = (on ? "Marked as a mentor couple, but their list access couldn’t be set: " : "Removed, but their list access couldn’t be changed: ") + (error.message || notice(error)); }
      render();
    },
    "mentor-branch": async target => {
      if (!(state.leaderMode && isLeader())) return;
      const c = allCouples().find(x => x.itemId === target.dataset.id), name = String(document.getElementById("mentor-branch")?.value || "").trim().slice(0, 60);
      if (!c || !name) return;
      target.disabled = true;
      for (const m of [c, ...menteesOf(c)]) await graph(`${base("couples")}/items/${encodeURIComponent(m.itemId)}/fields`, { method: "PATCH", body: JSON.stringify({ Branch: name }) });
      await load("couples"); state.message = `Branch set to ${name}.`; render();
    },
    "assign-mentor": async target => {
      if (!(state.leaderMode && isLeader())) return;
      const c = allCouples().find(x => x.itemId === target.dataset.id), sel = document.getElementById("assign-mentor");
      const m = allCouples().find(x => x.itemId === sel?.value);
      if (!c) return;
      target.disabled = true;
      const previous = mentorOf(c);
      await updateCouple(m ? { MentorCouple: emailsOf(m).join(";"), ...(m.branch ? { Branch: m.branch } : {}) } : { MentorCouple: null }, c);
      state.message = m ? `Assigned to ${pairNameOf(m)}.` : "Mentor assignment removed.";
      // Only the assigned mentor couple can see this couple's phones and emails.
      try {
        if (previous && previous.itemId !== m?.itemId) await contactAccess(c, previous, false);
        if (m && previous?.itemId !== m.itemId) await contactAccess(c, m, true);
      } catch (error) { state.message += " Their mentor couple’s access to contact details couldn’t be updated: " + (error.message || notice(error)); }
      render();
    },
    "react": async target => {
      const b = String(target.dataset.branch || ""), kind = target.dataset.kind, id = String(target.dataset.id || "").replace(/\D/g, "");
      if (!["heart", "up", "down"].includes(kind) || !id || (!isLeader() && b !== profile()?.branch)) return;
      target.disabled = true;
      if (target.dataset.mine) await graph(`${base("messages")}/items/${encodeURIComponent(target.dataset.mine)}`, { method: "DELETE" });
      else await graph(`${base("messages")}/items`, { method: "POST", body: JSON.stringify({ fields: { Title: `react:${id}:${kind}`, Branch: b, Message: "", AuthorName: myName() } }) });
      await load("messages"); render();
    },
    "delete-message": async target => {
      if (!confirm("Delete this message? This can’t be undone.")) return;
      target.disabled = true;
      await graph(`${base("messages")}/items/${encodeURIComponent(target.dataset.id)}`, { method: "DELETE" });
      await load("messages"); render();
    },
    "mentor-contacted": async target => {
      target.disabled = true;
      await graph(`${base("mentorRequests")}/items/${encodeURIComponent(target.dataset.id)}/fields`, { method: "PATCH", body: JSON.stringify({ Status: "Contacted" }) });
      await load("mentorRequests"); render();
    },
    "leader-request": async target => {
      const c = profile(); if (!c) throw new Error("No couple profile");
      target.disabled = true;
      // Saved privately like a mentor request; the pilot sync passes it on to the leaders only.
      await save("pilotIntake", `leader-request:${day()}`, { version: 1, kind: "leader-request", date: day() });
      state.leaderSent = true; render();
    },
    "mentor-request": async target => {
      const c = profile(); if (!c) throw new Error("No couple profile");
      target.disabled = true;
      // Saved privately; the pilot sync passes it on to the mentor couple and leaders.
      await save("pilotIntake", `mentor-request:${day()}`, { version: 1, kind: "mentor-request", date: day() });
      state.mentorSent = true; render();
    },
    "signout": async target => {
      if (push.busy) return;
      try { await changePush(false); } catch { /* Signing out still goes ahead if this device can't be unsubscribed. */ }
      controller.abort(); controller = new AbortController(); const account = state.account;
      try { localStorage.removeItem(snapKey()); } catch { /* Storage unavailable. */ }
      state.account = null; state.rows = {}; state.journal = null; state.shared = []; state.site = null; render();
      await auth.logoutRedirect({ account, postLogoutRedirectUri: C.redirectUri });
    }
  };
  document.addEventListener("click", async event => {
    const pick = event.target.closest("[data-couple]");
    if (pick) { state.coupleFrom = ["leaders", "mentor"].includes(state.view) ? state.view : "branch"; state.leaderMode = state.view === "leaders"; state.coupleId = pick.dataset.couple; state.view = "couple"; render(); window.scrollTo?.(0, 0); return; }
    const gday = event.target.closest("[data-gday]");
    if (gday) { state.gcal = { month: gday.dataset.gday.slice(0, 7), sel: gday.dataset.gday }; render(); return; }
    const gnav = event.target.closest("[data-gcal]");
    if (gnav && state.gcal) {
      const [y, m] = state.gcal.month.split("-").map(Number), t = day();
      const to = gnav.dataset.gcal === "today" ? t.slice(0, 7) : new Date(Date.UTC(y, m - 1 + (gnav.dataset.gcal === "next" ? 1 : -1), 1)).toISOString().slice(0, 7);
      state.gcal = { month: to, sel: gnav.dataset.gcal === "today" ? t : to + "-01" }; render(); return;
    }
    const view = event.target.closest("[data-view]");
    if (view && !state.loading) { if (view.dataset.view === "gather") state.gcal = null; state.view = view.dataset.view; state.message = ""; window.scrollTo?.(0, 0); await loadView(); window.scrollTo?.(0, 0); return; }
    const target = event.target.closest("[data-live]"); if (!target) return;
    const action = ACTIONS[target.dataset.live]; if (!action) return;
    try { await action(target); }
    catch (error) { state.message = notice(error); render(); }
  });
  document.addEventListener("change", async event => {
    if (event.target.id === "branch-view" && isLeader()) { state.branchView = event.target.value; render(); return; }
    if (event.target.id === "leader-week") {
      if (/^\d{4}-\d{2}-\d{2}$/.test(event.target.value)) { state.week = D.weekStart(event.target.value); render(); }
      return;
    }
    // Photo uploads from the profile page.
    const input = event.target;
    if (!["pf-photo", "pf-couple"].includes(input.id) || !input.files?.[0]) return;
    state.message = "Uploading photo…"; render();
    try { await uploadPhoto(input.dataset.field, input.files[0]); clearPhotos(); state.message = "Photo updated."; }
    catch (error) { state.message = error.userMessage || "Couldn’t update the photo. " + notice(error); }
    input.value = "";
    render();
  });
  document.addEventListener("submit", async event => {
    const form = event.target.closest("[data-form]"); if (!form) return;
    event.preventDefault(); const submit = form.querySelector('[type="submit"]');
    if (submit.disabled) return; submit.disabled = true;
    const status = form.querySelector(".form-status"), values = new FormData(form);
    if (form.dataset.form === "couple-onboarding") {
      if (state.view !== "leaders" || !state.lists.onboarding || state.errors.onboarding) return;
      status.textContent = "Queueing couple setup…";
      try {
        await queueCouple(values);
        state.addCouple = false;
        state.message = "Couple setup queued. Check the onboarding status before asking them to sign in.";
        render();
      } catch (error) {
        status.textContent = error.status ? notice(error) : error.message;
        submit.disabled = false;
      }
      return;
    }
    status.textContent = "Saving to SharePoint…";
    try {
      if (form.dataset.form === "answer") await save("answers", `prompt:${values.get("promptId")}:${day()}`, { version: 1, kind: "prompt-answer", promptId: values.get("promptId"), date: day(), answer: values.get("answer") });
      if (form.dataset.form === "checkin") {
        const cp = checkinPrompts(), ratings = [0,1,2,3].map(i=>Number(values.get(`rating${i}`)));
        const answers = cp.qs.map((q, i) => ({ q, a: String(values.get(`q${i}`) || "").trim() }));
        const summary = [...cp.rates.map((r, i) => `${r}: ${ratings[i] || "-"}/5`), "", ...answers.flatMap(x => [x.q, x.a || "-", ""])].join("\n").trim();
        // One check-in per person per week: update this week's if there is one.
        const logicalKey = myWeekCheckin()?.fields?.Title || `check-in:week:${D.weekStart(day())}`;
        await save("checkins", logicalKey, { version: 1, kind: "check-in", date: day(), ratings, prompts: cp.rates, answers, summary,
          need: answers[0]?.a || "", saw: answers[answers.length - 1]?.a || "", mentor: values.get("mentor") === "yes" });
      }
      if (form.dataset.form === "branch-message" || form.dataset.form === "branch-reply") {
        const c = profile(), text = String(values.get("text") || "").trim().slice(0, 2000), b = String(values.get("branch") || "");
        if (!text || !b || (!isLeader() && b !== c?.branch)) throw new Error("Write a message first.");
        const parent = form.dataset.form === "branch-reply" ? String(values.get("parent") || "").replace(/\D/g, "") : "";
        await graph(`${base("messages")}/items`, { method: "POST", body: JSON.stringify({ fields: { Title: parent ? "reply:" + parent : b, Branch: b, Message: text, AuthorName: myName() } }) });
        await load("messages");
      }
      if (form.dataset.form === "profile") {
        const anniv = String(values.get("anniversary") || ""), contact = String(values.get("contact") || ""), gathering = String(values.get("gathering") || "");
        if (anniv && !/^\d{4}-\d{2}-\d{2}$/.test(anniv)) throw new Error("Invalid date");
        const bday = String(values.get("birthday") || ""), phone = String(values.get("phone") || "").trim().slice(0, 40);
        if (bday && !/^\d{4}-\d{2}-\d{2}$/.test(bday)) throw new Error("Invalid date");
        const n = mySide() === "spouse2" ? "2" : "1";
        const allergies = String(values.get("allergies") || "").trim().slice(0, 200);
        const app = { ...(allCouples().find(x => x.itemId === profile()?.itemId)?.app || {}), [`allergies${n}`]: allergies };
        await updateCouple({ AppData: JSON.stringify(app), [`Spouse${n}Phone`]: phone || null, [`Spouse${n}Birthday`]: bday ? D.toDate(bday) : null, AnniversaryDate: anniv ? D.toDate(anniv) : null,
          PreferredContact: ["Text", "Call", "Email"].includes(contact) ? contact : null,
          PreferredGathering: ["In person", "Virtual"].includes(gathering) ? gathering : null });
        state.profileEdit = false;
      }
      if (form.dataset.form === "goal") {
        const goal = D.goals.find(item => item.key === values.get("goal"));
        const text = String(values.get("text") || "").trim();
        if (!goal || day() < goal.date || !text || text.length > 2000) throw new Error("Invalid goal");
        await updateJournal({ unionGoals: { ...D.parse(state.journal).unionGoals, [goal.key]: text } });
      }
      if (form.dataset.form === "sealed") await sealNote(String(values.get("text") || "").trim());
      if (["gathering-add", "gathering-edit"].includes(form.dataset.form)) {
        const editing = form.dataset.form === "gathering-edit";
        if (!canAddEveryone() && !canAddBranch()) throw new Error("Only ministry leaders and Branch leaders can manage dates.");
        const ymd = /^\d{4}-\d{2}-\d{2}$/;
        const title = String(values.get("title") || "").trim().slice(0, 120), date = String(values.get("date") || ""), endIn = String(values.get("end") || "");
        if (!title || !ymd.test(date)) throw new Error("Add a name and a date.");
        const existingItem = editing ? (state.rows.content || []).find(item => String(item.id) === form.dataset.id) : null;
        const existing = existingItem ? D.parse(existingItem) : {};
        const existingRow = editing ? gatherings().find(g => g.itemId === form.dataset.id) : null;
        if (editing && (!existingItem || !existingRow || !canRemoveGathering(existingRow))) throw new Error("You no longer have permission to edit this gathering. Refresh and try again.");
        const scope = canAddEveryone() ? String(values.get("scope") || "").trim() : myBranchName();
        let flyer = existing.flyer || "", flyerItemId = existing.flyerItemId || "";
        const file = values.get("flyer");
        if (values.get("removeFlyer") === "yes") { flyer = ""; flyerItemId = ""; }
        if (file && file.size) { const uploaded = await uploadGatheringFlyer(file); flyer = uploaded.url; flyerItemId = uploaded.itemId; }
        const app = { ...existing, version: 1, added: true, by: existing.by || myName(),
          end: ymd.test(endIn) && endIn > date ? endIn : "", when: String(values.get("when") || "").trim().slice(0, 120),
          details: String(values.get("details") || "").trim().slice(0, 1000), branch: scope, flyer, flyerItemId };
        const fields = { Title: title, Kind: "Gathering", PromptDate: `${date}T12:00:00Z`, AppData: JSON.stringify(app) };
        if (editing) await graph(`${base("content")}/items/${encodeURIComponent(existingItem.id)}/fields`, { method: "PATCH", body: JSON.stringify(fields) });
        else await graph(`${base("content")}/items`, { method: "POST", body: JSON.stringify({ fields }) });
        if (existing.flyerItemId && existing.flyerItemId !== flyerItemId) {
          try { await graph(`sites/${state.site.id}/lists/${encodeURIComponent("Site Assets")}/drive/items/${encodeURIComponent(existing.flyerItemId)}`, { method: "DELETE" }); } catch { /* Updated calendar record keeps the new flyer. */ }
        }
        await load("content"); state.gcal = { month: date.slice(0, 7), sel: date }; state.gaOpen = false; state.gEditId = "";
      }
      if (form.dataset.form === "rsvp") {
        const event = values.get("event"), response = values.get("response");
        const published = !!eventDetails(event);
        if (!published || !D.events.includes(event) || !["yes", "no"].includes(response)) throw new Error("Invalid RSVP");
        await save("pilotIntake", `rsvp:${SEASON}:${event}`, { version: 1, kind: "rsvp", season: SEASON, event, response });
      }
      if (form.dataset.form === "journal") {
        const couple = profile();
        if (!state.journal || !couple?.journalItemId) throw new Error("Refresh the journal before saving.");
        const entry = { version: 1, kind: "journal-entry", id: crypto.randomUUID(), date: new Date().toISOString(), text: String(values.get("text") || "") };
        D.validate(entry);
        await addJournalNote(entry, couple);
        await loadJournal();
      }
      state.message = ["branch-message", "branch-reply", "gathering-add"].includes(form.dataset.form) ? "" : "Saved to SharePoint."; render();
    } catch (error) {
      // Show our own plain-language messages; fall back to the generic connection notice for Microsoft/network errors.
      const own = !error.status && error.name === "Error" && error.message;
      if (status) status.textContent = own ? error.message : notice(error);
      submit.disabled = false;
    }
  });
