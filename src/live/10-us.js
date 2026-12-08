  // This person's check-in for the current ministry week (Monday–Sunday), if they've sent one.
  // Older check-ins were saved per day, so this matches by week rather than by the saved title.
  function myWeekCheckin() {
    const week = D.weekStart(day());
    return own("checkins").filter(item => { const date = D.read("checkins", item).date; return date && D.weekStart(date) === week; })
      .sort((a, b) => String(b.lastModifiedDateTime || "").localeCompare(String(a.lastModifiedDateTime || "")))[0] || null;
  }
  // Answers saved this week, for filling the form back in: ratings and each question's answer from the summary.
  function weekCheckinValues(item, cp) {
    if (!item) return { ratings: [], answers: [], mentor: false };
    const data = D.read("checkins", item), lines = String(item.fields?.Summary || "").split("\n");
    // An answer can span several lines, so take everything between its question and the next one.
    const starts = cp.qs.map(q => lines.indexOf(q));
    const answers = cp.qs.map((q, i) => {
      const at = starts[i], next = starts.slice(i + 1).find(n => n > at);
      const a = at >= 0 ? lines.slice(at + 1, next ?? lines.length).join("\n").trim() : "";
      if (a && a !== "-") return a;
      return i === 0 ? String(data.need || "") : i === cp.qs.length - 1 ? String(data.saw || "") : "";
    });
    return { ratings: Array.isArray(data.ratings) ? data.ratings.map(Number) : [], answers, mentor: !!data.mentor };
  }
  function checkin() {
    const cp = checkinPrompts(), prior = myWeekCheckin(), saved = weekCheckinValues(prior, cp);
    return `<form data-form="checkin" style="display:flex;flex-direction:column;gap:12px">
      <section class="card" style="gap:14px">${label("How we’re doing this week")}<p class="sub" style="font-size:15px;font-weight:600;color:var(--ink)">How was this week?</p><p class="sub" style="font-size:13px;margin-top:-8px">1 = not at all, 5 = very</p>
      ${cp.rates.map((name, i) => `<fieldset style="border:0;margin:0;padding:0;display:flex;flex-direction:column;gap:6px"><legend style="font-size:15px;font-weight:600;padding:0;margin-bottom:6px">${esc(name)}</legend><div class="rates">${[1,2,3,4,5].map(n => `<label class="rate"><input type="radio" name="rating${i}" value="${n}" required ${saved.ratings[i] === n ? "checked" : ""}><span>${n}</span></label>`).join("")}</div></fieldset>`).join("")}</section>
      <section class="card" style="gap:12px">${label("This week’s questions")}${cp.qs.map((q, i) => `<label for="live-q${i}">${esc(q)}</label><textarea id="live-q${i}" name="q${i}" maxlength="6000" rows="2">${esc(saved.answers[i] || "")}</textarea>`).join("")}</section>
      ${prior ? `<p class="sub" style="margin:0;font-weight:600;color:var(--fig)">You’ve checked in this week. Sending again updates it.</p>` : ""}
      <button class="btn" type="submit">${prior ? "Update check-in" : "Send check-in"}</button><p role="status" class="form-status sub" style="margin:0"></p>
      <section class="card"><label class="tog-check"><input type="checkbox" name="mentor" value="yes" ${saved.mentor ? "checked" : ""}><span>We’d like our mentor couple to reach out</span></label><p class="sub" style="font-size:13px">Optional. Only your mentor couple gets a heads-up, with no details.</p></section>
      </form>`
      + panel("Our Check-In History", sharedList("check-in", 8, "Check-ins you and your spouse save will appear here."));
  }
  const entryDate = value => { const t = Date.parse(value); return Number.isFinite(t) ? longDate(day(new Date(t))) : String(value || ""); };
  function journal() {
    if (state.errors.couples || state.errors.reveals) return card("Our Journal", empty(state.errors.reveals || state.errors.couples));
    if (!state.journal) return card("Our Journal", empty("Your couple profile has not been linked to its private journal folder yet. Ask a ministry administrator to finish setup."));
    const legacy = D.parse(state.journal).entries;
    const entries = [...(state.notes || []), ...(Array.isArray(legacy) ? legacy : []).filter(entry => !(state.notes || []).some(note => note.id === String(entry.id || entry.date || "")))]
      .sort((a, b) => String(a.date).localeCompare(String(b.date)));
    return card("Our shared journal", `<p class="sub">Notes added here are only visible to the two of you.</p>
      ${entries.map(entry=>`<article style="border-top:1px solid var(--line)"><p class="sub">${esc(entryDate(entry.date))}</p><p style="white-space:pre-wrap">${esc(entry.text)}</p></article>`).join("")}
      <form data-form="journal"><textarea id="journal-note" aria-label="Write a note to each other" placeholder="Write a note to each other…" name="text" maxlength="6000" rows="4" required></textarea><button class="btn" type="submit">Save to our journal</button><p role="status" class="form-status"></p></form>`) + sealed() + card("All our reveals", sharedList("reveal", 400, "No reveals yet."));
  }
  function pilotJournal() {
    const issue = state.errors.couples || state.errors.reveals;
    if (!state.journal) return card("Our Orchard", empty(issue || "Ask a ministry administrator to link your couple profile."));
    const data = D.parse(state.journal);
    const months = Array.isArray(data.pilotMonths) ? data.pilotMonths : [];
    const curMonth = parts().m;
    const orchard = `<section class="card" style="padding:14px"><div class="orchard">${FRUIT.map((f, index) => {
      const key = `${SEASON}-` + String(index + 1).padStart(2, "0");
      const st = months.includes(key) ? "done" : String(parts().y) === SEASON && index + 1 === curMonth ? "now" : "later";
      const fill = st === "done" ? FRUIT_COLOR[index] : st === "now" ? "rgba(196,149,95,.35)" : "none";
      const stroke = st === "done" ? FRUIT_COLOR[index] : st === "now" ? "#C4955F" : "#9AA3AE";
      return `<div class="orchard-cell${st === "now" ? " now" : ""}" role="img" aria-label="${f[0]}, ${f[1]}, ${st === "done" ? "gathered" : st === "now" ? "in progress" : "not yet"}"><svg aria-hidden="true" width="40" height="40" viewBox="0 0 40 40"><circle cx="20" cy="23" r="12" fill="${fill}" stroke="${stroke}" stroke-width="2" stroke-dasharray="${st === "done" ? "0" : "3 3"}"/><path d="M20 11c0-4.5 3.5-7 8-7 0 4.5-3.5 7-8 7z" fill="${st === "later" ? "#9AA3AE" : "#C4955F"}"/></svg><small>${f[0].slice(0,3)}</small><b>${esc(monthFocus(key)?.focus || f[1])}</b></div>`;
    }).join("")}</div><p class="sub" style="font-size:13px">A month fills in after either of you answers a prompt or checks in.</p></section>`;
    const goals = D.goals.map(goal => {
      const saved = data.unionGoals?.[goal.key] || "";
      if (day() < goal.date) return card(goal.label, empty("Opens " + longDate(goal.date) + "."));
      return card(goal.label, `<form data-form="goal"><input type="hidden" name="goal" value="${goal.key}">
        <label for="goal-${goal.key}">Our ${goal.label.toLowerCase()} goal</label>
        <textarea id="goal-${goal.key}" name="text" required maxlength="2000" rows="4">${esc(saved)}</textarea>
        <button class="btn" type="submit">Save goal</button><p class="form-status" role="status"></p></form>`);
    }).join("");
    const released = Array.isArray(data.releasedNotes) ? data.releasedNotes : [];
    const monthName = ym => { const m = Number(String(ym).slice(5, 7)); return FRUIT[m - 1] ? `${FRUIT[m - 1][0]} ${String(ym).slice(0, 4)}` : String(ym); };
    const notes = released.map(note => `<article style="border-top:1px solid var(--line);padding-top:10px"><p class="sub" style="margin:0 0 4px">${esc(note.author)} · ${esc(monthName(note.month))}</p><p style="white-space:pre-wrap;margin:0">${esc(note.text)}</p></article>`).join("");
    return orchard + `<h2 class="label" style="margin:4px 0 0;color:var(--muted)">Our Union Goals</h2>` + goals
      + card("Sealed notes", notes || empty("Sealed notes appear here after they’re released at the end of each month."));
  }
  function sealed() {
    const config = sealedConfig();
    if (state.errors.content || state.errors.pilotIntake) return card("Sealed note", empty(state.errors.content || state.errors.pilotIntake));
    const month = day().slice(0, 7);
    const releaseAt = D.monthlyRelease(month);
    const saved = own("pilotIntake").some(item => item.fields?.Title === `sealed:${month}`);
    if (saved) return card("Sealed note", empty("Your note is sealed. It will appear in Our Orchard after it’s released at the end of the month."));
    if (day() < D.seasonDates.sealedOpens) return card("Sealed note", empty("Opens " + longDate(D.seasonDates.sealedOpens) + "."));
    if (!config?.publicKey || !Number.isFinite(releaseAt)) return card("Sealed note", empty("The ministry is preparing the release."));
    if (Date.now() >= releaseAt) return card("Sealed note", empty("The submission window has closed."));
    const release = new Intl.DateTimeFormat("en-US", { dateStyle: "long", timeStyle: "short", timeZone: "America/New_York" }).format(new Date(releaseAt));
    return card("Sealed note", `<p class="sub">Opens ${esc(release)} Eastern. Your note is encrypted when you seal it and can’t be reopened in the app before release.</p>
      <form data-form="sealed"><label for="sealed-note">A note to your spouse</label><textarea id="sealed-note" name="text" rows="5" required maxlength="2000"></textarea>
      <button class="btn" type="submit">Seal my note</button><p class="form-status" role="status"></p></form>`);
  }
