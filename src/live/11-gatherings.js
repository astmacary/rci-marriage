  // Gatherings calendar, laid out like the Security app's calendar: tap a day to see details and RSVP.
  // Gatherings everyone sees, plus Branch-only dates for that Branch's couples (leaders see all of them).
  const myBranchName = () => String(myCouple()?.branch || "").trim();
  const canSeeGathering = g => !g.branch || isLeader() || g.branch.toLowerCase() === myBranchName().toLowerCase();
  const canAddEveryone = () => isLeader();
  const canAddBranch = () => isMentor(myCouple()) && !!myBranchName();
  const canRemoveGathering = g => !!g.added && (isLeader() || (canAddBranch() && String(g.branch || "").toLowerCase() === myBranchName().toLowerCase()));
  function gatherings() {
    return contentRows().map(({ item, data }) => ({ ...data, itemId: String(item.id || "") })).filter(row => row.kind === "gathering" && /^\d{4}-\d{2}-\d{2}$/.test(String(row.date || "")) && canSeeGathering(row))
      .map(row => ({ ...row, end: /^\d{4}-\d{2}-\d{2}$/.test(String(row.end || "")) && row.end > row.date ? row.end : row.date })).sort((a, b) => a.date.localeCompare(b.date));
  }
  const ymdAdd = (ymd, n) => { const [y, m, d] = ymd.split("-").map(Number); return new Date(Date.UTC(y, m - 1, d + n)).toISOString().slice(0, 10); };
  function rsvpForm(event) {
    const details = eventDetails(event);
    if (!details) return empty("RSVPs open closer to the date.");
    const saved = own("pilotIntake").find(item => item.fields?.Title === `rsvp:${SEASON}:` + event);
    const selection = saved ? D.parse(saved).response : "";
    return `<form data-form="rsvp"><input type="hidden" name="event" value="${event}">
      <fieldset style="border:0;margin:0;padding:0"><legend class="sub" style="padding:0;margin-bottom:6px">Your RSVP${selection ? ` · saved: ${selection === "yes" ? "We’re going" : "Can’t make it"}` : ""}</legend><div class="grid2">${[["yes","We’re going"],["no","Can’t make it"]].map(([value,text]) =>
        `<label class="tog-check"><input type="radio" name="response" value="${value}" required ${selection === value ? "checked" : ""}><span>${text}</span></label>`).join("")}</div></fieldset><button class="btn" type="submit" style="margin-top:10px">Save RSVP</button><p class="form-status sub" role="status"></p></form>`;
  }
  function addGatheringForm(sel, gathering = null) {
    const editing = !!gathering;
    const branches = [...new Set(allCouples().map(c => String(c.branch || "").trim()).filter(Boolean))].sort();
    const scope = canAddEveryone()
      ? `<label for="ga-scope">Who can see it</label><select id="ga-scope" name="scope"><option value="">Everyone</option>${branches.map(b => `<option value="${esc(b)}" ${gathering?.branch?.toLowerCase() === b.toLowerCase() ? "selected" : ""}>${esc(b)} Branch only</option>`).join("")}</select>`
      : `<input type="hidden" name="scope" value="${esc(myBranchName())}"><p class="sub" style="margin:0">Only the ${esc(myBranchName())} Branch will see this date.</p>`;
    const opener = editing ? `<svg aria-hidden="true" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>` : `<svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4M12 13v6M9 16h6"/></svg>`;
    return `<details class="cal-add" style="gap:10px"${state.gaOpen ? " open" : ""}><summary class="iconbtn" aria-label="${editing ? "Edit gathering date" : "Add a date"}" title="${editing ? "Edit gathering date" : "Add a date"}" style="list-style:none;box-sizing:border-box;width:40px;height:40px;min-width:40px;padding:0;border-radius:50%;font-size:14px">${opener}</summary>
      <form data-form="${editing ? "gathering-edit" : "gathering-add"}" data-id="${editing ? esc(gathering.itemId) : ""}" style="display:flex;flex-direction:column;gap:8px;margin-top:8px">
        <label for="ga-title">Name</label><input id="ga-title" name="title" required maxlength="120" placeholder="e.g. Branch dinner" value="${esc(gathering?.text || "")}">
        <div class="grid2"><div><label for="ga-date">Date</label><input id="ga-date" name="date" type="date" required value="${esc(gathering?.date || sel)}"></div>
        <div><label for="ga-end">Last day (optional)</label><input id="ga-end" name="end" type="date" value="${esc(gathering?.end === gathering?.date ? "" : gathering?.end || "")}"></div></div>
        <label for="ga-when">Time &amp; place (optional)</label><input id="ga-when" name="when" maxlength="120" placeholder="e.g. 6:30 PM · Fellowship Hall" value="${esc(gathering?.when || "")}">
        <label for="ga-details">Details (optional)</label><textarea id="ga-details" name="details" rows="3" maxlength="1000">${esc(gathering?.details || "")}</textarea>
        <label for="ga-flyer">Flyer (optional, image or PDF up to 4 MB)</label><input id="ga-flyer" name="flyer" type="file" accept="image/*,application/pdf">
        ${gathering?.flyer ? `<p class="sub">Current flyer: <a href="${esc(D.safeLink(gathering.flyer))}" target="_blank" rel="noopener noreferrer">View flyer</a>. <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" name="removeFlyer" value="yes" style="width:20px;height:20px"> Remove flyer</label></p>` : ""}
        ${scope}
        <div class="row" style="justify-content:flex-start;gap:8px"><button class="btn" type="submit">${editing ? "Save changes" : "Add to calendar"}</button>${editing ? '<button class="btn ghost" type="button" data-live="gathering-cancel">Cancel</button>' : ""}</div><p class="form-status sub" role="status"></p></form></details>`;
  }
  function gather() {
    if (state.errors.content || state.errors.pilotIntake) return card("Gather", empty(state.errors.content || state.errors.pilotIntake));
    const list = gatherings(), t = day();
    const people = (state.rows.couples || []).map(item => D.read("couples", item)).filter(c => c.kind === "couple" && c.active !== false);
    const first = n => String(n || "").trim().split(/\s+/)[0];
    const yearly = ymd => people.flatMap(c => [
      D.sameYearlyDay(c.birthday1, ymd) ? { kind: "birthday", text: `${first(c.spouse1Name) || "Spouse"}’s birthday` } : null,
      D.sameYearlyDay(c.birthday2, ymd) ? { kind: "birthday", text: `${first(c.spouse2Name) || "Spouse"}’s birthday` } : null,
      D.sameYearlyDay(c.anniversary, ymd) ? { kind: "anniversary", text: `${[first(c.spouse1Name), first(c.spouse2Name)].filter(Boolean).join(" & ") || "Couple"}’s anniversary`, years: Number(ymd.slice(0, 4)) - Number(c.anniversary.slice(0, 4)) } : null
    ]).filter(Boolean);
    const on = ymd => list.filter(g => g.date <= ymd && ymd <= g.end);
    if (!state.gcal) state.gcal = { month: t.slice(0, 7), sel: t };
    const { month, sel } = state.gcal, [y, m] = month.split("-").map(Number);
    const lead = new Date(Date.UTC(y, m - 1, 1)).getUTCDay(), dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const start = ymdAdd(`${month}-01`, -lead), weeks = Math.ceil((lead + dim) / 7);
    let cells = "";
    for (let n = 0; n < weeks * 7; n++) {
      const k = ymdAdd(start, n), ev = on(k), yr = yearly(k);
      const marks = (ev.length ? "<i></i>" : "") + (yr.some(x => x.kind === "birthday") ? '<span aria-hidden="true">🎂</span>' : "") + (yr.some(x => x.kind === "anniversary") ? '<span aria-hidden="true">💍</span>' : "");
      cells += `<button type="button" class="dcell${k.slice(0, 7) !== month ? " out" : ""}${k === t ? " today" : ""}${k === sel ? " sel" : ""}" data-gday="${k}" aria-label="${esc(longDate(k))}${[...ev, ...yr].length ? ", " + esc([...ev, ...yr].map(g => g.text).join(", ")) : ""}"><span>${Number(k.slice(8))}</span><span class="dots">${marks}</span></button>`;
    }
    const title = new Intl.DateTimeFormat("en-US", { month: "long", year: "numeric", timeZone: "UTC" }).format(new Date(Date.UTC(y, m - 1, 1)));
    const today = on(sel);
    const yrSel = yearly(sel);
    const celebrate = yrSel.length ? `<section class="card" style="gap:8px">${yrSel.map(x => `<div style="display:flex;align-items:center;gap:10px"><span aria-hidden="true" style="font-size:20px">${x.kind === "birthday" ? "🎂" : "💍"}</span><span style="font-weight:600">${esc(x.text)}${x.kind === "anniversary" && x.years > 0 ? ` <span class="sub" style="font-weight:400">· ${x.years} year${x.years === 1 ? "" : "s"}</span>` : ""}</span></div>`).join("")}</section>` : "";
    const detail = celebrate + (today.length ? today.map(g => `<section class="card"><span class="label" style="color:var(--fig)">${esc(g.when || longDate(g.date))}${g.branch ? ` · ${esc(g.branch)} Branch only` : ""}</span>
        <div style="font-size:17px;font-weight:700">${esc(g.text)}</div>
        ${g.details ? `<p class="sub" style="white-space:pre-wrap">${esc(g.details)}</p>` : `<p class="sub">Time and place to be announced.</p>`}
        ${g.flyer && D.safeLink(g.flyer) ? `<a href="${esc(D.safeLink(g.flyer))}" target="_blank" rel="noopener noreferrer">View flyer</a>` : ""}
        ${D.events.includes(g.event) ? rsvpForm(g.event) : g.added ? "" : `<p class="sub" style="font-size:13px">RSVPs open closer to the date.</p>`}
        ${canRemoveGathering(g) ? `<div style="display:flex;gap:8px;flex-wrap:wrap"><button type="button" class="btn ghost" data-live="gathering-edit-open" data-id="${esc(g.itemId)}">Edit date</button><button type="button" class="btn ghost" data-live="gathering-del" data-id="${esc(g.itemId)}" style="color:var(--danger,#B3261E)">Remove date</button></div>` : ""}</section>`).join("")
      : celebrate ? "" : `<section class="card"><p class="sub" style="text-align:center;margin:0">Nothing on this date.</p></section>`);
    const upcoming = list.map(g => `<button type="button" class="card" data-gday="${g.date}" style="flex-direction:row;justify-content:space-between;align-items:center;cursor:pointer;font:inherit;color:var(--ink);text-align:left;padding:12px 16px"><span style="font-weight:700">${esc(g.text)}${g.branch ? ` <span class="sub" style="font-weight:400">· ${esc(g.branch)}</span>` : ""}</span><span class="sub">${esc(longDate(g.date))}</span></button>`).join("");
    const editTarget = state.gEditId ? list.find(g => g.itemId === state.gEditId) : null;
    const addForm = editTarget && canRemoveGathering(editTarget) ? addGatheringForm(sel, editTarget) : (canAddEveryone() || canAddBranch()) ? addGatheringForm(sel) : "";
    return `<section class="card cal-panel"><div class="cal-head"><h2>${esc(title)}</h2>
        <button type="button" class="btn ghost" data-gcal="today" style="padding:6px 10px;min-height:0">Today</button>
        <button type="button" class="iconbtn" data-gcal="prev" aria-label="Previous month">‹</button><button type="button" class="iconbtn" data-gcal="next" aria-label="Next month">›</button></div>
        <div class="grid7">${["Sun","Mon","Tue","Wed","Thu","Fri","Sat"].map(x => `<div class="dowh">${x}</div>`).join("")}${cells}</div></section>
      <div class="row" style="justify-content:space-between;align-items:center;gap:8px;margin:4px 0 0"><h2 class="label" style="margin:0;color:var(--muted)">${esc(longDate(sel))}</h2>${addForm}</div>${detail}
      <h2 class="label" style="margin:4px 0 0;color:var(--muted)">${SEASON} Gatherings</h2>
      <p class="sub" style="font-size:13px;font-style:italic;margin:0">These are projected dates, pending the church calendar.</p>${upcoming}`;
  }
