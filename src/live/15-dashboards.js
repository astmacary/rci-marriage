  const leaders = () => isLeader() ? dashboard("all") : card("Leader dashboard", empty("The Leader dashboard is only for the ministry leaders."));
  const mentorDash = () => dashboard("mentor");
  const myCouple = () => allCouples().find(c => c.itemId === profile()?.itemId) || null;
  const myBranchCouples = () => { const me = myCouple(); if (!me) return [];
    const ids = new Set(menteesOf(me).map(c => c.itemId));
    return allCouples().filter(c => c.itemId !== me.itemId && (ids.has(c.itemId) || (me.branch && c.branch === me.branch && !isMentor(c)))); };
  const coupleInitials = c => sides(c).map(n => c["spouse" + n + "Name"]).map(n => String(n || "?").trim()[0] || "?").join("&");
  // A couple's round avatar button; pass the signed-in couple's key to mark them as "You".
  const circleOf = (c, mineKey) => { const me = mineKey && c.coupleKey === mineKey;
    return `<button type="button" class="av-btn${me ? " me" : ""}${isMentor(c) ? " mentor" : ""}" data-couple="${esc(c.itemId)}"><span><img alt="" data-photo="${esc(c.couplePhoto || "")}" hidden><b>${esc(coupleInitials(c))}</b></span>${me ? "You" : esc(pairNameOf(c))}</button>`; };
  function dashboard(scope) {
    const mentorView = scope === "mentor";
    if (state.errors.couples) return card("Dashboard", empty(state.errors.couples));
    if (mentorView && !isMentor(myCouple()) && !isLeader()) return card("Mentor dashboard", empty("This dashboard is for mentor couples."));
    const everyone = allCouples();
    const roster = (mentorView ? myBranchCouples() : everyone).map(c => ({ ...c, id: String(c.itemId) }));
    const parts = (state.rows.participation || []).map(D.parse).filter(r => r.kind === "participation");
    const ids = new Set(roster.map(c => c.id));
    const month = day().slice(0, 7), monthName = FRUIT[Number(month.slice(5)) - 1];
    const week = parts.filter(r => r.week === state.week);
    const did = (rows, c, flag) => rows.some(r => String(r.coupleId) === c.id && (!flag || r[flag]));
    // A week (Monday–Sunday) counts toward every month it touches, so a month's first days aren't missed.
    const touchesMonth = week => /^\d{4}-\d{2}-\d{2}$/.test(String(week || "")) && week.slice(0, 7) <= month && D.weekStart(week) === week && new Date(Date.parse(week + "T00:00:00Z") + 6 * 86400000).toISOString().slice(0, 7) >= month;
    const tookPart = roster.filter(c => parts.some(r => String(r.coupleId) === c.id && touchesMonth(r.week) && (r.answered || r.checkedIn))).length;
    // A Branch's mentor couple: the mentor couple in it, or the mentor its couples are assigned to.
    const branchMentor = cs => { const m = cs.find(isMentor) || cs.map(c => mentorOf(c, everyone)).find(Boolean); return m ? pairNameOf(m) : "—"; };
    const rsvps = (state.rows.rsvps || []).map(D.parse).filter(r => r.kind === "rsvp" && r.response === "yes");
    const going = ev => new Set(rsvps.filter(r => r.event === ev && (!mentorView || ids.has(String(r.coupleId)))).map(r => String(r.coupleId))).size;
    const keys = new Set(roster.map(c => String(c.coupleKey)));
    const requests = (state.rows.mentorRequests || []).map(item => ({ id: item.id, f: item.fields || {}, at: item.createdDateTime || "" }))
      .map(r => ({ ...r, toLeaders: String(r.f.Title || "").startsWith("leader:") }))
      .filter(r => !mentorView || (!r.toLeaders && keys.has(String(r.f.CoupleKey || "")))).sort((a, b) => b.at.localeCompare(a.at));
    const open = requests.filter(r => (r.f.Status || "New") !== "Contacted");
    const branches = [...new Set(roster.map(c => c.branch || "Unassigned"))].sort();
    const status = pct => pct >= .8 ? ["Healthy", "good"] : pct >= .4 ? ["Watch", "watch"] : ["Reach out", "reach"];
    const bar = (n, d) => `<span class="meter"><i style="width:${d ? Math.round(n / d * 100) : 0}%"></i></span>`;
    const tile = (lbl, big, small, hot) => `<div class="tile${hot ? " hot" : ""}"><span class="sub">${lbl}</span><b>${big}</b><span class="sub" style="font-size:13px">${small}</span></div>`;
    const tiles = `<div class="tiles">${mentorView ? tile("Couples in your Branch", roster.length, esc(myCouple()?.branch || "Your Branch")) : tile("Couples enrolled", roster.length, `${branches.length} Branch${branches.length === 1 ? "" : "es"}`)}
      ${tile(`Took part in ${monthName[0]}`, `${tookPart} of ${roster.length}`, "Answered or checked in")}
      ${tile("Retreat interest", going("retreat"), "couples · RSVP’d yes")}
      ${tile("Open mentor requests", open.length, "Reach out within a week", open.length > 0)}</div>`;
    const perCouple = `<section class="card dash"><h2>Couple health</h2><div class="scroll"><table class="health"><thead><tr><th>Couple</th><th>Sunday <span class="br-sm">Check In</span></th><th>Reveal <span class="br-sm">Together</span></th><th>Status</th></tr></thead><tbody>${roster.map(c => {
        const ci = did(week, c, "checkedIn"), an = did(week, c, "answered"), [st, cls] = status(ci || an ? (ci && an ? 1 : .5) : 0);
        return `<tr><td><b>${esc(pairNameOf(c))}</b></td><td>${ci ? "✓" : "—"}</td><td>${an ? "✓" : "—"}</td><td><span class="pill st-${cls}">${st}</span></td></tr>`;
      }).join("") || `<tr><td colspan="4">No couples are assigned to you yet.</td></tr>`}</tbody></table></div>
      <label for="leader-week" class="sub" style="margin-top:6px">Week containing</label><input id="leader-week" type="date" value="${state.week}" style="max-width:220px"></section>`;
    const health = `<section class="card dash"><h2>Branch health</h2><div class="scroll"><table class="health"><thead><tr><th>Branch</th><th class="hide-sm">Mentor couple</th><th>Sunday <span class="br-sm">Check Ins</span></th><th>Reveal <span class="br-sm">Together</span></th><th>Status</th></tr></thead><tbody>${branches.map(b => {
        const cs = roster.filter(c => (c.branch || "Unassigned") === b), n = cs.length;
        const ci = cs.filter(c => did(week, c, "checkedIn")).length, an = cs.filter(c => did(week, c, "answered")).length;
        const [st, cls] = status(n ? Math.max(ci, an) / n : 0);
        return `<tr><td><b>${esc(b)}</b></td><td class="hide-sm">${esc(branchMentor(cs))}</td><td><span class="meter-row">${bar(ci, n)}${ci} of ${n}</span></td><td>${an} of ${n}</td><td><span class="pill st-${cls}">${st}</span></td></tr>`;
      }).join("") || `<tr><td colspan="5">No active couples are listed.</td></tr>`}</tbody></table></div>
      <label for="leader-week" class="sub" style="margin-top:6px">Week containing</label><input id="leader-week" type="date" value="${state.week}" style="max-width:220px"><p class="sub" style="font-size:13px">Week of ${esc(longDate(state.week))} · Monday through Sunday, Eastern time</p></section>`;
    const coupleOf = key => roster.find(c => c.coupleKey === key);
    const mentor = `<section class="card dash"><h2>Mentor requests</h2>${state.errors.mentorRequests ? empty(state.errors.mentorRequests) : requests.slice(0, 8).map(r => {
        const c = coupleOf(r.f.CoupleKey), when = r.at ? new Intl.DateTimeFormat("en-US", { month: "short", day: "numeric", timeZone: "America/New_York" }).format(new Date(r.at)) : "";
        const done = (r.f.Status || "New") === "Contacted";
        return `<div class="req"><div><b>${esc(c ? pairNameOf(c) : r.f.CoupleKey || "Couple")}</b><span class="sub">${r.toLeaders ? "<b style=\"color:var(--fig)\">For Pastor Marvin &amp; Ashley</b> · " : ""}${esc(r.f.Branch || c?.branch || "")}${when ? " · asked " + esc(when) : ""}</span></div>
          <button type="button" class="btn ${done ? "" : "ghost"} small-btn" data-live="mentor-contacted" data-id="${esc(r.id)}" ${done ? "disabled" : ""}>${done ? "Contacted ✓" : "Mark contacted"}</button></div>`;
      }).join("") || empty("No mentor requests yet.")}</section>`;
    const events = [["harvest", "Harvest Celebration"], ["retreat", "Marriage Retreat"]];
    const signups = `<section class="card dash"><h2>Sign-ups</h2>${state.errors.rsvps ? empty(state.errors.rsvps) : events.map(([k, name]) => `<div class="signup"><div class="row"><b>${name}</b><span>${going(k)} going</span></div>${bar(going(k), roster.length)}</div>`).join("")}</section>`;
    const content = contentRows().map(row => row.data);
    const cols = [["video", "Leader Video"], ["devotional", "Devotional"]];
    const curM = Number(month.slice(5));
    const cell = (m, kind, y = Number(SEASON)) => {
      const ym = `${y}-${String(m).padStart(2, "0")}`;
      const water = kind === "challenge" && monthFocus(ym)?.water;
      const uploaded = kind === "video" && state.leaderVideos?.[ym];
      const has = uploaded || water || content.some(r => r.kind === kind && String(r.date || "").startsWith(ym));
      const live = has && day() >= ym + (water ? "-08" : "-01");
      if (kind === "video" && !has && !state.videoIssue) {
        return `<button class="pill cs-none" type="button" data-live="upload-leader-video" data-month="${ym}" aria-label="Add ${FRUIT[m - 1][0]} leader video" style="border:0;cursor:pointer">Add video</button>`;
      }
      return `<span class="pill cs-${live ? "live" : has ? "ready" : "none"}">${live ? "Live" : has ? "Ready" : "Not started"}</span>`;
    };
    const schedule = `<section class="card dash"><div class="row" style="flex-wrap:wrap"><h2>Content schedule</h2><span style="display:flex;gap:6px;flex-wrap:wrap"><span class="pill cs-live">Live</span><span class="pill cs-ready">Ready</span><span class="pill cs-none">Not started</span></span></div>
      <div class="scroll"><table><thead><tr><th>Month</th><th>Fruit</th>${cols.map(c => `<th>${c[1]}</th>`).join("")}</tr></thead><tbody>${(day() < `${SEASON}-01-01` ? [[11, Number(SEASON) - 1], [12, Number(SEASON) - 1]] : []).map(([m, y]) => { const f = FRUIT[m - 1], ym = `${y}-${m}`;
          return `<tr${day().startsWith(ym) ? ' class="cur"' : ""}><td><b>${f[0].slice(0, 3)} ${y}</b></td><td>${esc(monthFocus(ym)?.focus || f[1])}</td>${cols.map(c => `<td>${cell(m, c[0], y)}</td>`).join("")}</tr>`; }).join("")}${FRUIT.map((f, i) =>
        `<tr${day().startsWith(`${SEASON}-`) && i + 1 === curM ? ' class="cur"' : ""}><td><b>${f[0].slice(0, 3)} ${SEASON}</b></td><td>${esc(monthFocus(`${SEASON}-${String(i + 1).padStart(2, "0")}`)?.focus || f[1])}</td>${cols.map(c => `<td>${cell(i + 1, c[0])}</td>`).join("")}</tr>`).join("")}</tbody></table></div>
      <p class="sub" style="font-size:13px">${state.videoIssue ? "Leader video folder: " + esc(state.videoIssue) : "Upload each month’s MP4 to the ministry’s leader video Dropbox folder, copy that video’s share link, then tap Add video for the month and paste it."}</p></section>`;
    if (mentorView) return `<section class="card dash"><h2>Your Branch couples</h2>${roster.length ? `<div class="avatars big">${roster.map(c => circleOf(c)).join("")}</div>` : empty("Couples assigned to you will appear here.")}</section>
      ${state.errors.participation ? card("Participation", empty(state.errors.participation)) : ""}${tiles}
      <div class="cols"><div class="main">${perCouple}</div><div class="side">${mentor}${signups}</div></div>`;
    const mentors = everyone.filter(isMentor), unassigned = everyone.filter(c => !isMentor(c) && !mentorOf(c, everyone));
    const mentorCard = `<section class="card dash"><h2>Mentor couples · ${mentors.length}</h2>${mentors.map(m => `<div class="req"><div><b>${esc(pairNameOf(m))}</b><span class="sub">${esc(m.branch || "No Branch")} · ${menteesOf(m, everyone).length} couple${menteesOf(m, everyone).length === 1 ? "" : "s"}</span></div><button type="button" class="btn ghost small-btn" data-couple="${esc(m.itemId)}">Open</button></div>`).join("") || empty("No mentor couples yet. Open a couple below and tap “Mark as mentor couple.”")}</section>`;
    const unassignedCard = `<section class="card dash"><h2>Not assigned to a mentor · ${unassigned.length}</h2>${unassigned.length ? `<div class="avatars big">${unassigned.map(c => circleOf(c)).join("")}</div><p class="sub" style="font-size:13px">Tap a couple to assign them to a mentor couple.</p>` : empty("Every couple has a mentor couple.")}</section>`;
    const allCard = `<section class="card dash"><h2>All couples · ${everyone.length}</h2><div class="avatars big">${everyone.map(c => circleOf(c)).join("")}</div><p class="sub" style="font-size:13px">Tap a couple to mark them as a mentor couple or change their mentor.</p></section>`;
    return `${coupleOnboarding()}${allCard}${unassignedCard}${mentorCard}${state.errors.participation ? card("Participation", empty(state.errors.participation)) : ""}${tiles}
      <div class="cols"><div class="main">${health}</div><div class="side">${mentor}${signups}</div></div>${schedule}`;
  }
