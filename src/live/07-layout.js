  const FRUIT = D.fruit, FRUIT_COLOR = D.fruit.map(f => f[3]);
  const STEPS = ["Plant","Water","Grow","Harvest"];
  const parts = () => { const [y,m,d] = day().split("-").map(Number); return { y, m, d, date: new Date(Date.UTC(y, m - 1, d)) }; };
  const monthFocus = month => contentApp()
    .find(row => row.kind === "monthly-focus" && row.month === month);
  // Monthly Content columns on the month's focus row (scripture, prayer, declaration, reminder, activities, check-in prompts).
  function monthFields(month = day().slice(0, 7)) {
    const rows = contentRows().filter(row => row.app.kind === "monthly-focus");
    const row = rows.find(r => r.app.month === month) || rows.find(r => String(r.app.month || "").slice(5) === month.slice(5));
    return row?.item.fields || {};
  }
  const lines = text => String(text || "").split(/\n+/).map(x => x.trim()).filter(Boolean);
  const paras = text => lines(text).map(x => `<p class="sp" style="margin:0 0 8px;white-space:pre-wrap">${esc(x)}</p>`).join("");
  function checkinPrompts() {
    const mf = monthFields();
    const rates = lines(mf.SundayCheckIns).filter(x => !/^rate\b/i.test(x)).slice(0, 4);
    const qs = lines(mf.SundayCheckInQuestions).slice(0, 6);
    return { rates: rates.length === 4 ? rates : ["Connected", "Heard", "Spiritually together", "Having fun"],
      qs: qs.length ? qs : ["One thing I need this week", "Where I saw God at work in you"] };
  }
  function currentFruit() {
    const fallback = FRUIT[parts().m - 1], planned = monthFocus(day().slice(0, 7));
    return planned ? [fallback[0], planned.focus, planned.verse] : fallback;
  }
  const fmt = (opts) => new Intl.DateTimeFormat("en-US", { timeZone: "UTC", ...opts }).format(parts().date);
  // The month's Sundays; Week 1 opens on the 1st Sunday, Week 2 on the 2nd, and so on (Home and Grow agree).
  const monthSundays = () => { const { y, m } = parts(), out = []; for (let d = 1; d <= 31; d++) { const dt = new Date(Date.UTC(y, m - 1, d)); if (dt.getUTCMonth() !== m - 1) break; if (dt.getUTCDay() === 0) out.push(dt.toISOString().slice(0, 10)); } return out; };
  const weekIndex = () => Math.max(0, Math.min(3, monthSundays().filter(s => s <= day()).length - 1));
  const firstName = () => esc(String(myName() || "").replace(/^pastor\s+/i, "").split(/[\s,]+/).filter(Boolean)[0] || "");
  const label = (text, extra = "") => `<span class="label" style="color:var(--fig)${extra}">${text}</span>`;
  const panel = (lbl, body, extra = "") => `<section class="card"${extra}>${lbl ? label(lbl) : ""}${body}</section>`;
  const tile = (view, lbl, big, small) => `<button type="button" class="card" data-view="${view}" style="gap:4px;text-align:left;cursor:pointer;font:inherit;color:var(--ink)"><span style="font-size:12px;font-weight:700;color:var(--fig)">${lbl}</span><span style="font-size:16px;font-weight:700">${big}</span><span class="sub" style="font-size:13px">${small}</span></button>`;
  const TAB_OF = { today: "today", checkin: "us", journal: "us", orchard: "us", grow: "us", profile: "profile", mentor: "profile", branch: "branch", gather: "gather" };
  const TAB_ICON = {
    today: '<svg aria-hidden="true" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><circle cx="9" cy="13" r="5"/><circle cx="15" cy="13" r="5"/></svg>',
    us: '<svg aria-hidden="true" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"><path d="M12 20s-7.5-4.6-7.5-10A4.3 4.3 0 0 1 12 7.4 4.3 4.3 0 0 1 19.5 10c0 5.4-7.5 10-7.5 10z"/></svg>',
    branch: '<svg aria-hidden="true" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><circle cx="9" cy="8" r="3"/><circle cx="17" cy="9" r="2.5"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6M15 14.5c3 0 6 2 6 5.5"/></svg>',
    gather: '<svg aria-hidden="true" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/></svg>',
    profile: '<svg aria-hidden="true" width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><circle cx="12" cy="8" r="4"/><path d="M4 21c0-4.4 3.6-8 8-8s8 3.6 8 8"/></svg>'
  };
  function tabBar() {
    const cur = TAB_OF[state.view];
    const alerts = leaderAlerts();
    const item = (id, view, text) => `<button type="button" data-view="${view}" ${cur === id ? 'aria-current="page"' : ""} ${state.loading ? "disabled" : ""} style="position:relative"${id === "profile" && alerts ? ` aria-label="${text}, ${alerts} open request${alerts === 1 ? "" : "s"}"` : ""}>${TAB_ICON[id]}${text}${id === "profile" ? alertDot(alerts) : ""}</button>`;
    return `<nav class="tabs" aria-label="Main"><div>${item("today","today","Home")}${item("us","grow","Check In")}${item("branch","branch","Branch")}${item("gather","gather","Gatherings")}${item("profile","profile","Profile")}</div></nav>`;
  }
  function usSeg(cur) {
    const a = (view, text) => `<button type="button" data-view="${view}" ${cur === view ? 'aria-current="page"' : ""}>${text}</button>`;
    return `<div class="seg seg4">${a("grow","Grow")}${a("checkin","Check-in")}${a("journal","Journal")}${a("orchard","Our Orchard")}</div>`;
  }
  // Open (not yet contacted) requests for the leaders: a red dot on the way to the Leader dashboard.
  const leaderAlerts = () => isLeader() ? (state.rows.mentorRequests || []).filter(item => (item.fields?.Status || "New") !== "Contacted").length : 0;
  const alertDot = n => n ? `<span class="alert-dot" aria-hidden="true"></span>` : "";
  function header() {
    const v = state.view, f = currentFruit();
    const T = (title, below = "", seg = "") => `<header class="head"><h1>${title}</h1>${below ? `<div class="eyebrow" style="font-weight:400">${below}</div>` : ""}${seg}</header>`;
    const H = (eyebrow, title, top = "") => top ? `<header class="head">${top}<h1 style="margin-top:6px">${title}</h1>${eyebrow ? `<div class="eyebrow" style="font-weight:400">${eyebrow}</div>` : ""}</header>` : `<header class="head">${eyebrow ? `<div class="eyebrow">${eyebrow}</div>` : ""}<h1>${title}</h1></header>`;
    if (!state.account) return T("Welcome");
    if (v === "today") { const n = firstName(); const hr = Number(new Intl.DateTimeFormat("en-US", { timeZone: "America/New_York", hour: "numeric", hourCycle: "h23" }).format(new Date())); return T(`Good ${hr < 12 ? "morning" : hr < 17 ? "afternoon" : "evening"}${n ? ", " + n : ""}`, `${fmt({ weekday: "long", month: "long", day: "numeric" })} · Week ${weekIndex() + 1} of 4`); }
    if (v === "checkin") return T("Sunday Check In", `Your responses will be shared with ${spouseFirst() ? esc(spouseFirst()) : "your spouse"}.`, usSeg("checkin"));
    if (v === "orchard") return T("Our Orchard", "Fills in automatically month by month.", usSeg("orchard"));
    if (v === "journal") return T("Our Journal", `Only visible to you and ${spouseFirst() ? esc(spouseFirst()) : "your spouse"}.`, usSeg("journal"));
    if (v === "grow") return T(`${f[1]}, Week by Week`, `${f[0]} · ${f[2]}`, usSeg("grow"));
    if (v === "branch") return T(esc(profile()?.branch ? profile().branch + " Branch" : "Branch"));
    if (v === "couple") { const c = allCouples().find(x => x.itemId === String(state.coupleId)); return T(esc(c?.title || pairNameOf(c) || "Couple")); }
    if (v === "gather") return T("Gatherings &amp; Special Dates");
    if (v === "profile") return T(`<span style="display:flex;justify-content:space-between;align-items:center;gap:10px">My Profile${isMentor(myCouple()) || isLeader() ? `<button type="button" class="icon-round" data-view="mentor" aria-label="Mentor dashboard" title="Mentor dashboard" style="margin-left:auto;font-size:18px;color:var(--fig)">★</button>` : ""}${isLeader() ? `<button type="button" class="icon-round" data-view="leaders" aria-label="Leader view${leaderAlerts() ? `, ${leaderAlerts()} open request${leaderAlerts() === 1 ? "" : "s"}` : ""}" title="Leader view" style="position:relative">${alertDot(leaderAlerts())}<svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="7" r="3"/><circle cx="5" cy="10" r="2.2"/><circle cx="19" cy="10" r="2.2"/><path d="M7.5 20v-1.5a4.5 4.5 0 0 1 9 0V20M1.5 20v-1a3.5 3.5 0 0 1 4.6-3.3M22.5 20v-1a3.5 3.5 0 0 0-4.6-3.3"/></svg></button>` : ""}</span>`);
    if (v === "mentor") return T(`<span class="dash-title">How ${esc(myCouple()?.branch || "Your Branch")} Is Growing</span>`, `<span style="text-transform:uppercase;letter-spacing:.06em;font-weight:700;color:var(--fig)">Mentor dashboard · ${esc(fmt({ month: "long", year: "numeric" }))} · ${esc(f[1])}</span><br><em style="font-size:13px">Participation only, never what couples write.</em>`, `<button type="button" class="linkbtn" data-view="profile" style="color:var(--cream);min-height:32px">‹ Back to couple view</button>`);
    if (v === "leaders") return T(`<span style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px"><span class="dash-title">How The Ministry Is Growing</span>${state.lists.onboarding && !state.loading && !state.errors.onboarding ? button("couple-onboard-open", "+ Add Couple") : ""}</span>`, `<span style="text-transform:uppercase;letter-spacing:.06em;font-weight:700;color:var(--fig)">Leader dashboard · ${esc(fmt({ month: "long", year: "numeric" }))} · ${esc(f[1])}</span><br><em style="font-size:13px">Participation only, never what couples write.</em>`, `<button type="button" class="linkbtn" data-view="profile" style="color:var(--cream);min-height:32px">‹ Back to couple view</button>`);
    return H("", "RCI Marriage");
  }
