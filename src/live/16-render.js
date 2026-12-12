  function render() {
    const account = state.account, wide = ["leaders", "mentor"].includes(state.view) && !!account;
    root.className = "app" + (wide ? " wide" : "");
    const bar = document.getElementById("brandbar"); if (bar && bar !== root) bar.className = "brandbar" + (wide ? " wide" : "");
    const views = { couple: coupleView, profile: profileView, today, checkin, journal, orchard: pilotJournal, grow, branch, gather, leaders, mentor: mentorDash };
    root.innerHTML = header() + `<main>
      ${!account && state.booting ? "" : !account ? card("Sign in", `<p class="sub">Sign in with your provided email address. A “Sign in with Microsoft” screen is to be expected.</p>${C.clientId ? button("signin", "Sign in with Microsoft") : empty("Live sign-in is being configured.")}${state.message ? `<p role="status">${esc(state.message)}</p>` : ""}`) :
        `${state.message ? `<div class="banner" role="status">${esc(state.message)}</div>` : ""}${state.site && !state.loading && state.view === "today" ? notifications() : ""}${state.loading ? "" : !state.site ? empty("The connection is not ready. Pull down to refresh.") : (views[state.view] || today)()}`}
      ${account ? timingPanel() : ""}</main>${account && !wide ? tabBar() : ""}`;
    if (typeof document.querySelector === "function") { headerPhoto(); hydratePhotos(); document.body?.classList.toggle("signed-out", !account); }
    if (account) { try { localStorage.setItem("rci-marriage-view", JSON.stringify({ view: state.view, coupleId: state.coupleId || null })); } catch {} }
  }
  window.renderLive = render;
  // Load timings (when turned on): the newest first, slow ones marked.
  function timingPanel() {
    if (!timingOn()) return "";
    const rows = timings.map(t => `<tr${t.ms > 2000 ? ' style="color:var(--fig);font-weight:700"' : ""}><td>${esc(t.at)}</td><td>${esc(t.what)}</td><td style="text-align:right">${t.tokenMs}</td><td style="text-align:right">${t.ms}</td><td>${esc(String(t.status))}</td></tr>`).join("");
    return card("Load timings (ms)", rows ? `<div style="overflow-x:auto"><table class="tbl" style="font-size:12px"><thead><tr><th>Time</th><th>What</th><th>Sign-in</th><th>Total</th><th>Result</th></tr></thead><tbody>${rows}</tbody></table></div>
      <p class="sub" style="margin:0">Take a screenshot of this to share. Turn it off from Profile.</p>` : empty("Open a few pages to collect timings."));
  }
  // Pull down at the top of any page to refresh (same as RCI Security).
  if (typeof document.createElement === "function" && typeof addEventListener === "function") (function () {
    const ind = document.createElement("div"); ind.id = "ptr"; ind.innerHTML = "<span>↓ Pull to refresh</span>";
    if (document.body) document.body.appendChild(ind); else document.addEventListener("DOMContentLoaded", () => document.body.appendChild(ind));
    let y0 = null, h = 0;
    const editing = t => t && t.closest && t.closest("input,textarea,select,[contenteditable='true'],.grid7,.cal");
    addEventListener("touchstart", e => { y0 = (window.scrollY <= 0 && e.touches.length === 1 && !editing(e.target) && !editing(document.activeElement)) ? e.touches[0].clientY : null; h = 0; }, { passive: true });
    addEventListener("touchmove", e => {
      if (y0 == null) return;
      const dy = e.touches[0].clientY - y0;
      if (dy <= 0 || window.scrollY > 0) { ind.style.height = "0"; h = 0; return; }
      h = Math.min(dy * 0.5, 90); ind.style.height = h + "px";
      const ready = h >= 60; ind.classList.toggle("ready", ready); ind.firstChild.textContent = ready ? "↻ Release to refresh" : "↓ Pull to refresh";
    }, { passive: true });
    addEventListener("touchend", async () => {
      if (y0 == null) return; y0 = null;
      if (h >= 60 && state.account && !state.loading) { ind.firstChild.textContent = "Refreshing…"; ind.style.height = "48px"; clearPhotos(); state.viewFresh = {}; await loadViewNow(false); }
      ind.style.height = "0"; h = 0;
    });
  })();
