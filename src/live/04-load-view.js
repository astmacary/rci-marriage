  // The site's lists this person can see, by app name.
  async function findLists() {
    const lists = await pages(`sites/${state.site.id}/lists?$select=id,displayName`);
    for (const [key, name] of Object.entries(C.lists)) state.lists[key] = lists.find(list => list.displayName === name)?.id;
    state.listsCheckedAt = Date.now();
    try { localStorage.setItem(listsKey(), JSON.stringify({ site: state.site.id, lists: state.lists })); } catch { /* Storage unavailable. */ }
  }
  // The site and list IDs are remembered per person, so the app can start loading data at once.
  // They're checked again in the background on every start.
  const listsKey = () => "rci-marriage:lists:" + oid();
  function rememberedLists() {
    try { const saved = JSON.parse(localStorage.getItem(listsKey()) || "null"); return saved?.site && saved.lists ? saved : null; } catch { return null; }
  }
  // The SharePoint lists each screen reads.
  function needsFor(v) {
    return v === "leaders" ? ["couples", "participation", "rsvps", "content", "mentorRequests"]
        : v === "mentor" ? ["couples", "participation", "rsvps", "mentorRequests"]
        : v === "checkin" ? ["checkins", "couples"]
        : v === "journal" ? ["couples", "content", "pilotIntake"]
        : v === "orchard" ? ["couples", "content", "pilotIntake"]
        : v === "branch" ? ["couples", "messages", "pilotIntake"]
        : ["couple", "profile"].includes(v) ? ["couples"]
        : v === "grow" ? ["content", "couples", "pilotIntake"]
        : v === "gather" ? ["content", "pilotIntake", "couples"] : ["content", "answers", "couples", "pilotIntake"];
  }
  // The last data this person saw, kept on this device so the app opens showing it while it refreshes.
  const snapKey = () => "rci-marriage:snap:" + oid();
  function saveSnapshot() {
    try { localStorage.setItem(snapKey(), JSON.stringify({ at: Date.now(), rows: state.rows, journal: state.journal, shared: state.shared, notes: state.notes })); }
    catch { try { localStorage.removeItem(snapKey()); } catch { /* Storage unavailable. */ } }
  }
  function restoreSnapshot() {
    try {
      const snap = JSON.parse(localStorage.getItem(snapKey()) || "null"), saved = rememberedLists();
      if (!snap?.rows || !saved || Date.now() - snap.at > 14 * 864e5) return false;
      state.site = { id: saved.site }; Object.assign(state.lists, saved.lists);
      state.rows = snap.rows; state.journal = snap.journal || null; state.shared = snap.shared || []; state.notes = snap.notes || [];
      if (state.rows.content) state.content = state.rows.content.map(item => ({ item, app: D.parse(item), data: D.read("content", item) }));
      for (const v of ["today", "checkin", "branch", "gather", "profile", "grow", "journal", "orchard", "couple"]) state.viewFresh[v] = 1; // shown now, refreshed quietly
      return true;
    } catch { return false; }
  }
  // After the first screen, quietly load what the other main screens need, so their first visit is instant too.
  async function prefetchViews() {
    const views = ["today", "checkin", "branch", "gather", "profile", "grow"].filter(v => v !== state.view);
    const keys = [...new Set(views.flatMap(needsFor).concat(C.lists.directory && !isLeader() ? ["directory"] : [], isLeader() ? ["mentorRequests"] : []))].filter(k => state.lists[k]);
    try { await Promise.all(keys.map(load).concat(state.journal ? [] : [loadJournal()])); } catch { return; }
    const now = Date.now(); views.forEach(v => { state.viewFresh[v] = now; });
    saveSnapshot();
    const typing = document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);
    if (!typing && !state.loading) render();
  }
  // A screen already loaded once shows at once from what the app has, then refreshes quietly in the background.
  state.viewFresh = state.viewFresh || {};
  async function loadView() {
    const seen = state.viewFresh[state.view];
    if (seen && state.site) {
      render();
      state.viewFresh[state.view] = Date.now();
      return loadViewNow(true);
    }
    return loadViewNow(false);
  }
  async function loadViewNow(quiet) {
    const before = quiet ? JSON.stringify([state.rows, state.journal, state.shared, state.notes]).length : 0;
    if (!quiet) { state.loading = true; render(); }
    const viewStarted = performance.now(), viewName = state.view;
    try {
      // Leader screens only for leaders; a saved screen from someone else's role falls back to Home.
      if (state.view === "leaders" && !isLeader()) state.view = "today";
      if (!state.site) {
        const saved = rememberedLists();
        if (saved) {
          state.site = { id: saved.site }; Object.assign(state.lists, saved.lists);
          findLists().catch(() => null);
        } else {
          state.site = await graph(`sites/${C.siteHost}:${C.sitePath}`);
          await findLists();
        }
      }
      let needed = needsFor(state.view);
      // Mentor screens: check the roster first, and skip the mentor-only lists for couples who aren't mentors.
      if (state.view === "mentor" && !isLeader()) {
        await Promise.all([load("couples"), state.lists.directory ? load("directory") : null]);
        if (!isMentor(myCouple())) { state.view = "profile"; needed = ["couples"]; }
      }
      // Screens that show other couples read the Couple Directory too.
      if (needed.includes("couples") && C.lists.directory && !isLeader()) needed = [...needed, "directory"];
      // Access can be granted while the app is open (a couple becomes a mentor couple, the Directory is created),
      // so look the lists up again when this screen needs one the app hasn't seen yet.
      if (needed.some(key => C.lists[key] && !state.lists[key]) && Date.now() - (state.listsCheckedAt || 0) > 30000) await findLists();
      const tasks = needed.map(load);
      // The journal needs only the roster, so it starts as soon as the roster arrives.
      const journalViews = ["today", "checkin", "journal", "orchard", "branch"];
      if (journalViews.includes(state.view)) tasks.push((needed.includes("couples") ? tasks[needed.indexOf("couples")] : Promise.resolve()).then(loadJournal));
      if (state.view === "leaders" && state.lists.onboarding) tasks.push(load("onboarding"));
      await Promise.all(tasks);
      if (["leaders", "grow"].includes(state.view)) loadLeaderVideos();

    } catch (error) { state.message = notice(error); }
    timed(`Whole page: ${viewName}`, viewStarted, 0, quiet ? "background" : "done");
    if (!state.message) { state.viewFresh[viewName] = Date.now(); saveSnapshot(); }
    if (!quiet) { state.loading = false; render(); return; }
    // Quiet refresh: redraw only if something changed, and never while the person is typing.
    const typing = document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);
    if (state.view === viewName && !typing && JSON.stringify([state.rows, state.journal, state.shared, state.notes]).length !== before) render();
  }
  // The signed-in spouse's side of the couple row, and the other spouse's details.
  const mySide = () => D.side(profile(), state.account?.username, oid()) || "spouse1";
  const spouseOf = () => { const c = profile(); if (!c) return null; const two = mySide() === "spouse2";
    return { name: two ? c.spouse1Name : c.spouse2Name, photo: two ? c.photo1 : c.photo2, email: two ? c.email1 : c.email2 }; };
  const spouseFirst = () => String(spouseOf()?.name || "").trim().split(/\s+/)[0] || "";
  // The signed-in person's couple. Worked out once per roster load (and per account), not on every call.
  let profileCache = { rows: null, account: null, value: null };
  function profile() {
    if (profileCache.rows === state.rows.couples && profileCache.account === state.account) return profileCache.value;
    profileCache = { rows: state.rows.couples, account: state.account, value: findProfile() };
    return profileCache.value;
  }
  function findProfile() {
    const email = (state.account?.username || "").toLowerCase();
    return (state.rows.couples || []).map(item => D.read("couples", item)).find(data => data.kind === "couple" && data.active !== false &&
      ((Array.isArray(data.members) && data.members.some(member => member.objectId && String(member.objectId).toLowerCase() === String(oid()).toLowerCase())) ||
        (Array.isArray(data.memberObjectIds) && data.memberObjectIds.includes(oid())) ||
        (Array.isArray(data.memberEmails) && data.memberEmails.some(value => String(value).toLowerCase() === email))));
  }
