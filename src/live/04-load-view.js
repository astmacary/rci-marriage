  // The site's lists this person can see, by app name.
  async function findLists() {
    const lists = await pages(`sites/${state.site.id}/lists?$select=id,displayName`);
    for (const [key, name] of Object.entries(C.lists)) state.lists[key] = lists.find(list => list.displayName === name)?.id;
    state.listsCheckedAt = Date.now();
  }
  async function loadView() {
    state.loading = true; render();
    const viewStarted = performance.now(), viewName = state.view;
    try {
      // Leader screens only for leaders; a saved screen from someone else's role falls back to Home.
      if (state.view === "leaders" && !isLeader()) state.view = "today";
      if (!state.site) {
        state.site = await graph(`sites/${C.siteHost}:${C.sitePath}`);
        await findLists();
      }
      let needed = state.view === "leaders" ? ["couples", "participation", "rsvps", "content", "mentorRequests"]
        : state.view === "mentor" ? ["couples", "participation", "rsvps", "mentorRequests"]
        : state.view === "checkin" ? ["checkins", "couples"]
        : state.view === "journal" ? ["couples", "content", "pilotIntake"]
        : state.view === "orchard" ? ["couples", "content", "pilotIntake"]
        : state.view === "branch" ? ["couples", "messages", "pilotIntake"]
        : ["couple", "profile"].includes(state.view) ? ["couples"]
        : state.view === "grow" ? ["content", "couples", "pilotIntake"]
        : state.view === "gather" ? ["content", "pilotIntake", "couples"] : ["content", "answers", "couples", "pilotIntake"];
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
      if (state.view === "leaders" && state.lists.onboarding) tasks.push(load("onboarding"));
      await Promise.all(tasks);
      if (["leaders", "grow"].includes(state.view)) loadLeaderVideos();
      if (["today", "checkin", "journal", "orchard", "branch"].includes(state.view)) await loadJournal();
    } catch (error) { state.message = notice(error); }
    timed(`Whole page: ${viewName}`, viewStarted, 0, "done");
    state.loading = false; render();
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
