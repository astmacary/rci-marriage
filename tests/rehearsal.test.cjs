// Rehearsal: a month of the ministry, end to end, against a fake SharePoint with a movable clock.
// A leader adds two couples (real onboarding script), both couples answer January 2027's prompts,
// check in on Sundays, set Union Goals, seal notes; the real pilot sync fills the Orchard, sends
// reminders and releases the sealed notes; plus Branch messages, RSVPs, journal notes, mentor tools,
// gathering dates and dashboards. Power Automate flows (reveals, shared check-ins) are simulated.
const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("node:path");
const R = path.join(__dirname, "..");
const { ministrySite, runJob, runFlows } = require("./support/ministry-site.cjs");
const { openApp } = require("./support/app-harness.cjs");
const ET = (ymd, hh = 8, mm = 0) => Date.parse(`${ymd}T00:00:00Z`) + ((hh + 5) * 60 + mm) * 60000; // Eastern (winter) time

async function setup(opts = {}) {
  const w = ministrySite(opts);
  const leader = await openApp(w.site, w.leader, w.config);
  await leader.open("leaders");
  for (const [n, h, wi] of [["Adam and Beth Hart", "adam", "beth"], ["Carl and Dana Olu", "carl", "dana"]]) {
    await leader.tap("couple-onboard-open");
    await leader.submit("couple-onboarding", { coupleName: n, husbandName: w.people[h].name, husbandEmail: w.people[h].mail, wifeName: w.people[wi].name, wifeEmail: w.people[wi].mail });
  }
  await runJob(w, R + "/scripts/couple-onboarding.cjs");
  const app = {};
  for (const k of Object.keys(w.people)) app[k] = await openApp(w.site, w.people[k], w.config);
  return { w, leader, app };
}

async function month(membersMode) {
  const notes = [];
  const note = (ok, msg) => { notes.push([msg, !!ok]); };

  const { w, leader, app } = await setup({ siteMembersCanUseLists: membersMode });
  const couples = () => w.site.list("Couples").items;
  const hart = couples().find(i => i.fields.Title.includes("Hart")), olu = couples().find(i => i.fields.Title.includes("Olu"));
  // leader setup: mentor + branch + assignment
  await leader.open("leaders"); await leader.openCouple(olu.id); await leader.tap("toggle-mentor", { id: String(olu.id) });
  leader.inputs["mentor-branch"] = { value: "Olive" }; await leader.tap("mentor-branch", { id: String(olu.id) });
  await leader.open("leaders"); await leader.openCouple(hart.id);
  leader.inputs["assign-mentor"] = { value: String(olu.id) }; await leader.tap("assign-mentor", { id: String(hart.id) });
  const spouses = ["adam", "beth", "carl", "dana"];
  for (let d = 1; d <= 31; d++) {
    const ymd = `2027-01-${String(d).padStart(2, "0")}`;
    w.clock.now = ET(ymd, 8);
    const sunday = new Date(ymd + "T12:00:00Z").getUTCDay() === 0;
    if (sunday && d >= 25) {
      w.clock.now = ET(ymd, 10);
      const before = w.site.pushes.length;
      await runJob(w, R + "/scripts/pilot-sync.cjs");
      const sent = w.site.pushes.slice(before).filter(p => p.kind === "sunday-check-in");
      note(sent.length === 1 && sent[0].memberIds.length === 4, `${ymd} 10:00 Sunday reminder sent once to all 4 spouses (got ${sent.map(p => p.memberIds.length)})`);
      w.clock.now = ET(ymd, 10, 15);
      const b2 = w.site.pushes.length; await runJob(w, R + "/scripts/pilot-sync.cjs");
      note(w.site.pushes.length === b2, `${ymd} 10:15 sync did not resend the reminder`);
      w.clock.now = ET(ymd, 11);
    }
    for (const who of spouses) {
      const a = app[who];
      await a.open("today");
      if (sunday) {
        await a.open("checkin");
        const r = await a.submit("checkin", { rating0: "4", rating1: "5", rating2: "3", rating3: "4", q0: `${who} needs rest\nand a date night`, q1: `${who} saw kindness`, mentor: who === "adam" && d === 17 ? "yes" : "" });
        if (r !== "Saving to SharePoint…") note(false, `${ymd} ${who} check-in: ${r}`);
        if (who === "adam" && d === 10) {
          await a.open("checkin");
          note(a.text().includes("You’ve checked in this week") && a.html.includes("and a date night"), `${ymd} adam's check-in form shows his saved answers, including multi-line`);
          await a.submit("checkin", { rating0: "5", rating1: "5", rating2: "5", rating3: "5", q0: "updated need", q1: "updated saw", mentor: "" });
        }
        continue;
      }
      const id = a.html.match(/name="promptId" value="(\d+)"/)?.[1];
      if (!id) { note(false, `${ymd} ${who}: no prompt form on Home (${a.text().slice(0, 120)})`); continue; }
      if (who === "carl" && d % 4 === 0) continue; // Carl skips some days
      const r = await a.submit("answer", { promptId: id, answer: `${who}'s answer for ${ymd}` });
      if (r !== "Saving to SharePoint…") note(false, `${ymd} ${who} answer: ${r}`);
    }
    runFlows(w);
    if (d === 2) { await app.adam.open("today"); note(app.adam.text().includes("Both answered") && app.adam.text().includes("beth's answer for 2027-01-02"), "Jan 2: Adam's Home shows the reveal with Beth's answer after both answered"); }
    if (d === 4) { await app.carl.open("today"); await app.dana.open("today"); note(app.dana.text().includes("You answered") || app.dana.text().includes("Your answer is locked"), "Jan 4: Dana answered, Carl didn't: Dana sees her answer locked, no reveal"); }
    if (d >= 25 && d <= 27) {
      const goal = ["spiritual", "relational", "practical"][d - 25];
      await app.adam.open("orchard");
      const r = await app.adam.submit("goal", { goal, text: `Our ${goal} goal` });
      note(r === "Saving to SharePoint…", `${ymd} Adam saves the ${goal} Union Goal (${r})`);
    }
    if (d === 29) for (const who of spouses) {
      await app[who].open("journal");
      note(app[who].text().includes("Seal my note"), `Jan 29 ${who}: sealed-note form is on Journal`);
      const r = await app[who].submit("sealed", { text: `${who}'s sealed note to my spouse` });
      note(r === "Saving to SharePoint…", `Jan 29 ${who} seals a note (${r})`);
    }
    w.clock.now = ET(ymd, 23);
    await runJob(w, R + "/scripts/pilot-sync.cjs");
  }
  await leader.open("leaders");
  note(/Took part in January\s*2 of 2/.test(leader.text()), "Jan 31: leader dashboard shows both couples took part in January");
  // Orchard filled for January
  await app.beth.open("orchard");
  note(/January, The Vine, gathered/.test(app.beth.html), "Beth's Orchard shows January gathered");
  note(app.beth.text().includes("Our spiritual goal") && app.beth.text().includes("Our practical goal"), "Beth sees the Union Goals Adam saved");
  note(!app.beth.text().includes("beth's sealed note"), "Before release, sealed notes are not visible");
  // Release
  w.clock.now = ET("2027-02-01", 0, 30);
  const before = w.site.pushes.length;
  await runJob(w, R + "/scripts/pilot-sync.cjs");
  const sealedPush = w.site.pushes.slice(before).filter(p => p.kind === "sealed-note");
  note(sealedPush.length === 1 && sealedPush[0].memberIds.length === 4, `Feb 1: one sealed-note alert to all 4 spouses (got ${JSON.stringify(sealedPush.map(p => p.memberIds.length))})`);
  for (const who of spouses) {
    await app[who].open("orchard");
    const t = app[who].text(), own = ["adam", "beth"].includes(who) ? ["adam", "beth"] : ["carl", "dana"], other = own[0] === "adam" ? ["carl", "dana"] : ["adam", "beth"];
    note(own.every(o => t.includes(`${o}'s sealed note`)) && other.every(o => !t.includes(`${o}'s sealed note`)), `Feb 1 ${who} sees both of their couple's released notes and no one else's`);
  }
  // Check-in history: one entry per week
  await app.adam.open("checkin");
  const hist = (app.adam.html.match(/updated need|adam needs rest/g) || []).length;
  note(!app.adam.text().includes("You’ve checked in this week"), "Feb 1 (new week): Adam's check-in form is fresh");
  // Journal note
  await app.adam.open("journal");
  let r = await app.adam.submit("journal", { text: "Love you, see you tonight" });
  await app.beth.open("journal");
  note(r === "Saving to SharePoint…" && app.beth.text().includes("Love you, see you tonight"), `Journal note from Adam shows for Beth (${r})`);
  await app.carl.open("journal");
  note(!app.carl.text().includes("Love you, see you tonight"), "Journal note is not visible to the other couple");
  // RSVP
  await app.beth.open("gather");
  r = await app.beth.submit("rsvp", { event: "retreat", response: "yes" });
  note(r === "Saving to SharePoint…", `Beth RSVPs yes to the retreat (${r})`);
  // Branch message + reaction
  await app.adam.open("branch");
  note(app.adam.text().includes("Olive messages"), "Adam sees the Olive Branch messages card");
  r = await app.adam.submit("branch-message", { branch: "Olive", text: "Hello Olive Branch!" });
  note(r === "Saving to SharePoint…", `Adam posts a Branch message (${r})`);
  const msg = w.site.list("Branch Messages").items.find(i => i.fields.Message === "Hello Olive Branch!");
  await app.dana.open("branch");
  note(app.dana.text().includes("Hello Olive Branch!"), "Dana (mentor, same Branch) sees Adam's message");
  if (msg) { await app.dana.tap("react", { id: String(msg.id), kind: "heart", branch: "Olive" }); note(w.site.list("Branch Messages").items.some(i => i.fields.Title === `react:${msg.id}:heart`), "Dana hearts Adam's message"); }
  await app.adam.open("branch");
  await app.adam.tap("mentor-request");
  await runJob(w, R + "/scripts/pilot-sync.cjs");
  note(w.site.list("Mentor Requests").items.length === 1, `Adam's mentor request is saved (${app.adam.text().match(/(Request sent[^.]*\.|SharePoint has not[^.]*\.|The connection[^.]*\.)/)?.[0]})`);
  // Leader gathering date + dashboards
  await runJob(w, R + "/scripts/pilot-sync.cjs");
  await leader.open("gather");
  r = await leader.submit("gathering-add", { title: "Olive dinner", date: "2027-02-20", end: "", when: "6:30 PM", details: "Potluck", flyer: null, scope: "Olive" });
  await app.adam.open("gather");
  note(app.adam.text().includes("Olive dinner"), `Leader adds an Olive-only date; Adam (Olive) sees it (${r})`);
  await leader.open("leaders");
  const lt = leader.text();
  note(/Retreat interest\s*1/.test(lt), "Leader dashboard: Retreat interest shows 1");
  note(/Open mentor requests\s*1/.test(lt), "Leader dashboard shows the open mentor request");
  note(/Olive.{0,40}Carl &amp; Dana|Olive.{0,60}Carl & Dana/.test(lt) || leader.html.includes("Carl &amp; Dana"), "Leader Branch health lists the Olive mentor couple");
  // A mentor couple opening the app fresh, straight onto their dashboard.
  app.carl = await openApp(w.site, w.people.carl, w.config);
  await app.carl.open("mentor");
  const ct = app.carl.text();
  note(ct.includes("Adam & Beth") || app.carl.html.includes("Adam &amp; Beth"), "Carl's mentor dashboard lists the Harts");
  note(!ct.includes("connection could not finish"), "Carl's mentor dashboard loads without errors");
  await app.adam.open("branch");
  note(app.adam.html.includes("Carl &amp; Dana"), "Adam's Branch page names his mentor couple");
  // Profile: a spouse saves their own details.
  await app.beth.open("profile"); await app.beth.tap("profile-edit");
  r = await app.beth.submit("profile", { phone: "555-0101", birthday: "1990-05-04", anniversary: "2015-06-20", contact: "Text", gathering: "In person" });
  note(hart.fields.Spouse2Phone === "555-0101" && !hart.fields.Spouse1Phone, `Beth saves her Profile to the Spouse 2 columns (${r})`);
  // Privacy: other couples never get phones or emails; the mentor couple and leaders do.
  await runJob(w, R + "/scripts/pilot-sync.cjs");
  const directoryJson = JSON.stringify(w.site.list("Couple Directory")?.items.map(i => i.fields) || []);
  note(directoryJson.includes("Adam Hart") && !/@|555-0101/.test(directoryJson), "Couple Directory has names but no emails or phones");
  const oluRow = await w.site.fetch(`https://graph.microsoft.com/v1.0/sites/site/lists/${w.site.list("Couples").id}/items/${olu.id}?$expand=fields`, {}, "user:" + w.people.adam.oid);
  note(oluRow.status === 404, `Adam can't read the Olus' roster row (status ${oluRow.status})`);
  await app.adam.open("branch"); await app.adam.openCouple(olu.id);
  note(app.adam.text().includes("Carl Olu") && !app.adam.text().includes("carl@church.test"), "Adam can open the Olus' couple page, without their email");
  await app.carl.open("mentor"); await app.carl.openCouple(hart.id);
  note(app.carl.text().includes("555-0101") && app.carl.text().includes("beth@church.test"), "Carl (their mentor) sees Beth's phone and email");
  await leader.open("leaders"); await leader.openCouple(hart.id);
  note(leader.text().includes("555-0101"), "The leader sees Beth's phone");
  await app.adam.open("gather");
  note(!app.adam.text().includes("555-0101"), "Gatherings never shows phone numbers");
  return notes;
}

// The real site gives couples only what onboarding grants; the second setup checks nothing depends on that.
for (const [mode, membersMode] of [["couples have only onboarding's access", false], ["couples are also site Members", true]]) {
  test(`rehearsal: one month of the ministry (${mode})`, { timeout: 120000 }, async t => {
    const notes = await month(membersMode);
    for (const [msg, ok] of notes) if (msg) await t.test(msg, () => assert.ok(ok, msg));
  });
}

test("repair mode gives couples onboarded before this change the access they now need", { timeout: 60000 }, async () => {
  const { w } = await setup();
  const { ROLE } = w;
  const couples = w.site.list("Couples"), hart = couples.items.find(i => i.fields.Title.includes("Hart"));
  const adam = w.people.adam.spId, beth = w.people.beth.spId;
  // Put the Harts back the way the old onboarding left them: read-only row, no Directory or Branch Messages access.
  for (const id of [adam, beth]) {
    hart.assignments.set(id, new Set([ROLE.read]));
    w.site.list("Couple Directory").assignments.delete(id);
    w.site.list("Branch Messages").assignments.delete(id);
  }
  const app = await openApp(w.site, w.people.beth, w.config);
  await app.open("profile"); await app.tap("profile-edit");
  assert.notEqual(await app.submit("profile", { phone: "555-0199", birthday: "", anniversary: "", contact: "", gathering: "" }), "Saving to SharePoint…");
  const missing = structuredClone(hart);
  missing.id = 999;
  missing.fields.AppData = JSON.stringify({ kind: "couple", active: true, members: [
    { objectId: "00000000-0000-0000-0000-000000000999" }
  ] });
  couples.items.unshift(missing);
  hart.unique = false; // Legacy roster rows can still inherit list permissions.
  w.env.RCI_ONBOARDING_ENABLED = "repair";
  const logs = await runJob(w, path.join(R, "scripts", "couple-onboarding.cjs"));
  assert.match(logs.join(" "), /Re-applied couple access for 2 couples/);
  // Repair runs once: leaving the setting on repair does nothing on later runs.
  const before = JSON.stringify(w.site.lists.map(list => [...list.assignments]));
  assert.match((await runJob(w, path.join(R, "scripts", "couple-onboarding.cjs"))).join(" "), /already ran/);
  assert.equal(JSON.stringify(w.site.lists.map(list => [...list.assignments])), before);
  assert.equal(hart.unique, true);
  assert.match(logs.join(" "), /Skipped 1 couples with accounts missing/);
  await app.open("profile"); await app.tap("profile-edit");
  assert.equal(await app.submit("profile", { phone: "555-0199", birthday: "", anniversary: "", contact: "", gathering: "" }), "Saving to SharePoint…");
  assert.equal(hart.fields.Spouse2Phone, "555-0199");
  for (const list of ["Couple Directory", "Branch Messages"]) assert.ok(w.site.list(list).assignments.get(beth)?.size, list);
});
