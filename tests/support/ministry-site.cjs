// Builds a fake RCI Marriage site set up like the real one: the same lists and permissions,
// a leader, January 2027's Monthly Content (prompts, focus, events, sealed-note key), and test people.
const { generateKeyPairSync } = require("node:crypto");
const { FakeSharePoint, ROLE } = require("./fake-sharepoint.cjs");

const PROMPT_TYPES = ["Reflect", "Faith", "Fun", "Appreciate", "Plan"];

function ministrySite({ siteMembersCanUseLists = false, start = "2027-01-01T13:00:00Z" } = {}) {
  const clock = { now: Date.parse(start) };
  const site = new FakeSharePoint({ clock, siteMembersCanUseLists });
  const leader = site.addUser({ name: "Pastor Lee Leader", mail: "leader@church.test", owner: true });
  // Spouses' sign-in names (UPN) differ from their email, like many real accounts.
  const people = {
    adam: site.addUser({ name: "Adam Hart", mail: "adam@church.test", upn: "ahart@corp.church.test" }),
    beth: site.addUser({ name: "Beth Hart", mail: "beth@church.test", upn: "bhart@corp.church.test" }),
    carl: site.addUser({ name: "Carl Olu", mail: "carl@church.test", upn: "colu@corp.church.test" }),
    dana: site.addUser({ name: "Dana Olu", mail: "dana@church.test", upn: "dolu@corp.church.test" })
  };
  // Lists, with the permissions onboarding checks for.
  site.addList("Couples");
  site.addList("Prompt Answers", { authorOnly: true });
  site.addList("Sunday Check-ins", { authorOnly: true });
  site.addList("Pilot Intake", { authorOnly: true });
  site.addList("Couple Journal");
  site.addList("Monthly Content");
  site.addList("Couple Onboarding");
  for (const name of ["Participation", "RSVPs", "Mentor Requests", "Branch Messages"]) site.addList(name, { unique: false });

  // January 2027 Monthly Content.
  const content = (fields, app) => site.addItem("Monthly Content", { ...fields, ...(app ? { AppData: JSON.stringify(app) } : {}) }, leader);
  for (let d = 1; d <= 31; d++) {
    const date = `2027-01-${String(d).padStart(2, "0")}`;
    const sunday = new Date(date + "T12:00:00Z").getUTCDay() === 0;
    content({ Title: sunday ? "Sunday check-in" : `January prompt ${d}`, Kind: "Prompt", PromptDate: date + "T12:00:00Z", PromptType: sunday ? "Check-in" : PROMPT_TYPES[d % 5] });
  }
  content({ Title: "January focus", MonthlyScripture: "John 15:5", InteractiveActivity: "Take a walk together." },
    { kind: "monthly-focus", month: "2027-01", focus: "The Vine", verse: "John 15:5", water: "Plant something together." });
  content({ Title: "Stay connected this week", Kind: "Challenge", PromptDate: "2027-01-04T12:00:00Z" });
  content({ Title: "Marriage Retreat", Kind: "Gathering", PromptDate: "2027-03-12T12:00:00Z" }, { event: "retreat" });
  content({ Title: "Retreat RSVP" }, { kind: "event", event: "retreat", season: "2027" });
  const keys = generateKeyPairSync("rsa", { modulusLength: 2048 });
  content({ Title: "Sealed notes 2027" }, { kind: "sealed-release", season: "2027", publicKey: keys.publicKey.export({ format: "jwk" }) });

  const config = {
    clientId: "public-client", tenantId: "tenant", appHosts: ["example.test"], appPath: "/rci-marriage/", redirectUri: "https://example.test/rci-marriage/",
    siteHost: site.host, sitePath: site.sitePath, leaderIds: [leader.oid],
    lists: { couples: "Couples", answers: "Prompt Answers", reveals: "Couple Journal", checkins: "Sunday Check-ins", pilotIntake: "Pilot Intake",
      participation: "Participation", mentorRequests: "Mentor Requests", onboarding: "Couple Onboarding", content: "Monthly Content", rsvps: "RSVPs", messages: "Branch Messages", directory: "Couple Directory" }
  };
  const env = {
    IDENTITY_ENDPOINT: "https://identity.local/token", IDENTITY_HEADER: "x", RCI_SITE_ID: "site",
    RCI_SEALED_PRIVATE_KEY: keys.privateKey.export({ type: "pkcs8", format: "pem" }), RCI_MARRIAGE_PUSH_KEY: "push-key",
    RCI_ONBOARDING_ENABLED: "true", RCI_ONBOARDING_SITE: `https://${site.host}${site.sitePath}`,
    RCI_ONBOARDING_LEADER_IDS: String(leader.spId), RCI_ONBOARDING_CLIENT_ID: "11111111-2222-4333-8444-555555555555"
  };
  return { site, clock, leader, people, config, env, ROLE };
}

// Runs a background job (pilot sync or onboarding) against the fake site at the fake time.
async function runJob(world, script) {
  const saved = { fetch: globalThis.fetch, now: Date.now, env: { ...process.env } };
  Object.assign(process.env, world.env);
  globalThis.fetch = (url, options) => world.site.fetch(url, options);
  Date.now = () => world.clock.now;
  const logs = [];
  try { await require(script).run(message => logs.push(message)); return logs; }
  finally { globalThis.fetch = saved.fetch; Date.now = saved.now; process.env = saved.env; }
}

// Stands in for the Power Automate flows (not in this repo): once both spouses answer a day's prompt,
// write a Reveal into their journal folder; for each week's check-ins, keep one shared Check-in entry up to date.
function runFlows(world) {
  const { site } = world;
  const journal = site.list("Couple Journal"), answers = site.list("Prompt Answers"), checkins = site.list("Sunday Check-ins");
  for (const row of site.list("Couples").items) {
    const app = JSON.parse(row.fields.AppData || "{}");
    if (!app.active || !row.fields.JournalItemId) continue;
    const ids = (app.members || []).map(m => m.objectId);
    const sideOf = item => ids.indexOf(item.author?.oid);
    const folderId = Number(row.fields.JournalItemId);
    const upsert = (match, fields) => {
      const found = journal.items.find(x => x.folderId === folderId && match(x));
      if (found) site.touch(found, fields); else site.addItem("Couple Journal", fields, { app: "flow" }, { folderId });
    };
    const byDate = new Map();
    for (const a of answers.items.filter(a => sideOf(a) >= 0)) (byDate.get(a.fields.PromptDate) || byDate.set(a.fields.PromptDate, []).get(a.fields.PromptDate)).push(a);
    for (const [date, pair] of byDate) {
      const one = pair.find(a => sideOf(a) === 0), two = pair.find(a => sideOf(a) === 1);
      if (!one || !two) continue;
      const prompt = site.list("Monthly Content").items.find(p => p.fields.Kind === "Prompt" && p.fields.PromptDate === date);
      upsert(x => x.fields.Kind === "Reveal" && x.fields.PromptDate === date,
        { Kind: "Reveal", Title: prompt?.fields.Title || "Prompt", PromptDate: date, CoupleKey: row.fields.CoupleKey, Spouse1Answer: one.fields.Answer, Spouse2Answer: two.fields.Answer });
    }
    for (const c of checkins.items.filter(c => sideOf(c) >= 0)) {
      const field = sideOf(c) === 0 ? "Spouse1Answer" : "Spouse2Answer";
      upsert(x => x.fields.Kind === "Check-in" && x.fields.WeekOf === c.fields.WeekOf, { Kind: "Check-in", WeekOf: c.fields.WeekOf, CoupleKey: row.fields.CoupleKey, [field]: c.fields.Summary });
    }
  }
}

module.exports = { ministrySite, runJob, runFlows };
