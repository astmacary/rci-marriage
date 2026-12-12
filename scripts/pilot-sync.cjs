// Run on a private scheduler with a managed identity. Never run in the browser.
const { privateDecrypt, createDecipheriv, constants } = require("node:crypto");
const { parse, read: readRow, ministryDay, weekStart, monthlyRelease, instant, events, season, seasonDates, pushApi } = require("../src/data.js");

const origin = "https://graph.microsoft.com";
const lower = value => String(value || "").toLowerCase();

function project(roster, answers, checkins, intake, published, now) {
  const couples = roster.filter(row => row.data.kind === "couple" && row.data.active !== false);
  const members = new Map();
  const folders = new Set();
  for (const couple of couples) {
    if (couple.data.journalItemId) {
      const folder = String(couple.data.journalItemId);
      if (!/^\d+$/.test(folder) || folders.has(folder)) throw new Error("Invalid or duplicate journal folder");
      folders.add(folder);
    }
    for (const member of couple.data.members || []) {
      const id = lower(member.objectId);
      if (!id || members.has(id)) throw new Error("Invalid or duplicate roster member");
      members.set(id, { couple, name: member.name });
    }
  }
  const participation = new Map();
  const rsvps = new Map();
  const journals = new Map();
  const eventKeys = new Set(published.filter(row => row.kind === "event" && row.season === season).map(row => row.event));

  function record(row, source) {
    const memberId = lower(row.createdBy?.user?.id);
    const member = members.get(memberId);
    const created = instant(row.createdDateTime);
    const updated = instant(row.lastModifiedDateTime || row.createdDateTime);
    if (!member || !Number.isFinite(created) || !Number.isFinite(updated) || updated > now) return;
    const date = ministryDay(new Date(created));
    const { couple, name } = member, data = readRow(source, row);
    const month = date.slice(0, 7);
    const journal = journals.get(couple.id) || { months: new Set(), notes: new Map(), folder: couple.data.journalItemId };
    journals.set(couple.id, journal);
    if (date.startsWith(season + "-") && ((source === "answers" && data.kind === "prompt-answer") ||
        (source === "checkins" && data.kind === "check-in"))) {
      const week = weekStart(date), key = `week:${week}:${couple.id}:${memberId}`;
      const flags = participation.get(key) || { version: 1, kind: "participation", week, coupleId: couple.id, memberId, answered: false, checkedIn: false };
      if (source === "answers") flags.answered = true;
      else flags.checkedIn = true;
      participation.set(key, flags);
      journal.months.add(month);
    }
    if (source === "pilotIntake" && data.kind === "rsvp" && data.season === season &&
      events.includes(data.event) && eventKeys.has(data.event) && ["yes", "no"].includes(data.response)) {
      const key = `rsvp:${season}:${data.event}:${couple.id}:${memberId}`;
      if (!rsvps.has(key) || updated > rsvps.get(key).updated) rsvps.set(key, {
        version: 1, kind: "rsvp", event: data.event, season, coupleId: couple.id, memberId, response: data.response, updated
      });
    }
    const releaseTime = monthlyRelease(month);
    if (source === "pilotIntake" && now >= releaseTime && data.kind === "sealed-note" && data.season === season &&
        data.month === month && row.fields?.Title === `sealed:${month}` && date >= seasonDates.sealedOpens && date.startsWith(season + "-") && updated < releaseTime) {
      const key = `${month}:${memberId}`;
      const previous = journal.notes.get(key);
      if (!previous || created < previous.created) journal.notes.set(key, { month, memberId, author: name, data, created });
    }
  }
  answers.forEach(row => record(row, "answers"));
  checkins.forEach(row => record(row, "checkins"));
  intake.forEach(row => record(row, "pilotIntake"));
  return { participation, rsvps, journals };
}

function decryptNote(data, privateKey) {
  const key = privateDecrypt({ key: privateKey, padding: constants.RSA_PKCS1_OAEP_PADDING, oaepHash: "sha256" }, Buffer.from(data.wrappedKey, "base64"));
  const payload = Buffer.from(data.ciphertext, "base64"), iv = Buffer.from(data.iv, "base64");
  if (key.length !== 32 || iv.length !== 12 || payload.length < 17 || payload.length > 8016) throw new Error("Invalid sealed note");
  const cipher = createDecipheriv("aes-256-gcm", key, iv);
  cipher.setAuthTag(payload.subarray(-16));
  return Buffer.concat([cipher.update(payload.subarray(0, -16)), cipher.final()]).toString("utf8");
}

async function managedToken() {
  const { IDENTITY_ENDPOINT, IDENTITY_HEADER } = process.env;
  if (!IDENTITY_ENDPOINT || !IDENTITY_HEADER) throw new Error("Managed identity is required");
  const url = new URL(IDENTITY_ENDPOINT);
  url.searchParams.set("resource", origin);
  url.searchParams.set("api-version", "2019-08-01");
  const response = await fetch(url, { redirect: "error", headers: { "X-IDENTITY-HEADER": IDENTITY_HEADER } });
  if (!response.ok) throw new Error(`Managed identity failed (${response.status})`);
  return (await response.json()).access_token;
}

// Pastor Marvin & Ashley's Microsoft account IDs (the same leaderIds as config.js); RCI_LEADER_IDS overrides them.
const LEADER_IDS = String(process.env.RCI_LEADER_IDS || "03cedae8-d903-4a97-aed2-56970713f7dc,3a2ed4d3-ed6a-4a0b-9ab8-cee6fee04c02").split(/[,;\s]+/).filter(Boolean);
async function sendMarriageNotifications(kind, eventId, recipients) {
  const key = process.env.RCI_MARRIAGE_PUSH_KEY;
  if (!key || !recipients.size) return;
  const memberIds = [...recipients];
  for (let i = 0; i < memberIds.length; i += 100) {
    const response = await fetch(pushApi + "marriage-send", {
      method: "POST", redirect: "error", signal: AbortSignal.timeout(30000),
      headers: { "Content-Type": "application/json", "x-functions-key": key },
      body: JSON.stringify({ kind, eventId, memberIds: memberIds.slice(i, i + 100) })
    });
    if (!response.ok) throw new Error(`Marriage notification delivery failed (${response.status})`);
  }
}

// What couples may see about each other: names, Branch, mentor couple, photos, birthdays and anniversary.
// Never phones, emails or contact preferences; those stay on each couple's private roster row.
function directoryEntries(couples) {
  const active = couples.filter(couple => couple.data.kind === "couple" && couple.data.active !== false);
  const emailsOf = couple => (couple.data.memberEmails || []).map(lower);
  return active.map(({ id, data }) => {
    const wanted = lower(data.mentorCouple).split(/[;,\s]+/).filter(Boolean);
    const mentor = wanted.length ? active.find(other => other.id !== id && emailsOf(other).some(email => wanted.includes(email))) : null;
    return { version: 1, kind: "couple", active: true, itemId: String(id), coupleKey: String(data.coupleKey || id),
      spouse1Name: data.spouse1Name || "", spouse2Name: data.spouse2Name || "", branch: data.branch || "",
      isMentor: !!data.isMentor, mentorItemId: mentor ? String(mentor.id) : "",
      photo1: data.photo1 || "", photo2: data.photo2 || "", couplePhoto: data.couplePhoto || "",
      birthday1: data.birthday1 || "", birthday2: data.birthday2 || "", anniversary: data.anniversary || "",
      members: (data.members || []).map(member => ({ objectId: lower(member.objectId) })) };
  });
}

// Couples ask for their mentor couple in their private Pilot Intake; pass each request on to Mentor Requests,
// which only mentor couples and leaders can read. Each request is forwarded once.
async function forwardMentorRequests(couples, intake, existing, create) {
  const byMember = new Map();
  for (const couple of couples) for (const member of couple.data.members || []) byMember.set(lower(member.objectId), couple);
  const done = new Set(existing.map(item => item.fields?.Title));
  for (const row of intake) {
    const couple = byMember.get(lower(row.createdBy?.user?.id));
    const kind = parse(row).kind, title = kind === "leader-request" ? `leader:${row.id}` : `request:${row.id}`;
    if (!couple || !["mentor-request", "leader-request"].includes(kind) || done.has(title)) continue;
    // A leader request goes to Pastor Marvin & Ashley only; the app hides it from mentor couples.
    await create({ Title: title, CoupleKey: String(couple.data.coupleKey || couple.id), Branch: String(couple.data.branch || ""), Status: "New" });
    // A phone heads-up for Pastor Marvin & Ashley. A failed send is logged, not retried: the request is on their dashboard.
    if (kind === "leader-request") await sendMarriageNotifications("leader-request", title, new Set(LEADER_IDS)).catch(error => console.warn("Leader request heads-up", error.message));
  }
}

function rosterMemberIds(couple) {
  return (couple?.members || []).map(member => lower(member.objectId))
    .filter(id => /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/.test(id));
}

async function run(log = console.log) {
  const { RCI_SITE_ID, RCI_SEALED_PRIVATE_KEY } = process.env;
  if (!RCI_SITE_ID || !/^[a-zA-Z0-9.,-]+$/.test(RCI_SITE_ID)) throw new Error("Set RCI_SITE_ID");
  const token = await managedToken();
  const site = `/v1.0/sites/${RCI_SITE_ID}`;
  async function request(path, method = "GET", body, etag) {
    const url = new URL(path, origin);
    if (url.origin !== origin || !url.pathname.startsWith(site + "/")) throw new Error("Unexpected Graph destination");
    const response = await fetch(url, {
      method, redirect: "error", headers: {
        Authorization: `Bearer ${token}`, "Content-Type": "application/json", ...(etag ? { "If-Match": etag } : {})
      }, body: body && JSON.stringify(body)
    });
    if (!response.ok) { const error = new Error(`Graph ${method} failed (${response.status})`); error.status = response.status; throw error; }
    return response.status === 204 ? null : response.json();
  }
  async function pages(path) {
    const items = [];
    while (path) {
      const page = await request(path);
      items.push(...page.value);
      path = page["@odata.nextLink"];
    }
    return items;
  }
  const lists = await pages(site + "/lists?$select=id,displayName");
  const path = name => {
    const list = lists.find(item => item.displayName === name);
    if (!list) throw new Error("Missing list " + name);
    return `${site}/lists/${list.id}/items`;
  };
  const read = name => pages(path(name) + "?$expand=fields&$top=200");
  const [roster, answers, checkins, intake, content, participationRows, rsvpRows] = await Promise.all(
    ["Couples", "Prompt Answers", "Sunday Check-ins", "Pilot Intake", "Monthly Content", "Participation", "RSVPs"].map(read)
  );
  const now = Date.now();
  const couples = roster.map(item => ({ id: item.id, data: readRow("couples", item) }));
  const result = project(couples, answers, checkins, intake, content.map(parse), now);
  async function publish(name, existing, records) {
    const byTitle = new Map(existing.map(item => [item.fields?.Title, item]));
    for (const [Title, record] of records) {
      const fields = { Title, AppData: JSON.stringify(record) };
      const prior = byTitle.get(Title);
      if (prior && prior.fields.AppData !== fields.AppData) {
        if (!prior.eTag) throw new Error("Missing projection eTag");
        await request(`${path(name)}/${prior.id}/fields`, "PATCH", fields, prior.eTag);
      }
      if (!prior) await request(path(name), "POST", { fields });
    }
  }
  await publish("Participation", participationRows, result.participation);
  await publish("RSVPs", rsvpRows, result.rsvps);
  if (lists.some(item => item.displayName === "Couple Directory")) {
    const directoryRows = await read("Couple Directory");
    const entries = new Map(directoryEntries(couples).map(entry => [`couple:${entry.itemId}`, entry]));
    await publish("Couple Directory", directoryRows, entries);
    // Couples who left the roster (or were made inactive) leave the directory.
    for (const item of directoryRows) if (!entries.has(item.fields?.Title)) await request(`${path("Couple Directory")}/${item.id}`, "DELETE");
  }
  await forwardMentorRequests(couples, intake, await read("Mentor Requests"), (fields) => request(path("Mentor Requests"), "POST", { fields }));
  let noteErrors = 0;
  const sealedRecipients = new Map();
  const coupleById = new Map(couples.map(couple => [couple.id, couple.data]));
  let journalErrors = 0;
  // Each sealed note is decrypted once per run (not again on a retry). A note that can't be decrypted is
  // counted once, logged, and left unreleased; it doesn't mark every run as failed.
  const decrypted = new Map();
  function releaseText(note) {
    const key = `${note.month}:${note.memberId}`;
    if (!decrypted.has(key)) {
      try { decrypted.set(key, decryptNote(note.data, RCI_SEALED_PRIVATE_KEY)); }
      catch { decrypted.set(key, null); noteErrors++; }
    }
    return decrypted.get(key);
  }
  // Writes Orchard months and released sealed notes into one couple's journal folder.
  // Returns the notes now released. Retries once if the couple saved to the folder at the same moment.
  async function updateJournalFolder(journal) {
    const target = `${path("Couple Journal")}/${journal.folder}`;
    for (let attempt = 0; ; attempt++) {
      const item = await request(target + "?$expand=fields");
      const old = parse(item);
      const pilotMonths = [...new Set([...(old.pilotMonths || []), ...journal.months])].sort();
      const releasedNotes = [...(old.releasedNotes || [])];
      for (const note of journal.notes.values()) {
        if (releasedNotes.some(saved => saved.month === note.month && saved.memberId === note.memberId)) continue;
        const text = releaseText(note);
        if (text !== null) releasedNotes.push({ season, month: note.month, memberId: note.memberId, author: note.author, text });
      }
      if (JSON.stringify(old.pilotMonths || []) === JSON.stringify(pilotMonths) &&
          JSON.stringify(old.releasedNotes || []) === JSON.stringify(releasedNotes)) return releasedNotes;
      const AppData = JSON.stringify({ ...old, version: 1, pilotMonths, releasedNotes });
      if (!item.eTag || AppData.length > 60000) throw new Error("Journal missing eTag or at capacity");
      try { await request(target + "/fields", "PATCH", { AppData }, item.eTag); return releasedNotes; }
      catch (error) { if (error.status !== 412 || attempt > 0) throw error; }
    }
  }
  for (const [coupleId, journal] of result.journals) {
    if (!journal.folder) continue;
    let releasedNotes;
    // One couple's problem (a full journal, a conflicting save) must not stop the run for everyone else.
    try { releasedNotes = await updateJournalFolder(journal); }
    catch { journalErrors++; continue; }
    for (const note of releasedNotes) {
      const release = monthlyRelease(note.month);
      if (note.season !== season || !Number.isFinite(release) || now < release || now >= release + 86400000) continue;
      const recipients = sealedRecipients.get(note.month) || new Set();
      rosterMemberIds(coupleById.get(coupleId)).forEach(id => recipients.add(id));
      sealedRecipients.set(note.month, recipients);
    }
  }
  log(`Processed ${result.participation.size} participation and ${result.rsvps.size} RSVP projections.`);
  // The scheduler runs several times inside each notification window, so record each send
  // and skip it on later runs. Only couples not yet notified for that event get it.
  const sentTitle = eventId => `notified:${eventId}`;
  // Kept in Pilot Intake, which is author-only, so mentor couples (who can read Participation) never see them.
  const sentRows = new Map(intake.filter(item => String(item.fields?.Title || "").startsWith("notified:")).map(item => [item.fields.Title, item]));
  async function notifyOnce(kind, eventId, recipients) {
    const prior = sentRows.get(sentTitle(eventId));
    const already = new Set(prior ? parse(prior).memberIds || [] : []);
    const fresh = new Set([...recipients].filter(id => !already.has(id)));
    if (!fresh.size) return;
    await sendMarriageNotifications(kind, eventId, fresh);
    if (!process.env.RCI_MARRIAGE_PUSH_KEY) return;
    const fields = { Title: sentTitle(eventId), AppData: JSON.stringify({ version: 1, kind: "notification-sent", eventId, memberIds: [...already, ...fresh].sort() }) };
    if (prior) await request(`${path("Pilot Intake")}/${prior.id}/fields`, "PATCH", fields, prior.eTag);
    else await request(path("Pilot Intake"), "POST", { fields });
  }
  for (const [month, recipients] of sealedRecipients) await notifyOnce("sealed-note", `sealed:${month}`, recipients);
  const date = ministryDay(new Date(now));
  const hour = Number(new Intl.DateTimeFormat("en-US", { timeZone: "America/New_York", hour: "numeric", hourCycle: "h23" }).format(now));
  if (date >= seasonDates.remindersStart && date.startsWith(season + "-") && new Date(date + "T00:00:00Z").getUTCDay() === 0 && hour >= 9 && hour < 12) {
    const recipients = new Set();
    for (const { id, data } of couples) {
      if (data.kind !== "couple" || data.active === false) continue;
      rosterMemberIds(data).forEach(memberId => {
        const flags = result.participation.get(`week:${weekStart(date)}:${id}:${memberId}`);
        if (!flags?.checkedIn) recipients.add(memberId);
      });
    }
    await notifyOnce("sunday-check-in", `sunday:${date}`, recipients);
  }
  if (journalErrors) log(`${journalErrors} couple journals could not be updated this run; they will be retried.`);
  if (noteErrors) log(`${noteErrors} sealed notes could not be decrypted and were left sealed. Check the sealing key.`);
  if (journalErrors) throw new Error(`${journalErrors} journals could not be updated`);
}

if (require.main === module) run().catch(error => {
  // Never print Graph response bodies, note text, secrets or raw fetch errors.
  console.error("Pilot sync failed:", error.message);
  process.exitCode = 1;
});
module.exports = { run, project, decryptNote, directoryEntries };
