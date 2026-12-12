// Data helpers contain no live records. SharePoint is the authorization boundary.
(function (root) {
  const parse = item => {
    try {
      const data = JSON.parse(item.fields?.AppData || "{}");
      return data && !Array.isArray(data) && typeof data === "object" ? data : {};
    } catch { return {}; }
  };
  const own = (items, oid) => items.filter(item =>
    String(item.createdBy?.user?.id || "").toLowerCase() === String(oid).toLowerCase());
  const escape = value => String(value ?? "").replace(/[&<>"']/g,
    c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const safeLink = value => {
    try { const url = new URL(value); return url.protocol === "https:" ? url.href : ""; }
    catch { return ""; }
  };
  const validate = data => {
    if (!data || data.version !== 1 || !["prompt-answer", "check-in", "journal-entry", "rsvp", "sealed-note", "leader-video-watched", "mentor-request", "leader-request"].includes(data.kind))
      throw new Error("Please refresh the app before saving.");
    if (JSON.stringify(data).length > 24000) throw new Error("Please shorten your response before saving.");
    return data;
  };
  const ministryDay = (date = new Date()) => {
    const parts = new Intl.DateTimeFormat("en-US", {
      timeZone: "America/New_York", year: "numeric", month: "2-digit", day: "2-digit"
    }).formatToParts(date);
    const get = type => parts.find(part => part.type === type).value;
    return [get("year"), get("month"), get("day")].join("-");
  };
  const weekStart = day => {
    const date = new Date(day + "T00:00:00Z");
    date.setUTCDate(date.getUTCDate() - (date.getUTCDay() + 6) % 7);
    return date.toISOString().slice(0, 10);
  };
  // The ministry season. Change this one value (and publish that year's Monthly Content) to start a new year.
  const season = "2027";
  const seasonDates = {
    remindersStart: `${season}-01-25`, // Sunday check-in reminders begin
    sealedOpens: `${season}-01-29` // sealed notes can be written from this day
  };
  const goals = [
    { key: "spiritual", label: "Spiritual", date: `${season}-01-25` },
    { key: "relational", label: "Relational", date: `${season}-01-26` },
    { key: "practical", label: "Practical", date: `${season}-01-27` }
  ];
  // Fruit of Our Union: [month, fruit, verse, color], shared by the demo and the live app.
  const fruit = [["January","The Vine","John 15:5","#2F5D3F"],["February","Love","1 Corinthians 13:4–7","#B23A48"],["March","Joy","Philippians 4:4","#D99A1E"],
    ["April","Peace","Colossians 3:15","#3E7CB1"],["May","Patience","Ephesians 4:2","#C4955F"],["June","Kindness","Ephesians 4:32","#C77D3A"],
    ["July","Goodness","Galatians 6:10","#5B7F3A"],["August","Faithfulness","Proverbs 3:3","#6B4F9E"],["September","Gentleness","Proverbs 15:1","#4F8A8B"],
    ["October","Self-control","Proverbs 25:28","#8A5A44"],["November","Gratitude","1 Thessalonians 5:18","#B8860B"],["December","Harvest","John 15:8","#C4955F"]];
  // Notification service shared by the app (subscriptions) and the pilot sync (sending).
  const pushApi = "https://rci-push-astmacary-16343.azurewebsites.net/api/push/";
  const events = ["retreat", "harvest"];
  const instant = value => typeof value === "string" && /(?:Z|[+-]\d{2}:\d{2})$/.test(value) ? Date.parse(value) : NaN;
  // SharePoint date-only columns: write noon UTC so the day never shifts; read back as YYYY-MM-DD.
  const toDate = day => day ? `${day}T12:00:00Z` : null;
  const fromDate = value => value ? String(value).slice(0, 10) : "";
  const str = v => v == null ? "" : String(v);
  // Image columns arrive as a JSON string (or object) holding the file's server-relative URL.
  const photoRaw = v => !v ? "" : typeof v === "string" ? v : JSON.stringify(v);
  // Path of an uploaded image inside the site's Site Assets library, from its image-column value.
  const assetPath = (raw, sitePath) => {
    try {
      const url = String(JSON.parse(raw).serverRelativeUrl || "");
      const root = `${sitePath}/SiteAssets/`;
      if (!url.toLowerCase().startsWith(root.toLowerCase())) return "";
      const rest = url.slice(root.length);
      return rest.split("/").every(part => part && part !== ".." && part !== ".") ? rest : "";
    } catch { return ""; }
  };
  // Read a row from its named columns, falling back to the older AppData JSON.
  const read = (key, item) => {
    const f = item?.fields || {}, old = parse(item);
    if (key === "content") return { ...old,
      kind: f.Kind ? str(f.Kind).toLowerCase() : old.kind,
      date: f.PromptDate ? fromDate(f.PromptDate) : old.date,
      type: f.PromptType || old.type, week: f.Week || old.week,
      text: f.Kind ? str(f.Title) : (old.text ?? str(f.Title)),
      url: f.Link || old.url };
    if (key === "couples") {
      const emails = [f.Spouse1Email, f.Spouse2Email].filter(Boolean);
      return { ...old, kind: old.kind || (emails.length ? "couple" : undefined),
        memberEmails: emails.length ? emails : old.memberEmails,
        branch: f.Branch || old.branch, mentorCouple: f.MentorCouple || old.mentorCouple,
        coupleKey: f.CoupleKey || old.coupleKey || str(item?.id),
        journalItemId: f.JournalItemId || old.journalItemId,
        spouse1Name: f.Spouse1Name || old.members?.[0]?.name || "", spouse2Name: f.Spouse2Name || old.members?.[1]?.name || "",
        anniversary: f.AnniversaryDate ? fromDate(f.AnniversaryDate) : (old.anniversary || ""),
        itemId: str(item?.id), photo1: photoRaw(f.Spouse1Photo), photo2: photoRaw(f.Spouse2Photo), couplePhoto: photoRaw(f.CouplePhoto),
        email1: f.Spouse1Email || "", email2: f.Spouse2Email || "", phone1: f.Spouse1Phone || "", phone2: f.Spouse2Phone || "",
        birthday1: f.Spouse1Birthday ? fromDate(f.Spouse1Birthday) : "", birthday2: f.Spouse2Birthday ? fromDate(f.Spouse2Birthday) : "",
        contact: f.PreferredContact || "", gathering: f.PreferredGathering || "" };
    }
    if (key === "answers") return { ...old,
      kind: old.kind || (f.PromptDate ? "prompt-answer" : undefined),
      date: f.PromptDate ? fromDate(f.PromptDate) : old.date, answer: f.Answer ?? old.answer };
    if (key === "checkins") return { ...old,
      kind: old.kind || (f.WeekOf ? "check-in" : undefined),
      date: f.WeekOf ? fromDate(f.WeekOf) : old.date,
      ratings: f.Connected != null ? [f.Connected, f.Heard, f.Spiritual, f.Fun] : old.ratings,
      need: f.Need ?? old.need, saw: f.SawInYou ?? old.saw,
      mentor: f.MentorRequest ?? old.mentor };
    return old;
  };
  // Turn validated app data into the list's named columns.
  const columns = (data, coupleKey) => {
    if (data.kind === "prompt-answer") return { PromptDate: toDate(data.date), Answer: str(data.answer), CoupleKey: str(coupleKey) };
    if (data.kind === "check-in") {
      const r = data.ratings.map(n => (Number.isInteger(n) && n >= 1 && n <= 5) ? n : null);
      return { WeekOf: toDate(data.date), Connected: r[0], Heard: r[1], Spiritual: r[2], Fun: r[3],
        Need: str(data.need), SawInYou: str(data.saw), Summary: str(data.summary), MentorRequest: !!data.mentor, CoupleKey: str(coupleKey) };
    }
    throw new Error("Please refresh the app before saving.");
  };
  // Items the flows write into a couple's journal folder: reveals and shared check-ins.
  // SharePoint permissions already limit what a spouse can read; this also skips the folder
  // itself and anything tagged for another couple (site owners can see every folder).
  const shared = (items, couple) => (items || []).map(item => {
    const f = item?.fields || {}, kind = str(f.Kind).toLowerCase();
    if (!["reveal", "check-in"].includes(kind)) return null;
    if (couple?.journalItemId && str(item.id) === str(couple.journalItemId)) return null;
    if (f.CoupleKey && couple?.coupleKey && str(f.CoupleKey) !== str(couple.coupleKey)) return null;
    return { id: str(item.id), kind, title: str(f.Title),
      date: fromDate(f.PromptDate || f.WeekOf || item.createdDateTime),
      spouse1: str(f.Spouse1Answer), spouse2: str(f.Spouse2Answer) };
  }).filter(Boolean).sort((a, b) => b.date.localeCompare(a.date) || Number(b.id) - Number(a.id));
  // Which side of a shared item belongs to the signed-in spouse.
  // Which spouse is signed in. The Microsoft account ID (saved in roster order at onboarding) decides first,
  // because a sign-in name can differ from the email on the roster. Then the Spouse 1/Spouse 2 email columns
  // by position, so a blank Spouse 1 email can't shift spouse 2 into slot 1.
  const side = (couple, email, oid) => {
    const id = String(oid || "").toLowerCase();
    const members = Array.isArray(couple?.members) ? couple.members : [];
    const at = id ? members.findIndex(member => String(member?.objectId || "").toLowerCase() === id) : -1;
    if (at === 0 || at === 1) return at === 1 ? "spouse2" : "spouse1";
    const e = String(email || "").toLowerCase();
    if (!e) return "";
    if (String(couple?.email1 || "").toLowerCase() === e) return "spouse1";
    if (String(couple?.email2 || "").toLowerCase() === e) return "spouse2";
    if (couple?.email1 || couple?.email2) return "";
    const emails = (couple?.memberEmails || []).map(v => String(v).toLowerCase());
    const i = emails.indexOf(e);
    return i === 1 ? "spouse2" : i === 0 ? "spouse1" : "";
  };
  // True when a yearly date (birthday or anniversary, YYYY-MM-DD) falls on day; Feb 29 dates show on Feb 28 in other years.
  const sameYearlyDay = (date, day) => {
    if (!date || !day) return false;
    const md = String(date).slice(5), dmd = String(day).slice(5), year = Number(String(day).slice(0, 4));
    if (md === dmd) return true;
    const leap = new Date(Date.UTC(year, 1, 29)).getUTCMonth() === 1;
    return md === "02-29" && dmd === "02-28" && !leap;
  };
  // Journal notes, each its own item in the couple's journal folder. Skips the folder and other couples' notes.
  const notes = (items, couple) => (items || []).map(item => {
    if (!String(item?.fields?.Title || "").startsWith("note:")) return null;
    if (couple?.journalItemId && str(item.id) === str(couple.journalItemId)) return null;
    const data = parse(item);
    if (data.kind !== "journal-entry" || (data.coupleKey && couple?.coupleKey && str(data.coupleKey) !== str(couple.coupleKey))) return null;
    return { id: str(data.id || item.id), itemId: str(item.id), date: str(data.date), text: str(data.text) };
  }).filter(Boolean).sort((a, b) => a.date.localeCompare(b.date));
  const monthlyRelease = month => {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) return NaN;
    const [year, number] = month.split("-").map(Number);
    const last = new Date(Date.UTC(year, number, 0, 12));
    const offset = new Intl.DateTimeFormat("en-US", {
      timeZone: "America/New_York", timeZoneName: "longOffset"
    }).formatToParts(last).find(part => part.type === "timeZoneName").value.slice(3);
    return Date.parse(last.toISOString().slice(0, 10) + "T23:59:00" + offset);
  };
  const api = { notes, sameYearlyDay, season, seasonDates, fruit, pushApi, photoRaw, assetPath, monthlyRelease, ministryDay, weekStart, goals, events, instant, shared, side, parse, own, escape, safeLink, validate, read, columns, toDate, fromDate };
  root.RCIData = api;
  if (typeof module !== "undefined") module.exports = api;
})(typeof window === "undefined" ? globalThis : window);
