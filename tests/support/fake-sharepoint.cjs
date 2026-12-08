// An in-memory stand-in for the RCI Marriage SharePoint site, for rehearsal tests.
// It answers the Microsoft Graph and SharePoint REST calls the app, the pilot sync and couple onboarding make,
// and it enforces permissions the way the real site does: list and item permissions (with folders passing theirs
// to the items inside), author-only lists, the site owners group, and If-Match version checks.
// Nothing here talks to the network.

const ROLE = { read: 1073741826, contribute: 1073741827, full: 1073741829, limited: 1073741825 };
const ROLE_NAME = { [ROLE.read]: "Read", [ROLE.contribute]: "Contribute", [ROLE.full]: "Full Control", [ROLE.limited]: "Limited Access" };
const LEVEL = { [ROLE.read]: 1, [ROLE.contribute]: 2, [ROLE.full]: 3, [ROLE.limited]: 0 };
const OWNERS = 3;

class FakeSharePoint {
  constructor({ clock, host = "example.sharepoint.com", sitePath = "/sites/RCIMarriage", siteMembersCanUseLists = false }) {
    this.clock = clock; this.host = host; this.sitePath = sitePath;
    this.users = []; this.owners = new Set(); this.lists = []; this.nextId = 100; this.nextSpId = 10;
    this.pushes = [];
    // When true, everyone signed in to the site can use lists that inherit site permissions (as site Members).
    this.siteMembersCanUseLists = siteMembersCanUseLists;
  }
  // ---------- setup ----------
  addUser({ name, mail, upn = mail, owner = false }) {
    const spId = this.nextSpId++;
    const user = { name, mail: mail.toLowerCase(), upn: upn.toLowerCase(), spId,
      oid: `${String(this.users.length + 1).padStart(8, "0")}-0000-4000-8000-${String(spId).padStart(12, "0")}` };
    this.users.push(user);
    if (owner) this.owners.add(user.spId);
    return user;
  }
  addList(name, { unique = true, authorOnly = false } = {}) {
    const list = { id: "list" + (this.lists.length + 1), name, unique, readSecurity: authorOnly ? 2 : 1, writeSecurity: authorOnly ? 2 : 1,
      assignments: new Map([[OWNERS, new Set([ROLE.full])]]), items: [], rootUrl: `${this.sitePath}/Lists/${name.replace(/\s+/g, "")}` };
    this.lists.push(list);
    return list;
  }
  list(name) { return this.lists.find(list => list.name === name); }
  addItem(listName, fields, author = null, extra = {}) {
    const list = this.list(listName);
    const now = new Date(this.clock.now).toISOString();
    const item = { id: this.nextId++, fields: { ...fields }, author, created: now, modified: now, version: 1, unique: false, assignments: new Map(), folderId: null, isFolder: false, ...extra };
    list.items.push(item);
    return item;
  }
  // ---------- permissions ----------
  identity(token) {
    if (token === "sync" || token === "onboarding") return { app: token };
    return this.users.find(user => "user:" + user.oid === token) || null;
  }
  isOwner(who) { return !!who?.app || this.owners.has(who?.spId); }
  roleLevel(who, assignments) {
    if (who?.app) return 3;
    let level = 0;
    for (const [principal, roles] of assignments) {
      if (principal === who.spId || (principal === OWNERS && this.owners.has(who.spId)))
        for (const role of roles) level = Math.max(level, LEVEL[role] ?? 0);
    }
    return level;
  }
  effective(list, item) {
    if (item?.unique) return item.assignments;
    if (item?.folderId) return this.effective(list, list.items.find(x => x.id === item.folderId));
    if (list.unique) return list.assignments;
    const site = new Map([[OWNERS, new Set([ROLE.full])]]);
    if (this.siteMembersCanUseLists) for (const user of this.users) site.set(user.spId, new Set([ROLE.contribute]));
    return site;
  }
  canRead(who, list, item) {
    if (this.isOwner(who)) return true;
    if (this.roleLevel(who, this.effective(list, item)) < 1) return false;
    return list.readSecurity !== 2 || item.author?.oid === who.oid;
  }
  canEdit(who, list, item) {
    if (this.isOwner(who)) return true;
    if (this.roleLevel(who, this.effective(list, item)) < 2) return false;
    return list.writeSecurity !== 2 || item.author?.oid === who.oid;
  }
  canCreate(who, list, folder = null) { return this.isOwner(who) || this.roleLevel(who, this.effective(list, folder)) >= 2; }
  canSeeList(who, list) {
    return this.isOwner(who) || this.roleLevel(who, this.effective(list, null)) >= 1 || list.items.some(item => this.canRead(who, list, item));
  }
  // ---------- shapes ----------
  graphItem(list, item) {
    const by = item.author?.app ? { id: item.author.app + "-app" } : { id: item.author?.oid, email: item.author?.mail, displayName: item.author?.name };
    return { id: String(item.id), eTag: `"{item-${item.id}},${item.version}"`, createdDateTime: item.created, lastModifiedDateTime: item.modified,
      createdBy: { user: by }, fields: { id: String(item.id), ...item.fields } };
  }
  spItem(list, item) {
    return { Id: item.id, ID: item.id, ...item.fields, AuthorId: item.author?.spId ?? 1, "odata.etag": `"${item.version}"`,
      HasUniqueRoleAssignments: item.unique, FileLeafRef: item.name, FileSystemObjectType: item.isFolder ? 1 : 0 };
  }
  folderUrl(list, item) { return `${list.rootUrl}/${item.name}`; }
  touch(item, fields) { Object.assign(item.fields, fields); item.version++; item.modified = new Date(this.clock.now).toISOString(); }
  // ---------- HTTP ----------
  async fetch(url, options = {}, token) {
    url = new URL(String(url));
    const method = (options.method || "GET").toUpperCase();
    const headers = Object.fromEntries(Object.entries(options.headers || {}).map(([k, v]) => [k.toLowerCase(), v]));
    const auth = token ?? String(headers.authorization || "").replace(/^Bearer /, "");
    const body = typeof options.body === "string" && options.body ? JSON.parse(options.body) : options.body;
    const who = this.identity(auth);
    const json = (status, data) => (process.env.FAKE_DEBUG && status >= 400 && console.error("FAKE", status, who?.name || who?.app, method, url.pathname, data?.error || ""), new Response(data === undefined || status === 204 ? null : JSON.stringify(data), { status, headers: { "Content-Type": "application/json" } }));
    if (url.hostname === "identity.local") return json(200, { access_token: url.searchParams.get("resource")?.includes("sharepoint") || url.searchParams.get("client_id") ? "onboarding" : "sync" });
    if (url.href.startsWith("https://rci-push-")) { this.pushes.push(body); return json(200, {}); }
    if (!who) return json(401, { error: "unauthenticated" });
    try {
      if (url.hostname === "graph.microsoft.com") return this.graph(url, method, headers, body, who, json);
      if (url.hostname === this.host) return this.rest(url, method, headers, body, who, json);
    } catch (error) { if (error.status) return json(error.status, { error: error.message }); throw error; }
    return json(404, {});
  }
  fail(status, message) { const error = new Error(message); error.status = status; throw error; }
  graph(url, method, headers, body, who, json) {
    const path = decodeURIComponent(url.pathname);
    if (path === `/v1.0/sites/${this.host}:${this.sitePath}`) return json(200, { id: "site" });
    if (path === "/v1.0/sites/site/lists") return json(200, { value: this.lists.filter(list => this.canSeeList(who, list)).map(list => ({ id: list.id, displayName: list.name })) });
    let u = path.match(/^\/v1\.0\/users\/([0-9a-f-]{36})$/);
    if (u) { const user = this.users.find(x => x.oid === u[1]); return user ? json(200, { id: user.oid, userPrincipalName: user.upn }) : json(404, {}); }
    if (path === "/v1.0/users") {
      const wanted = [...String(url.searchParams.get("$filter")).matchAll(/'([^']+)'/g)].map(m => m[1].toLowerCase());
      return json(200, { value: this.users.filter(user => wanted.includes(user.upn) || wanted.includes(user.mail)).map(user => ({ id: user.oid, userPrincipalName: user.upn, mail: user.mail })) });
    }
    let m = path.match(/^\/v1\.0\/sites\/site\/lists\/([^/]+)\/items(?:\/(\d+))?(\/fields)?$/);
    if (!m) return json(404, {});
    const list = this.lists.find(x => x.id === m[1]); if (!list) return json(404, {});
    if (!m[2] && method === "GET") {
      if (!this.canSeeList(who, list)) this.fail(403, "no access");
      return json(200, { value: list.items.filter(item => this.canRead(who, list, item)).map(item => this.graphItem(list, item)) });
    }
    if (!m[2] && method === "POST") {
      if (!this.canCreate(who, list)) this.fail(403, "cannot add");
      return json(201, this.graphItem(list, this.addItem(list.name, body.fields, who)));
    }
    const item = list.items.find(x => x.id === Number(m[2]));
    if (!item || !this.canRead(who, list, item)) this.fail(404, "not found");
    if (method === "GET") return json(200, this.graphItem(list, item));
    if (!this.canEdit(who, list, item)) this.fail(403, "cannot edit");
    if (method === "DELETE") { list.items.splice(list.items.indexOf(item), 1); return json(204); }
    if (method === "PATCH" && m[3]) {
      const match = headers["if-match"];
      if (match && match !== "*" && match !== this.graphItem(list, item).eTag) this.fail(412, "changed");
      this.touch(item, body); return json(200, { ...item.fields });
    }
    return json(405, {});
  }
  rest(url, method, headers, body, who, json) {
    const prefix = this.sitePath + "/_api/";
    let path = decodeURIComponent(url.pathname);
    if (!path.startsWith(prefix)) return json(404, {});
    path = path.slice(prefix.length);
    const query = Object.fromEntries(url.searchParams);
    const httpMethod = String(headers["x-http-method"] || method).toUpperCase();
    if (path === "web/associatedownergroup") return json(200, { Id: OWNERS });
    if (path === "web/roledefinitions") return json(200, { value: Object.entries(ROLE_NAME).map(([Id, Name]) => ({ Id: Number(Id), Name })) });
    let m;
    if ((m = path.match(/^web\/getuserbyid\((\d+)\)$/))) { const u = this.users.find(x => x.spId === Number(m[1])); return u ? json(200, { Email: u.mail, UserPrincipalName: u.upn }) : json(404, {}); }
    if (path === "web/ensureuser") {
      const login = String(body.logonName).split("|").at(-1).toLowerCase();
      const u = this.users.find(x => x.upn === login || x.mail === login);
      return u ? json(200, { Id: u.spId, Email: u.mail, UserPrincipalName: u.upn, LoginName: "i:0#.f|membership|" + u.upn }) : json(404, {});
    }
    if (path === "web/lists" && method === "POST") {
      if (!this.isOwner(who)) this.fail(403, "cannot create lists");
      if (this.list(body.Title)) this.fail(409, "exists");
      const list = this.addList(body.Title, { unique: false }); return json(201, { Id: list.id, Title: list.name });
    }
    if (path === "web/folders" && method === "POST") {
      const journal = this.lists.find(list => body.ServerRelativeUrl.startsWith(list.rootUrl + "/"));
      const name = body.ServerRelativeUrl.slice(journal.rootUrl.length + 1);
      if (journal.items.some(x => x.isFolder && x.name === name)) this.fail(409, "exists");
      const folder = this.addItem(journal.name, { Title: name }, who, { isFolder: true, name });
      return json(201, { ServerRelativeUrl: this.folderUrl(journal, folder) });
    }
    if ((m = path.match(/^web\/GetFolderByServerRelativePath\(decodedurl='(.*)'\)(\/ListItemAllFields)?$/))) {
      const wanted = m[1].replace(/''/g, "'");
      for (const list of this.lists) for (const item of list.items)
        if (item.isFolder && this.folderUrl(list, item) === wanted) {
          if (m[2]) return json(200, this.spItem(list, item));
          return json(200, { ItemCount: list.items.filter(x => x.folderId === item.id).length });
        }
      return json(404, {});
    }
    m = path.match(/^web\/lists\/getbytitle\('(.+?)'\)(.*)$/);
    if (!m) return json(404, {});
    const list = this.list(m[1].replace(/''/g, "'")); if (!list) return json(404, {});
    const rest = m[2];
    const assignmentsOf = target => [...target.entries()].map(([PrincipalId, roles]) => ({ PrincipalId, RoleDefinitionBindings: [...roles].map(Id => ({ Id, Name: ROLE_NAME[Id] })) }));
    const scope = item => item ? item : list;
    const ensureManage = () => { if (!this.isOwner(who) && this.roleLevel(who, list.assignments) < 3) this.fail(403, "needs Full Control"); };
    if (rest === "") return json(200, { HasUniqueRoleAssignments: list.unique, ReadSecurity: list.readSecurity, WriteSecurity: list.writeSecurity, RootFolder: { ServerRelativeUrl: list.rootUrl } });
    if (rest === "/AddValidateUpdateItemUsingPath" && method === "POST") {
      const folderUrl = body.listItemCreateInfo?.FolderPath?.DecodedUrl;
      const folder = list.items.find(x => x.isFolder && this.folderUrl(list, x) === folderUrl);
      if (!folder || !this.canCreate(who, list, folder)) this.fail(403, "cannot add here");
      const fields = Object.fromEntries(body.formValues.map(v => [v.FieldName, v.FieldValue]));
      this.addItem(list.name, fields, who, { folderId: folder.id });
      return json(200, { value: body.formValues.map(v => ({ FieldName: v.FieldName, HasException: false })) });
    }
    if (rest === "/items" && method === "GET") {
      if (!this.canSeeList(who, list)) this.fail(403, "no access");
      return json(200, { value: list.items.filter(item => this.canRead(who, list, item)).map(item => this.spItem(list, item)) });
    }
    if (rest === "/items" && method === "POST") {
      if (!this.canCreate(who, list)) this.fail(403, "cannot add");
      return json(201, this.spItem(list, this.addItem(list.name, body, who)));
    }
    if (rest === "/fields" && method === "POST") { ensureManage(); return json(201, { Title: body.Title }); }
    if ((m = rest.match(/^\/breakroleinheritance\(copyRoleAssignments=(true|false)/))) {
      ensureManage();
      if (!list.unique) { const copy = m[1] === "true" ? new Map([...this.effective(list, null)].map(([k, v]) => [k, new Set(v)])) : new Map(); list.unique = true; list.assignments = copy; }
      return json(200, {});
    }
    if (rest === "/roleassignments") return json(200, { value: assignmentsOf(list.unique ? list.assignments : this.effective(list, null)) });
    if ((m = rest.match(/^\/roleassignments\/(add|remove)roleassignment\(principalid=(\d+),roledefid=(\d+)\)$/))) {
      ensureManage();
      if (!list.unique) this.fail(400, "This operation is not allowed on an object that inherits permissions.");
      const roles = list.assignments.get(Number(m[2])) || new Set();
      if (m[1] === "add") roles.add(Number(m[3])); else roles.delete(Number(m[3]));
      list.assignments.set(Number(m[2]), roles);
      return json(200, {});
    }
    m = rest.match(/^\/items\((\d+)\)(.*)$/);
    if (!m) return json(404, {});
    const item = list.items.find(x => x.id === Number(m[1]));
    if (!item || !this.canRead(who, list, item)) this.fail(404, "not found");
    const sub = m[2];
    if (sub === "" && httpMethod === "GET") return json(200, this.spItem(list, item));
    if (sub === "" && httpMethod === "MERGE") {
      if (!this.canEdit(who, list, item)) this.fail(403, "cannot edit");
      const match = headers["if-match"];
      if (match && match !== "*" && match !== `"${item.version}"`) this.fail(412, "changed");
      const { FileLeafRef, ...fields } = body;
      if (FileLeafRef) item.name = FileLeafRef;
      this.touch(item, fields); return json(204);
    }
    if (sub === "/Folder") return json(200, { ServerRelativeUrl: item.isFolder ? this.folderUrl(list, item) : null });
    if (sub === "/roleassignments") return json(200, { value: assignmentsOf(this.effective(list, item)) });
    if (sub.startsWith("/breakroleinheritance")) {
      ensureManage();
      item.unique = true; item.assignments = new Map(); return json(200, {});
    }
    if ((m = sub.match(/^\/roleassignments\/(add|remove)roleassignment\(principalid=(\d+),roledefid=(\d+)\)$/))) {
      ensureManage();
      if (!item.unique) this.fail(400, "inherits permissions");
      const roles = item.assignments.get(Number(m[2])) || new Set();
      if (m[1] === "add") roles.add(Number(m[3])); else roles.delete(Number(m[3]));
      item.assignments.set(Number(m[2]), roles);
      return json(200, {});
    }
    return json(404, {});
  }
}

module.exports = { FakeSharePoint, ROLE };
