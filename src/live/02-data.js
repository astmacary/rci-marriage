  const siteUrl = `https://${C.siteHost}${C.sitePath}`;
  const longDate = ymd => { const [y, m, d] = String(ymd).split("-").map(Number); return new Intl.DateTimeFormat("en-US", { dateStyle: "long", timeZone: "UTC" }).format(new Date(Date.UTC(y, m - 1, d))); };
  const day = D.ministryDay;
  const oid = () => state.account?.idTokenClaims?.oid || state.account?.localAccountId;
  const own = key => D.own(state.rows[key] || [], oid());
  const link = key => `${siteUrl}/Lists/${encodeURIComponent(C.lists[key])}/AllItems.aspx`;
  const button = (action, text) => `<button class="btn" type="button" data-live="${action}">${text}</button>`;
  const empty = text => `<p class="sub">${esc(text)}</p>`;
  const card = (title, body) => `<section class="card"><h2 class="label" style="margin:0;color:var(--fig)">${esc(title)}</h2>${body}</section>`;
  function notice(error) {
    if (error.status === 403) return "SharePoint has not granted your account access to this area. Ask a ministry administrator to finish your couple setup.";
    if (error.status === 412) return "This entry changed in another session. Refresh before editing it again.";
    if (error.status === 429) return "Microsoft is busy. Please wait a moment, then refresh.";
    if (error.status === 401 || error.name === "InteractionRequiredAuthError") return "Please sign in again to reconnect to Microsoft.";
    return "The connection could not finish. Your response has not been confirmed saved. Check your saved entries before trying again.";
  }
  // Load timings: turned on from Profile (or ?timing=on), they list how long each token and request took.
  const timingKey = "rci-marriage:timing";
  try { const t = new URLSearchParams(location.search).get("timing"); if (t === "on") localStorage.setItem(timingKey, "1"); if (t === "off") localStorage.removeItem(timingKey); } catch { /* No location or storage. */ }
  const timingOn = () => { try { return localStorage.getItem(timingKey) === "1"; } catch { return false; } };
  const timings = [];
  function timed(what, started, tokenMs, status) {
    if (!timingOn()) return;
    timings.unshift({ what, tokenMs: Math.round(tokenMs), ms: Math.round(performance.now() - started), status, at: new Date().toLocaleTimeString() });
    timings.length = Math.min(timings.length, 40);
  }
  // A short, readable name for a request: the list name instead of its ID.
  const describe = url => { let text = decodeURIComponent(url.pathname).replace(/^\/v1\.0\/sites\/[^/]+/, "").replace(/^.*\/_api\//, "SharePoint: ");
    const names = new Map(Object.entries(state.lists).filter(([, id]) => id).map(([key, id]) => [id, C.lists[key]]));
    return text.split("/").map(part => names.get(part) || part).join("/").replace(/^\/lists\//, "").slice(0, 80); };
  // Microsoft asks web apps to sign in again about once a day. Like the team apps, go through Microsoft and
  // come straight back (no password while the Microsoft session lasts) instead of stopping on a sign-in screen.
  let reauthing = null;
  function clearStuck() { for (const name of ["sessionStorage", "localStorage"]) { try { globalThis[name]?.removeItem("msal.interaction.status"); } catch { /* Storage unavailable. */ } } }
  async function silentToken(extra = scopes) {
    try { return await auth.acquireTokenSilent({ scopes: extra, account: state.account }); }
    catch (error) {
      if (!reauthing) reauthing = (async () => {
        const go = () => auth.acquireTokenRedirect({ scopes, account: state.account, loginHint: state.account?.username });
        try { await go(); } catch (e) { if (e?.errorCode === "interaction_in_progress") { clearStuck(); await go(); } else { reauthing = null; throw error; } }
      })();
      await reauthing; return new Promise(() => {}); // the page is leaving for Microsoft
    }
  }
  async function graph(path, options = {}) {
    const url = new URL(path, "https://graph.microsoft.com/v1.0/");
    if (url.origin !== "https://graph.microsoft.com" || !(url.pathname.startsWith("/v1.0/sites/") || url.pathname === "/v1.0/me/photo/$value")) throw new Error("Unexpected data destination");
    const started = performance.now();
    const token = await silentToken();
    const tokenMs = performance.now() - started;
    const response = await fetch(url, { ...options, cache: "no-store", signal: controller.signal,
      headers: { Authorization: `Bearer ${token.accessToken}`, "Content-Type": "application/json", ...options.headers } });
    timed(describe(url), started, tokenMs, response.status);
    if (!response.ok) { const error = new Error("Microsoft request failed"); error.status = response.status; throw error; }
    if (options.raw) return response;
    return response.status === 204 ? null : response.json();
  }
  async function uploadGatheringFlyer(file) {
    if (!file || file.size > 4 * 1024 * 1024 || !(/^(image\/|application\/pdf$)/i.test(file.type))) throw new Error("Choose an image or PDF flyer under 4 MB.");
    const safeName = file.name.replace(/[^a-zA-Z0-9._-]/g, "_").slice(-100) || "flyer";
    const fileName = `gathering_${crypto.randomUUID()}_${safeName}`;
    const result = await graph(`sites/${state.site.id}/lists/${encodeURIComponent("Site Assets")}/drive/root:/${encodeURIComponent(fileName)}:/content`,
      { method: "PUT", headers: { "Content-Type": file.type || "application/octet-stream" }, body: file });
    if (!result?.id || !result?.webUrl) throw new Error("The flyer uploaded, but its link could not be saved. Please try again.");
    return { url: result.webUrl, itemId: result.id };
  }
  async function pages(path) {
    const rows = []; let next = path;
    while (next) { const result = await graph(next); rows.push(...result.value); next = result["@odata.nextLink"]; }
    return rows;
  }
  const base = key => `sites/${state.site.id}/lists/${state.lists[key]}`;
  async function rows(key) {
    if (!state.lists[key]) throw new Error("List is not configured");
    // 999 per page (Graph's largest), so a big list such as Monthly Content arrives in one round, not several.
    return pages(`${base(key)}/items?$expand=fields&$top=999`);
  }
  async function load(key) {
    delete state.errors[key];
    try { state.rows[key] = await rows(key); }
    catch (error) {
      state.rows[key] = []; state.errors[key] = notice(error);
      // A remembered list ID that no longer works: forget the saved IDs so the next start looks them up again.
      if (error.status === 404) try { localStorage.removeItem("rci-marriage:lists:" + oid()); } catch { /* Storage unavailable. */ }
    }
    if (key === "content") state.content = state.rows.content.map(item => ({ item, app: D.parse(item), data: D.read("content", item) }));
  }
  // Monthly Content, parsed once per load: app = raw AppData, data = named columns with AppData fallback.
  const contentRows = () => state.content || [];
  const contentApp = () => contentRows().map(row => row.app);
  const sealedConfig = () => contentApp().find(row => row.kind === "sealed-release" && row.season === SEASON);
  const eventDetails = event => contentApp().find(row => row.kind === "event" && row.event === event && row.season === SEASON);
