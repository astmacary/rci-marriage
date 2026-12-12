  if (window.RCI_APP.DEMO) return;
  const C = window.RCI_CONFIG, D = window.RCIData, esc = D.escape;
  const scopes = ["Sites.ReadWrite.All", "User.Read"];
  const state = { shared: [], account: null, site: null, lists: {}, rows: {}, errors: {}, loading: false, message: "", view: (() => { if (!/[#&?](code|error)=/.test(typeof location === "undefined" ? "" : location.hash + location.search)) return "today"; try { const v = JSON.parse(localStorage.getItem("rci-marriage-view") || "{}"); return typeof v.view === "string" && v.view ? v.view : "today"; } catch { return "today"; } })(), coupleId: (() => { try { return JSON.parse(localStorage.getItem("rci-marriage-view") || "{}").coupleId || null; } catch { return null; } })(), week: D.weekStart(D.ministryDay()) };
  let auth, controller = new AbortController();
  const root = document.getElementById("app");
  const pushApi = D.pushApi, SEASON = D.season;
  const pushApp = "rci-marriage";
  const push = { key: null, enabled: false, busy: false, message: "" };
  const pushSupported = () => window.isSecureContext && "Notification" in window && "PushManager" in window && "serviceWorker" in navigator;
  async function pushRegistration() {
    const scope = new URL("./", location.href).href;
    const reg = await navigator.serviceWorker.getRegistration(scope);
    return reg?.scope === scope ? reg : null;
  }
  async function pushRequest(path, data) {
    const options = { cache: "no-store", redirect: "error", signal: AbortSignal.timeout(15000) };
    if (data) {
      const { accessToken } = await auth.acquireTokenSilent({ scopes, account: state.account });
      Object.assign(options, { method: "POST", headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" }, body: JSON.stringify({ appId: pushApp, ...data }) });
    }
    const response = await fetch(pushApi + path, options);
    if (!response.ok) throw new Error("Notification service unavailable");
    return response.json();
  }
  async function checkPush() {
    if (!pushSupported()) return;
    try {
      const reg = await pushRegistration();
      const sub = await reg?.pushManager.getSubscription();
      push.enabled = Boolean(sub && Notification.permission === "granted");
      const { publicKey } = await pushRequest(`config?appId=${pushApp}`);
      const base64 = publicKey.replace(/-/g, "+").replace(/_/g, "/");
      const key = Uint8Array.from(atob(base64), char => char.charCodeAt(0));
      if (key.length !== 65 || key[0] !== 4) throw new Error("Invalid push key");
      push.key = key;
    } catch { push.message = "Couldn’t connect to notifications. Try again."; }
    render();
  }
  async function changePush(enable) {
    if (push.busy || !pushSupported()) return;
    push.busy = true; push.message = "";
    try {
      if (enable && await Notification.requestPermission() !== "granted") {
        push.message = "Notifications are off. You can allow them in your device settings.";
        return;
      }
      const reg = await pushRegistration();
      let sub = await reg?.pushManager.getSubscription();
      if (enable) {
        if (!reg?.active || !push.key) throw new Error("Notifications are not ready");
        sub ||= await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: push.key });
        try { await pushRequest("subscriptions", { action: "upsert", subscription: sub.toJSON() }); }
        catch (error) { await sub.unsubscribe(); throw error; }
      } else {
        if (sub) {
          try { await pushRequest("subscriptions", { action: "remove", endpoint: sub.endpoint }); } catch { /* Unsubscribing invalidates the device endpoint. */ }
          if (!await sub.unsubscribe() && await reg.pushManager.getSubscription()) throw new Error("Unsubscribe failed");
        }
      }
      push.enabled = enable;
    } catch {
      push.message = enable ? "Couldn’t enable notifications. Please try again." : "Couldn’t turn off notifications on this device. Please try again.";
      if (!enable) throw new Error(push.message);
    } finally { push.busy = false; render(); }
  }
  const pushDoneKey = "rci-marriage-push-on";
  const pushDone = () => { try { return localStorage.getItem(pushDoneKey) === "1"; } catch { return false; } };
  function notifications() {
    // Same rule as RCI Security: only an "Enable Notifications" prompt, and only when this device can turn them on.
    if (push.enabled || pushDone()) { if (push.enabled) { try { localStorage.setItem(pushDoneKey, "1"); } catch {} } return ""; }
    if (!pushSupported() || !push.key || Notification.permission === "denied") return "";
    return `<section class="card" style="gap:8px"><h2 class="label" style="margin:0;color:var(--fig)">Lock-Screen Notifications</h2><p class="sub">Receive reminders and ministry updates, even when the app is closed.</p>
      ${push.message ? `<p role="alert" class="sub">${esc(push.message)}</p>` : ""}<button class="btn badge-red" type="button" data-live="push-on" ${push.busy ? "disabled" : ""}>${push.busy ? "Please wait…" : "Enable Notifications"}</button></section>`;
  }

  // Profile switch for lock-screen notifications on this device.
  function notificationSettings() {
    if (!pushSupported()) return "";
    const blocked = Notification.permission === "denied";
    const body = blocked ? `<p class="sub" style="margin:0">Notifications are blocked for this app. You can allow them in your device settings.</p>`
      : `<p class="sub" style="margin:0">${push.enabled ? "On for this device." : "Off for this device."}</p>${push.message ? `<p role="alert" class="sub" style="margin:0">${esc(push.message)}</p>` : ""}
        <button class="btn ghost" type="button" data-live="${push.enabled ? "push-off" : "push-on"}" ${push.busy || (!push.enabled && !push.key) ? "disabled" : ""}>${push.busy ? "Please wait…" : push.enabled ? "Turn off notifications" : "Turn on notifications"}</button>`;
    return card("Notifications", body);
  }
