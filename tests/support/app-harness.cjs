// Runs the real app (src/data.js + live.js) as one signed-in person against the fake SharePoint,
// with a shared, movable clock. It drives the app the way a person would: opening screens,
// tapping buttons and submitting forms, and reads what's on screen from the rendered HTML.
const fs = require("node:fs");
const vm = require("node:vm");
const path = require("node:path");

const root = path.join(__dirname, "..", "..");
const DATA = fs.readFileSync(path.join(root, "src", "data.js"), "utf8");
const LIVE = fs.readFileSync(path.join(root, "live.js"), "utf8");

function clockedDate(clock) {
  return class ClockDate extends Date {
    constructor(...args) { if (args.length) super(...args); else super(clock.now); }
    static now() { return clock.now; }
  };
}

async function openApp(server, user, config) {
  const rootEl = { innerHTML: "", className: "" }, listeners = {}, inputs = {};
  const account = { name: user.name, username: user.upn, localAccountId: user.oid, tenantId: config.tenantId, idTokenClaims: { oid: user.oid } };
  class Msal {
    async initialize() {} async handleRedirectPromise() { return { account }; }
    getAllAccounts() { return [account]; } setActiveAccount() {}
    async acquireTokenSilent() { return { accessToken: "user:" + user.oid }; }
    async acquireTokenPopup() { throw new Error("A sign-in pop-up was opened during the rehearsal"); }
    async loginRedirect() {} async logoutRedirect() {}
  }
  const storage = new Map();
  const window = { RCI_APP: { DEMO: false }, RCI_CONFIG: config };
  const context = vm.createContext({
    window, console,
    document: {
      getElementById: id => id === "app" ? rootEl : (inputs[id] ??= { value: "" }),
      addEventListener: (name, cb) => { (listeners[name] ||= []).push(cb); }
    },
    localStorage: { getItem: k => storage.get(k) ?? null, setItem: (k, v) => storage.set(k, String(v)), removeItem: k => storage.delete(k) },
    Date: clockedDate(server.clock), Intl, URL, URLSearchParams, AbortController, AbortSignal, Response, TextEncoder, TextDecoder,
    crypto: globalThis.crypto, performance, btoa, atob, setTimeout, clearTimeout, confirm: () => true, prompt: () => "",
    msal: { PublicClientApplication: Msal },
    FormData: class { constructor(form) { return form.values; } },
    fetch: (url, options) => server.fetch(url, options, "user:" + user.oid)
  });
  vm.runInContext(DATA, context);
  window.RCIData = context.window.RCIData;
  await vm.runInContext(LIVE, context);

  const fire = async (name, event) => { for (const cb of listeners[name] || []) await cb(event); };
  const closestFrom = map => selector => map[selector] ?? null;
  const app = {
    user, inputs,
    get html() { return rootEl.innerHTML; },
    text() { return rootEl.innerHTML.replace(/<[^>]+>/g, " ").replace(/&amp;/g, "&").replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/\s+/g, " "); },
    async open(view) { await fire("click", { target: { closest: closestFrom({ "[data-view]": { dataset: { view } } }) } }); },
    async openCouple(itemId) { await fire("click", { target: { closest: closestFrom({ "[data-couple]": { dataset: { couple: String(itemId) } } }) } }); },
    async tap(live, dataset = {}) {
      const target = { dataset: { live, ...dataset }, disabled: false, style: {} };
      target.closest = closestFrom({ "[data-live]": target });
      await fire("click", { target });
      return target;
    },
    // Submits a form; returns the status text the form showed (empty when it saved and re-rendered).
    async submit(form, values, dataset = {}) {
      const status = { textContent: "" }, submitButton = { disabled: false };
      const formEl = { dataset: { form, ...dataset }, values: new Map(Object.entries(values)),
        querySelector: selector => selector === '[type="submit"]' ? submitButton : selector === ".form-status" ? status : null };
      formEl.closest = closestFrom({ "[data-form]": formEl });
      await fire("submit", { target: formEl, preventDefault() {} });
      return status.textContent;
    },
    async change(id, value) { await fire("change", { target: { id, value, dataset: {} } }); }
  };
  return app;
}

module.exports = { openApp };
