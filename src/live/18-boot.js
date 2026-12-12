  state.booting = !!C.clientId; render();
  if (!C.clientId) return;
  try {
    auth = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: `https://login.microsoftonline.com/${C.tenantId}`, redirectUri: C.redirectUri, navigateToLoginRequestUrl: false }, cache: { cacheLocation: "localStorage" } });
    await auth.initialize();
    if (!/[#&?](code|error)=/.test(typeof location === "undefined" ? "" : location.hash + location.search)) clearStuck();
    let result = null;
    try { result = await auth.handleRedirectPromise(); }
    catch (e) { if (e?.errorCode === "interaction_in_progress") { clearStuck(); result = await auth.handleRedirectPromise(); } else throw e; }
    state.account = result?.account || auth.getAllAccounts().find(account => account.tenantId === C.tenantId) || null;
    if (state.account) {
      auth.setActiveAccount(state.account);
      if (restoreSnapshot()) { state.booting = false; render(); }
      await checkPush(); await loadView(); celebrateOpening();
      setTimeout(() => { if (state.account) prefetchViews(); }, 1500);
    }
  } catch (error) { state.message = notice(error); }
  state.booting = false; if (!state.account) render();
