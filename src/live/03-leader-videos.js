  // Leader videos live in the ministry's Dropbox folder. Each month's video is a Dropbox share link
  // saved as a "Video" row in Monthly Content (dated the 1st of that month).
  const isVideoMonth = value => /^\d{4}-(0[1-9]|1[0-2])$/.test(value);
  const videoRevision = item => item?.eTag || item?.lastModifiedDateTime || item?.id;
  const dropboxLink = value => { try { const u = new URL(String(value).trim()); return u.protocol === "https:" && /(^|\.)dropbox\.com$/i.test(u.hostname) ? u : null; } catch { return null; } };
  const dropboxRaw = value => { const u = dropboxLink(value); if (!u) return ""; u.searchParams.delete("dl"); u.searchParams.set("raw", "1"); return u.href; };
  function loadLeaderVideos() {
    state.leaderVideos = {};
    state.videoIssue = "";
    for (const { item, data } of contentRows()) {
      const month = String(data.date || "").slice(0, 7);
      if (data.kind === "video" && isVideoMonth(month) && dropboxLink(data.url))
        state.leaderVideos[month] = { id: String(item.id), url: data.url, eTag: item.eTag, lastModifiedDateTime: item.lastModifiedDateTime };
    }
  }
  async function addLeaderVideo(month, link) {
    if (!isVideoMonth(month)) throw new Error("Pick a month first.");
    if (!dropboxLink(link)) throw new Error("Paste a Dropbox share link for the video (it starts with https://www.dropbox.com/).");
    if (state.leaderVideos?.[month]) throw new Error("This month already has a leader video.");
    const [y, m] = month.split("-").map(Number);
    await graph(`${base("content")}/items`, { method: "POST", body: JSON.stringify({ fields: {
      Title: `${FRUIT[m - 1][0]} ${y} leader video`, Kind: "Video", PromptDate: D.toDate(month + "-01"), Link: dropboxLink(link).href } }) });
    await load("content"); loadLeaderVideos();
  }
  const watchedTitle = month => `watched-video:${month}`;
  function videoWatched(month, item) {
    return own("pilotIntake").some(row => row.fields?.Title === watchedTitle(month) && D.parse(row).revision === videoRevision(item));
  }
  function watchedEnough(video) {
    const { duration, played } = video;
    if (!Number.isFinite(duration) || duration <= 0) return false;
    let watched = 0;
    for (let i = 0; i < played.length; i++) watched += played.end(i) - played.start(i);
    return watched >= duration * 0.95;
  }
  async function startLeaderVideo(button) {
    const month = button.dataset.month, item = state.leaderVideos?.[month];
    if (!item) return;
    const card = button.closest("section");
    const video = card.querySelector("video"), status = card.querySelector("[role=status]");
    button.disabled = true;
    status.textContent = "Opening video…";
    try {
      const src = D.safeLink(dropboxRaw(item.url));
      if (!src) throw new Error("Video link missing");
      video.src = src;
      video.style.display = "block";
      status.textContent = "";
      video.addEventListener("error", () => {
        status.textContent = "The video couldn’t play. Try opening it again."; button.disabled = false; button.style.display = "";
      }, { once: true });
      button.style.display = "none";
      if (!card.dataset.bound) card.dataset.bound = "true";
      else { await video.play().catch(() => { status.textContent = "Press play to watch."; }); return; }
      video.addEventListener("ended", async () => {
        if (videoWatched(month, item)) return;
        if (!watchedEnough(video)) { status.textContent = "Watch the full video to mark it done."; return; }
        if (card.dataset.saving) return;
        card.dataset.saving = "true";
        try {
          await save("pilotIntake", watchedTitle(month), { version: 1, kind: "leader-video-watched", month, revision: videoRevision(item) });
          if (!videoWatched(month, item)) throw new Error("Completion could not be confirmed");
          card.querySelector("[data-video-done]").style.display = "";
          status.textContent = "";
        } catch { status.textContent = "The video finished, but your Done status couldn’t be saved. Refresh and try again."; }
        finally { delete card.dataset.saving; }
      });
      await video.play().catch(() => { status.textContent = "Press play to watch."; });
    } catch (error) { status.textContent = error.status === 403 ? notice(error) : "Couldn’t open the video. Refresh and try again."; }
    finally { button.disabled = false; }
  }
