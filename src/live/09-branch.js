  function branch() {
    const couple = profile();
    const issue = state.errors.couples;
    if (issue) return panel("Your Branch", empty(issue));
    const mine = couple?.coupleKey;
    const branchNames = [...new Set(allCouples().map(c => c.branch).filter(Boolean))].sort();
    const viewing = isLeader() ? (state.branchView ?? "all") : (couple?.branch || "");
    const all = allCouples().sort((a, b) => pairNameOf(a).localeCompare(pairNameOf(b)));
    const mates = viewing ? all.filter(c => viewing === "all" || c.branch === viewing) : [];
    const circle = c => circleOf(c, mine);
    const ministry = panel(`The ministry · ${all.length} couple${all.length === 1 ? "" : "s"}`, all.length ? `<div class="avatars big">${all.map(circle).join("")}</div>` : empty("Couples will appear here as they join."));
    const picker = isLeader() ? `<label for="branch-view" class="sub">Viewing</label><select id="branch-view"><option value="all"${viewing === "all" ? " selected" : ""}>All Branches</option>${branchNames.map(b => `<option value="${esc(b)}"${viewing === b ? " selected" : ""}>${esc(b)}</option>`).join("")}</select>` : "";
    const yours = panel(isLeader() ? "Branches" : "Your Branch", `${picker}<div style="font-size:16px;font-weight:700">${esc(viewing === "all" ? "All Branches" : viewing ? viewing + " Branch" : "Branch not assigned yet")}</div>
      ${mates.length ? `<div class="avatars big">${mates.map(circle).join("")}</div>` : empty("Your Branch couples will appear here once you’re assigned.")}
      <p class="sub">Your Branch is 4–5 couples with a mentor couple.</p>`);
    return ministry + yours
      + messagesCard(viewing)
      + panel("Your mentor couple", `<div style="font-size:16px;font-weight:700">${esc((() => { const full = allCouples().find(x => x.itemId === couple?.itemId); const m = full && mentorOf(full); return m ? pairNameOf(m) : "To be announced"; })())}</div><p class="sub">Want to talk something through? Tick “We’d like our mentor couple to reach out” on your Sunday check-in. Only they get a heads-up, with no details.</p>${state.mentorSent ? `<p class="sub" style="font-weight:600;color:var(--fig)">Request sent. Your mentor couple will reach out.</p>` : `<button class="btn" type="button" data-live="mentor-request">We’d like our mentor couple to reach out</button>`}`)
      + panel("Need Pastor Marvin & Ashley?", `<p class="sub" style="margin:0">If something needs the ministry leaders, let them know and they'll reach out to you. They get a heads-up with no details; your mentor couple isn't told.</p>${state.leaderSent ? `<p class="sub" style="font-weight:600;color:var(--fig)">Sent. Pastor Marvin & Ashley will reach out.</p>` : `<button class="btn ghost" type="button" data-live="leader-request">We’d like Pastor Marvin & Ashley to reach out</button>`}`);
  }
  // Branch messages (like RCI Security): a "Branch Messages" list; the app shows only your Branch's posts.
  const REACTS = [["heart", "❤️"], ["up", "👍"], ["down", "👎"]];
  function messagesCard(branchName) {
    if (!state.lists.messages || !branchName) return "";
    if (state.errors.messages) return panel("Branch messages", empty(state.errors.messages));
    const all = (state.rows.messages || []).filter(item => branchName === "all" || String(item.fields?.Branch || "") === String(branchName));
    const tag = item => String(item.fields?.Title || "");
    const posts = all.filter(item => !/^(reply|react):/.test(tag(item))).sort((a, b) => String(b.createdDateTime || "").localeCompare(String(a.createdDateTime || ""))).slice(0, 30);
    const me = String(state.account?.username || "").toLowerCase();
    const mineItem = item => String(item.createdBy?.user?.email || "").toLowerCase() === me;
    const when = at => at ? new Intl.DateTimeFormat("en-US", { month: "short", day: "numeric", hour: "numeric", minute: "2-digit", timeZone: "America/New_York" }).format(new Date(at)) : "";
    const who = item => esc(item.fields?.AuthorName || item.createdBy?.user?.displayName || "Someone");
    const del = item => mineItem(item) ? `<button type="button" class="linkbtn" data-live="delete-message" data-id="${esc(item.id)}" style="font-size:13px;min-height:28px">Delete</button>` : "";
    const post = item => {
      const id = String(item.id);
      const replies = all.filter(x => tag(x) === "reply:" + id).sort((a, b) => String(a.createdDateTime).localeCompare(String(b.createdDateTime)));
      const reacts = REACTS.map(([k, emo]) => { const r = all.filter(x => tag(x) === `react:${id}:${k}`), mine = r.find(mineItem);
        return `<button type="button" data-live="react" data-id="${esc(id)}" data-kind="${k}" data-branch="${esc(item.fields?.Branch || "")}" ${mine ? `data-mine="${esc(mine.id)}"` : ""} aria-pressed="${mine ? "true" : "false"}" aria-label="${k === "heart" ? "Heart" : k === "up" ? "Thumbs up" : "Thumbs down"}">${emo}${r.length ? " " + r.length : ""}</button>`; }).join("");
      return `<article class="msg-row"><div class="row"><b>${who(item)}</b><span class="sub" style="font-size:12px">${branchName === "all" ? esc(item.fields?.Branch || "") + " · " : ""}${esc(when(item.createdDateTime))}</span></div>
        <p style="margin:4px 0 0;white-space:pre-wrap;overflow-wrap:anywhere">${esc(item.fields?.Message || "")}</p>
        <div class="react">${reacts}</div>
        ${replies.map(r => `<div class="msg-reply"><div class="row"><b style="font-size:14px">${who(r)}</b><span class="sub" style="font-size:12px">${esc(when(r.createdDateTime))}</span></div><p style="margin:2px 0 0;white-space:pre-wrap;overflow-wrap:anywhere;font-size:14px">${esc(r.fields?.Message || "")}</p>${del(r)}</div>`).join("")}
        <details style="margin-top:6px"><summary class="linkbtn" style="font-size:13px;cursor:pointer;min-height:28px">Reply</summary>
          <form data-form="branch-reply" style="display:flex;flex-direction:column;gap:6px;margin-top:6px"><input type="hidden" name="parent" value="${esc(id)}"><input type="hidden" name="branch" value="${esc(item.fields?.Branch || "")}"><textarea name="text" rows="2" maxlength="2000" required aria-label="Write a reply"></textarea><button class="btn small-btn" type="submit" style="align-self:flex-end">Reply</button><p class="form-status sub" role="status" style="margin:0"></p></form></details>
        ${del(item)}</article>`;
    };
    const canPost = branchName !== "all";
    return panel(branchName === "all" ? "All Branch messages" : `${esc(branchName)} messages`, `${canPost ? `<form data-form="branch-message" style="display:flex;flex-direction:column;gap:8px"><input type="hidden" name="branch" value="${esc(branchName)}"><textarea name="text" rows="2" maxlength="2000" required aria-label="Write a message to your Branch" placeholder="Write a message to your Branch…"></textarea><button class="btn" type="submit" style="align-self:flex-end">Post</button><p class="form-status sub" role="status" style="margin:0"></p></form>` : `<p class="sub" style="font-size:13px;margin:0">Choose a Branch above to post a message.</p>`}
      ${posts.map(post).join("") || empty("No messages yet. Say hello to your Branch.")}
      <p class="sub" style="font-size:12px;font-style:italic;margin:0">Only couples in this Branch see these messages in the app.</p>`);
  }
