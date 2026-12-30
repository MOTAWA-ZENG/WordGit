// WordGit for Microsoft Word (macOS) — task pane.
//
// The pane is served by the local WordGit service (same origin as /api/v1), so it talks to the
// kernel directly: the token is delivered by /word-addin/config.js. The document itself is read
// from disk by the kernel; Word only contributes its saved path (Office.context.document.url) and
// the "save first" call before committing or restoring.
(function () {
  "use strict";

  var BOOT = window.WORDGIT_BOOT || {};
  var TOKEN = BOOT.token || "";
  var ROW_H = 80, LANE = 14, LEFT = 12;
  var LANE_COLORS = ["#3370ff", "#2ea121", "#f0820f", "#c71585", "#008b8b", "#8a2be2"];

  var els = {};
  var state = { path: "", status: null, busy: false, toastTimer: 0, modalOk: null, modalCancel: null, mergeCtx: null };

  // ---- helpers ------------------------------------------------------------------------------

  function $(id) { return document.getElementById(id); }

  function esc(value) {
    return String(value == null ? "" : value).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }

  function baseName(path) {
    var parts = String(path || "").split(/[\\/]/);
    return parts[parts.length - 1] || String(path || "");
  }

  function errorText(error) {
    if (!error) return "未知错误";
    return String(error.message || error.description || error);
  }

  function delay(ms) { return new Promise(function (resolve) { setTimeout(resolve, ms); }); }

  function isReviewSource(ref) { return String(ref || "").indexOf("refs/wordgit/reviews/") === 0; }

  // 把文件读成 base64 分块拼接（避免一次 apply 参数过多）
  function bufferToBase64(buffer) {
    var bytes = new Uint8Array(buffer);
    var chunks = [];
    for (var i = 0; i < bytes.length; i += 0x8000) {
      chunks.push(String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)));
    }
    return btoa(chunks.join(""));
  }

  async function api(path, body) {
    var response;
    try {
      response = await fetch("/api/v1/" + path, {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-WordGit-Token": TOKEN },
        body: JSON.stringify(body || {})
      });
    } catch (networkError) {
      var offline = new Error("无法连接 WordGit 本地服务（" + location.host + "）。请确认 wordgit serve 正在运行后点右上角刷新。");
      offline.code = "offline";
      throw offline;
    }
    var data = null;
    try { data = await response.json(); } catch (e) { data = null; }
    if (!response.ok) {
      var failure = new Error((data && data.error) || ("服务返回 HTTP " + response.status));
      failure.code = data && data.code;
      failure.hint = data && data.hint;
      failure.status = response.status;
      throw failure;
    }
    return data || {};
  }

  function describeError(error) {
    var text = errorText(error);
    if (error && error.hint) text += "\n提示：" + error.hint;
    return text;
  }

  function isBindingConflict(error) {
    return !!error && error.code === "binding_conflict";
  }

  // Word for Mac 保存时会重写文档（换 inode，并可能补上 w:rsidRoot），内核的文件身份校验会因此把
  // 同一份稿子当成「另一份文档」而拒绝提交。这里给一个明确的恢复入口：确认仍是同一份稿件时重新沿用原历史。
  async function inheritBinding() {
    if (state.busy || !state.path) return;
    setBusy(true);
    clearBanner();
    try {
      var listed = await api("storage/bindings", { action: "list", document: state.path });
      await api("storage/bindings", { action: "inherit", document: state.path, token: listed.token || "" });
      setBusy(false);
      toast("已沿用原历史，可以继续提交了");
      await refresh();
    } catch (error) {
      setBusy(false);
      showError(error);
    }
  }

  function showError(error) {
    if (isBindingConflict(error)) {
      setBanner("warn", "Word 保存文档后文件标识变了，WordGit 先暂停使用原历史以免认错稿。如果这仍是同一份稿件，可以重新沿用它。", [
        { label: "仍是这份稿件，沿用原历史", run: inheritBinding }
      ]);
      return;
    }
    setBanner("error", describeError(error));
  }

  // ---- Word bridge --------------------------------------------------------------------------

  function normalizePath(raw) {
    var path = String(raw || "").trim();
    if (!path) return "";
    path = path.replace(/^file:\/\//i, "");
    try { path = decodeURIComponent(path); } catch (e) { /* keep raw */ }
    if (/^\/[A-Za-z]:[\\/]/.test(path)) path = path.slice(1);
    return path;
  }

  function documentPath() {
    var url = "";
    try { url = Office.context.document.url || ""; } catch (e) { url = ""; }
    return normalizePath(url);
  }

  async function saveDocument() {
    await Word.run(async function (context) {
      context.document.save(Word.SaveBehavior.save);
      await context.sync();
    });
  }

  // Word for Mac replaces the saved file asynchronously: the Office.js save call can resolve
  // before the new bytes are on disk. The kernel exposes the file's cheap on-disk stamp so the
  // pane can wait for the write to land (and settle) before committing or restoring.
  function stampKey(stamp) {
    if (!stamp || !stamp.exists) return "missing";
    return [stamp.size, stamp.modifiedNs, stamp.device, stamp.ino].join(":");
  }

  async function readStamp(path) {
    try { return await api("document/stamp", { document: path }); } catch (error) { return null; }
  }

  async function waitForSaveToLand(path, before) {
    var startKey = stampKey(before);
    var lastKey = startKey;
    var start = Date.now();
    var changedAt = 0;
    var deadline = start + 6000;
    while (Date.now() < deadline) {
      await delay(90);
      var stamp = await readStamp(path);
      if (!stamp) continue;
      var key = stampKey(stamp);
      if (key !== lastKey) {
        lastKey = key;
        changedAt = Date.now();
        continue;
      }
      if (changedAt && Date.now() - changedAt >= 300) return; // write finished and stayed stable
      if (!changedAt && Date.now() - start >= 1000) return;   // nothing was pending on disk
    }
  }

  async function saveAndWait(path) {
    var before = path ? await readStamp(path) : null;
    await saveDocument();
    if (before && before.exists) await waitForSaveToLand(path, before);
    else await delay(700);
  }

  async function saveOrExplain() {
    try {
      await saveAndWait(state.path);
    } catch (error) {
      var failure = new Error("无法自动保存文档（" + errorText(error) + "）。请先按 ⌘S 手动保存后重试。");
      failure.local = true;
      throw failure;
    }
  }

  function isWordDocumentPath(path) {
    return /\.(docx|docm|dotx|odt)$/i.test(path);
  }

  // ---- rendering ----------------------------------------------------------------------------

  function setBusy(busy) {
    state.busy = busy;
    [els.commitBtn, els.branchBtn, els.remoteLinkBtn, els.remoteEditBtn, els.remoteFetchBtn, els.remotePullBtn, els.remotePushBtn, els.importReviewBtn, els.mergeBranchBtn]
      .forEach(function (button) { if (button) button.disabled = busy; });
    if (els.refreshBtn) els.refreshBtn.classList.toggle("spin", busy);
    Array.prototype.forEach.call(document.querySelectorAll(".row-actions button"), function (button) {
      button.disabled = busy;
    });
  }

  function toast(message) {
    els.toast.textContent = message;
    els.toast.classList.remove("hidden");
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(function () { els.toast.classList.add("hidden"); }, 2800);
  }

  function clearBanner() {
    els.banner.className = "banner hidden";
    els.banner.innerHTML = "";
  }

  // actions: [{ label, run }]
  function setBanner(kind, text, actions) {
    els.banner.className = "banner banner-info " + kind;
    els.banner.innerHTML = "";
    var message = document.createElement("div");
    message.textContent = text;
    els.banner.appendChild(message);
    if (actions && actions.length) {
      var row = document.createElement("div");
      row.className = "banner-actions";
      actions.forEach(function (action) {
        var button = document.createElement("button");
        button.type = "button";
        button.textContent = action.label;
        button.addEventListener("click", function () { action.run(); });
        row.appendChild(button);
      });
      els.banner.appendChild(row);
    }
    els.banner.classList.remove("hidden");
  }

  function showEmpty(title, text) {
    els.commitCard.classList.add("hidden");
    els.remoteCard.classList.add("hidden");
    els.collabCard.classList.add("hidden");
    els.historySec.classList.add("hidden");
    els.emptyTitle.textContent = title;
    els.emptyText.textContent = text || "";
    els.empty.classList.remove("hidden");
  }

  function showContent() {
    els.empty.classList.add("hidden");
    els.commitCard.classList.remove("hidden");
    els.collabCard.classList.remove("hidden");
    els.historySec.classList.remove("hidden");
  }

  function laneColor(index) {
    var n = LANE_COLORS.length;
    return LANE_COLORS[((index % n) + n) % n];
  }

  function lanesSvg(row, columns) {
    var width = LEFT * 2 + Math.max(1, columns || row.columns || 1) * LANE;
    var height = ROW_H;
    var parts = ['<svg width="' + width + '" height="' + height + '" viewBox="0 0 ' + width + " " + height + '" aria-hidden="true">'];
    (row.edges || []).forEach(function (edge) {
      var x1 = LEFT + edge.from * LANE, x2 = LEFT + edge.to * LANE;
      var y1 = edge.start * height / 2, y2 = edge.end * height / 2, bend = (y2 - y1) / 2;
      parts.push('<path d="M' + x1 + " " + y1 + " C" + x1 + " " + (y1 + bend) + " " + x2 + " " + (y2 - bend) + " " + x2 + " " + y2 +
        '" stroke="' + laneColor(edge.color) + '" stroke-width="2" fill="none"/>');
    });
    var cx = LEFT + row.node * LANE, color = laneColor(row.node_color);
    if (row.is_head) parts.push('<circle cx="' + cx + '" cy="' + height / 2 + '" r="7.5" stroke="' + color + '" stroke-width="1.6" fill="#ffffff"/>');
    parts.push('<circle cx="' + cx + '" cy="' + height / 2 + '" r="4.2" fill="' + color + '"/>');
    parts.push("</svg>");
    return parts.join("");
  }

  function refsHtml(revision) {
    return (revision.references || []).map(function (ref) {
      var label = String(ref).replace(/^HEAD -> /, "");
      if (label === "HEAD" || !label) return "";
      var isTag = label.indexOf("tag: ") === 0;
      var text = isTag ? label.slice(5) : label;
      var kind = isTag ? "tag" : (label.indexOf("origin/") === 0 ? "remote" : "");
      return '<span class="ref ' + kind + '">' + esc(text) + "</span>";
    }).join("");
  }

  function renderGraph(status) {
    var history = status.history || [];
    var graph = status.graph || [];
    var head = status.head || null;
    els.countLabel.textContent = history.length ? history.length + " 个版本" : "";
    if (!history.length) {
      els.graph.innerHTML = '<div class="graph-empty">还没有提交记录。写一句说明，点「提交版本」创建第一个版本。<br>每次提交都会保存此刻的文档全文，可随时预览、导出或恢复。</div>';
      return;
    }
    var columns = 1;
    graph.forEach(function (row) { if (row.columns > columns) columns = row.columns; });
    els.graph.innerHTML = history.map(function (revision, index) {
      var row = graph[index] || { columns: 1, node: 0, node_color: 0, is_head: revision.id === head, edges: [] };
      var current = revision.id === head;
      var meta = [
        refsHtml(revision),
        '<span class="short">' + esc(revision.shortId || String(revision.id || "").slice(0, 8)) + "</span>",
        "<span>" + esc(revision.author || "") + "</span>",
        "<span>" + esc(revision.dateText || "") + "</span>"
      ].join(" ");
      return '<div class="commit-row' + (current ? " current" : "") + '" data-index="' + index + '" role="listitem" title="' + esc(revision.message || revision.subject || "") + '">' +
        '<div class="lanes">' + lanesSvg(row, columns) + "</div>" +
        '<div class="commit-main">' +
          '<div class="subject">' + esc(revision.subject || "(无说明)") + "</div>" +
          '<div class="meta">' + meta + "</div>" +
          '<div class="row-actions">' +
            '<button type="button" data-act="preview" data-index="' + index + '">预览</button>' +
            '<button type="button" data-act="export" data-index="' + index + '">导出</button>' +
            '<button type="button" data-act="restore" data-index="' + index + '">恢复</button>' +
          "</div>" +
        "</div>" +
      "</div>";
    }).join("");
  }

  function renderStatus(status) {
    state.status = status;
    var docName = baseName(status.document || state.path);
    els.docName.textContent = docName;
    els.docName.title = status.document || state.path;

    var saved = (status.workingView && status.workingView.saved) || { label: "…", tone: "muted" };
    els.stateChip.textContent = saved.label || "";
    els.stateChip.className = "chip " + (saved.tone || "muted");
    els.stateChip.title = saved.tooltip || "";

    var branch = (status.view && status.view.branch) || { label: "当前分支 " + (status.branch || ""), tone: "normal" };
    els.branchLabel.textContent = branch.label || "";
    els.branchLabel.title = branch.tooltip || (status.branch || "");

    var reminder = status.reminder;
    if (reminder && reminder.label) {
      els.reminder.textContent = reminder.label;
      els.reminder.title = reminder.tooltip || "";
      els.reminder.classList.remove("hidden");
    } else {
      els.reminder.classList.add("hidden");
    }

    renderGraph(status);
    renderRemote(status);
    showContent();
  }

  // Remote origin line + buttons: unlinked shows「关联仓库…」, linked shows 获取 / 拉取 / 推送.
  function renderRemote(status) {
    var remote = status.remote || {};
    var view = (status.view && status.view.remote) || {};
    var linked = !!remote.linked;
    els.remoteCard.classList.remove("hidden");
    els.remoteCaption.textContent = view.label || remote.caption || "尚未关联远程仓库";
    els.remoteCaption.className = "remote-caption" + (linked ? "" : " muted");
    els.remoteCaption.title = view.tooltip || remote.url || "";
    els.remoteEditBtn.classList.toggle("hidden", !linked);
    els.remoteLinkBtn.classList.toggle("hidden", linked);
    [els.remoteFetchBtn, els.remotePullBtn, els.remotePushBtn].forEach(function (button) {
      button.classList.toggle("hidden", !linked);
    });
  }

  function setRemoteBusyLabel(label) {
    els.remoteCaption.textContent = label;
    els.remoteCaption.className = "remote-caption busy";
  }

  // ---- actions ------------------------------------------------------------------------------

  async function refresh(options) {
    options = options || {};
    var path = documentPath();
    state.path = path;
    if (!options.quiet) clearBanner();

    if (!path) {
      els.docName.textContent = "未保存的文档";
      els.docName.title = "";
      showEmpty("这份文档还没有保存到磁盘", "请先按 ⌘S 保存为 .docx 文件（例如「论文-第一章.docx」），再点右上角刷新。\n未保存的新文档没有磁盘路径，无法记录版本。");
      return;
    }
    els.docName.textContent = baseName(path);
    els.docName.title = path;
    if (!isWordDocumentPath(path)) {
      showEmpty("暂不支持这种文件格式", "当前文档是 " + path + "\nWordGit 需要 .docx 格式：请在 Word 里「文件 → 另存为」一份 .docx 后再打开本面板。");
      return;
    }

    if (!options.quiet) setBusy(true);
    try {
      var status = await api("status", { document: path });
      if (state.path !== path) return; // 文档在请求期间被切换
      if (status.session) {
        showEmpty("这是 WordGit 的预览／比较稿", "临时会话稿没有独立的历史。请回到原文档继续操作。");
        return;
      }
      renderStatus(status);
    } catch (error) {
      if (state.path !== path) return;
      var hadStatus = !!state.status;
      state.status = null;
      if (error.code === "offline" && !hadStatus) {
        showEmpty("连接不上 WordGit 本地服务", errorText(error));
      } else if (isBindingConflict(error)) {
        state.status = null;
        showError(error);
        if (!hadStatus) showEmpty("需要确认历史关联", "Word for Mac 保存文档时会重写文件，WordGit 先暂停使用原历史，避免认错稿件。确认还是同一份稿件后，点上方「仍是这份稿件，沿用原历史」即可继续。");
      } else if (hadStatus) {
        showError(error);
      } else {
        showEmpty("读取版本信息失败", describeError(error));
      }
    } finally {
      if (!options.quiet && state.path === path) setBusy(false);
    }
  }

  async function commit() {
    if (state.busy || !state.path) return;
    var message = els.message.value.trim();
    if (!message) {
      els.message.focus();
      els.message.placeholder = "请先写一句提交说明再提交";
      els.message.classList.remove("shake");
      void els.message.offsetWidth;
      els.message.classList.add("shake");
      return;
    }
    setBusy(true);
    clearBanner();
    try {
      await saveOrExplain();
      var body = { document: state.path, message: message };
      var current = state.status;
      if (current && current.head) body.expectedHead = current.head;
      if (current && current.branch) body.expectedBranch = current.branch;
      var result = await api("commit", body);
      els.message.value = "";
      toast(result.message || ("已提交 " + String(result.commit || "").slice(0, 8)));
      setBusy(false);
      await refresh({ quiet: true });
    } catch (error) {
      setBusy(false);
      if (error && error.local) setBanner("error", errorText(error));
      else showError(error);
    }
  }

  async function reveal(path) {
    try { await api("workspace/reveal", { path: path }); } catch (e) { /* 仅提示，不影响主流程 */ }
  }

  function revisionAt(index) {
    var history = (state.status && state.status.history) || [];
    return history[index] || null;
  }

  async function previewRevision(revision) {
    if (state.busy) return;
    setBusy(true);
    clearBanner();
    try {
      var result = await api("version/preview", { document: state.path, revision: revision.id });
      await reveal(result.file);
      toast("已生成预览副本，并在 Finder 中显示");
    } catch (error) {
      showError(error);
    } finally {
      setBusy(false);
    }
  }

  async function exportRevision(revision) {
    if (state.busy) return;
    setBusy(true);
    clearBanner();
    try {
      var result = await api("version/export", { document: state.path, revision: revision.id });
      await reveal(result.file);
      toast(result.message || "已导出到文档所在文件夹");
    } catch (error) {
      showError(error);
    } finally {
      setBusy(false);
    }
  }

  function openModal(options) {
    $("modalTitle").textContent = options.title;
    $("modalBody").innerHTML = options.bodyHtml;
    var error = $("modalError");
    error.textContent = "";
    error.classList.add("hidden");
    var ok = $("modalOk");
    ok.textContent = options.okLabel || "确定";
    ok.className = options.okClass || "primary";
    ok.classList.toggle("hidden", !!options.hideOk);
    $("modalCancel").textContent = options.cancelLabel || "取消";
    state.modalOk = options.onOk || null;
    state.modalCancel = options.onCancel || null;
    $("modal").classList.remove("hidden");
    if (options.onOpen) options.onOpen();
    if (!options.hideOk) ok.focus();
  }

  function closeModal() {
    $("modal").classList.add("hidden");
    state.modalOk = null;
    state.modalCancel = null;
    state.mergeCtx = null;
  }

  function showModalError(message) {
    var error = $("modalError");
    error.textContent = message;
    error.classList.remove("hidden");
  }

  function shakeField(field) {
    if (!field) return;
    field.classList.remove("shake");
    void field.offsetWidth;
    field.classList.add("shake");
    field.focus();
  }

  function askRestore(revision) {
    var bodyHtml =
      "<div>将把文档替换为下面这个历史版本，并记成一次新提交：</div>" +
      '<div class="quote">' + esc(revision.subject || "(无说明)") +
        '<div class="quote-meta">' + esc(revision.shortId || "") + " · " + esc(revision.dateText || "") + " · " + esc(revision.author || "") + "</div></div>" +
      "<div>当前内容会先自动保存为一个「恢复前自动保存」提交，不会丢失。</div>" +
      '<div class="modal-note">恢复写回磁盘后，Word 里显示的仍是恢复前的内容：请立即关闭本文档（不要保存）再重新打开。</div>';
    openModal({
      title: "恢复旧版",
      bodyHtml: bodyHtml,
      okLabel: "恢复",
      okClass: "danger",
      onOk: function () { restoreRevision(revision); }
    });
  }

  function closeDocument() {
    var doc = Office.context && Office.context.document;
    if (doc && typeof doc.close === "function") {
      try { doc.close(); return; } catch (e) { /* fall through */ }
    }
    toast("请按 ⌘W 关闭文档（弹窗询问时选择「不保存」）");
  }

  async function restoreRevision(revision) {
    closeModal();
    setBusy(true);
    clearBanner();
    try {
      await saveOrExplain();
      var prepared = await api("version/restore", { document: state.path, revision: revision.id, author: "" });
      if (prepared.unchanged) {
        toast(prepared.message || "当前内容与该版本完全相同");
        return;
      }
      var done = await api("plan/apply", { plan: prepared.plan });
      setBusy(false);
      await refresh({ quiet: true });
      var lead = (done && done.message) ? done.message + "\n\n" : "";
      setBanner("warn",
        lead + "Word 中显示的仍是恢复前的内容：请立即关闭此文档（不要保存），再重新打开该文件，才能看到恢复后的版本。",
        [{ label: "关闭文档", run: closeDocument }]);
    } catch (error) {
      setBusy(false);
      if (error && error.local) setBanner("error", errorText(error));
      else showError(error);
    } finally {
      if (state.busy) setBusy(false);
    }
  }

  // ---- branches -----------------------------------------------------------------------------

  function localBranches() {
    var all = (state.status && state.status.branches) || [];
    return all.filter(function (name) { return String(name).indexOf("refs/remotes/") !== 0; });
  }

  function branchDialogHtml() {
    var current = (state.status && state.status.branch) || "";
    var rows = localBranches().map(function (name) {
      var isCurrent = name === current;
      return '<div class="br-row' + (isCurrent ? " current" : "") + '">' +
        '<button type="button" class="br-pick" data-branch-pick="' + esc(name) + '"' + (isCurrent ? " disabled" : "") + ">" +
          '<span class="br-name">' + esc(name) + "</span>" +
          (isCurrent ? '<span class="br-badge">当前</span>' : "") +
        "</button>" +
        (isCurrent ? "" : '<button type="button" class="br-merge" data-branch-merge="' + esc(name) + '">合并</button>' +
          '<button type="button" class="br-del" data-branch-del="' + esc(name) + '">删除</button>') +
      "</div>";
    }).join("");
    return '<div class="br-list">' + (rows || '<div class="br-empty">还没有分支</div>') + "</div>" +
      '<div class="br-new">' +
        '<input id="newBranchName" type="text" placeholder="新分支名称，例如 第二章改写" autocomplete="off" spellcheck="false" aria-label="新分支名称">' +
        '<button type="button" class="mini accent" id="newBranchBtn">新建分支</button>' +
      "</div>" +
      '<div class="br-note">点其他分支可切换，点「合并」把该分支合入当前分支；新分支从当前最新版本创建，创建后仍停留在「' + esc(current) + "」。</div>";
  }

  function openBranchDialog() {
    if (!state.status || state.status.session) return;
    openModal({
      title: "分支",
      bodyHtml: branchDialogHtml(),
      hideOk: true,
      cancelLabel: "关闭",
      onOpen: function () {
        var input = $("newBranchName");
        if (input) input.focus();
      }
    });
  }

  function askSwitchBranch(name) {
    var current = (state.status && state.status.branch) || "";
    var body =
      "<div>把文档切换为「<b>" + esc(name) + "</b>」的最新内容，并停在「" + esc(name) + "」分支上。</div>" +
      '<div class="modal-note">当前稿会先自动保存并提交到「' + esc(current) + "」，不会丢失。</div>" +
      '<div class="modal-note">切换写回磁盘后，Word 里显示的仍是切换前的内容：请立即关闭本文档（不要保存）再重新打开。</div>';
    openModal({
      title: "切换分支",
      bodyHtml: body,
      okLabel: "切换",
      okClass: "primary",
      onOk: function () { switchBranch(name); }
    });
  }

  async function switchBranch(name) {
    closeModal();
    setBusy(true);
    clearBanner();
    try {
      await saveOrExplain();
      var dialog = (state.status && state.status.view && state.status.view.switchDialog) || {};
      var prepared = await api("branch/switch", {
        document: state.path, name: name, message: dialog.defaultMessage || "切换前保存当前稿", author: ""
      });
      var done = await api("plan/apply", { plan: prepared.plan });
      setBusy(false);
      await refresh({ quiet: true });
      var lead = (done && done.message) ? done.message + "\n\n" : "";
      setBanner("warn",
        lead + "Word 中显示的仍是切换前的内容：请立即关闭此文档（不要保存），再重新打开该文件，才能看到「" + name + "」的内容。",
        [{ label: "关闭文档", run: closeDocument }]);
    } catch (error) {
      setBusy(false);
      if (error && error.local) setBanner("error", errorText(error));
      else showError(error);
    }
  }

  async function createBranch() {
    if (state.busy) return;
    var input = $("newBranchName");
    var name = input ? String(input.value || "").trim() : "";
    if (!name) { shakeField(input); return; }
    setBusy(true);
    try {
      var result = await api("branch/create", { document: state.path, name: name });
      closeModal();
      toast(result.message || ("已创建分支「" + name + "」"));
      setBusy(false);
      await refresh({ quiet: true });
    } catch (error) {
      setBusy(false);
      showModalError(describeError(error));
    }
  }

  async function deleteBranch(name) {
    if (state.busy) return;
    setBusy(true);
    try {
      var deletable = await api("branch/deletable", { document: state.path });
      var item = (deletable.items || []).find(function (entry) { return entry.name === name; });
      setBusy(false);
      if (!item) {
        toast("分支「" + name + "」还有未合并的提交，不能删除");
        return;
      }
      openModal({
        title: "删除分支",
        bodyHtml: '<div class="confirm-text">' + esc(item.confirm) + "</div>",
        okLabel: "删除",
        okClass: "danger",
        onCancel: function () { openBranchDialog(); },
        onOk: function () { doDeleteBranch(name); }
      });
    } catch (error) {
      setBusy(false);
      showError(error);
    }
  }

  async function doDeleteBranch(name) {
    closeModal();
    setBusy(true);
    clearBanner();
    try {
      var result = await api("branch/delete", { document: state.path, name: name });
      toast(result.message || ("已删除分支「" + name + "」"));
      setBusy(false);
      await refresh({ quiet: true });
      openBranchDialog();
    } catch (error) {
      setBusy(false);
      showError(error);
    }
  }

  // ---- remote -------------------------------------------------------------------------------

  function canManageRemote() {
    return !!(state.status && !state.status.session && state.path);
  }

  function openLinkRemoteDialog() {
    if (!canManageRemote()) return;
    var remote = state.status.remote || {};
    var url = remote.url || "";
    var branch = remote.remote_branch || "main";
    var body =
      '<div class="field"><label for="remoteUrl">仓库地址</label>' +
        '<input id="remoteUrl" type="text" placeholder="https://github.com/你/仓库.git" value="' + esc(url) + '" spellcheck="false" autocomplete="off"></div>' +
      '<div class="field"><label for="remoteBranch">远程分支</label>' +
        '<input id="remoteBranch" type="text" placeholder="main" value="' + esc(branch) + '" spellcheck="false" autocomplete="off"></div>' +
      '<div class="br-note">支持 GitHub、Gitee 或自建 Git 服务的 HTTPS / SSH 地址，例如 git@github.com:你/仓库.git。' +
      "私有仓库需本机 Git 已配置好凭据（SSH Key 或钥匙串里的账号令牌）；首次关联会顺便获取远程并提示落后几个版本。</div>";
    openModal({
      title: url ? "更换关联仓库" : "关联远程仓库",
      bodyHtml: body,
      okLabel: "关联并获取",
      okClass: "primary",
      onOpen: function () {
        var input = $("remoteUrl");
        if (input) input.focus();
      },
      onOk: function () { linkRemote(); }
    });
  }

  async function linkRemote() {
    var urlInput = $("remoteUrl");
    var url = urlInput ? String(urlInput.value || "").trim() : "";
    var branchInput = $("remoteBranch");
    var branch = branchInput ? String(branchInput.value || "").trim() : "";
    if (!url) { shakeField(urlInput); return; }
    if (state.busy) return;
    closeModal();
    await runRemote("正在关联仓库并获取…", async function () {
      var result = await api("remote/link", { document: state.path, url: url, branch: branch || "main" });
      toast(result.message || "已关联远程仓库");
    });
  }

  async function runRemote(label, action) {
    setBusy(true);
    clearBanner();
    setRemoteBusyLabel(label);
    try {
      await action();
      setBusy(false);
      await refresh({ quiet: true });
    } catch (error) {
      setBusy(false);
      if (state.status) renderRemote(state.status);
      showError(error);
    }
  }

  function fetchRemote() {
    if (state.busy || !canManageRemote()) return;
    runRemote("正在获取远程信息…", async function () {
      var result = await api("remote/fetch", { document: state.path });
      toast(result.message || "已获取远程信息");
    });
  }

  function pushRemote() {
    if (state.busy || !canManageRemote()) return;
    runRemote("正在推送到远程…", async function () {
      var result = await api("remote/push", { document: state.path });
      toast(result.message || "已推送到远程");
    });
  }

  async function pullRemote() {
    if (state.busy || !canManageRemote()) return;
    setBusy(true);
    clearBanner();
    setRemoteBusyLabel("正在拉取远程更新…");
    try {
      await saveOrExplain();
      var result = await api("remote/pull", { document: state.path });
      if (result.action === "replace") {
        var done = await api("plan/apply", { plan: result.plan });
        setBusy(false);
        await refresh({ quiet: true });
        var lead = (done && done.message) ? done.message + "\n\n" : "";
        setBanner("warn",
          lead + "远程的新版本已写入磁盘。Word 中显示的仍是拉取前的内容：请立即关闭此文档（不要保存），再重新打开该文件，才能看到最新版本。",
          [{ label: "关闭文档", run: closeDocument }]);
        return;
      }
      setBusy(false);
      await refresh({ quiet: true });
      if (result.action === "merge") {
        await startMergeFlow(result.source);
        return;
      }
      if (result.action === "commitFirst") {
        setBanner("warn", result.message || "当前稿还有未提交的修改，请先提交后再拉取。");
      } else {
        toast(result.message || "已是最新，没有需要拉取的内容");
      }
    } catch (error) {
      setBusy(false);
      if (state.status) renderRemote(state.status);
      if (error && error.local) setBanner("error", errorText(error));
      else showError(error);
    }
  }

  // ---- review import & merge ----------------------------------------------------------------

  function localHistory() {
    return (state.status && state.status.history) || [];
  }

  function importDialogHtml() {
    var status = state.status || {};
    var head = status.head || "";
    var options = localHistory().map(function (revision) {
      var selected = revision.id === head ? " selected" : "";
      var label = (revision.shortId || String(revision.id || "").slice(0, 8)) + " · " + (revision.subject || "(无说明)") + " · " + (revision.dateText || "");
      return '<option value="' + esc(revision.id) + '"' + selected + ">" + esc(label) + "</option>";
    }).join("");
    var current = status.branch || "";
    return '<div class="field"><label for="reviewFile">返稿文件（.docx）</label>' +
        '<div class="file-row">' +
          '<input id="reviewFile" type="text" placeholder="/Users/你/Downloads/导师返稿.docx" spellcheck="false" autocomplete="off">' +
          '<button type="button" class="mini" id="pickReviewFileBtn">选择文件…</button>' +
        "</div></div>" +
      '<div class="field"><label for="reviewBasis">发给审阅人的版本（返稿基于哪一版改的）</label>' +
        '<select id="reviewBasis">' + options + "</select></div>" +
      '<div class="field"><label for="reviewer">审阅人</label>' +
        '<input id="reviewer" type="text" placeholder="例如：王老师（留空记为「审阅人」）" autocomplete="off"></div>' +
      '<div class="br-note">导入会先把返稿存为一个审阅归档（提交历史里可见），再合并到当前分支「' + esc(current) + "」。若当前稿有未提交的修改，会先自动提交一份「导入返稿前保存当前稿」。</div>";
  }

  function openImportDialog() {
    if (state.busy || !canManageRemote()) return;
    var status = state.status || {};
    if (!status.head) {
      toast("请先提交一个版本（把发给审阅人的那一版记下来），再导入返稿");
      return;
    }
    openModal({
      title: "导入返稿",
      bodyHtml: importDialogHtml(),
      okLabel: "导入并合并",
      okClass: "primary",
      onOpen: function () { var input = $("reviewFile"); if (input) input.focus(); },
      onOk: function () { doImportReview(); }
    });
  }

  function openMergeBranchDialog() {
    if (state.busy || !canManageRemote()) return;
    var current = (state.status && state.status.branch) || "";
    var others = localBranches().filter(function (name) { return name !== current; });
    var rows = others.map(function (name) {
      return '<div class="br-row">' +
        '<span class="br-pick"><span class="br-name">' + esc(name) + "</span></span>" +
        '<button type="button" class="mini accent" data-branch-merge="' + esc(name) + '">合并到当前</button>' +
      "</div>";
    }).join("");
    var body = '<div class="br-list">' + (rows || '<div class="br-empty">没有其他分支可以合并。先在「分支」里新建一个分支并在上面提交修改，再回来合并。</div>') + "</div>" +
      '<div class="br-note">把所选分支的最新内容合入当前分支「' + esc(current) + '」。合并前请先提交当前稿的改动；若两边分叉后都有修改，会让你选择以哪边为准。</div>';
    openModal({ title: "合并分支", bodyHtml: body, hideOk: true, cancelLabel: "关闭" });
  }

  async function pickReviewFile() {
    var picker = els.reviewFilePicker;
    var file = picker && picker.files && picker.files[0];
    if (picker) picker.value = "";
    if (!file) return;
    var error = $("modalError");
    if (error) error.classList.add("hidden");
    if (!/\.docx$/i.test(file.name)) {
      showModalError("只支持 .docx 格式的返稿文件。");
      return;
    }
    if (file.size > 96 * 1024 * 1024) {
      showModalError("返稿文件太大（超过 96 MB）。");
      return;
    }
    try {
      var buffer = await file.arrayBuffer();
      var result = await api("review/upload", { name: file.name, data: bufferToBase64(buffer) });
      var field = $("reviewFile");
      if (field) { field.value = result.file; field.classList.remove("shake"); }
      toast("已选择返稿：" + file.name);
    } catch (failure) {
      showModalError(describeError(failure));
    }
  }

  async function doImportReview() {
    if (state.busy) return;
    var fileInput = $("reviewFile");
    var file = fileInput ? String(fileInput.value || "").trim() : "";
    if (!file) { shakeField(fileInput); return; }
    var basisInput = $("reviewBasis");
    var basis = basisInput ? String(basisInput.value || "") : ((state.status && state.status.head) || "");
    if (!basis) { showModalError("缺少基准版本：请刷新后重新打开本窗口。"); return; }
    var reviewerInput = $("reviewer");
    var reviewer = reviewerInput ? String(reviewerInput.value || "").trim() : "";
    var before = { branch: (state.status && state.status.branch) || "", head: (state.status && state.status.head) || "" };
    closeModal();
    setBusy(true);
    clearBanner();
    setRemoteBusyLabel("正在归档并合并返稿…");
    try {
      await saveOrExplain();
      var current = await api("status", { document: state.path });
      if (!current.head || current.branch !== before.branch || current.head !== before.head) {
        throw new Error("分支或版本在操作期间发生了变化，请点右上角刷新后重新导入。");
      }
      var head = current.head;
      if (current.workingState !== "clean") {
        var committed = await api("commit", {
          document: state.path, message: "导入返稿前保存当前稿", author: "",
          expectedHead: head, expectedBranch: current.branch
        });
        head = committed.commit || head;
      }
      var body = { document: state.path, file: file, basis: basis, archiveOnly: true, expectedHead: head, expectedBranch: current.branch };
      if (reviewer) body.reviewer = reviewer;
      var imported = await api("review/import", body);
      setBusy(false);
      toast(imported.message || "返稿已归档");
      await refresh({ quiet: true });
      await startMergeFlow(imported.source, { summary: imported.message || "" });
    } catch (failure) {
      setBusy(false);
      if (state.status) renderRemote(state.status);
      if (failure && failure.local) setBanner("error", errorText(failure));
      else showError(failure);
    }
  }

  // 拉取分叉、分支合并、返稿合并共用：向内核要三份文件，再让用户确认合并结果。
  async function startMergeFlow(source, options) {
    if (!source || state.busy || !state.path) return;
    setBusy(true);
    clearBanner();
    setRemoteBusyLabel("正在准备合并…");
    try {
      var ctx = await api("merge/context", { document: state.path, source: source });
      setBusy(false);
      if (ctx.upToDate) {
        toast(ctx.message || "该分支已经合入当前分支，无需再合并");
        await refresh({ quiet: true });
        return;
      }
      if (state.status) renderRemote(state.status);
      openMergeDialog(ctx, options || {});
    } catch (failure) {
      setBusy(false);
      if (state.status) renderRemote(state.status);
      showError(failure);
    }
  }

  function mergeSourceLabel(ctx) {
    var source = String((ctx && ctx.sourceBranch) || "");
    if (isReviewSource(source)) return "返稿";
    if (source.indexOf("refs/remotes/") === 0) return "远程更新";
    return "分支「" + source + "」";
  }

  function readMergeMessage() {
    var input = $("mergeMessage");
    var value = input ? String(input.value || "").trim() : "";
    if (!value) { shakeField(input); return ""; }
    return value;
  }

  function focusMergeMessage() {
    var input = $("mergeMessage");
    if (input) { input.focus(); input.select && input.select(); }
  }

  function openMergeDialog(ctx, options) {
    var target = ctx.targetBranch || ((state.status && state.status.branch) || "");
    var source = String(ctx.sourceBranch || "");
    var review = isReviewSource(source);
    var label = mergeSourceLabel(ctx);
    var defaultMessage = review ? "合并返稿" : ("合并 " + label + " 到 " + target);
    var summary = options && options.summary ? '<div class="merge-summary">' + esc(options.summary) + "</div>" : "";
    var messageField = '<div class="field merge-message"><label for="mergeMessage">合并说明</label>' +
      '<input id="mergeMessage" type="text" value="' + esc(defaultMessage) + '" spellcheck="false" autocomplete="off"></div>';
    var closeNote = '<div class="modal-note">合并结果会写回磁盘并记成一次新提交。写回后 Word 里显示的仍是合并前的内容：请立即关闭本文档（不要保存）再重新打开。</div>';
    var title = "合并到「" + target + "」";
    if (ctx.basisIsTarget) {
      var lead = review
        ? "返稿要合入当前分支 <b>" + esc(target) + "</b>。"
        : "「" + esc(label) + "」有新的内容要合入当前分支 <b>" + esc(target) + "</b>。";
      var body = summary + "<div>" + lead + "</div>" +
        '<div class="modal-note">分叉之后「' + esc(target) + '」没有新提交，合并结果就是' + esc(label) + "的最新内容，可以直接采用。</div>" +
        (review ? '<div class="modal-note">返稿里的修订标记和批注会原样保留：重新打开文档后可在 Word「审阅」里逐条接受或拒绝，再保存并提交。</div>' : "") +
        messageField + closeNote;
      openModal({
        title: title,
        bodyHtml: body,
        okLabel: "合并并写回",
        okClass: "primary",
        onOpen: focusMergeMessage,
        onOk: function () {
          var message = readMergeMessage();
          if (!message) return;
          applyMerge(ctx, "incoming", message);
        }
      });
      return;
    }
    var both = summary +
      "<div>分叉之后，「<b>" + esc(target) + "</b>」和" + esc(label) + "都有修改。</div>" +
      '<div class="merge-warn">Word for Mac 没有「比较文档」接口，无法像 WPS / Windows 版那样自动生成带修订的逐段合并稿。请选择这份合并结果以哪边为准：</div>' +
      messageField +
      '<div class="merge-choices">' +
        '<button type="button" class="merge-choice" data-merge-side="incoming">' +
          '<span class="merge-choice-title">采用' + esc(label) + "的内容</span>" +
          '<span class="merge-choice-text">整份使用' + esc(label) + "；「" + esc(target) + "」分叉后的改动不进入新版本（仍可在提交历史里找回）。</span>" +
        "</button>" +
        '<button type="button" class="merge-choice" data-merge-side="target">' +
          '<span class="merge-choice-title">保留「' + esc(target) + "」当前内容</span>" +
          '<span class="merge-choice-text">不改文档，只把这次合并记入历史（之后可删除来源分支）。想手动挑选两边改动，可先「预览」来源内容再自行粘贴。</span>' +
        "</button>" +
      "</div>" +
      '<div class="modal-note">要逐段保留两边改动：先选「保留当前稿」合并，再点「导出」把' + esc(label) + "导出成 docx，把需要的段落复制进当前稿后提交。</div>" +
      closeNote;
    openModal({ title: title, bodyHtml: both, hideOk: true, cancelLabel: "取消" });
    state.mergeCtx = ctx;
  }

  // side = "incoming"（采用来源整份内容）或 "target"（保留当前分支内容）
  async function applyMerge(ctx, side, message) {
    closeModal();
    setBusy(true);
    clearBanner();
    setRemoteBusyLabel("正在合并并写回…");
    var plan = null;
    try {
      var draft = side === "incoming" ? ctx.incoming : ctx.target;
      if (!draft) throw new Error("内核没有返回可用的合并文件，请重试。");
      var review = ctx.review || {};
      await api("merge/register", {
        draft: draft,
        review: {
          original: review.original || state.path,
          head: review.head,
          branch: review.branch,
          sourceBranch: review.sourceBranch || ctx.sourceBranch || null,
          sourceTip: review.sourceTip || null,
          applyToOriginal: false,
          recordOnlyMerge: false
        }
      });
      var prepared = await api("merge/finish", { draft: draft, message: message, author: "" });
      plan = prepared.plan;
      var done = await api("plan/apply", { plan: plan });
      plan = null;
      setBusy(false);
      await refresh({ quiet: true });
      var lead = (done && done.message) ? done.message + "\n\n" : "";
      setBanner("warn",
        lead + "合并结果已写入磁盘。Word 中显示的仍是合并前的内容：请立即关闭此文档（不要保存），再重新打开该文件，才能看到合并后的版本。",
        [{ label: "关闭文档", run: closeDocument }]);
    } catch (failure) {
      if (plan) { try { await api("plan/cancel", { plan: plan }); } catch (e) { /* 释放文档锁，忽略清理失败 */ } }
      setBusy(false);
      if (state.status) renderRemote(state.status);
      if (failure && failure.local) setBanner("error", errorText(failure));
      else showError(failure);
    }
  }

  // ---- wiring -------------------------------------------------------------------------------

  function bindEvents() {
    els.refreshBtn.addEventListener("click", function () { refresh(); });
    els.commitBtn.addEventListener("click", commit);
    els.message.addEventListener("keydown", function (event) {
      if ((event.metaKey || event.ctrlKey) && event.key === "Enter") {
        event.preventDefault();
        commit();
      }
    });
    els.message.addEventListener("input", function () {
      els.message.placeholder = "这次改了什么？（例如：补充第二章案例）";
    });

    els.graph.addEventListener("click", function (event) {
      var button = event.target.closest ? event.target.closest("button[data-act]") : null;
      if (!button) return;
      var revision = revisionAt(Number(button.getAttribute("data-index")));
      if (!revision) return;
      var action = button.getAttribute("data-act");
      if (action === "preview") previewRevision(revision);
      else if (action === "export") exportRevision(revision);
      else if (action === "restore") askRestore(revision);
    });

    els.branchBtn.addEventListener("click", openBranchDialog);

    els.remoteLinkBtn.addEventListener("click", openLinkRemoteDialog);
    els.remoteEditBtn.addEventListener("click", openLinkRemoteDialog);
    els.remoteFetchBtn.addEventListener("click", fetchRemote);
    els.remotePullBtn.addEventListener("click", pullRemote);
    els.remotePushBtn.addEventListener("click", pushRemote);

    els.importReviewBtn.addEventListener("click", openImportDialog);
    els.mergeBranchBtn.addEventListener("click", openMergeBranchDialog);
    if (els.reviewFilePicker) els.reviewFilePicker.addEventListener("change", pickReviewFile);

    $("modalBody").addEventListener("click", function (event) {
      var target = event.target;
      if (!target || !target.closest) return;
      var pick = target.closest("[data-branch-pick]");
      if (pick) {
        var name = pick.getAttribute("data-branch-pick");
        if (name && name !== (state.status && state.status.branch)) askSwitchBranch(name);
        return;
      }
      var mergeBranch = target.closest("[data-branch-merge]");
      if (mergeBranch) {
        var mergeName = mergeBranch.getAttribute("data-branch-merge");
        if (mergeName) { closeModal(); startMergeFlow(mergeName); }
        return;
      }
      var sideButton = target.closest("[data-merge-side]");
      if (sideButton) {
        var side = sideButton.getAttribute("data-merge-side");
        var pending = state.mergeCtx;
        if (!pending || !side) return;
        var message = readMergeMessage();
        if (!message) return;
        applyMerge(pending, side, message);
        return;
      }
      var del = target.closest("[data-branch-del]");
      if (del) {
        var doomed = del.getAttribute("data-branch-del");
        if (doomed) deleteBranch(doomed);
        return;
      }
      if (target.closest("#newBranchBtn")) createBranch();
      if (target.closest("#pickReviewFileBtn")) {
        var picker = els.reviewFilePicker;
        if (picker && typeof picker.click === "function") picker.click();
        return;
      }
    });
    $("modalBody").addEventListener("keydown", function (event) {
      if (event.key === "Enter" && event.target && event.target.id === "newBranchName") {
        event.preventDefault();
        createBranch();
      }
    });

    $("modalCancel").addEventListener("click", function () {
      var run = state.modalCancel;
      if (run) run();
      else closeModal();
    });
    $("modalOk").addEventListener("click", function () {
      var run = state.modalOk;
      if (run) run();
    });
    $("modal").addEventListener("click", function (event) {
      if (event.target === $("modal")) closeModal();
    });
    document.addEventListener("keydown", function (event) {
      if (event.key === "Escape") closeModal();
      if (event.key === "r" && (event.metaKey || event.ctrlKey) && !event.shiftKey && event.target !== els.message) {
        event.preventDefault();
        refresh();
      }
    });

    window.addEventListener("focus", function () {
      if (state.path && !state.busy && documentPath() !== state.path) refresh({ quiet: true });
    });
  }

  function fatal(message) {
    showEmpty("WordGit 无法启动", message);
  }

  function start() {
    els.app = $("app");
    els.docName = $("docName");
    els.refreshBtn = $("refreshBtn");
    els.banner = $("banner");
    els.commitCard = $("commitCard");
    els.stateChip = $("stateChip");
    els.branchBtn = $("branchBtn");
    els.branchLabel = $("branchLabel");
    els.remoteCard = $("remoteCard");
    els.remoteCaption = $("remoteCaption");
    els.remoteEditBtn = $("remoteEditBtn");
    els.remoteLinkBtn = $("remoteLinkBtn");
    els.remoteFetchBtn = $("remoteFetchBtn");
    els.remotePullBtn = $("remotePullBtn");
    els.remotePushBtn = $("remotePushBtn");
    els.collabCard = $("collabCard");
    els.importReviewBtn = $("importReviewBtn");
    els.mergeBranchBtn = $("mergeBranchBtn");
    els.reviewFilePicker = $("reviewFilePicker");
    els.message = $("message");
    els.commitBtn = $("commitBtn");
    els.historySec = $("historySec");
    els.countLabel = $("countLabel");
    els.reminder = $("reminder");
    els.graph = $("graph");
    els.empty = $("empty");
    els.emptyTitle = $("emptyTitle");
    els.emptyText = $("emptyText");
    els.toast = $("toast");
    bindEvents();
    showEmpty("正在读取文档…", "");
    refresh();
  }

  function boot() {
    if (!window.Office || typeof Office.onReady !== "function") {
      // 页面结构就绪后显示错误（Office.js 未加载，离线或被拦截）
      document.addEventListener("DOMContentLoaded", function () {
        els.empty = $("empty"); els.emptyTitle = $("emptyTitle"); els.emptyText = $("emptyText");
        els.commitCard = $("commitCard"); els.historySec = $("historySec");
        fatal("未能加载 Office.js（需要联网访问 Microsoft CDN）。\n请检查网络后重新打开面板。");
      });
      return;
    }
    Office.onReady(function (info) {
      if (!info || (info.host && info.host !== Office.HostType.Word)) {
        document.addEventListener("DOMContentLoaded", function () {
          els.empty = $("empty"); els.emptyTitle = $("emptyTitle"); els.emptyText = $("emptyText");
          els.commitCard = $("commitCard"); els.historySec = $("historySec");
          fatal("请在 Microsoft Word 中使用本面板。");
        });
        return;
      }
      if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start);
      else start();
    });
  }

  boot();
})();