/*
 * SiHUB NEO for Forma: Outlook add-in prototype.
 *
 * Compose mode: pick a Forma project and add its Correspondence address to CC.
 *   Forma logs the email (with attachments) when the user sends it.
 * Read mode: pick a project and open a new email to its Correspondence address,
 *   with the received email's details in the body and the original email attached.
 *   The user presses Send, and Forma logs it.
 *
 * There is no Correspondence API, so everything goes through the project's email address.
 * Outside Outlook (opened in a browser) the pane runs in preview mode with a fake mailbox.
 */
(function () {
  "use strict";

  var MAX_RECENT = 3;
  var HTML_BODY_LIMIT = 30000; // displayNewMessageForm accepts up to 32 KB of HTML

  var state = {
    mode: null,          // "compose" | "read"
    preview: false,
    projects: [],
    selectedId: null,
    filedEmails: []      // compose: project addresses already on the email
  };

  var $ = function (id) { return document.getElementById(id); };

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function norm(email) { return String(email || "").trim().toLowerCase(); }

  // ---------- settings storage (Outlook roaming settings, or localStorage in preview) ----------
  var store = {
    get: function (key) {
      if (state.preview) {
        try { return JSON.parse(localStorage.getItem("neo." + key)); } catch (e) { return null; }
      }
      return Office.context.roamingSettings.get(key);
    },
    set: function (key, value) {
      if (state.preview) { localStorage.setItem("neo." + key, JSON.stringify(value)); return Promise.resolve(); }
      if (value === null) { Office.context.roamingSettings.remove(key); }
      else { Office.context.roamingSettings.set(key, value); }
      return new Promise(function (resolve, reject) {
        Office.context.roamingSettings.saveAsync(function (r) {
          r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error);
        });
      });
    }
  };

  // ---------- preview mailbox (used only outside Outlook) ----------
  function makePreviewMailbox(mode) {
    var cc = [{ displayName: "Dana Lee", emailAddress: "dana.lee@contractor-example.com" }];
    var to = [{ displayName: "Owner Rep", emailAddress: "owner.rep@client-example.com" }];
    function wrap(list) {
      return {
        getAsync: function (cb) { cb({ status: "succeeded", value: list.slice() }); },
        addAsync: function (items, cb) { items.forEach(function (i) { list.push(i); }); cb({ status: "succeeded" }); },
        setAsync: function (items, cb) { list.length = 0; items.forEach(function (i) { list.push(i); }); cb({ status: "succeeded" }); }
      };
    }
    if (mode === "compose") {
      return { item: { itemType: "message", cc: wrap(cc), to: wrap(to) } };
    }
    return {
      item: {
        itemType: "message",
        itemId: "PREVIEW-ITEM-ID",
        subject: "RFI 014 response: Level 2 slab penetrations",
        from: { displayName: "Dana Lee", emailAddress: "dana.lee@contractor-example.com" },
        to: [{ displayName: "You", emailAddress: "you@example.com" }],
        cc: [],
        dateTimeCreated: new Date(),
        attachments: [
          { name: "RFI-014-markup.pdf", isInline: false, size: 482000 },
          { name: "Slab-photos.zip", isInline: false, size: 3100000 }
        ],
        body: { getAsync: function (t, cb) { cb({ status: "succeeded", value: "<p>Please see the attached markup for the revised penetration layout.</p>" }); } }
      },
      displayNewMessageForm: function (p) {
        toast("Preview: Outlook would now open a new email to " + p.toRecipients[0] +
          (p.attachments && p.attachments.length ? ", with the original email attached." : "."));
      }
    };
  }

  // ---------- startup ----------
  function start(mailboxOrNull) {
    var params = new URLSearchParams(location.search);
    var mailbox = mailboxOrNull;
    if (!mailbox) {
      state.preview = true;
      $("previewBanner").classList.remove("hidden");
      mailbox = makePreviewMailbox(params.get("mode") === "read" ? "read" : "compose");
    }
    state.mailbox = mailbox;

    loadProjects().then(function () {
      wireUi();
      if (!state.preview && Office.EventType && Office.EventType.ItemChanged && Office.context.mailbox.addHandlerAsync) {
        // Pinned read pane: refresh when the user selects another email.
        Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () { setupForItem(); });
      }
      setupForItem();
    });
  }

  function setupForItem() {
    var item = state.mailbox.item;
    hideAll();
    if (!item) {
      $("readView").classList.remove("hidden");
      $("emailSummary").innerHTML = '<span class="meta">Select an email to file it.</span>';
      return;
    }
    // Compose items have Recipients objects with addAsync; read items have plain arrays.
    state.mode = item.cc && typeof item.cc.addAsync === "function" ? "compose" : "read";
    state.selectedId = null;
    if (state.mode === "compose") {
      $("composeView").classList.remove("hidden");
      $("attachOpt").classList.add("hidden");
      $("forwardTip").classList.add("hidden");
      refreshFiled();
    } else {
      $("readView").classList.remove("hidden");
      $("attachOpt").classList.remove("hidden");
      $("forwardTip").classList.toggle("hidden", fileAttachments(item).length === 0);
      renderSummary(item);
    }
    $("pickerView").classList.remove("hidden");
    renderLists();
  }

  function hideAll() {
    ["composeView", "readView", "pickerView", "settingsView", "toast"].forEach(function (id) { $(id).classList.add("hidden"); });
  }

  // ---------- projects ----------
  function loadProjects() {
    var saved = store.get("projects");
    if (Array.isArray(saved) && saved.length) { state.projects = saved; return Promise.resolve(); }
    return fetch("projects.json", { cache: "no-store" })
      .then(function (r) { return r.json(); })
      .then(function (j) { state.projects = j.projects || []; })
      .catch(function () { state.projects = []; });
  }

  function recentIds() { var r = store.get("recent"); return Array.isArray(r) ? r : []; }
  function pushRecent(id) {
    var r = recentIds().filter(function (x) { return x !== id; });
    r.unshift(id);
    return store.set("recent", r.slice(0, MAX_RECENT)).catch(function () {});
  }
  function byId(id) { return state.projects.filter(function (p) { return p.id === id; })[0]; }

  function projectLi(p) {
    var li = document.createElement("li");
    var already = state.mode === "compose" && state.filedEmails.indexOf(norm(p.email)) >= 0;
    li.className = (p.id === state.selectedId ? "selected " : "") + (already ? "already" : "");
    li.innerHTML =
      '<span class="p-name">' + esc(p.name) + "</span>" +
      '<span class="p-meta">' + esc([p.number, p.hub].filter(Boolean).join(" · ")) + "</span>" +
      '<span class="p-meta">' + esc(p.email) + "</span>" +
      (already ? '<span class="p-tag">Already on this email</span>' : "");
    if (!already) {
      li.addEventListener("click", function () { state.selectedId = p.id; renderLists(); });
    }
    return li;
  }

  function renderLists() {
    var q = $("search").value.trim().toLowerCase();
    var match = function (p) {
      return !q || (p.name + " " + (p.number || "") + " " + (p.hub || "")).toLowerCase().indexOf(q) >= 0;
    };
    var list = $("projectList"); list.innerHTML = "";
    var shown = state.projects.filter(match);
    shown.forEach(function (p) { list.appendChild(projectLi(p)); });
    $("emptyList").classList.toggle("hidden", shown.length > 0);

    var recent = q ? [] : recentIds().map(byId).filter(Boolean);
    var rl = $("recentList"); rl.innerHTML = "";
    recent.forEach(function (p) { rl.appendChild(projectLi(p)); });
    $("recentWrap").classList.toggle("hidden", recent.length === 0);

    var sel = byId(state.selectedId);
    var btn = $("primaryBtn");
    btn.disabled = !sel;
    if (!sel) btn.textContent = "Select a project";
    else btn.textContent = (state.mode === "compose" ? "CC " : "File to ") + sel.name;
  }

  // ---------- compose mode ----------
  function getRecipients(field) {
    return new Promise(function (resolve) {
      state.mailbox.item[field].getAsync(function (r) { resolve(ok(r) ? r.value || [] : []); });
    });
  }
  function Office_Succeeded() { return window.Office && Office.AsyncResultStatus ? Office.AsyncResultStatus.Succeeded : "succeeded"; }
  function ok(r) { return r.status === "succeeded" || r.status === Office_Succeeded(); }

  function refreshFiled() {
    return Promise.all([getRecipients("to"), getRecipients("cc")]).then(function (res) {
      var all = res[0].concat(res[1]).map(function (x) { return norm(x.emailAddress); });
      var projectEmails = state.projects.map(function (p) { return norm(p.email); });
      state.filedEmails = all.filter(function (e) { return projectEmails.indexOf(e) >= 0; });
      var ul = $("filedItems"); ul.innerHTML = "";
      state.filedEmails.forEach(function (e) {
        var p = state.projects.filter(function (x) { return norm(x.email) === e; })[0];
        var li = document.createElement("li");
        li.innerHTML = "<span>" + esc(p ? p.name : e) + '</span><button class="link">Remove</button>';
        li.querySelector("button").addEventListener("click", function () { removeProject(e); });
        ul.appendChild(li);
      });
      $("filedList").classList.toggle("hidden", state.filedEmails.length === 0);
      renderLists();
    });
  }

  function ccProject(p) {
    var item = state.mailbox.item;
    item.cc.addAsync([{ displayName: "Forma: " + p.name, emailAddress: p.email }], function (r) {
      if (!ok(r)) { toast("Couldn't add the project to CC: " + (r.error && r.error.message), true); return; }
      pushRecent(p.id);
      state.selectedId = null;
      refreshFiled().then(function () {
        toast(p.name + " is in CC. Forma will log this email and its attachments when you send it.");
      });
    });
  }

  function removeProject(email) {
    var item = state.mailbox.item;
    ["to", "cc"].forEach(function (field) {
      item[field].getAsync(function (r) {
        if (!ok(r)) return;
        var keep = r.value.filter(function (x) { return norm(x.emailAddress) !== email; });
        if (keep.length !== r.value.length) {
          item[field].setAsync(keep, function () { refreshFiled(); });
        }
      });
    });
  }

  // ---------- read mode ----------
  function fmtDate(d) {
    try { return new Date(d).toLocaleString(); } catch (e) { return String(d || ""); }
  }
  function fileAttachments(item) {
    return (item.attachments || []).filter(function (a) { return !a.isInline; });
  }
  function people(list) {
    return (list || []).map(function (x) { return x.displayName ? x.displayName + " <" + x.emailAddress + ">" : x.emailAddress; }).join("; ");
  }

  function renderSummary(item) {
    var files = fileAttachments(item);
    $("emailSummary").innerHTML =
      '<div class="subj">' + esc(item.subject || "(no subject)") + "</div>" +
      '<div class="meta">From ' + esc(item.from ? (item.from.displayName || item.from.emailAddress) : "unknown") +
      " · " + esc(fmtDate(item.dateTimeCreated)) + "</div>" +
      '<div class="meta">' + (files.length ? files.length + " attachment" + (files.length > 1 ? "s" : "") + ": " +
        esc(files.map(function (a) { return a.name; }).join(", ")) : "No attachments") + "</div>";
  }

  function headerBlock(item, p) {
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;border-left:3px solid #0e7490;padding:6px 10px;margin:0 0 12px;color:#333">' +
      "<div><b>Filed to Forma project:</b> " + esc(p.name) + (p.number ? " (" + esc(p.number) + ")" : "") + "</div>" +
      "<div><b>Original sender:</b> " + esc(item.from ? people([item.from]) : "") + "</div>" +
      "<div><b>Sent:</b> " + esc(fmtDate(item.dateTimeCreated)) + "</div>" +
      "<div><b>To:</b> " + esc(people(item.to)) + "</div>" +
      (item.cc && item.cc.length ? "<div><b>Cc:</b> " + esc(people(item.cc)) + "</div>" : "") +
      "<div><b>Subject:</b> " + esc(item.subject || "") + "</div>" +
      "</div><hr>";
  }

  function getBody(item, type) {
    return new Promise(function (resolve) {
      if (!item.body || !item.body.getAsync) return resolve("");
      var t = window.Office && Office.CoercionType ? Office.CoercionType[type] : type;
      item.body.getAsync(t, function (r) { resolve(ok(r) ? r.value || "" : ""); });
    });
  }

  function fileEmail(p) {
    var item = state.mailbox.item;
    if (!state.preview && !Office.context.requirements.isSetSupported("Mailbox", "1.6")) {
      toast("This version of Outlook can't open the filing email. Press Forward instead, then use \"CC a Forma project\".", true);
      return;
    }
    var attachOriginal = $("attachOriginal").checked;
    var subject = item.subject || "";
    if (!/^(fw|fwd):/i.test(subject)) subject = "FW: " + subject;

    getBody(item, "Html").then(function (html) {
      var head = headerBlock(item, p);
      if (head.length + html.length <= HTML_BODY_LIMIT) return head + html;
      // Body too large for the form: send a text excerpt; the attached original keeps everything.
      return getBody(item, "Text").then(function (text) {
        var excerpt = text.slice(0, HTML_BODY_LIMIT - head.length - 400);
        return head + "<pre style=\"white-space:pre-wrap;font-family:inherit\">" + esc(excerpt) +
          "</pre><p><i>The message was shortened here. The full original email is attached.</i></p>";
      });
    }).then(function (htmlBody) {
      var form = { toRecipients: [p.email], subject: subject, htmlBody: htmlBody };
      if (attachOriginal && item.itemId) {
        // Give the attached email a file name ending in .eml. Without an extension,
        // Forma showed the attachment as "unknown".
        var base = (item.subject || "Original email").replace(/[\\/:*?"<>|\r\n\t]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 200) || "Original email";
        form.attachments = [{ type: "item", itemId: item.itemId, name: base + ".eml" }];
      }
      var mb = state.preview ? state.mailbox : Office.context.mailbox;
      mb.displayNewMessageForm(form);
      pushRecent(p.id);
      if (!state.preview) {
        toast("A new email to " + p.name + " is open with the original attached. Press Send to log it in Forma.");
      }
    });
  }

  // ---------- settings ----------
  function renderSettings() {
    var ul = $("settingsList"); ul.innerHTML = "";
    state.projects.forEach(function (p) {
      var li = document.createElement("li");
      li.innerHTML = '<div><div class="p-name">' + esc(p.name) + '</div><div class="p-meta">' + esc(p.email) +
        '</div></div><button class="link">Remove</button>';
      li.querySelector("button").addEventListener("click", function () {
        state.projects = state.projects.filter(function (x) { return x.id !== p.id; });
        saveProjects().then(renderSettings);
      });
      ul.appendChild(li);
    });
  }
  function saveProjects() {
    return store.set("projects", state.projects).catch(function (e) {
      toast("Couldn't save the project list: " + (e && e.message), true);
    });
  }
  function openSettings() {
    hideAll();
    $("settingsView").classList.remove("hidden");
    renderSettings();
  }

  // ---------- UI wiring ----------
  var wired = false;
  function wireUi() {
    if (wired) return; wired = true;
    $("search").addEventListener("input", renderLists);
    $("primaryBtn").addEventListener("click", function () {
      var p = byId(state.selectedId);
      if (!p) return;
      if (state.mode === "compose") ccProject(p); else fileEmail(p);
    });
    $("settingsBtn").addEventListener("click", openSettings);
    $("doneBtn").addEventListener("click", setupForItem);
    $("resetBtn").addEventListener("click", function () {
      store.set("projects", null).then(function () {
        state.projects = [];
        return loadProjects();
      }).then(renderSettings);
    });
    $("addForm").addEventListener("submit", function (ev) {
      ev.preventDefault();
      var email = $("fEmail").value.trim();
      if (!email) return;
      state.projects.push({
        id: "u" + Date.now().toString(36),
        name: $("fName").value.trim(),
        number: $("fNumber").value.trim(),
        hub: "",
        email: email
      });
      $("addForm").reset();
      saveProjects().then(renderSettings);
    });
  }

  var toastTimer;
  function toast(msg, isError) {
    var t = $("toast");
    t.textContent = msg;
    t.className = "toast" + (isError ? " error" : "");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.classList.add("hidden"); }, 9000);
  }

  // ---------- boot ----------
  if (window.Office && Office.onReady) {
    Office.onReady(function (info) {
      start(info && info.host === Office.HostType.Outlook ? Office.context.mailbox : null);
    });
  } else {
    document.addEventListener("DOMContentLoaded", function () { start(null); });
  }
})();
