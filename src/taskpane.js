/* Task pane: reads the selected emails as .eml and streams them to the folder dialog. */
(function () {
  "use strict";

  var VERSION = "1.1.0";
  var OPTIONS = { maxLength: 80 };

  var CHUNK = 256 * 1024; // characters of Base64 per message to the dialog
  var MAX_SELECTION = 100; // Outlook's limit for multi-select

  var $ = function (id) { return document.getElementById(id); };
  var dialog = null;
  var pendingAck = null;
  var running = false;

  var readyTimer = setTimeout(function () {
    $("selection").textContent = "Outlook's add-in library (office.js) didn't load. Check your internet connection and reopen this pane.";
  }, 8000);

  window.addEventListener("error", function (e) {
    $("selection").textContent = "Error: " + e.message;
  });

  Office.onReady(function (info) {
    clearTimeout(readyTimer);
    $("version").textContent = "Version " + VERSION;
    if (info.host !== Office.HostType.Outlook) {
      $("selection").textContent = "This page only works inside Outlook.";
      return;
    }
    $("fileBtn").addEventListener("click", start);
    if (Office.context.mailbox.addHandlerAsync && Office.EventType.SelectedItemsChanged) {
      Office.context.mailbox.addHandlerAsync(Office.EventType.SelectedItemsChanged, refreshSelection);
    }
    refreshSelection();
  });

  // ---------- selection ----------
  function getSelection() {
    return new Promise(function (resolve, reject) {
      var mb = Office.context.mailbox;
      if (mb.getSelectedItemsAsync) {
        mb.getSelectedItemsAsync(function (r) {
          if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(r.error);
          // itemType comes back as "Message" while the enum is "message": compare case-insensitively
          // and only drop items that are clearly appointments.
          resolve((r.value || []).filter(function (i) {
            return String(i.itemType || "message").toLowerCase() !== "appointment";
          }));
        });
      } else if (mb.item) {
        resolve([{ itemId: mb.item.itemId, subject: mb.item.subject, single: true }]);
      } else {
        resolve([]);
      }
    });
  }

  function refreshSelection() {
    if (running) return;
    getSelection().then(function (items) {
      var n = items.length;
      $("selection").textContent = n === 0 ? "No emails selected." :
        n === 1 ? "1 email selected." : n + " emails selected.";
      if (n >= MAX_SELECTION) $("selection").textContent += " (Outlook allows up to " + MAX_SELECTION + " at a time.)";
      $("fileBtn").disabled = false;
      updatePreview(items);
    }, function (err) {
      $("selection").textContent = "Couldn't read the selection: " + (err && err.message);
      $("fileBtn").disabled = false;
    });
  }

  // ---------- loading items (Outlook allows only one loaded item at a time) ----------
  var itemQueue = Promise.resolve();
  function withItem(entry, fn) {
    var p = itemQueue.then(function () {
      return new Promise(function (resolve, reject) {
        var mb = Office.context.mailbox;
        if (entry.single || !mb.loadItemByIdAsync) {
          return Promise.resolve(fn(mb.item)).then(resolve, reject);
        }
        mb.loadItemByIdAsync(entry.itemId, function (r) {
          if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(r.error);
          var item = r.value;
          Promise.resolve().then(function () { return fn(item); }).then(function (v) {
            item.unloadAsync(function () { resolve(v); });
          }, function (e) {
            item.unloadAsync(function () { reject(e); });
          });
        });
      });
    });
    itemQueue = p.catch(function () {});
    return p;
  }

  function readEml(entry) {
    return withItem(entry, function (item) {
      return new Promise(function (resolve, reject) {
        item.getAsFileAsync(function (r) {
          if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(r.error);
          resolve({ base64: r.value, subject: item.subject, date: item.dateTimeCreated });
        });
      });
    });
  }

  // ---------- preview of filenames ----------
  var metaCache = {};
  var previewGen = 0;

  function getMeta(entry) {
    var key = entry.itemId || "current";
    if (metaCache[key]) return Promise.resolve(metaCache[key]);
    return withItem(entry, function (item) {
      return { subject: item.subject, date: item.dateTimeCreated };
    }).then(function (m) { metaCache[key] = m; return m; });
  }

  function previewNames(metas) {
    var seen = {};
    return metas.map(function (m) {
      if (!m) return null;
      var base = EmlFilename.buildBaseName(m.date, m.subject, OPTIONS);
      var n = (seen[base] || 0) + 1;
      seen[base] = n;
      return base + (n === 1 ? "" : "_" + n) + ".eml";
    });
  }

  function renderPreview(names, pending) {
    var ul = $("preview");
    ul.innerHTML = "";
    names.forEach(function (name) {
      var li = document.createElement("li");
      li.textContent = name || "…";
      if (!name) li.className = "muted";
      ul.appendChild(li);
    });
    $("previewBox").hidden = names.length === 0;
    $("previewTitle").textContent = "Files to be created (" + names.length + ")" + (pending ? " – loading…" : "");
  }

  function updatePreview(items) {
    var gen = ++previewGen;
    var metas = items.map(function (e) { return metaCache[e.itemId || "current"] || null; });
    renderPreview(previewNames(metas), metas.some(function (m) { return !m; }));
    var chain = Promise.resolve();
    items.forEach(function (entry, i) {
      if (metas[i]) return;
      chain = chain.then(function () {
        if (gen !== previewGen || running) return;
        return getMeta(entry).then(function (m) {
          metas[i] = m;
        }, function () {
          metas[i] = { subject: entry.subject, date: new Date(NaN) };
        }).then(function () {
          if (gen === previewGen) renderPreview(previewNames(metas), metas.some(function (m) { return !m; }));
        });
      });
    });
  }

  // ---------- dialog ----------
  function openDialog(opts) {
    return new Promise(function (resolve, reject) {
      var url = new URL("dialog.html", location.href);
      url.searchParams.set("max", String(opts.maxLength));
      url.searchParams.set("v", VERSION);
      Office.context.ui.displayDialogAsync(url.toString(),
        { height: 45, width: 35, displayInIframe: false, promptBeforeOpen: false },
        function (r) {
          if (r.status !== Office.AsyncResultStatus.Succeeded) return reject(r.error);
          dialog = r.value;
          var settled = false;
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
            var msg;
            try { msg = JSON.parse(arg.message); } catch (e) { return; }
            if (!settled) {
              settled = true;
              if (msg.type === "ready") return resolve(msg);
              return reject(new Error(msg.message || "Cancelled"));
            }
            if (pendingAck && (msg.type === "saved" || msg.type === "error")) {
              var p = pendingAck; pendingAck = null; p(msg);
            }
          });
          dialog.addEventHandler(Office.EventType.DialogEventReceived, function () {
            dialog = null;
            if (!settled) { settled = true; reject(new Error("The folder window was closed.")); }
            if (pendingAck) { var p = pendingAck; pendingAck = null; p({ type: "error", message: "The folder window was closed." }); }
          });
        });
    });
  }

  function send(obj) { dialog.messageChild(JSON.stringify(obj)); }

  function sendEmail(id, eml) {
    return new Promise(function (resolve) {
      if (!dialog) return resolve({ type: "error", message: "The folder window was closed." });
      pendingAck = resolve;
      var b64 = eml.base64;
      var total = Math.max(1, Math.ceil(b64.length / CHUNK));
      for (var seq = 0; seq < total; seq++) {
        var m = { type: "chunk", id: id, seq: seq, total: total, data: b64.slice(seq * CHUNK, (seq + 1) * CHUNK) };
        if (seq === 0) {
          m.subject = eml.subject;
          m.date = eml.date instanceof Date ? eml.date.toISOString() : String(eml.date || "");
        }
        send(m);
      }
    });
  }

  // ---------- main ----------
  function log(text, cls) {
    var li = document.createElement("li");
    li.textContent = text;
    if (cls) li.className = cls;
    $("log").appendChild(li);
    li.scrollIntoView({ block: "nearest" });
  }

  function start() {
    if (running) return;
    var opts = OPTIONS;
    running = true;
    previewGen++;
    $("fileBtn").disabled = true;
    $("log").innerHTML = "";
    $("progress").hidden = false;
    $("status").textContent = "Waiting for you to choose a folder…";
    $("bar").removeAttribute("value");

    var items, folder, saved = 0, failed = 0;
    getSelection().then(function (sel) {
      items = sel;
      if (!items.length) throw new Error("No emails selected. Select one or more emails in the message list, then try again.");
      return openDialog(opts);
    }).then(function (ready) {
      folder = ready.folder;
      $("bar").max = items.length;
      $("bar").value = 0;
      var chain = Promise.resolve();
      items.forEach(function (entry, i) {
        chain = chain.then(function () {
          if (!dialog) throw new Error("The folder window was closed.");
          $("status").textContent = "Filing " + (i + 1) + " of " + items.length + " into " + folder + "…";
          return readEml(entry).then(function (eml) {
            return sendEmail(i, eml);
          }).then(function (ack) {
            if (ack.type === "saved") { saved++; log("✓ " + ack.name, "ok"); }
            else { failed++; log("✗ " + (entry.subject || "(no subject)") + ": " + ack.message, "err"); }
          }, function (err) {
            failed++;
            log("✗ " + (entry.subject || "(no subject)") + ": " + (err && err.message || err), "err");
          }).then(function () { $("bar").value = i + 1; });
        });
      });
      return chain;
    }).then(function () {
      $("status").textContent = "Done. " + saved + " filed" + (failed ? ", " + failed + " failed" : "") + " in " + folder + ".";
    }, function (err) {
      $("status").textContent = (err && err.message) || String(err);
      if (saved || failed) $("status").textContent += " (" + saved + " filed before it stopped.)";
    }).then(function () {
      if (dialog) { try { send({ type: "done", saved: saved, failed: failed }); } catch (e) { /* ignore */ } }
      setTimeout(function () { if (dialog) { dialog.close(); dialog = null; } }, 1500);
      running = false;
      refreshSelection();
    });
  }
})();
