/* Folder dialog: runs as its own top-level window so the folder picker is allowed,
   receives .eml content from the task pane and writes it to the chosen folder. */
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };
  var params = new URLSearchParams(location.search);
  var opts = {
    mode: params.get("mode") === "remove" ? "remove" : "underscore",
    stripPrefixes: params.get("strip") === "1",
    maxLength: parseInt(params.get("max"), 10) || 80
  };
  var dir = null;
  var parts = {}; // id -> {chunks:[], meta}
  var saved = 0;
  var queue = Promise.resolve();

  // ---------- remembered folder (IndexedDB) ----------
  function idb(mode, fn) {
    return new Promise(function (resolve, reject) {
      var open = indexedDB.open("emlFiler", 1);
      open.onupgradeneeded = function () { open.result.createObjectStore("kv"); };
      open.onerror = function () { reject(open.error); };
      open.onsuccess = function () {
        var tx = open.result.transaction("kv", mode);
        var req = fn(tx.objectStore("kv"));
        tx.oncomplete = function () { resolve(req && req.result); };
        tx.onerror = function () { reject(tx.error); };
      };
    });
  }
  function getLast() { return idb("readonly", function (s) { return s.get("dir"); }).catch(function () { return null; }); }
  function setLast(h) { return idb("readwrite", function (s) { return s.put(h, "dir"); }).catch(function () {}); }

  function ensurePermission(handle) {
    var o = { mode: "readwrite" };
    return handle.queryPermission(o).then(function (p) {
      return p === "granted" ? p : handle.requestPermission(o);
    }).then(function (p) {
      if (p !== "granted") throw new Error("Permission to save into the folder was not given.");
      return handle;
    });
  }

  function tell(obj) { Office.context.ui.messageParent(JSON.stringify(obj)); }

  function begin(handle) {
    dir = handle;
    $("choose").hidden = true;
    $("working").hidden = false;
    $("folderName").textContent = handle.name;
    setLast(handle);
    tell({ type: "ready", folder: handle.name });
  }

  function showError(e) { $("error").textContent = (e && e.message) || String(e); }

  Office.onReady(function () {
    if (typeof window.showDirectoryPicker !== "function") {
      $("choose").hidden = true;
      showError("This version of Outlook doesn't support choosing a folder. Use the new Outlook for Windows or Outlook on the web in Edge or Chrome.");
      setTimeout(function () { tell({ type: "error", message: "Folder picking isn't supported in this Outlook." }); }, 4000);
      return;
    }

    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage);

    getLast().then(function (h) {
      if (!h) return;
      $("lastBox").hidden = false;
      $("lastName").textContent = h.name;
      $("useLast").onclick = function () { ensurePermission(h).then(begin, showError); };
    });

    $("pick").onclick = function () {
      window.showDirectoryPicker({ id: "emlFiler", mode: "readwrite", startIn: "documents" })
        .then(ensurePermission).then(begin, function (e) {
          if (e && e.name === "AbortError") return; // user cancelled the picker
          showError(e);
        });
    };
    $("cancel").onclick = function () { tell({ type: "cancel", message: "Cancelled." }); };
  });

  // ---------- receiving and writing ----------
  function onParentMessage(arg) {
    var msg;
    try { msg = JSON.parse(arg.message); } catch (e) { return; }
    if (msg.type === "done") {
      $("count").textContent = "Finished: " + msg.saved + " saved" + (msg.failed ? ", " + msg.failed + " failed" : "") + ".";
      return;
    }
    if (msg.type !== "chunk") return;
    var p = parts[msg.id] || (parts[msg.id] = { chunks: new Array(msg.total), got: 0 });
    if (msg.seq === 0) { p.subject = msg.subject; p.date = msg.date; }
    p.chunks[msg.seq] = msg.data;
    p.got++;
    if (p.got === msg.total) {
      delete parts[msg.id];
      queue = queue.then(function () { return writeEmail(msg.id, p); });
    }
  }

  function exists(name) {
    return dir.getFileHandle(name).then(function () { return true; }, function (e) {
      if (e && e.name === "NotFoundError") return false;
      throw e;
    });
  }

  function base64ToBytes(b64) {
    var bin = atob(b64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }

  function writeEmail(id, p) {
    var base = EmlFilename.buildBaseName(p.date ? new Date(p.date) : new Date(), p.subject, opts);
    var finalName;
    return EmlFilename.uniqueFileName(base, exists).then(function (name) {
      finalName = name;
      return dir.getFileHandle(name, { create: true });
    }).then(function (fh) {
      return fh.createWritable();
    }).then(function (w) {
      return w.write(base64ToBytes(p.chunks.join(""))).then(function () { return w.close(); });
    }).then(function () {
      saved++;
      $("count").textContent = saved + " saved";
      var li = document.createElement("li");
      li.textContent = finalName;
      li.className = "ok";
      $("log").appendChild(li);
      li.scrollIntoView({ block: "nearest" });
      tell({ type: "saved", id: id, name: finalName });
    }, function (e) {
      tell({ type: "error", id: id, message: (e && e.message) || String(e) });
    });
  }
})();
