/* Folder dialog: runs as its own top-level window so the folder picker is allowed,
   receives .eml content from the task pane and writes it to the chosen folder. */
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };
  var params = new URLSearchParams(location.search);
  var opts = {
    maxLength: parseInt(params.get("max"), 10) || 80
  };
  var dir = null;
  var parts = {}; // id -> {chunks:[], meta}
  var saved = 0;
  var queue = Promise.resolve();

  // ---------- remembered top folder + last subfolder (IndexedDB) ----------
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
  function kvGet(k) { return idb("readonly", function (st) { return st.get(k); }).catch(function () { return null; }); }
  function kvSet(k, v) { return idb("readwrite", function (st) { return st.put(v, k); }).catch(function () {}); }

  function tell(obj) { Office.context.ui.messageParent(JSON.stringify(obj)); }
  function showError(e) { $("error").textContent = e ? ((e && e.message) || String(e)) : ""; }
  function show(id) {
    ["setup", "resume", "browse"].forEach(function (x) { $(x).hidden = x !== id; });
  }

  // ---------- state ----------
  var root = null;   // top folder handle (permission granted)
  var path = [];     // [{name, handle}] below root
  function current() { return path.length ? path[path.length - 1].handle : root; }
  function pathText() { return [root.name].concat(path.map(function (p) { return p.name; })).join(" › "); }

  function begin() {
    dir = current();
    kvSet("subpath", path.map(function (p) { return p.name; }));
    show(null);
    $("working").hidden = false;
    $("cancel").hidden = true;
    $("folderName").textContent = pathText();
    tell({ type: "ready", folder: pathText() });
  }

  // ---------- folder browser ----------
  function listSubfolders(handle) {
    var out = [];
    var it = handle.values();
    function next() {
      return it.next().then(function (r) {
        if (r.done) return out.sort(function (a, b) { return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" }); });
        if (r.value.kind === "directory") out.push(r.value);
        return next();
      });
    }
    return next();
  }

  function render() {
    showError(null);
    show("browse");
    var crumbs = $("crumbs");
    crumbs.innerHTML = "";
    [{ name: root.name }].concat(path).forEach(function (p, i, all) {
      var b = document.createElement("button");
      b.className = "crumb";
      b.textContent = p.name;
      b.onclick = function () { path = path.slice(0, i); render(); };
      crumbs.appendChild(b);
      if (i < all.length - 1) crumbs.appendChild(document.createTextNode(" › "));
    });
    $("saveHere").textContent = "Save here (" + (path.length ? path[path.length - 1].name : root.name) + ")";
    $("up").disabled = path.length === 0;
    var ul = $("folders");
    ul.innerHTML = "<li class='muted'>Loading…</li>";
    listSubfolders(current()).then(function (subs) {
      ul.innerHTML = "";
      if (!subs.length) { ul.innerHTML = "<li class='muted'>No subfolders</li>"; return; }
      subs.forEach(function (h) {
        var li = document.createElement("li");
        var b = document.createElement("button");
        b.className = "folderItem";
        b.textContent = "📁 " + h.name;
        b.onclick = function () { path.push({ name: h.name, handle: h }); render(); };
        li.appendChild(b);
        ul.appendChild(li);
      });
    }, function (e) { ul.innerHTML = ""; showError(e); });
  }

  function restorePath(names) {
    var i = 0;
    function step() {
      if (!names || i >= names.length) return Promise.resolve();
      return current().getDirectoryHandle(names[i]).then(function (h) {
        path.push({ name: names[i], handle: h }); i++; return step();
      }, function () { /* folder gone: stop here */ });
    }
    return step();
  }

  function openRoot(handle) {
    root = handle; path = [];
    return kvSet("root", handle).then(function () { return kvGet("subpath"); })
      .then(restorePath).then(render);
  }

  function chooseRoot() {
    window.showDirectoryPicker({ id: "emlFilerRoot", mode: "readwrite", startIn: "documents" })
      .then(function (h) {
        return h.requestPermission({ mode: "readwrite" }).then(function (p) {
          if (p !== "granted") throw new Error("Permission to save into the folder was not given.");
          return kvSet("subpath", []).then(function () { return openRoot(h); });
        });
      })
      .catch(function (e) { if (!e || e.name !== "AbortError") showError(e); });
  }

  Office.onReady(function () {
    if (typeof window.showDirectoryPicker !== "function") {
      showError("This version of Outlook doesn't support choosing a folder. Use the new Outlook for Windows or Outlook on the web in Edge or Chrome.");
      setTimeout(function () { tell({ type: "error", message: "Folder picking isn't supported in this Outlook." }); }, 4000);
      return;
    }
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, onParentMessage);

    $("setupBtn").onclick = chooseRoot;
    $("changeRoot").onclick = chooseRoot;
    $("cancel").onclick = function () { tell({ type: "cancel", message: "Cancelled." }); };
    $("up").onclick = function () { path.pop(); render(); };
    $("saveHere").onclick = begin;
    $("newFolder").onclick = function () {
      var name = ($("newName").value || "").trim();
      if (!name) return;
      if (/[<>:"/\\|?*]/.test(name) || /[. ]$/.test(name)) { showError("A folder name can't contain < > : \" / \\ | ? * or end with a dot or space."); return; }
      current().getDirectoryHandle(name, { create: true }).then(function (h) {
        $("newName").value = "";
        path.push({ name: h.name, handle: h }); render();
      }, showError);
    };
    $("resumeBtn").onclick = function () {
      var h = $("resumeBtn")._handle;
      h.requestPermission({ mode: "readwrite" }).then(function (p) {
        if (p === "granted") return openRoot(h);
        showError("Permission was not given. Choose the top folder again.");
        show("setup");
      }, function (e) { showError(e); show("setup"); });
    };

    kvGet("root").then(function (h) {
      if (!h) return show("setup");
      return h.queryPermission({ mode: "readwrite" }).then(function (p) {
        if (p === "granted") return openRoot(h); // remembered permission: straight to the folder list
        $("resumeName").textContent = h.name;
        $("resumeBtn")._handle = h;
        show("resume");
      });
    }).catch(function (e) { showError(e); show("setup"); });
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
