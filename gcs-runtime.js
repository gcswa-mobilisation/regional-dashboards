/* GCSWA Regional Dashboards – website runtime.
   Signs people in with their GCSWA Microsoft 365 account (MSAL) and stores
   everything in SharePoint lists through Microsoft Graph. It provides the
   same window.claude interface the dashboard was written against, so the
   dashboard code itself is unchanged. */
(function () {
  "use strict";
  var C = window.GCS_CONFIG;
  var SCOPES = ["User.Read", "Sites.ReadWrite.All", "Mail.ReadWrite"];
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var POLL_MS = 15000;

  /* ---------- sign-in ---------- */
  var app = new msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: location.origin + location.pathname.replace(/index\.html$/, "") },
    cache: { cacheLocation: "localStorage" }
  });
  var account = null;
  function overlay(msg, err) {
    var o = document.getElementById("gcsAuth");
    if (!o) {
      o = document.createElement("div"); o.id = "gcsAuth";
      o.style.cssText = "position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;background:rgba(35,31,32,.86);color:#fff;font:600 16px/1.5 Roboto,Arial,sans-serif;text-align:center;padding:24px";
      (document.body || document.documentElement).appendChild(o);
    }
    o.innerHTML = '<div style="max-width:440px"><div style="font-size:20px;font-weight:800;margin-bottom:8px">GCSWA Regional Dashboards</div><div>' + msg + '</div>' +
      (err ? '<button id="gcsRetry" style="margin-top:16px;padding:10px 18px;border:0;border-radius:8px;background:#ED1C25;color:#fff;font:inherit;cursor:pointer">Sign in again</button>' : "") + "</div>";
    if (err) document.getElementById("gcsRetry").onclick = function () { app.loginRedirect({ scopes: SCOPES, prompt: "select_account" }); };
  }
  function hideOverlay() { var o = document.getElementById("gcsAuth"); if (o) o.remove(); }

  var ready = app.initialize()
    .then(function () { return app.handleRedirectPromise(); })
    .then(function (res) {
      account = (res && res.account) || app.getActiveAccount() || app.getAllAccounts()[0] || null;
      if (!account) { overlay("Signing you in with your GCSWA Microsoft account…"); return app.loginRedirect({ scopes: SCOPES }).then(function () { return new Promise(function () {}); }); }
      app.setActiveAccount(account);
      return resolveSite();
    })
    .then(function () { hideOverlay(); })
    .catch(function (e) {
      console.error(e);
      var m = String((e && (e.errorMessage || e.message)) || e);
      if (/AADSTS65001|consent/i.test(m)) overlay("Your Microsoft account needs approval to use this dashboard. Ask IT to grant admin consent for “GCSWA Regional Dashboards”, then try again.", true);
      else if (/403|accessDenied|invalid_argument/i.test(m)) overlay("You're signed in, but you don't have access to the NW Region Operations SharePoint site yet. Ask Chey to add you as a member.", true);
      else overlay("Couldn't sign you in or reach SharePoint. Check your connection and try again.", true);
      throw e;
    });

  function token() {
    return app.acquireTokenSilent({ scopes: SCOPES, account: account }).then(function (r) { return r.accessToken; })
      .catch(function (e) { if (e instanceof msal.InteractionRequiredAuthError) return app.acquireTokenRedirect({ scopes: SCOPES }); throw e; });
  }
  function graph(method, path, body) {
    return token().then(function (t) {
      return fetch(path.indexOf("http") === 0 ? path : GRAPH + path, {
        method: method,
        headers: { Authorization: "Bearer " + t, "Content-Type": "application/json", Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" },
        body: body ? JSON.stringify(body) : undefined
      });
    }).then(function (r) {
      if (r.status === 429 || r.status >= 500) throw { code: "unavailable", status: r.status };
      if (r.status === 401 || r.status === 403) throw { code: "invalid_argument", status: r.status };
      if (r.status === 404) throw { code: "not_found", status: 404 };
      if (!r.ok) return r.text().then(function (t) { throw { code: "unknown", status: r.status, detail: t }; });
      return r.status === 204 ? null : r.json();
    });
  }

  /* ---------- SharePoint lists ---------- */
  var siteId = null, LISTS = {};
  var DATA_COL = { requests: "RequestData", changes: "ChangeData", bookings: "RequestData", _config: "Data" };
  function resolveSite() {
    return graph("GET", "/sites/" + C.siteHost + ":" + C.sitePath + "?$select=id").then(function (s) {
      siteId = s.id;
      return graph("GET", "/sites/" + siteId + "/lists?$select=id,displayName&$top=500");
    }).then(function (r) {
      var byName = {}; r.value.forEach(function (l) { byName[l.displayName] = l.id; });
      Object.keys(C.lists).forEach(function (k) {
        if (!byName[C.lists[k]]) throw new Error("SharePoint list missing: " + C.lists[k]);
        LISTS[k] = byName[C.lists[k]];
      });
    });
  }
  function listKey(coll) { return coll !== "_config" && C.lists[coll] ? coll : "_config"; }

  var cache = {};   // listKey -> {loaded:bool, byPath:{path:{itemId,data}}}
  function bucket(k) { return cache[k] || (cache[k] = { loaded: false, byPath: {}, loading: null }); }
  function parse(item, k) {
    var f = item.fields || {}, raw = f[DATA_COL[k]];
    if (!raw) return null;
    try { var d = JSON.parse(raw); } catch (e) { return null; }
    var path = d.__path; if (!path) return null; delete d.__path;
    return { path: path, itemId: item.id, data: d };
  }
  function loadList(k) {
    var b = bucket(k);
    if (b.loading) return b.loading;
    var next = {};
    function page(u) {
      return graph("GET", u).then(function (r) {
        r.value.forEach(function (it) { var p = parse(it, k); if (p) next[p.path] = { itemId: p.itemId, data: p.data }; });
        if (r["@odata.nextLink"]) return page(r["@odata.nextLink"]);
      });
    }
    b.loading = ready.then(function () { return page("/sites/" + siteId + "/lists/" + LISTS[k] + "/items?$expand=fields($select=Title," + DATA_COL[k] + ")&$top=999"); }).then(function () {
      var changed = !b.loaded || JSON.stringify(b.byPath) !== JSON.stringify(next);
      b.byPath = next; b.loaded = true; b.loading = null;
      if (changed) notify(k);
    }, function (e) { b.loading = null; notifyErr(k, e); throw e; });
    return b.loading;
  }

  /* promoted columns so the lists read well in SharePoint */
  var RSTAT = { new: "New", info: "Info needed", prog: "In progress", mob: "Mobilised", done: "Demobilised", cancel: "Cancelled" };
  var BSTAT = { new: "Awaiting acceptance", info: "Info needed", prog: "Booking in progress", booked: "Booked", done: "Completed", cancel: "Cancelled" };
  function dt(v) { return /^\d{4}-\d{2}-\d{2}$/.test(v || "") ? v + "T00:00:00Z" : null; }
  function firstDate(d) {
    var a = []; if (d.flights) a.push(d.flights.outDate); if (d.accom) a.push(d.accom.checkIn); if (d.vehicle) a.push(d.vehicle.pickupDate);
    a = a.filter(Boolean).sort(); return a[0] || "";
  }
  function columns(k, path, d) {
    var id = path.split("/").slice(1).join("/");
    if (k === "requests") return {
      Title: d.ref || id,
      Status: d.status === "new" && !d.acceptedAt ? "Awaiting acceptance" : (RSTAT[d.status] || d.status || ""),
      JobNumber: d.jobNumber || "", Client: d.client || "", Site: d.site || "", PersonnelName: d.personnelName || "", Role: d.role || "",
      MobDate: dt(d.mobDate), DemobDate: dt(d.demobDate), AssignedTo: d.assignedTo || "", RequestedBy: d.requesterName || ""
    };
    if (k === "changes") return {
      Title: (d.jobNumber ? "Job " + d.jobNumber : "Change") + " – " + (d.kind || d.type || ""),
      Status: d.status || "", ChangeType: [d.type, d.kind].filter(Boolean).join(" / "), JobNumber: d.jobNumber || "", RequestedBy: d.requestedBy || ""
    };
    if (k === "bookings") return {
      Title: d.ref || id, Status: BSTAT[d.status] || d.status || "", JobNumber: d.jobNumber || "",
      Travellers: (d.travellers || []).map(function (t) { return t.name; }).filter(Boolean).join(", "),
      BookingTypes: (d.types || []).join(", "), FirstDate: dt(firstDate(d)), AssignedTo: d.assignedTo || "", RequestedBy: d.requesterName || ""
    };
    return { Title: path };
  }
  function fieldsFor(k, path, d) {
    var f = columns(k, path, d);
    var copy = JSON.parse(JSON.stringify(d)); copy.__path = path;
    f[DATA_COL[k]] = JSON.stringify(copy);
    return f;
  }
  function writeItem(k, path, data) {
    var b = bucket(k), ex = b.byPath[path], f = fieldsFor(k, path, data);
    var p = ex
      ? graph("PATCH", "/sites/" + siteId + "/lists/" + LISTS[k] + "/items/" + ex.itemId + "/fields", f).then(function () { return ex.itemId; })
      : graph("POST", "/sites/" + siteId + "/lists/" + LISTS[k] + "/items", { fields: f }).then(function (r) { return r.id; });
    return p.then(function (itemId) {
      b.byPath[path] = { itemId: itemId, data: JSON.parse(JSON.stringify(data)) };
      notify(k);
      setTimeout(function () { loadList(k).catch(function () {}); }, 1500);
    });
  }
  function freshItem(k, path) {
    var ex = bucket(k).byPath[path];
    if (!ex) return Promise.resolve(null);
    return graph("GET", "/sites/" + siteId + "/lists/" + LISTS[k] + "/items/" + ex.itemId + "?$expand=fields($select=" + DATA_COL[k] + ")")
      .then(function (it) { var p = parse(it, k); return p ? p.data : null; })
      .catch(function (e) { if (e.code === "not_found") return null; throw e; });
  }

  /* ---------- subscriptions ---------- */
  var collSubs = [], docSubs = [];
  function collDocs(coll) {
    var k = listKey(coll), pre = coll + "/", by = bucket(k).byPath;
    return Object.keys(by).filter(function (p) { return p.indexOf(pre) === 0 && p.split("/").length === 2; }).map(function (p) {
      var d = by[p].data; return { id: p.split("/")[1], data: function () { return JSON.parse(JSON.stringify(d)); } };
    });
  }
  function notify(k) {
    collSubs.forEach(function (s) { if (listKey(s.coll) === k) s.f({ docs: collDocs(s.coll), metadata: { fromCache: false } }); });
    docSubs.forEach(function (s) { if (listKey(s.path.split("/")[0]) === k) { var e = bucket(k).byPath[s.path]; s.f({ exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }); } });
  }
  function notifyErr(k, e) {
    collSubs.concat(docSubs).forEach(function (s) { var c = s.coll || s.path.split("/")[0]; if (listKey(c) === k && s.err) s.err(e); });
  }
  function watched() {
    var ks = {}; collSubs.forEach(function (s) { ks[listKey(s.coll)] = 1; }); docSubs.forEach(function (s) { ks[listKey(s.path.split("/")[0])] = 1; }); return Object.keys(ks);
  }
  function pollAll() { if (document.hidden) return; watched().forEach(function (k) { loadList(k).catch(function () {}); }); }
  setInterval(pollAll, POLL_MS);
  document.addEventListener("visibilitychange", function () { if (!document.hidden) pollAll(); });
  window.addEventListener("focus", pollAll);

  /* ---------- db API ---------- */
  function rid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 10); }
  function doc(path) {
    var coll = path.split("/")[0], k = listKey(coll);
    return {
      get: function () { return loadList(k).then(function () { var e = bucket(k).byPath[path]; return { exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }; }); },
      set: function (d) { return ready.then(function () { return (bucket(k).loaded ? null : loadList(k)); }).then(function () { return writeItem(k, path, d); }); },
      update: function (d) {
        return ready.then(function () { return bucket(k).loaded ? null : loadList(k); })
          .then(function () { return freshItem(k, path); })
          .then(function (cur) {
            if (!cur) throw { code: "not_found" };
            var merged = Object.assign(cur, JSON.parse(JSON.stringify(d)));
            Object.keys(merged).forEach(function (x) { if (merged[x] && merged[x].__delete__) delete merged[x]; });
            return writeItem(k, path, merged);
          });
      },
      delete: function () {
        var ex = bucket(k).byPath[path]; if (!ex) return Promise.resolve();
        return graph("DELETE", "/sites/" + siteId + "/lists/" + LISTS[k] + "/items/" + ex.itemId).then(function () { delete bucket(k).byPath[path]; notify(k); });
      },
      acquire: function () { return Promise.resolve({ acquired: true }); },
      release: function () { return Promise.resolve(); },
      onSnapshot: function (f, err) {
        var s = { path: path, f: f, err: err }; docSubs.push(s);
        var b = bucket(k);
        if (b.loaded) setTimeout(function () { var e = b.byPath[path]; f({ exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }); }, 0);
        else loadList(k).catch(function () {});
        return function () { docSubs.splice(docSubs.indexOf(s), 1); };
      }
    };
  }
  var db = {
    doc: doc,
    collection: function (name) {
      return {
        doc: function (id) { return doc(name + "/" + (id || rid())); },
        onSnapshot: function (f, err) {
          var s = { coll: name, f: f, err: err }; collSubs.push(s);
          var k = listKey(name), b = bucket(k);
          if (b.loaded) setTimeout(function () { f({ docs: collDocs(name), metadata: { fromCache: false } }); }, 0);
          else loadList(k).catch(function () {});
          return function () { collSubs.splice(collSubs.indexOf(s), 1); };
        }
      };
    }
  };

  /* ---------- user ---------- */
  var EDITORS = (C.editors || []).map(function (e) { return e.toLowerCase(); });
  var user = {
    id: function () { return account ? account.localAccountId || account.homeAccountId : null; },
    me: function () { return Promise.resolve(account ? { name: account.name || "", email: (account.username || "").toLowerCase() } : null); },
    can: function () { return true; },
    canEdit: function () { return !!account && EDITORS.indexOf((account.username || "").toLowerCase()) >= 0; }
  };

  /* ---------- Outlook drafts ---------- */
  var mcp = {
    callTool: function (server, tool, input) {
      if (tool !== "outlook_create_draft") return Promise.reject({ code: "not_in_manifest" });
      var rec = function (a) { return (a || []).map(function (x) { return { emailAddress: { address: x } }; }); };
      return graph("POST", "/me/messages", {
        subject: input.subject || "",
        body: { contentType: /html/i.test(input.bodyType || "") ? "HTML" : "Text", content: input.body || "" },
        toRecipients: rec(input.to), ccRecipients: rec(input.cc)
      }).then(function (m) { return { payload: { webLink: m.webLink || "" } }; })
        .catch(function (e) { if (e.code === "invalid_argument") throw { code: "not_granted" }; throw e; });
    }
  };

  /* personnel list lives in SharePoint (config/personnel), not in this public website */
  var _fetch = window.fetch.bind(window);
  window.fetch = function (u, o) {
    if (typeof u === "string" && /(^|\/)data\/personnel\.json$/.test(u)) {
      return doc("config/personnel").get().then(function (s) {
        var d = s.exists ? s.data() : { people: [] };
        return new Response(JSON.stringify(d), { status: 200, headers: { "Content-Type": "application/json" } });
      });
    }
    return _fetch(u, o);
  };

  window.claude = {
    use: function (name) {
      if (name === "db") return ready.then(function () { return db; });
      if (name === "user") return ready.then(function () { return user; });
      if (name === "mcp") return ready.then(function () { return mcp; });
      return Promise.resolve(null);
    }
  };
  window.gcsSignOut = function () { app.logoutRedirect({ account: account }); };
})();
