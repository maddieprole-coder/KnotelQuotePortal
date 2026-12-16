/* Knotel Quote Portal: script for the GitHub Pages site.
   Started from the Power Pages script (power-pages/web-files/kqp.js); this file is now edited directly.

   Each page is a plain HTML file containing <div id="kqp-app" data-view="...">. This script draws the
   header, the page and the footer, signs people in with an emailed code, and talks to two Power
   Automate flows ("When an HTTP request is received"), which read and write the SharePoint lists.

   SETUP: paste the two flows' HTTP URLs into FLOWS below. While either is blank the portal runs in
   DEMO MODE: sample data saved in this browser, any email can sign in, and no flows are called. */
(function () {
  "use strict";

  // ======================= CONFIG =======================
  var FLOWS = {
    signIn: "https://defaultd4c3fb1c987e45e8a44f3d23ddab0b.8b.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/20/workflows/487f49192a924406a9c72f0fb81275f9/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=-4cXXUqMw_IF_hljxZDHqs7vbt9iQcRAc3p9gjveC5w",
    api: "https://defaultd4c3fb1c987e45e8a44f3d23ddab0b.8b.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/04/workflows/951e55d9b55d49d186d4c50944e7bafa/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=rARVkEs1qc7z9SXEqQMSvvfY3DBzdY4ZsQf3BY79-7s"
  };
  var PAGES = { home: "index.html", request: "request.html", quotes: "my-quotes.html", manage: "manage-quotes.html",
                hq: "head-office.html", signIn: "sign-in.html" };
  var IMG = { logo: "assets/img/kqp-logo.webp", swirl: "assets/img/kqp-swirl.webp", lobby: "assets/img/kqp-lobby.webp" };
  var SERVICES = [
    { id: "office-deep-clean", name: "Office deep clean", desc: "A full deep clean for your office space.", top: true, icon: "sparkle" },
    { id: "events",            name: "Events",            desc: "Cleaning and support for events at your site.", top: true, icon: "event" },
    { id: "window-cleaning",   name: "Window cleaning",   desc: "Window cleaning for your site.", top: true, icon: "window" },
    { id: "carpet-cleaning",   name: "Carpet cleaning",   desc: "Carpet cleaning for your site.", top: true, icon: "carpet" },
    { id: "other",             name: "Other",             desc: "Anything else you need for your site.", top: true, icon: "plus" },
    { id: "office-cleaning",   name: "Regular office cleaning",      icon: "broom" },
    { id: "washroom",          name: "Washroom services",            icon: "drop" },
    { id: "waste",             name: "Recycling & waste management", icon: "recycle" },
    { id: "pest-control",      name: "Pest control",                 icon: "shield" }
  ];
  // Must match the Title column of the "KQP Sites" SharePoint list.
  var SITES = [
    "Demo site",
    "1 Marsden St, Manc",
    "101 New Cavendish",
    "15 Hatfields",
    "18-20 Farringdon",
    "2 Pear tree Court",
    "2-4 Great Titch St",
    "23-31 Great Titchfield",
    "30 Little Russell",
    "33 Charlotte St",
    "33 Soho Sq",
    "45 Church St, Birm",
    "7 Noel St",
    "Bowling green lane",
    "Eldon House",
    "Exchange Square",
    "Fitzroy 6 Mortimer St",
    "Gilray House",
    "Hallmark",
    "Hylo",
    "Kings Hill",
    "Little Portland St",
    "Marlow House",
    "Mosaic Building",
    "Old Sessions House",
    "One Lackington",
    "Percy House",
    "Toronto Sq Leeds",
    "Vincent St, Glasgow",
    "Wingate"
  ];
  var FREQUENCIES = ["One-off", "Daily", "Weekly", "Fortnightly", "Monthly", "Not sure"];
  // Must match the choices of the Status column in the "KQP Quotes" list.
  var STATUSES = [
    { id: "Submitted",           css: "submitted", step: 0 },
    { id: "Priced",              css: "priced",    step: 1 },
    { id: "Sent to head office", css: "sent",      step: 2 },
    { id: "Quote issued",        css: "issued",    step: 3 },
    { id: "Accepted",            css: "accepted",  step: 4 },
    { id: "Booked",              css: "booked",    step: 5 },
    { id: "Completed",           css: "completed", step: 6 },
    { id: "Invoiced",            css: "invoiced",  step: 7 }
  ];
  // ======================================================

  var DEMO = Object.keys(FLOWS).some(function (k) { return !FLOWS[k]; });

  // ---------- session (set by the sign-in page) ----------
  var SK = "kqp.session.v1";
  function readSession() {
    var x; try { x = JSON.parse(localStorage.getItem(SK)); } catch (e) { x = null; }
    if (!x || !x.token || !x.user || new Date(x.expires) <= new Date()) { localStorage.removeItem(SK); return null; }
    return x;
  }
  // Every account signed in on this browser, so people with more than one role can switch without signing in again.
  var AK = "kqp.accounts.v1";
  function readAccounts() {
    var a; try { a = JSON.parse(localStorage.getItem(AK)); } catch (e) { a = null; }
    a = a && typeof a === "object" ? a : {};
    Object.keys(a).forEach(function (k) { var x = a[k]; if (!x || !x.token || !x.user || new Date(x.expires) <= new Date()) delete a[k]; });
    localStorage.setItem(AK, JSON.stringify(a)); return a;
  }
  function saveAccount(x) { var a = readAccounts(); a[String(x.user.email || "").toLowerCase()] = x; localStorage.setItem(AK, JSON.stringify(a)); }
  function dropAccount(email) { var a = readAccounts(); delete a[String(email || "").toLowerCase()]; localStorage.setItem(AK, JSON.stringify(a)); }
  function roleOf(r) { r = String(r || "").toLowerCase(); return r.indexOf("head") > -1 || r === "hq" ? "hq" : r.indexOf("manager") > -1 ? "manager" : "client"; }
  var SESSION = readSession();
  var USER = SESSION ? (function (u) {
    var name = u.name || u.email || "";
    return { name: name, first: name.split(" ")[0] || "there", email: u.email || "", phone: u.phone || "", company: u.company || "", role: roleOf(u.role) };
  })(SESSION.user) : null;
  if (SESSION) saveAccount(SESSION);
  var TK = "kqp.testkey.v1";
  (function () {
    var q = new URLSearchParams(location.search), k = q.get("testkey");
    if (k === null) return;
    if (k === "off" || !k) localStorage.removeItem(TK); else localStorage.setItem(TK, k);
    q.delete("testkey"); history.replaceState(null, "", location.pathname + (String(q) ? "?" + q : "") + location.hash);
  })();
  var TEST_KEY = localStorage.getItem(TK) || "";
  var ACCOUNTS = readAccounts();
  var roleName = function (r) { return r === "hq" ? "Head office" : r === "manager" ? "Site manager" : "Client"; };
  var homeFor = function (u) { return !u ? "index.html" : u.role === "hq" ? PAGES.hq : u.role === "manager" ? PAGES.manage : PAGES.home; };

  // ---------- header and footer (on every page) ----------
  (function chrome() {
    var e = function (x) { return String(x == null ? "" : x).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); };
    var links = !USER ? [[PAGES.signIn, "Sign in"]] : USER.role === "hq" ? [[PAGES.hq, "All quotes"], [PAGES.hq + "?tab=invoice", "Invoices"]] : USER.role === "manager" ? [[PAGES.manage, "Requests to price"], [PAGES.manage + "?tab=jobs", "Jobs"]]
      : [[PAGES.home, "Home"], [PAGES.request, "Request a quote"], [PAGES.quotes, "My quotes"]];
    var nav = links.map(function (l) { return '<a href="' + l[0] + '">' + l[1] + "</a>"; }).join("");
    var initials = USER ? USER.name.split(/\s+/).filter(Boolean).slice(0, 2).map(function (w) { return w[0].toUpperCase(); }).join("") : "";
    var head = document.getElementById("kq-header");
    if (head) head.innerHTML = '<div class="kqp"><header class="site-head"><div class="wrap">' +
      '<a class="brand" href="' + homeFor(USER) + '" aria-label="Knotel Quote Portal home"><img src="' + IMG.logo + '" alt="Key Enviro Solutions"><span class="x" aria-hidden="true"></span><span class="kn">Knotel<small>Quote Portal</small></span></a>' +
      (USER ? '<button class="menu-toggle" aria-label="Menu" aria-expanded="false" data-kq="menu"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true"><path d="M3 6h18M3 12h18M3 18h18"/></svg></button>' +
        '<nav class="kq-nav" id="kq-nav" aria-label="Main">' + nav + "</nav>" +
        '<div class="user"><button class="user-btn" data-kq="user" aria-haspopup="true" aria-expanded="false"><span class="avatar">' + e(initials) + '</span><span class="nm">' + e(USER.first) + "</span></button>" +
        '<div class="user-menu" id="kq-umenu" hidden><div class="who">' + e(USER.name) + "<span>" + (USER.role === "hq" ? "Head office" : USER.role === "manager" ? "Site manager" : "Client") + " · " + e(USER.email) + "</span></div>" +
        Object.keys(ACCOUNTS).filter(function (k) { return k !== USER.email.toLowerCase(); }).map(function (k) {
          var u = ACCOUNTS[k].user; return '<a href="#" data-switch="' + e(k) + '" class="um-link">Switch to ' + e(roleName(roleOf(u.role))) + "<span>" + e(u.email) + "</span></a>"; }).join("") +
        '<a href="' + PAGES.signIn + '?add=1" class="um-link">Sign in to another account</a>' +
        '<a href="#" data-act="signout" class="um-link">Sign out</a></div></div>'
      : '<nav class="kq-nav" style="display:flex" aria-label="Main">' + nav + "</nav>") +
      "</div></header></div>";
    var foot = document.getElementById("kq-footer");
    if (foot) foot.innerHTML = '<div class="kqp"><footer class="site-foot"><div class="wrap"><div class="top">' +
      '<div><span class="brand"><img src="' + IMG.logo + '" alt="Key Enviro Solutions"></span><p class="tag">Facilities management and commercial cleaning for Knotel sites, quoted and tracked in one place.</p></div>' +
      "<div><h4>Portal</h4><ul>" + links.map(function (l) { return '<li><a href="' + l[0] + '">' + l[1] + "</a></li>"; }).join("") + "</ul></div>" +
      "<div><h4>Help</h4><ul><li>Questions about a quote? Contact your Knotel site team.</li></ul></div></div>" +
      '<div class="bottom"><span>Knotel Quote Portal · Key Enviro Solutions</span><span>&copy; ' + new Date().getFullYear() + "</span></div></div></footer></div>";

    var keys = Object.keys(ACCOUNTS);
    if (TEST_KEY || (USER && keys.length > 1)) {
      var bar = document.createElement("div"); bar.className = "kqp";
      bar.innerHTML = '<nav class="role-tab" aria-label="Switch role"><span class="rt-l">' + (TEST_KEY ? "Test · view as" : "View as") + "</span>" +
        (TEST_KEY ? [["client", "Client"], ["manager", "Site manager"], ["hq", "Head office"]].map(function (r) {
            return '<button type="button" data-test-role="' + r[1] + '"' + (USER && USER.role === r[0] ? ' aria-current="true"' : "") + ">" + r[1] + "</button>"; }).join("") +
            '<button type="button" data-test-off title="Turn off test mode in this browser" aria-label="Turn off test mode">×</button>'
          : keys.map(function (k) { var u = ACCOUNTS[k].user, cur = k === USER.email.toLowerCase();
              return '<button type="button" data-switch="' + e(k) + '"' + (cur ? ' aria-current="true"' : "") + ' title="' + e(u.email) + '">' + e(roleName(roleOf(u.role))) + "</button>"; }).join("") +
            '<a href="' + PAGES.signIn + '?add=1" title="Sign in to another account" aria-label="Sign in to another account">+</a>') + "</nav>";
      document.body.appendChild(bar); document.body.style.paddingBottom = "76px";
    }
    var useAccount = function (x) { saveAccount(x); localStorage.setItem(SK, JSON.stringify(x)); location.href = homeFor({ role: roleOf(x.user.role) }); };
    document.addEventListener("click", function (ev) {
      if (ev.target.closest("[data-test-off]")) { localStorage.removeItem(TK); location.reload(); return; }
      var t = ev.target.closest("[data-test-role]");
      if (t) {
        var want = roleOf(t.dataset.testRole), have = readAccounts();
        var k = Object.keys(have).filter(function (k) { return roleOf(have[k].user.role) === want; })[0];
        if (k) { useAccount(have[k]); return; }
        t.disabled = true; t.textContent = "Signing in…";
        testSignIn(t.dataset.testRole).then(useAccount).catch(function (err) { alert(err.message); location.reload(); });
        return;
      }
      var b = ev.target.closest("[data-switch]"); if (!b) return; ev.preventDefault();
      var x = readAccounts()[b.dataset.switch];
      if (!x) { location.href = PAGES.signIn + "?add=1"; return; }
      localStorage.setItem(SK, JSON.stringify(x)); location.href = homeFor({ role: roleOf(x.user.role) });
    });

    var here = location.pathname.replace(/index\.html$/, "").replace(/\/+$/, "").toLowerCase();
    Array.prototype.forEach.call(document.querySelectorAll(".kq-nav a"), function (a) {
      if (a.pathname.replace(/index\.html$/, "").replace(/\/+$/, "").toLowerCase() === here) a.setAttribute("aria-current", "page");
    });
    var menu = document.querySelector('[data-kq="menu"]'), navEl = document.getElementById("kq-nav");
    var ub = document.querySelector('[data-kq="user"]'), um = document.getElementById("kq-umenu");
    if (menu && navEl) menu.addEventListener("click", function () { var o = navEl.classList.toggle("open"); menu.setAttribute("aria-expanded", String(o)); });
    if (ub && um) {
      ub.addEventListener("click", function (ev) { ev.stopPropagation(); um.hidden = !um.hidden; ub.setAttribute("aria-expanded", String(!um.hidden)); });
      document.addEventListener("click", function (ev) { if (!ev.target.closest(".user")) { um.hidden = true; ub.setAttribute("aria-expanded", "false"); } });
      document.addEventListener("keydown", function (ev) { if (ev.key === "Escape" && !um.hidden) { um.hidden = true; ub.focus(); } });
    }
  })();

  var root = document.getElementById("kqp-app");
  if (!root) return;
  document.body.classList.add("kqp-body");
  var D = root.dataset;

  // ---------- helpers ----------
  var $ = function (s, el) { return (el || document).querySelector(s); };
  var $$ = function (s, el) { return Array.prototype.slice.call((el || document).querySelectorAll(s)); };
  var esc = function (s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); };
  var svcById = function (id) { return SERVICES.filter(function (s) { return s.id === id; })[0]; };
  var atHO = function (r) { return statusOf(r.status).step >= 2; };   // priced and sent on: the price is locked
  var is = function () { var a = arguments; return function (r) { return Array.prototype.indexOf.call(a, r.status) >= 0; }; };
  var statusOf = function (s) { return STATUSES.filter(function (x) { return x.id === s; })[0] || STATUSES[0]; };
  var hasPrice = function (q) { return q.price !== null && q.price !== undefined && q.price !== "" && !isNaN(+q.price); };
  var money = function (n) { return new Intl.NumberFormat("en-GB", { style: "currency", currency: "GBP" }).format(+n); };
  var moneyShort = function (n) { return money(n).replace(/\.00$/, ""); };
  var isHourly = function (q) { return q.priceType === "Hourly"; };
  var hasParts = function (q) { return isHourly(q) && +q.hours > 0 && +q.operatives > 0 && +q.rate > 0; };
  var plural = function (n, w) { return n + " " + w + (+n === 1 ? "" : "s"); };
  var partsText = function (q) { return plural(q.operatives, "operative") + " × " + plural(q.hours, "hour") + " at " + money(q.rate) + " per hour"; };
  var priceText = function (q) { return money(q.price) + (hasParts(q) ? " (" + partsText(q) + ")" : isHourly(q) ? " per hour" : ""); };
  var jobText = function (q) {
    if (!q.jobDate) return "";
    var d = new Date(q.jobDate + "T00:00"), day = isNaN(d) ? q.jobDate : d.toLocaleDateString("en-GB", { weekday: "short", day: "numeric", month: "long", year: "numeric" });
    return day + (q.jobStart ? ", " + q.jobStart + (q.jobEnd ? "–" + q.jobEnd : "") : "");
  };
  var fixedTotal = function (rows) { return rows.reduce(function (a, r) { return a + (isHourly(r) && !hasParts(r) ? 0 : +r.price || 0); }, 0); };
  var fmtDate = function (v, long) {
    if (!v) return ""; var d = new Date(String(v).length === 10 ? v + "T00:00" : v);
    return isNaN(d) ? String(v) : d.toLocaleDateString("en-GB", long ? { day: "numeric", month: "long", year: "numeric" } : { day: "numeric", month: "short", year: "numeric" });
  };
  var fmtTime = function (v) { var d = new Date(v); return isNaN(d) ? "" : d.toLocaleDateString("en-GB", { day: "numeric", month: "short" }) + ", " + d.toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" }); };
  var todayISO = function () { var d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
  var params = new URLSearchParams(location.search);
  var link = function (page, ref) { return PAGES[page] + (ref ? "?ref=" + encodeURIComponent(ref) : ""); };

  var P = {
    upload: '<path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 15v5h16v-5"/>',
    file: '<path d="M6 2h8l4 4v16H6z"/><path d="M14 2v4h4"/>',
    sparkle: '<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8z"/><path d="M5 3l.6 1.4L7 5l-1.4.6L5 7l-.6-1.4L3 5l1.4-.6z"/>',
    event: '<rect x="3" y="5" width="18" height="16"/><path d="M3 10h18M8 3v4M16 3v4"/><path d="M12 13l1 2.2 2.4.3-1.8 1.6.5 2.4-2.1-1.2-2.1 1.2.5-2.4-1.8-1.6 2.4-.3z"/>',
    window: '<rect x="4" y="3" width="16" height="18"/><path d="M12 3v18M4 12h16"/><path d="M7 7l2-2M15 15l2-2"/>',
    carpet: '<rect x="4" y="5" width="16" height="14"/><rect x="7" y="8" width="10" height="8"/><path d="M4 7H2M4 10H2M4 13H2M4 16H2M20 7h2M20 10h2M20 13h2M20 16h2"/>',
    plus: '<circle cx="12" cy="12" r="9"/><path d="M12 8v8M8 12h8"/>',
    broom: '<path d="M14 3l-4 9"/><path d="M6 12h8l2 9H4z"/><path d="M8 16v5M12 16v5"/>',
    drop: '<path d="M12 3s6 6.5 6 11a6 6 0 01-12 0c0-4.5 6-11 6-11z"/>',
    recycle: '<path d="M7 19H4l3-5M17 19h3l-3-5M9 5l3-2 3 5"/><path d="M7 14l2.5-4.5M17 14l-2.5-4.5M8 19h8"/>',
    shield: '<path d="M12 3l8 3v6c0 4.5-3.4 8-8 9-4.6-1-8-4.5-8-9V6z"/><path d="M9 12l2 2 4-4"/>',
    arrow: '<path d="M4 12h16M14 6l6 6-6 6"/>', back: '<path d="M20 12H4M10 6l-6 6 6 6"/>',
    search: '<circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/>', lock: '<rect x="5" y="11" width="14" height="10"/><path d="M8 11V7a4 4 0 018 0v4"/>',
    check: '<path d="M5 12l5 5L20 7"/>', chev: '<path d="M9 6l6 6-6 6"/>'
  };
  var icon = function (n, cls) { return '<svg class="' + (cls || "") + '" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="square" aria-hidden="true">' + (P[n] || "") + "</svg>"; };

  var toastEl = document.createElement("div"); toastEl.className = "kq-toast"; toastEl.setAttribute("role", "status"); toastEl.setAttribute("aria-live", "polite");
  var toastWrap = document.createElement("div"); toastWrap.className = "kqp"; toastWrap.appendChild(toastEl); document.body.appendChild(toastWrap);
  function toast(msg) { toastEl.textContent = msg; toastEl.classList.add("show"); clearTimeout(toast.t); toast.t = setTimeout(function () { toastEl.classList.remove("show"); }, 3000); }

  // ---------- data: flows ----------
  function post(url, body) {
    // The flow's HTTP trigger only accepts JSON.
    return fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) })
      .catch(function () { throw new Error("Couldn't reach the server. Check your connection and try again."); })
      .then(function (r) {
        return r.text().then(function (t) {
          var out = {}; try { out = t ? JSON.parse(t) : {}; } catch (e) { out = null; }
          if (out && String(out.ok).toLowerCase() === "false") {
            if (out.code === "signin") { dropAccount(USER && USER.email); localStorage.removeItem(SK); location.href = PAGES.signIn + "?next=" + encodeURIComponent(location.pathname.split("/").pop() + location.search); }
            throw new Error(out.message || "That didn't work. Please try again.");
          }
          if (!r.ok) throw new Error("The server returned an error (" + r.status + (out && out.error && out.error.message ? ": " + out.error.message : "") + "). Please try again.");
          if (!out) throw new Error("The server's reply couldn't be read.");
          return out;
        });
      });
  }
  function callFlow(action, inputs) {
    var body = { action: action, token: SESSION ? SESSION.token : "" };
    Object.keys(inputs || {}).forEach(function (k) { body[k] = inputs[k]; });
    return post(FLOWS.api, body);
  }
  function readQuotes(out) {
    var v = out && (out.quotes !== undefined ? out.quotes : out);
    if (typeof v === "string") { try { v = v ? JSON.parse(v) : []; } catch (e) { throw new Error("The list of quotes couldn't be read."); } }
    if (!Array.isArray(v)) throw new Error("The flow didn't return a list of quotes.");
    return v.map(norm);
  }
  function norm(q) {
    var o = {}; Object.keys(q).forEach(function (k) { o[k] = q[k]; });
    if (o.status && typeof o.status === "object") o.status = o.status.Value || o.status.value || "";
    o.status = o.status || "Submitted";
    if (!hasPrice(o)) o.price = null; else o.price = +o.price;
    if (o.priceType && typeof o.priceType === "object") o.priceType = o.priceType.Value || o.priceType.value || "";
    o.priceType = /hour/i.test(o.priceType || "") ? "Hourly" : "Fixed";
    ["rate", "hours", "operatives"].forEach(function (k) { o[k] = o[k] === "" || o[k] == null || isNaN(+o[k]) ? null : +o[k]; });
    return o;
  }

  // ---------- data: demo (no flows configured) ----------
  var LS = "kqp.demo.quotes.v1";
  function demoSeed() {
    var ago = function (d, h) { var x = new Date(); x.setDate(x.getDate() - d); x.setHours(h || 10, 12, 0, 0); return x.toISOString(); };
    var ahead = function (d) { var x = new Date(); x.setDate(x.getDate() + d); return x.toISOString().slice(0, 10); };
    var c = USER && USER.role === "client" ? USER : { name: "Jo Smith", email: "jo.smith@acme.co.uk", phone: "020 7946 0123", company: "Acme Ltd" };
    var b = { contactName: c.name, email: c.email, phone: c.phone, company: c.company, accessNotes: "", outOfHours: "No", areaSqFt: "", price: null };
    var mk = function (o) { var r = {}; Object.keys(b).forEach(function (k) { r[k] = b[k]; }); Object.keys(o).forEach(function (k) { r[k] = o[k]; }); return r; };
    return [
      mk({ ref: "KQ-1046", serviceCode: "office-deep-clean", service: "Office deep clean", site: "Old Sessions House", frequency: "One-off", startDate: ahead(18), areaSqFt: "6500", outOfHours: "Yes",
           accessNotes: "After 6pm only. Ask reception for passes.", description: "Full deep clean of floors 2 and 3 ahead of a client visit, including kitchens, meeting rooms and all hard floors.", status: "Submitted", submittedOn: ago(0, 9) }),
      mk({ ref: "KQ-1043", serviceCode: "window-cleaning", service: "Window cleaning", site: "Hylo", frequency: "Monthly", startDate: ahead(9), description: "Monthly internal and external window clean across floors 1 to 4.", status: "Submitted", submittedOn: ago(3) }),
      mk({ ref: "KQ-1039", serviceCode: "events", service: "Events", site: "Old Sessions House", frequency: "One-off", startDate: ahead(6), description: "Clean-up before and after a 120-person evening event in the ground-floor lounge.",
           status: "Priced", price: 640, managerNotes: "Two staff on the night plus a morning reset.", pricedBy: "Sam Patel", submittedOn: ago(8), pricedOn: ago(6, 14) }),
      mk({ ref: "KQ-1031", serviceCode: "carpet-cleaning", service: "Carpet cleaning", site: "Hylo", frequency: "One-off", startDate: ahead(-4), areaSqFt: "3200", description: "Hot-water extraction clean of all carpeted areas on floor 2.",
           status: "Sent to head office", price: 1850, managerNotes: "Includes stain treatment and fast-dry. Two-night job.", pricedBy: "Sam Patel", submittedOn: ago(21), pricedOn: ago(19, 11), sentOn: ago(18, 16) })
    ];
  }
  function demoAll() { var q; try { q = JSON.parse(localStorage.getItem(LS)); } catch (e) { q = null; } if (!Array.isArray(q)) { q = demoSeed(); localStorage.setItem(LS, JSON.stringify(q)); } return q; }
  function demoSave(q) { localStorage.setItem(LS, JSON.stringify(q)); }
  var wait = function (v) { return new Promise(function (r) { setTimeout(function () { r(v); }, 450); }); };

  var api = {
    submit: function (d) {
      if (!DEMO) return callFlow("submit", d).then(function (o) { return o.reference || o.Reference || "Received"; });
      var all = demoAll(), ref = "KQ-" + (Math.max.apply(null, [1046].concat(all.map(function (q) { return parseInt(String(q.ref).replace(/\D/g, ""), 10) || 0; }))) + 1);
      var q = norm(Object.assign({}, d, { ref: ref, email: USER.email, status: "Submitted", submittedOn: new Date().toISOString(), price: null }));
      all.unshift(q); demoSave(all); return wait(ref);
    },
    myQuotes: function () { return DEMO ? wait(demoAll()) : callFlow("myQuotes").then(readQuotes); },
    managerQuotes: function () { return DEMO ? wait(demoAll()) : callFlow("managerQuotes").then(readQuotes); },
    allQuotes: function () { return DEMO ? wait(demoAll()) : callFlow("allQuotes").then(readQuotes); },
    priceQuote: function (ref, price, notes, action, priceType, parts) {
      parts = priceType === "Hourly" && parts ? parts : { rate: null, hours: null, operatives: null };
      if (!DEMO) return callFlow("priceQuote", { reference: ref, price: String(price), priceType: priceType, notes: notes, mode: action,
        rate: parts.rate == null ? "" : String(parts.rate), hours: parts.hours == null ? "" : String(parts.hours), operatives: parts.operatives == null ? "" : String(parts.operatives) });
      var all = demoAll(), q = all.filter(function (x) { return x.ref === ref; })[0], now = new Date().toISOString();
      if (!q) return Promise.reject(new Error("Quote not found."));
      if (atHO(q)) return Promise.reject(new Error("This quote has already been sent to head office, so its price is locked."));
      q.price = price; q.priceType = priceType; q.rate = parts.rate; q.hours = parts.hours; q.operatives = parts.operatives; q.managerNotes = notes; q.pricedBy = USER.name; if (q.status === "Submitted" || !q.pricedOn) q.pricedOn = now;
      q.status = action === "send" ? "Sent to head office" : "Priced"; if (action === "send") q.sentOn = now;
      demoSave(all); return wait({ ok: "true" });
    },
    acceptQuote: function (ref) { return step(ref, "acceptQuote", {}, ["Quote issued"], function (q, now) { q.status = "Accepted"; q.acceptedOn = now; }); },
    bookJob: function (ref, job) {
      return step(ref, "bookJob", job, ["Accepted", "Booked"], function (q, now) { q.status = "Booked"; q.jobDate = job.jobDate; q.jobStart = job.jobStart; q.jobEnd = job.jobEnd; q.bookedOn = now; });
    },
    completeJob: function (ref) { return step(ref, "completeJob", {}, ["Booked"], function (q, now) { q.status = "Completed"; q.completedOn = now; }); },
    markInvoiced: function (ref) { return step(ref, "markInvoiced", {}, ["Completed"], function (q, now) { q.status = "Invoiced"; q.invoicedOn = now; q.invoicedBy = USER.name; }); },
    issueQuote: function (ref, mail) {
      if (!DEMO) return callFlow("issueQuote", { reference: ref, quoteNumber: mail.quoteNumber, subject: mail.subject, message: mail.message, fileName: mail.fileName, fileContent: mail.fileContent });
      var all = demoAll(), q = all.filter(function (x) { return x.ref === ref; })[0];
      if (!q || q.status !== "Sent to head office") return Promise.reject(new Error("Only quotes sent to head office can be issued."));
      q.status = "Quote issued"; q.quoteNumber = mail.quoteNumber; q.issuedOn = new Date().toISOString(); q.issuedBy = USER.name; q.issuedFile = q.ref + "." + mail.fileName.split(".").pop().toLowerCase();
      demoSave(all); return wait({ ok: "true" });
    }
  };

  // one step of the job: the flow in live mode, local data in demo mode
  function step(ref, action, inputs, from, apply) {
    if (!DEMO) return callFlow(action, Object.assign({ reference: ref }, inputs));
    var all = demoAll(), q = all.filter(function (x) { return x.ref === ref; })[0];
    if (!q || from.indexOf(q.status) < 0) return Promise.reject(new Error("This can't be done at this stage."));
    apply(q, new Date().toISOString()); demoSave(all); return wait({ ok: "true" });
  }

  function testSignIn(role) {
    if (DEMO) {
      var em = { "Client": "jo.smith@example.com", "Site manager": "sam.manager@example.com", "Head office": "alex.headoffice@example.com" }[role];
      return auth.verify("demo-test", "123456", em).then(function (o) { return { token: o.token, expires: o.expires, user: o.user }; });
    }
    return post(FLOWS.signIn, { action: "testSignIn", testKey: TEST_KEY, role: role }).then(function (o) { return { token: o.token, expires: o.expires, user: o.user }; });
  }

  var auth = {
    start: function (email) {
      if (DEMO) return wait({ ok: true, session: "demo-" + Date.now() });
      return post(FLOWS.signIn, { action: "start", email: email });
    },
    verify: function (session, code, email) {
      if (DEMO) {
        if (code !== "123456") return wait(null).then(function () { throw new Error("That code isn't right. Check the email and try again."); });
        var r = /head|hq/i.test(email) ? "Head office" : /manager/i.test(email) ? "Site manager" : "Client";
        var nm = email.split("@")[0].replace(/[._-]+/g, " ").replace(/\b\w/g, function (c) { return c.toUpperCase(); });
        return wait({ ok: true, token: session, expires: new Date(Date.now() + 12 * 3600e3).toISOString(),
          user: { email: email, name: nm, role: r, company: r === "Client" ? "Sample Ltd" : "Key Enviro Solutions", phone: "" } });
      }
      return post(FLOWS.signIn, { action: "verify", session: session, code: code });
    },
    signOut: function () {
      if (DEMO || !SESSION) return Promise.resolve();
      return post(FLOWS.signIn, { action: "signout", session: SESSION.token }).catch(function () {});
    }
  };

  // ---------- shared pieces ----------
  function demoBanner() {
    return DEMO ? '<div class="proto">Demo mode: sample data saved in this browser. The flows aren\'t connected yet, and any email can sign in with the code 123456. <button class="link" data-act="reset" style="font-size:12px">Reset demo data</button></div>' : "";
  }
  function pageHead(o) {
    return '<section class="page-head on-dark"><img class="swirl" src="' + IMG.swirl + '" alt="">' +
      '<div class="wrap">' + (o.crumb ? '<div class="crumb">' + o.crumb + "</div>" : "") +
      '<div class="kq-row"><div><p class="eyebrow">' + o.eyebrow + '</p><h1 class="kq-display">' + o.title + "</h1>" + (o.intro ? "<p>" + o.intro + "</p>" : "") + "</div>" + (o.right || "") + "</div>" +
      (o.kpis ? '<div class="kpis">' + o.kpis.map(function (k) { return '<div><div class="k">' + esc(k[0]) + '</div><div class="v ' + (k[2] || "") + '">' + esc(k[1]) + "</div></div>"; }).join("") + "</div>" : "") +
      "</div></section>";
  }
  function loading() { return '<div class="wrap kq-loading" aria-label="Loading"><div class="kq-skel"></div><div class="kq-skel"></div><div class="kq-skel"></div></div>'; }
  function failBox(err, retry) {
    return '<div class="wrap"><div class="kq-alert" role="alert" style="margin:40px 0 96px"><strong>Something went wrong.</strong> ' + esc(err.message || err) +
      (retry ? ' <div style="margin-top:14px"><button class="btn btn-line btn-sm" data-act="retry">Try again</button></div>' : "") + "</div></div>";
  }
  function setMain(html) { root.innerHTML = demoBanner() + html; }

  // ---------- views ----------
  function viewSignedOut() {
    setMain(
      '<section class="hero on-dark" style="background-image:url(\'' + IMG.lobby + '\')"><img class="swirl" src="' + IMG.swirl + '" alt="">' +
      '<div class="wrap"><p class="eyebrow">Knotel Quote Portal</p><h1 class="kq-display">Request services for your site, <em>quoted and tracked</em> in one place.</h1>' +
      '<p class="lead">Sign in to request cleaning and facilities services at your Knotel site and follow every quote from request to price.</p>' +
      '<div class="actions"><a class="btn btn-gold" href="' + PAGES.signIn + '">Sign in ' + icon("arrow") + '</a></div>' +
      '<p style="margin:22px 0 0;color:rgba(255,255,255,.7);font-size:14px">New here? Ask your Knotel site team to add your email address to the portal.</p></div></section>');
  }

  function viewSignIn() {
    var next = params.get("next") || "";
    if (!/^[a-z0-9-]+\.html(\?[^#]*)?$/i.test(next)) next = "";
    var adding = params.get("add") === "1";
    if (USER && !adding) { location.replace(next || homeFor(USER)); return; }
    var sid = "", email = "";
    root.innerHTML = '<div class="auth"><section class="auth-art on-dark" style="background-image:url(\'' + IMG.lobby + '\')"><a class="brand" href="' + PAGES.home + '" aria-label="Knotel Quote Portal home"><img src="' + IMG.logo + '" alt="Key Enviro Solutions"><span class="x" aria-hidden="true"></span><span class="kn">Knotel<small>Quote Portal</small></span></a><div>' +
      '<p class="eyebrow">Knotel Quote Portal</p><h1 class="kq-display">Request services for your site, <em>quoted and tracked</em> in one place.</h1>' +
      "<p>Request cleaning and facilities services at your Knotel site and follow every quote from request to price.</p></div>" +
      '<img class="swirl" src="' + IMG.swirl + '" alt=""></section>' +
      '<section class="auth-panel"><div class="auth-card"><h2 class="kq-display" id="a-h" tabindex="-1">Sign in</h2>' +
      '<p class="muted" id="a-intro" style="margin:0 0 26px">' + (adding && USER ? "Sign in to another account. You'll stay signed in as " + esc(USER.email) + " too, and can switch between them." : "Enter your email and we\'ll send you a 6-digit code. No password needed.") + "</p>" +
      '<div class="kq-alert" id="a-alert" role="alert" hidden></div>' +
      '<form id="a-form" novalidate>' +
      '<div class="field" id="a-email-w"><label for="a-email">Email</label><input class="input" id="a-email" type="email" autocomplete="email" inputmode="email"><div class="err" data-err="email"></div></div>' +
      '<div class="field" id="a-code-w" hidden><label for="a-code">6-digit code</label><input class="input" id="a-code" autocomplete="one-time-code" inputmode="numeric" maxlength="6" style="letter-spacing:.3em;font-size:22px"><div class="err" data-err="code"></div></div>' +
      '<button class="btn btn-gold btn-block" id="a-go" type="submit">Email me a code ' + icon("arrow") + "</button>" +
      '<p style="margin:18px 0 0;font-size:14px" id="a-again" hidden><button type="button" class="link" data-act="again">Use a different email</button> · <button type="button" class="link" data-act="resend">Send a new code</button></p>' +
      "</form>" +
      (DEMO ? '<div class="demo-as"><p><strong style="color:var(--ink)">Demo mode:</strong> any email works and the code is <strong style="color:var(--ink)">123456</strong>. Or sign in as</p>' +
        '<div style="display:flex;flex-wrap:wrap;gap:8px"><button class="chip" data-as="jo.smith@example.com">Client</button><button class="chip" data-as="sam.manager@example.com">Site manager</button><button class="chip" data-as="alex.headoffice@example.com">Head office</button></div></div>' : "") +
      "</div></section></div>";
    var f = $("#a-form"), go = $("#a-go"), alertEl = $("#a-alert");
    var fail = function (m) { alertEl.textContent = m; alertEl.hidden = false; };
    var busy = function (on, label) { go.disabled = on; if (label) go.innerHTML = label; };
    var codeStep = function () {
      $("#a-email-w").hidden = true; $("#a-code-w").hidden = false; $("#a-again").hidden = false;
      $("#a-h").textContent = "Check your email";
      $("#a-intro").innerHTML = "If <strong>" + esc(email) + "</strong> has access to the portal, we've sent it a 6-digit code. It works for 10 minutes.";
      busy(false, "Sign in " + icon("arrow")); $("#a-code").value = ""; $("#a-code").focus();
    };
    var send = function () {
      alertEl.hidden = true; busy(true, "Sending…");
      return auth.start(email).then(function (o) { sid = o.session || ""; codeStep(); })
        .catch(function (err) { busy(false, "Email me a code " + icon("arrow")); fail(err.message); });
    };
    var finish = function (o) {
      var x = { token: o.token || sid, expires: o.expires, user: o.user };
      localStorage.setItem(SK, JSON.stringify(x)); saveAccount(x);
      location.replace(next || homeFor({ role: roleOf(o.user && o.user.role) }));
    };
    f.onsubmit = function (ev) {
      ev.preventDefault(); $$(".err", f).forEach(function (x) { x.textContent = ""; });
      if (!sid) {
        email = $("#a-email").value.trim().toLowerCase();
        if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { $('[data-err="email"]').textContent = "Enter your email address."; $("#a-email").focus(); return; }
        send(); return;
      }
      var code = $("#a-code").value.replace(/\D/g, "");
      if (code.length !== 6) { $('[data-err="code"]').textContent = "Enter the 6-digit code from the email."; $("#a-code").focus(); return; }
      alertEl.hidden = true; busy(true, "Checking…");
      auth.verify(sid, code, email).then(finish).catch(function (err) { busy(false, "Sign in " + icon("arrow")); fail(err.message); $("#a-code").select(); });
    };
    f.addEventListener("click", function (ev) {
      var b = ev.target.closest("[data-act]"); if (!b) return;
      if (b.dataset.act === "again") { sid = ""; alertEl.hidden = true; $("#a-email-w").hidden = false; $("#a-code-w").hidden = true; $("#a-again").hidden = true;
        $("#a-h").textContent = "Sign in"; $("#a-intro").textContent = "Enter your email and we'll send you a 6-digit code. No password needed."; busy(false, "Email me a code " + icon("arrow")); $("#a-email").focus(); }
      if (b.dataset.act === "resend") { send().then(function () { toast("We've sent a new code."); }); }
    });
    $$("[data-as]").forEach(function (b) { b.onclick = function () { email = b.dataset.as; sid = "demo-" + Date.now(); auth.verify(sid, "123456", email).then(finish); }; });
    $("#a-email").focus();
  }

  function svcCard(s, i) {
    return '<a class="svc" href="' + PAGES.request + "?type=" + encodeURIComponent(s.id) + '"><span class="num">0' + (i + 1) + "</span>" + icon(s.icon, "ico") +
      "<h3>" + esc(s.name) + "</h3><p>" + esc(s.desc) + '</p><span class="go">Start a request ' + icon("arrow") + "</span></a>";
  }
  function qCard(q) {
    var st = statusOf(q.status);
    return '<a class="qcard" href="' + link("quotes", q.ref) + '"><div class="top"><span class="ref">' + esc(q.ref) + '</span><span class="status st-' + st.css + '">' + esc(q.status) + "</span></div>" +
      "<h3>" + esc(q.service) + '</h3><div class="meta">' + esc(q.site) + " · " + esc(fmtDate(q.submittedOn)) + "</div>" +
      (hasPrice(q) ? '<div class="price">' + esc(priceText(q)) + "</div>" : '<div class="price none">Waiting for a price</div>') + "</a>";
  }

  function viewHome() {
    if (USER.role === "manager") { location.replace(PAGES.manage); return; }
    if (USER.role === "hq") { location.replace(PAGES.hq); return; }
    setMain(
      '<section class="hero on-dark" style="background-image:url(\'' + IMG.lobby + '\')"><img class="swirl" src="' + IMG.swirl + '" alt="">' +
      '<div class="wrap"><p class="eyebrow">Welcome back, ' + esc(USER.first) + '</p><h1 class="kq-display">Services for your Knotel site, <em>on request</em>.</h1>' +
      '<p class="lead">Tell us what you need. Your site manager prices it, and you can follow every quote from here.</p>' +
      '<div class="actions"><a class="btn btn-gold" href="' + PAGES.request + '">Request a quote ' + icon("arrow") + '</a><a class="btn btn-line" href="' + PAGES.quotes + '">View my quotes</a></div></div></section>' +
      '<section class="sec"><div class="wrap"><div class="sec-head"><div><p class="eyebrow">Quick select · Most requested</p><h2 class="kq-display">Start a request</h2>' +
      '<p>Our most frequently quoted services. Need something else? <a class="link" href="' + PAGES.request + '">Choose from the full list</a>.</p></div></div>' +
      '<div class="svc-grid">' + SERVICES.filter(function (s) { return s.top; }).map(svcCard).join("") + "</div></div></section>" +
      '<div id="kq-recent"></div>' +
      '<section class="sec dark-sec on-dark"><div class="wrap"><div class="sec-head"><div><p class="eyebrow">How it works</p><h2 class="kq-display">From request to price</h2></div></div>' +
      '<div class="how"><div><div class="n">01</div><h3>Request</h3><p>Choose a service and your site, and tell us what you need. It takes about two minutes.</p></div>' +
      '<div><div class="n">02</div><h3>Priced by your site manager</h3><p>Your site manager reviews the request and prices it. You\'ll see the price on My quotes.</p></div>' +
      '<div><div class="n">03</div><h3>Sent to head office</h3><p>The priced quote goes to head office for sign-off. You\'ll get an email at each step.</p></div></div></div></section>');
    api.myQuotes().then(function (qs) {
      if (!qs.length) return;
      qs.sort(function (a, b) { return String(b.submittedOn).localeCompare(String(a.submittedOn)); });
      $("#kq-recent").innerHTML = '<section class="sec stone tight"><div class="wrap"><div class="sec-head"><div><p class="eyebrow">Your quotes</p><h2 class="kq-display">Recent requests</h2></div>' +
        '<a class="arrow-link" href="' + PAGES.quotes + '">View all ' + qs.length + " " + icon("arrow") + '</a></div><div class="recent">' + qs.slice(0, 3).map(qCard).join("") + "</div></div></section>";
    }).catch(function () { /* the home page still works without the recent list */ });
  }

  // ---- request form ----
  function viewRequest() {
    var pre = params.get("type") || params.get("service") || "", step = 1;
    var choice = function (s) { return '<label class="choice"><input type="radio" name="service" value="' + esc(s.id) + '"' + (s.id === pre ? " checked" : "") + '><span class="box">' + icon(s.icon) + '<span class="t">' + esc(s.name) + '</span><span class="tick"></span></span></label>'; };
    setMain(pageHead({ crumb: '<a href="' + PAGES.home + '">Home</a> / Request a quote', eyebrow: "New quote request", title: "Tell us what you need",
        intro: "Three short steps. Your site manager will price the request and you can follow it on My quotes." }) +
      '<div class="wrap"><div class="req" id="req"><div>' +
      '<ol class="steps" aria-label="Progress"><li><b>01</b>Service and site</li><li><b>02</b>Details</li><li><b>03</b>Review and send</li></ol>' +
      '<div class="kq-alert" id="r-alert" role="alert" tabindex="-1" hidden></div><form id="rf" novalidate>' +
      '<section class="step" data-step="1"><h2>Service and site</h2><p class="muted">Pick the service and the Knotel site it\'s for.</p>' +
        '<fieldset><legend class="lbl">Which service do you need?</legend><div class="group-lbl">Most requested</div><div class="choices top">' + SERVICES.filter(function (s) { return s.top; }).map(choice).join("") + "</div>" +
        '<div class="group-lbl">Other services</div><div class="choices">' + SERVICES.filter(function (s) { return !s.top; }).map(choice).join("") + '</div><div class="err" data-err="service"></div></fieldset>' +
        '<div class="field"><label for="r-site">Which Knotel site is it for?</label><select class="input" id="r-site"><option value="">Choose a site</option>' + SITES.map(function (s) { return "<option>" + esc(s) + "</option>"; }).join("") + '<option value="__other">Another site (type it in)</option></select><div class="err" data-err="site"></div></div>' +
        '<div class="field" id="r-site-other-w" hidden><label for="r-site-other">Site name and address</label><input class="input" id="r-site-other" maxlength="200"><div class="err" data-err="siteOther"></div></div>' +
        '<fieldset><legend class="lbl">How often?</legend><div class="pills">' + FREQUENCIES.map(function (f) { return '<label class="choice"><input type="radio" name="frequency" value="' + esc(f) + '"><span class="box"><span class="t">' + esc(f) + '</span><span class="tick"></span></span></label>'; }).join("") + '</div><div class="err" data-err="frequency"></div></fieldset></section>' +
      '<section class="step" data-step="2" hidden><h2>Details</h2><p class="muted">The more detail you give, the more accurate the price.</p>' +
        '<div class="field"><label for="r-desc">Describe what you need</label><p class="hint">Areas, rooms or floors, and anything specific to include or avoid.</p><textarea class="input" id="r-desc" maxlength="4000"></textarea><div class="err" data-err="description"></div></div>' +
        '<div class="grid2"><div class="field"><label for="r-start">Preferred start date</label><input class="input" type="date" id="r-start" min="' + todayISO() + '"><div class="err" data-err="startDate"></div></div>' +
        '<div class="field"><label for="r-area">Approximate area <span class="opt">(sq ft, optional)</span></label><input class="input" type="number" id="r-area" min="0" inputmode="numeric"><div class="err" data-err="areaSqFt"></div></div></div>' +
        '<div class="field"><label for="r-access">Access and timing <span class="opt">(optional)</span></label><p class="hint">E.g. "Before 8am only" or "Ask reception for a pass".</p><input class="input" id="r-access" maxlength="500"></div>' +
        '<label class="check"><input type="checkbox" id="r-ooh"> The work needs to happen out of hours</label></section>' +
      '<section class="step" data-step="3" hidden><h2>Review and send</h2><p class="muted">Check your details. We\'ll email a copy to you.</p><div class="grid2">' +
        '<div class="field"><label for="r-name">Your name</label><input class="input" id="r-name" value="' + esc(USER.name) + '" autocomplete="name"><div class="err" data-err="contactName"></div></div>' +
        '<div class="field"><label for="r-email">Email</label><input class="input" id="r-email" value="' + esc(USER.email) + '" readonly><p class="hint" style="margin:6px 0 0">From your account.</p></div>' +
        '<div class="field"><label for="r-phone">Phone <span class="opt">(optional)</span></label><input class="input" id="r-phone" type="tel" value="' + esc(USER.phone) + '"></div>' +
        '<div class="field"><label for="r-company">Company or team <span class="opt">(optional)</span></label><input class="input" id="r-company" value="' + esc(USER.company) + '"></div></div>' +
        '<div class="review"><div class="rh"><h3>Your request</h3><button type="button" class="link" data-goto="1" style="font-size:14px">Edit</button></div><dl id="r-review"></dl></div></section>' +
      '<div class="form-nav"><button type="button" class="btn btn-line" id="r-back" hidden>' + icon("back") + ' Back</button><span class="sp"></span>' +
        '<button type="button" class="btn btn-gold" id="r-next">Continue ' + icon("arrow") + '</button><button type="submit" class="btn btn-gold" id="r-send" hidden>Send request ' + icon("arrow") + "</button></div>" +
      '</form></div><aside class="summary" aria-label="Request summary"><h3>Your request</h3><dl id="r-sum"></dl><p class="help">Your site manager usually prices requests within two working days.</p></aside></div></div>');

    var f = $("#rf"), site = $("#r-site");
    var val = function (n) { var el = f.querySelector('input[name="' + n + '"]:checked'); return el ? el.value : ""; };
    var data = function () {
      return { serviceCode: val("service"), service: (svcById(val("service")) || {}).name || "",
        site: site.value === "__other" ? $("#r-site-other").value.trim() : site.value, frequency: val("frequency"),
        description: $("#r-desc").value.trim(), startDate: $("#r-start").value, areaSqFt: $("#r-area").value.trim(),
        accessNotes: $("#r-access").value.trim(), outOfHours: $("#r-ooh").checked ? "Yes" : "No",
        contactName: $("#r-name").value.trim(), phone: $("#r-phone").value.trim(), company: $("#r-company").value.trim() };
    };
    var area = function (a) { return a ? Number(a).toLocaleString("en-GB") + " sq ft" : ""; };
    var sum = function () {
      var d = data();
      $("#r-sum").innerHTML = [["Service", d.service], ["Site", d.site], ["Frequency", d.frequency], ["Start", d.startDate ? fmtDate(d.startDate, true) : ""], ["Area", area(d.areaSqFt)]]
        .map(function (r) { return "<div><dt>" + r[0] + '</dt><dd class="' + (r[1] ? "" : "unset") + '">' + (r[1] ? esc(r[1]) : "Not chosen yet") + "</dd></div>"; }).join("");
    };
    var review = function () {
      var d = data();
      $("#r-review").innerHTML = [["Service", d.service], ["Site", d.site], ["Frequency", d.frequency], ["Preferred start", fmtDate(d.startDate, true)], ["Area", area(d.areaSqFt) || "Not given"],
        ["Out of hours", d.outOfHours], ["Access and timing", d.accessNotes || "None"], ["Description", d.description]].map(function (r) { return "<dt>" + r[0] + "</dt><dd>" + esc(r[1]) + "</dd>"; }).join("");
    };
    var FIELD = { service: 'input[name="service"]', frequency: 'input[name="frequency"]', site: "#r-site", siteOther: "#r-site-other", description: "#r-desc", startDate: "#r-start", areaSqFt: "#r-area", contactName: "#r-name" };
    var check = function (n) {
      var d = data(), e = {};
      if (n === 1) { if (!d.serviceCode) e.service = "Choose a service."; if (!site.value) e.site = "Choose a site."; else if (site.value === "__other" && !d.site) e.siteOther = "Enter the site name and address."; if (!d.frequency) e.frequency = "Choose how often."; }
      if (n === 2) { if (d.description.length < 10) e.description = "Add a short description (at least 10 characters)."; if (!d.startDate) e.startDate = "Choose a preferred start date."; else if (d.startDate < todayISO()) e.startDate = "The start date can't be in the past."; if (d.areaSqFt && (isNaN(+d.areaSqFt) || +d.areaSqFt < 0)) e.areaSqFt = "Enter the area as a number."; }
      if (n === 3) { if (!d.contactName) e.contactName = "Enter your name."; }
      return e;
    };
    var show = function (e) {
      $$(".err", f).forEach(function (x) { x.textContent = ""; }); $$(".bad", f).forEach(function (x) { x.classList.remove("bad"); }); $$("[aria-invalid]", f).forEach(function (x) { x.removeAttribute("aria-invalid"); });
      Object.keys(e).forEach(function (k) { var s = $('[data-err="' + k + '"]', f); if (s) s.textContent = e[k]; $$(FIELD[k], f).forEach(function (el) { el.classList.add("bad"); el.setAttribute("aria-invalid", "true"); }); });
      var k = Object.keys(e)[0]; if (k) { var el = $(FIELD[k], f); if (el) el.focus(); } return !k;
    };
    var go = function (n, quiet) {
      step = n;
      $$(".step", f).forEach(function (s) { s.hidden = +s.dataset.step !== n; });
      $$(".steps li").forEach(function (li, i) { li.className = i + 1 < n ? "done" : i + 1 === n ? "cur" : ""; if (i + 1 === n) li.setAttribute("aria-current", "step"); else li.removeAttribute("aria-current"); });
      $("#r-back").hidden = n === 1; $("#r-next").hidden = n === 3; $("#r-send").hidden = n !== 3; $("#r-alert").hidden = true;
      if (n === 3) review();
      if (!quiet) { var h = $('.step[data-step="' + n + '"] h2', f); h.tabIndex = -1; h.focus({ preventScroll: true }); $("#req").scrollIntoView({ behavior: "smooth", block: "start" }); }
    };
    site.onchange = function () { $("#r-site-other-w").hidden = site.value !== "__other"; sum(); };
    f.addEventListener("input", sum); f.addEventListener("change", sum);
    $("#r-next").onclick = function () { if (show(check(step))) go(step + 1); };
    $("#r-back").onclick = function () { show({}); go(step - 1); };
    $$("[data-goto]", f).forEach(function (b) { b.onclick = function () { go(+b.dataset.goto); }; });
    f.onsubmit = function (ev) {
      ev.preventDefault();
      for (var n = 1; n <= 3; n++) { var er = check(n); if (Object.keys(er).length) { if (n !== step) go(n); show(er); return; } }
      var btn = $("#r-send"); btn.disabled = true; btn.innerHTML = "Sending…";
      var d = data();
      api.submit(d).then(function (ref) { viewSent(ref); }).catch(function (err) {
        var a = $("#r-alert"); a.innerHTML = "<strong>Your request wasn't sent.</strong> Nothing has been lost, so you can try again. " + esc(err.message); a.hidden = false; a.focus();
        btn.disabled = false; btn.innerHTML = "Send request " + icon("arrow");
      });
    };
    sum(); go(1, true);
  }
  function viewSent(ref) {
    setMain('<div class="wrap done-box"><div class="check-ico">' + icon("check") + '</div><p class="eyebrow">Request sent</p>' +
      '<h1 class="kq-display" style="font-size:clamp(34px,4.4vw,54px);line-height:1.06" tabindex="-1" id="sent-h">Thank you, ' + esc(USER.first) + '.</h1>' +
      '<p class="muted" style="margin:16px 0 6px">Your reference is</p><div class="ref-big">' + esc(ref) + "</div>" +
      '<p style="max-width:580px" class="muted">We\'ve emailed a copy to <strong style="color:var(--ink)">' + esc(USER.email) + "</strong>. Your site manager will review and price the request, and you'll see the price on My quotes.</p>" +
      '<div style="display:flex;gap:14px;flex-wrap:wrap;margin-top:34px"><a class="btn btn-gold" href="' + link("quotes", ref) + '">View this quote ' + icon("arrow") + '</a><a class="btn btn-line" href="' + PAGES.request + '">Request another</a></div></div>');
    window.scrollTo(0, 0); $("#sent-h").focus();
  }

  // ---- lists ----
  function listView(o) {
    var want = params.get("tab"), tab = o.tabs.some(function (t) { return t.id === want; }) ? want : (o.defaultTab || "all"), q = "", siteF = "";
    setMain(pageHead({ eyebrow: o.eyebrow, title: o.title, intro: o.intro, right: o.cta, kpis: o.kpis }) +
      '<div class="wrap"><div class="toolbar"><div class="tabs" role="group" aria-label="Filter by status" id="tabs"></div><div class="filters">' +
      (o.siteFilter ? '<label class="sr" for="sitef">Site</label><select class="input" id="sitef"><option value="">All sites</option>' + uniq(o.rows.map(function (r) { return r.site; })).map(function (s) { return "<option>" + esc(s) + "</option>"; }).join("") + "</select>" : "") +
      '<div class="search">' + icon("search") + '<label class="sr" for="qsearch">Search</label><input id="qsearch" type="search" placeholder="Search quotes"></div></div></div><div id="lbody"></div></div>');
    var draw = function () {
      $("#tabs").innerHTML = o.tabs.map(function (t) { return '<button class="tab" data-t="' + t.id + '" aria-pressed="' + (t.id === tab) + '">' + esc(t.label) + '<span class="c">' + o.rows.filter(t.test).length + "</span></button>"; }).join("");
      var needle = q.toLowerCase(), t = o.tabs.filter(function (x) { return x.id === tab; })[0];
      var rows = o.rows.filter(t.test).filter(function (r) { return !siteF || r.site === siteF; })
        .filter(function (r) { return !needle || [r.ref, r.service, r.site, r.contactName, r.company].join(" ").toLowerCase().indexOf(needle) >= 0; })
        .sort(function (a, b) { return String(b.submittedOn).localeCompare(String(a.submittedOn)); });
      if (!o.rows.length) { $("#lbody").innerHTML = o.empty; return; }
      if (!rows.length) { $("#lbody").innerHTML = '<div class="empty"><h2>Nothing here</h2><p>No quotes match this filter' + (q ? " and search" : "") + ".</p></div>"; return; }
      $("#lbody").innerHTML = '<table class="tbl"><thead><tr><th>Reference</th><th>Service</th>' + (o.showContact ? "<th>Client</th>" : "") + '<th>Site</th><th>Status</th><th class="num">Price</th><th></th></tr></thead><tbody>' +
        rows.map(function (r) {
          var st = statusOf(r.status);
          return '<tr data-ref="' + esc(r.ref) + '" tabindex="0" aria-label="Open ' + esc(r.ref) + '"><td class="c-ref ref">' + esc(r.ref) + "</td>" +
            '<td class="c-svc"><span class="svc-n">' + esc(r.service) + '</span><span class="sub">Submitted ' + esc(fmtDate(r.submittedOn)) + "</span></td>" +
            (o.showContact ? '<td class="c-date">' + esc(r.contactName) + '<span class="sub">' + esc(r.company || "") + "</span></td>" : "") +
            '<td class="c-site">' + esc(r.site) + '</td><td class="c-status"><span class="status st-' + st.css + '">' + esc(r.status) + "</span></td>" +
            '<td class="c-price num">' + (hasPrice(r) ? esc(priceText(r)) : '<span class="none">' + (o.noPriceText || "Not priced yet") + "</span>") + '</td><td class="c-chev">' + icon("chev", "chev") + "</td></tr>";
        }).join("") + "</tbody></table>";
    };
    $("#tabs").addEventListener("click", function (e) { var b = e.target.closest("[data-t]"); if (b) { tab = b.dataset.t; draw(); $('[data-t="' + tab + '"]').focus(); } });
    $("#qsearch").addEventListener("input", function (e) { q = e.target.value.trim(); draw(); });
    var sf = $("#sitef"); if (sf) sf.onchange = function () { siteF = sf.value; draw(); };
    var open = function (tr) { location.href = link(o.page, tr.dataset.ref); };
    $("#lbody").addEventListener("click", function (e) { var tr = e.target.closest("tr[data-ref]"); if (tr) open(tr); });
    $("#lbody").addEventListener("keydown", function (e) { var tr = e.target.closest("tr[data-ref]"); if (tr && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); open(tr); } });
    draw();
  }
  function uniq(a) { return a.filter(function (x, i) { return x && a.indexOf(x) === i; }).sort(); }

  function load(fetcher, then) {
    setMain(loading());
    fetcher().then(then).catch(function (err) { setMain(failBox(err, true)); var r = $("[data-act=retry]"); if (r) r.onclick = function () { load(fetcher, then); }; });
  }

  function viewQuotes() {
    load(api.myQuotes, function (rows) {
      var ref = params.get("ref"); if (ref) return viewDetail(rows, ref, "quotes");
      listView({ page: "quotes", eyebrow: "My quotes", title: "Your quote requests", rows: rows, noPriceText: "Waiting for a price",
        intro: 'Requests sent from <strong style="color:#fff">' + esc(USER.email) + "</strong>. Select one to see the details.",
        cta: '<a class="btn btn-gold" href="' + PAGES.request + '">Request a quote ' + icon("arrow") + "</a>",
        tabs: [{ id: "all", label: "All", test: function () { return true; } }, { id: "open", label: "Waiting for a price", test: function (r) { return r.status === "Submitted"; } },
               { id: "accept", label: "To accept", test: is("Quote issued") }, { id: "jobs", label: "Booked", test: is("Accepted", "Booked") }, { id: "done", label: "Completed", test: is("Completed", "Invoiced") }],
        empty: '<div class="empty"><h2>No quote requests yet</h2><p>When you send a request it will appear here, with its status and price.</p><a class="btn btn-gold" href="' + PAGES.request + '">Request a quote ' + icon("arrow") + "</a></div>" });
    });
  }
  function viewManage() {
    load(api.managerQuotes, function (rows) {
      var ref = params.get("ref"); if (ref) return viewDetail(rows, ref, "manage");
      var toPrice = rows.filter(function (r) { return r.status === "Submitted"; }).length, priced = rows.filter(function (r) { return r.status === "Priced"; }).length;
      var toBook = rows.filter(is("Accepted")).length, booked = rows.filter(is("Booked")).length;
      listView({ page: "manage", eyebrow: "Site manager", title: "Requests to price", rows: rows, showContact: true, defaultTab: toPrice ? "todo" : "all",
        intro: "Requests for your sites. Price them and send them to head office. When a client accepts a quote, book the job and mark it as completed when it's done.",
        kpis: [["To price", String(toPrice), "gold"], ["Priced, not sent", String(priced)], ["Jobs to book", String(toBook), toBook ? "gold" : ""], ["Jobs booked", String(booked)]],
        tabs: [{ id: "todo", label: "To price", test: function (r) { return r.status === "Submitted"; } }, { id: "priced", label: "Priced", test: function (r) { return r.status === "Priced"; } },
               { id: "sent", label: "With head office", test: is("Sent to head office", "Quote issued") },
               { id: "jobs", label: "Jobs to book", test: is("Accepted") }, { id: "booked", label: "Booked", test: is("Booked") }, { id: "done", label: "Completed", test: is("Completed", "Invoiced") },
               { id: "all", label: "All", test: function () { return true; } }],
        empty: '<div class="empty"><h2>No requests yet</h2><p>New requests for your sites will appear here.</p></div>' });
    });
  }
  function viewHQ() {
    load(api.allQuotes, function (rows) {
      var ref = params.get("ref"); if (ref) return viewDetail(rows, ref, "hq");
      var toIssue = rows.filter(is("Sent to head office")), toInvoice = rows.filter(is("Completed")), invoiced = rows.filter(is("Invoiced"));
      listView({ page: "hq", eyebrow: "Head office", title: "All quotes", rows: rows, showContact: true, siteFilter: true, defaultTab: toIssue.length ? "sent" : "all",
        intro: "Every request across all sites. Prices are set by site managers and are read-only here. Open a received quote to send your quote document to the client, or a completed job to mark it as invoiced.",
        kpis: [["Quotes to issue", String(toIssue.length), "gold"], ["Jobs to invoice", String(toInvoice.length), toInvoice.length ? "gold" : ""],
               ["Invoiced", String(invoiced.length)], ["With site managers", String(rows.filter(function (r) { return !atHO(r); }).length)]],
        tabs: [{ id: "sent", label: "To issue", test: is("Sent to head office") }, { id: "issued", label: "Issued", test: is("Quote issued", "Accepted", "Booked") },
               { id: "invoice", label: "To invoice", test: is("Completed") }, { id: "invoiced", label: "Invoiced", test: is("Invoiced") },
               { id: "pricing", label: "With site managers", test: function (r) { return !atHO(r); } }, { id: "all", label: "All", test: function () { return true; } }],
        empty: '<div class="empty"><h2>No quotes yet</h2></div>' });
    });
  }

  // ---- head office: send the quote document to the site manager ----
  var MAX_MB = 10, OK_EXT = ["docx", "doc", "pdf"];
  function composer(q) {
    var mail = mailText(q, "");
    return '<section class="issue" aria-labelledby="mail-h"><h2 class="h-sec" id="mail-h">Send the quote to the client</h2>' +
      '<p class="muted" style="margin:-6px 0 20px">Write the quote as usual, then add its quote number and drag the file in below. It\'s emailed to the client with the file attached, and the request is marked as issued.</p>' +
      '<form class="mail" id="mail" novalidate>' +
      '<div class="mrow"><span class="ml">To</span><span>' + esc(q.contactName || "The client") + (q.email ? " (" + esc(q.email) + ")" : "") + "</span></div>" +
      '<div class="mrow"><span class="ml">Cc</span><span>You (' + esc(USER.email) + ")</span></div>" +
      '<div class="mrow"><label class="ml" for="m-num">Quote no.</label><input class="input" id="m-num" placeholder="The number on your quote document" autocomplete="off"></div>' +
      '<div class="err" data-err="num" style="margin:-4px 0 8px"></div>' +
      '<div class="mrow"><label class="ml" for="m-subj">Subject</label><input class="input" id="m-subj" value="' + esc(mail.subject) + '"></div>' +
      '<label class="sr" for="m-msg">Message</label><textarea class="input" id="m-msg">' + esc(mail.message) + "</textarea>" +
      '<div class="drop" id="m-drop" role="button" tabindex="0" aria-describedby="m-drop-h">' + icon("upload") +
      '<div><b>Drag the quote file here</b> or <span class="link">choose a file</span><div class="hint" id="m-drop-h">Word or PDF, up to ' + MAX_MB + " MB</div></div>" +
      '<input type="file" id="m-file" accept=".docx,.doc,.pdf" hidden></div>' +
      '<div class="att" id="m-att" hidden>' + icon("file") + '<span id="m-att-n"></span><button type="button" class="link" data-act="unattach">Remove</button></div>' +
      '<div class="err" data-err="file"></div><div class="kq-alert" id="m-alert" role="alert" hidden></div>' +
      '<div class="mfoot"><button type="submit" class="btn btn-gold" id="m-send">Send to client ' + icon("arrow") + '</button><span class="hint">The price can\'t be changed.</span></div></form></section>';
  }
  function mailText(q, num) {
    var first = q.contactName ? String(q.contactName).split(" ")[0] : "";
    return { subject: (num ? "Quote " + num : "Your quote") + " – " + q.service + ", " + q.site,
      message: "Hi" + (first ? " " + first : "") + ",\n\nPlease find attached " + (num ? "quote " + num : "our quote") + " for " + q.service + " at " + q.site +
        " (your request " + q.ref + ").\n\nAny questions, just reply to this email.\n\nThanks,\n" + USER.name + "\nKey Enviro Solutions" };
  }
  function wireComposer(q) {
    var f = $("#mail"), drop = $("#m-drop"), input = $("#m-file"), file = null, errEl = $('[data-err="file"]');
    var num = $("#m-num"), subj = $("#m-subj"), msg = $("#m-msg"), last = mailText(q, "");
    num.addEventListener("input", function () {
      $('[data-err="num"]').textContent = ""; num.classList.remove("bad");
      var next = mailText(q, num.value.trim());
      if (subj.value === last.subject) subj.value = next.subject;   // only update text that hasn't been edited by hand
      if (msg.value === last.message) msg.value = next.message;
      last = next;
    });
    var size = function (n) { return n > 1048576 ? (n / 1048576).toFixed(1) + " MB" : Math.max(1, Math.round(n / 1024)) + " KB"; };
    var pick = function (x) {
      errEl.textContent = "";
      if (!x) return;
      var ext = (x.name.split(".").pop() || "").toLowerCase();
      if (OK_EXT.indexOf(ext) < 0) { errEl.textContent = "Choose a Word (.docx or .doc) or PDF file."; return; }
      if (x.size > MAX_MB * 1048576) { errEl.textContent = "That file is over " + MAX_MB + " MB. Save a smaller copy and try again."; return; }
      file = x; $("#m-att-n").textContent = x.name + " · " + size(x.size); $("#m-att").hidden = false; drop.hidden = true;
    };
    ["dragover", "drop"].forEach(function (ev) { document.addEventListener(ev, function (e) { e.preventDefault(); }); });
    drop.addEventListener("dragover", function () { drop.classList.add("over"); });
    drop.addEventListener("dragleave", function () { drop.classList.remove("over"); });
    drop.addEventListener("drop", function (e) { drop.classList.remove("over"); pick(e.dataTransfer.files[0]); });
    drop.addEventListener("click", function () { input.click(); });
    drop.addEventListener("keydown", function (e) { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
    input.addEventListener("change", function () { pick(input.files[0]); input.value = ""; });
    $("[data-act=unattach]").onclick = function () { file = null; $("#m-att").hidden = true; drop.hidden = false; drop.focus(); };
    f.onsubmit = function (e) {
      e.preventDefault(); $("#m-alert").hidden = true;
      var qn = num.value.trim();
      if (!qn) { $('[data-err="num"]').textContent = "Enter the quote number from your quote document."; num.classList.add("bad"); num.focus(); return; }
      if (!file) { errEl.textContent = "Add the quote file first."; drop.focus(); return; }
      if (!confirm("Email quote " + qn + " (" + file.name + ") to " + (q.email || "the client") + " and mark " + q.ref + " as issued?")) return;
      var btn = $("#m-send"); btn.disabled = true; btn.innerHTML = "Sending…";
      new Promise(function (res, rej) { var r = new FileReader(); r.onload = function () { res(String(r.result).split(",")[1] || ""); }; r.onerror = function () { rej(new Error("The file couldn't be read.")); }; r.readAsDataURL(file); })
        .then(function (b64) { return api.issueQuote(q.ref, { quoteNumber: qn, subject: subj.value.trim() || ("Quote " + qn), message: msg.value, fileName: file.name, fileContent: b64 }); })
        .then(function () { toast("Quote " + qn + " sent to the client."); setTimeout(function () { location.href = link("hq", q.ref); }, 900); })
        .catch(function (err) { btn.disabled = false; btn.innerHTML = "Send to client " + icon("arrow"); var a = $("#m-alert"); a.textContent = err.message; a.hidden = false; });
    };
  }

  // ---- jobs: client accepts, manager books and completes, head office marks invoiced ----
  function jobPanel(q, page) {
    var box = function (title, intro, body) { return '<section class="issue jobp" aria-labelledby="job-h"><h2 class="h-sec" id="job-h">' + title + "</h2>" + (intro ? '<p class="muted" style="margin:-6px 0 20px">' + intro + "</p>" : "") + body + '<div class="kq-alert" id="j-alert" role="alert" hidden></div></section>'; };
    if (page === "quotes" && q.status === "Quote issued")
      return box("Accept this quote", "We've emailed you quote" + (q.quoteNumber ? " " + esc(q.quoteNumber) : "") + ". If you're happy with it, accept it here and your site manager will book in the job.",
        '<button class="btn btn-gold" data-job="accept">Accept quote ' + icon("arrow") + "</button>");
    if (page === "manage" && (q.status === "Accepted" || q.status === "Booked")) {
      var booked = q.status === "Booked";
      return box(booked ? "Job booked" : "Book the job", booked ? "Booked for <strong>" + esc(jobText(q)) + "</strong>. Change the date below if you need to, or mark the job as completed once it's done."
          : "The client has accepted the quote. Choose a date and time. You'll get a calendar invite, and the client is emailed the date.",
        '<form class="jobf" id="jobf" novalidate><div class="jrow">' +
        '<div class="field"><label for="j-date">Date</label><input class="input" type="date" id="j-date" value="' + esc(q.jobDate || "") + '" min="' + todayISO() + '"></div>' +
        '<div class="field"><label for="j-start">Start</label><input class="input" type="time" id="j-start" value="' + esc(q.jobStart || "") + '"></div>' +
        '<div class="field"><label for="j-end">Finish</label><input class="input" type="time" id="j-end" value="' + esc(q.jobEnd || "") + '"></div></div>' +
        '<div class="err" data-err="job"></div><div class="jbtns"><button type="submit" class="btn ' + (booked ? "btn-line" : "btn-gold") + '">' + (booked ? "Change date" : "Book job " + icon("arrow")) + "</button>" +
        (booked ? '<button type="button" class="btn btn-gold" data-job="complete">Mark as completed ' + icon("arrow") + "</button>" : "") + "</div></form>");
    }
    if (page === "hq" && q.status === "Completed")
      return box("Ready to invoice", "The site manager marked this job as completed" + (q.completedOn ? " on " + esc(fmtDate(q.completedOn, true)) : "") + ". Raise the invoice in Xero, then mark it as invoiced here.",
        '<button class="btn btn-gold" data-job="invoice">Mark as invoiced ' + icon("arrow") + "</button>");
    return "";
  }
  function wireJobPanel(q, page) {
    var back = function (msg) { toast(msg); setTimeout(function () { location.href = link(page, q.ref); }, 900); };
    var fail = function (btn, html) { return function (err) { btn.disabled = false; btn.innerHTML = html; var a = $("#j-alert"); a.textContent = err.message; a.hidden = false; }; };
    var run = function (btn, confirmText, call, done) {
      if (confirmText && !confirm(confirmText)) return;
      var html = btn.innerHTML; btn.disabled = true; btn.innerHTML = "Saving…"; $("#j-alert").hidden = true;
      call().then(function () { back(done); }).catch(fail(btn, html));
    };
    var acc = $("[data-job=accept]"), inv = $("[data-job=invoice]"), done = $("[data-job=complete]");
    if (acc) acc.onclick = function () { run(acc, "Accept quote " + (q.quoteNumber || q.ref) + " for " + q.service + " at " + q.site + "?", function () { return api.acceptQuote(q.ref); }, "Quote accepted. Your site manager will book the job."); };
    if (inv) inv.onclick = function () { run(inv, "Mark " + q.ref + " as invoiced?", function () { return api.markInvoiced(q.ref); }, q.ref + " marked as invoiced."); };
    if (done) done.onclick = function () { run(done, "Mark " + q.ref + " as completed? Head office will be emailed to invoice it.", function () { return api.completeJob(q.ref); }, q.ref + " marked as completed."); };
    var f = $("#jobf"); if (!f) return;
    f.onsubmit = function (e) {
      e.preventDefault();
      var d = $("#j-date").value, st = $("#j-start").value, en = $("#j-end").value, err = $('[data-err="job"]');
      err.textContent = "";
      if (!d || !st || !en) { err.textContent = "Choose a date, a start time and a finish time."; return; }
      if (en <= st) { err.textContent = "The finish time must be after the start time."; return; }
      var btn = $("button[type=submit]", f);
      run(btn, (q.status === "Booked" ? "Move " : "Book ") + q.ref + " to " + jobText({ jobDate: d, jobStart: st, jobEnd: en }) + "? The client will be emailed.",
        function () { return api.bookJob(q.ref, { jobDate: d, jobStart: st, jobEnd: en }); }, "Job booked. Check your calendar for the invite.");
    };
  }

  // ---- detail ----
  function viewDetail(rows, ref, page) {
    var q = rows.filter(function (x) { return x.ref === ref; })[0];
    var backTxt = { quotes: "My quotes", manage: "Requests to price", hq: "All quotes" }[page];
    if (!q) { setMain('<div class="wrap empty"><h2>Quote not found</h2><p>It may have been removed, or it isn\'t one you can see.</p><a class="btn btn-line" href="' + PAGES[page] + '">' + icon("back") + " Back to " + backTxt + "</a></div>"); return; }
    document.title = q.ref + " | Knotel Quote Portal";
    var st = statusOf(q.status), canEdit = page === "manage" && !atHO(q);
    var steps = [["Request received", q.submittedOn], ["Priced by site manager", q.pricedOn], ["Sent to head office", q.sentOn], ["Quote issued", q.issuedOn],
      ["Accepted by client", q.acceptedOn], ["Job booked", q.bookedOn], ["Job completed", q.completedOn], ["Invoiced", q.invoicedOn]];
    var details = [["Service", q.service], ["Site", q.site], ["Frequency", q.frequency], ["Preferred start", fmtDate(q.startDate, true)], ["Area", q.areaSqFt ? Number(q.areaSqFt).toLocaleString("en-GB") + " sq ft" : "Not given"],
      ["Out of hours", q.outOfHours || "No"], ["Access and timing", q.accessNotes || "None"], ["Description", q.description]];
    var contact = [["Name", q.contactName], ["Email", q.email], ["Phone", q.phone || "Not given"], ["Company", q.company || "Not given"]];
    var card;
    if (canEdit) {
      card = '<form class="price-card on-dark" id="pf" novalidate><img class="swirl" src="' + IMG.swirl + '" alt=""><div class="k">Price this request</div>' +
        '<fieldset class="ptype" style="margin-top:16px"><legend class="sr">How is it charged?</legend>' +
        [["Fixed", "Set price"], ["Hourly", "Hourly rate"]].map(function (t) { return '<label><input type="radio" name="ptype" value="' + t[0] + '"' + (q.priceType === t[0] ? " checked" : "") + "><span>" + t[1] + "</span></label>"; }).join("") + "</fieldset>" +
        '<div class="field" id="p-fixed"' + (isHourly(q) ? " hidden" : "") + '><label for="p-amt">Price (£, excl. VAT)</label><div class="money"><span>£</span><input class="input" id="p-amt" type="number" min="0" step="0.01" inputmode="decimal" value="' + (hasPrice(q) && !isHourly(q) ? esc(q.price) : "") + '"></div><div class="err" data-err="price"></div></div>' +
        '<div id="p-hourly"' + (isHourly(q) ? "" : " hidden") + '><div class="hgrid">' +
          '<div class="field"><label for="p-ops">Operatives</label><input class="input" id="p-ops" type="number" min="1" step="1" inputmode="numeric" value="' + (q.operatives || "") + '"></div>' +
          '<div class="field"><label for="p-hrs">Hours</label><input class="input" id="p-hrs" type="number" min="0" step="0.25" inputmode="decimal" value="' + (q.hours || "") + '"></div></div>' +
          '<div class="field"><label for="p-rate">Rate per hour, per operative (£, excl. VAT)</label><div class="money"><span>£</span><input class="input" id="p-rate" type="number" min="0" step="0.01" inputmode="decimal" value="' + (q.rate || (isHourly(q) && hasPrice(q) && !q.hours ? esc(q.price) : "")) + '"></div></div>' +
          '<div class="htotal" id="p-total"></div><div class="err" data-err="hourly"></div></div>' +
        '<div class="field"><label for="p-notes">Notes for the client <span class="opt" style="color:rgba(255,255,255,.6)">(optional)</span></label><textarea class="input" id="p-notes" style="min-height:110px">' + esc(q.managerNotes || "") + "</textarea></div>" +
        '<div class="kq-alert" id="p-alert" role="alert" hidden style="background:#3a1512;color:#fff"></div>' +
        '<div class="btns"><button type="button" class="btn btn-gold" data-act="send">Send to head office ' + icon("arrow") + '</button><button type="submit" class="btn btn-line light">Save price</button></div>' +
        '<div class="lock">' + icon("lock") + "<span>Once sent, the price is locked. Head office can view it but not change it.</span></div></form>";
    } else {
      var lockMsg = page === "hq" ? "Set by the site manager. Head office can view this price but not change it." : page === "manage" ? "Sent to head office. The price is now locked." : "";
      card = '<div class="price-card on-dark"><img class="swirl" src="' + IMG.swirl + '" alt=""><div class="k">' + (hasPrice(q) ? "Quoted price" : "Price") + "</div>" +
        (hasPrice(q) ? '<div class="amt">' + esc(money(q.price)) + (isHourly(q) && !hasParts(q) ? '<small class="per"> per hour</small>' : "") + '</div><div class="vat">' + (hasParts(q) ? esc(partsText(q)) + ", excluding VAT" : isHourly(q) ? "Hourly rate, excluding VAT" : "Set price, excluding VAT") + (q.frequency && q.frequency !== "One-off" && q.frequency !== "Not sure" ? " · " + esc(q.frequency.toLowerCase()) : "") + "</div>"
          : '<div class="amt none">Your site manager is reviewing this request. You\'ll get an email when it\'s priced.</div>') +
        (q.managerNotes ? '<hr><div class="k" style="margin-bottom:8px">Notes from the site manager</div><div class="mn">' + esc(q.managerNotes) + "</div>" : "") +
        (q.pricedBy ? '<hr><div class="vat">Priced by ' + esc(q.pricedBy) + "</div>" : "") +
        (lockMsg && hasPrice(q) ? '<div class="lock">' + icon("lock") + "<span>" + lockMsg + "</span></div>" : "") +
        (q.status === "Quote issued" ? '<hr><div class="vat">' + (q.quoteNumber ? "Quote " + esc(q.quoteNumber) + " issued" : "Quote issued") + (q.issuedOn ? " " + esc(fmtDate(q.issuedOn, true)) : "") + (q.issuedBy ? " by " + esc(q.issuedBy) : "") +
          (page !== "quotes" ? ". " + (q.issuedFile ? esc(q.issuedFile) : "The quote document") + " was emailed to the client." : "") + "</div>" : "") +
        (q.jobDate ? '<hr><div class="k" style="margin-bottom:8px">' + (statusOf(q.status).step >= 6 ? "Job date" : "Job booked for") + '</div><div class="mn">' + esc(jobText(q)) + "</div>" : "") + "</div>";
    }
    setMain(pageHead({ crumb: '<a href="' + PAGES[page] + '">' + backTxt + "</a> / " + esc(q.ref), eyebrow: esc(q.ref) + " · " + esc(q.site), title: esc(q.service),
        intro: "Submitted " + esc(fmtDate(q.submittedOn, true)) + (page !== "quotes" ? " by " + esc(q.contactName) + (q.company ? ", " + esc(q.company) : "") : ""),
        right: '<span class="status st-' + st.css + '" style="font-size:14px;padding:8px 14px">' + esc(q.status) + "</span>" }) +
      '<div class="wrap"><div class="detail"><div><ol class="timeline" aria-label="Progress">' +
      steps.map(function (s, i) { return '<li class="' + (i <= st.step ? "done" : "") + (i === st.step ? " cur" : "") + '"><b>' + s[0] + "</b><span>" + (s[1] ? esc(fmtTime(s[1])) : i <= st.step ? "Done" : "Pending") + "</span></li>"; }).join("") +
      "</ol>" + (page === "hq" && q.status === "Sent to head office" ? composer(q) : "") + jobPanel(q, page) + '<h2 class="h-sec">Request</h2><dl class="dl">' + details.map(function (r) { return "<dt>" + r[0] + "</dt><dd>" + esc(r[1]) + "</dd>"; }).join("") + "</dl>" +
      (page !== "quotes" ? '<h2 class="h-sec">Client</h2><dl class="dl">' + contact.map(function (r) { return "<dt>" + r[0] + "</dt><dd>" + esc(r[1]) + "</dd>"; }).join("") + "</dl>" : "") +
      '<p style="margin-top:36px"><a class="arrow-link" href="' + PAGES[page] + '">' + icon("back") + " Back to " + backTxt + "</a></p></div><aside>" + card + "</aside></div></div>");

    if ($("#mail")) wireComposer(q);
    wireJobPanel(q, page);
    if (!canEdit) return;
    var pf = $("#pf"), amt = $("#p-amt");
    amt.addEventListener("input", function () { amt.classList.remove("bad"); $('[data-err="price"]').textContent = ""; });
    var ptype = function () { var c = $('input[name="ptype"]:checked', pf); return c ? c.value : "Fixed"; };
    var ops = $("#p-ops"), hrs = $("#p-hrs"), rate = $("#p-rate"), herr = $('[data-err="hourly"]');
    var parts = function () { return { operatives: +ops.value, hours: +hrs.value, rate: Math.round(+rate.value * 100) / 100 }; };
    var showTotal = function () {
      var x = parts(), ok = x.operatives > 0 && x.hours > 0 && x.rate > 0;
      $("#p-total").innerHTML = ok ? "Total <b>" + esc(money(Math.round(x.operatives * x.hours * x.rate * 100) / 100)) + "</b><span>" + esc(partsText(x)) + "</span>" : "Fill in all three to see the total.";
    };
    [ops, hrs, rate].forEach(function (el) { el.addEventListener("input", function () { el.classList.remove("bad"); herr.textContent = ""; showTotal(); }); });
    showTotal();
    $$('input[name="ptype"]', pf).forEach(function (r) { r.addEventListener("change", function () { var h = ptype() === "Hourly"; $("#p-fixed").hidden = h; $("#p-hourly").hidden = !h; }); });
    var readPrice = function () {
      if (ptype() === "Hourly") {
        var x = parts(), bad = [[ops, x.operatives >= 1 && x.operatives % 1 === 0], [hrs, x.hours > 0], [rate, x.rate > 0]].filter(function (c) { return !c[1]; });
        if (bad.length) { bad.forEach(function (c) { c[0].classList.add("bad"); }); herr.textContent = "Enter the number of operatives, the hours and a rate greater than £0."; bad[0][0].focus(); return null; }
        return Math.round(x.operatives * x.hours * x.rate * 100) / 100;
      }
      var v = amt.value.trim(), err = $('[data-err="price"]');
      if (v === "" || isNaN(+v) || +v <= 0) { err.textContent = "Enter a price greater than £0."; amt.classList.add("bad"); amt.focus(); return null; }
      return Math.round(+v * 100) / 100;
    };
    var busy = function (on) { $$("button", pf).forEach(function (b) { b.disabled = on; }); };
    var submit = function (action) {
      var p = readPrice(); if (p == null) return;
      var pt = ptype();
      if (action === "send" && !confirm("Send " + q.ref + " to head office at " + priceText(Object.assign({ price: p, priceType: pt }, pt === "Hourly" ? parts() : {})) + "? You won't be able to change the price after this.")) return;
      busy(true); $("#p-alert").hidden = true;
      api.priceQuote(q.ref, p, $("#p-notes").value.trim(), action, pt, pt === "Hourly" ? parts() : null).then(function () {
        toast(action === "send" ? q.ref + " sent to head office." : "Price saved. The client can now see it.");
        setTimeout(function () { location.href = link("manage", q.ref); }, action === "send" ? 900 : 700);
      }).catch(function (err) { busy(false); var a = $("#p-alert"); a.textContent = err.message; a.hidden = false; });
    };
    pf.onsubmit = function (e) { e.preventDefault(); submit("save"); };
    $("[data-act=send]", pf).onclick = function () { submit("send"); };
  }

  // ---------- start ----------
  document.addEventListener("click", function (e) {
    var a = e.target.closest("[data-act]"); if (!a) return;
    if (a.dataset.act === "reset" && confirm("Reset the demo data?")) { localStorage.removeItem(LS); location.reload(); }
    if (a.dataset.act === "signout") { e.preventDefault(); auth.signOut().then(function () { dropAccount(USER && USER.email); localStorage.removeItem(SK); location.href = PAGES.home; }); }
  });
  var VIEWS = { home: viewHome, request: viewRequest, quotes: viewQuotes, manage: viewManage, hq: viewHQ };
  if (D.view === "signin") { viewSignIn(); return; }
  if (!USER) { if (D.view === "home") viewSignedOut(); else location.replace(PAGES.signIn + "?next=" + encodeURIComponent(location.pathname.split("/").pop() + location.search)); return; }
  var want = { manage: "manager", hq: "hq" }[D.view];
  if (want && USER.role !== want) { setMain('<div class="wrap empty"><h2>You don\'t have access to this page</h2><p>It\'s for ' + (want === "hq" ? "head office" : "site managers") + ' only.</p><a class="btn btn-line" href="' + PAGES.home + '">Go to the home page</a></div>'); return; }
  (VIEWS[D.view] || viewHome)();
})();
