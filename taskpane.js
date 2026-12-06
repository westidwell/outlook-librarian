/* Librarian Search for Outlook. Plain JS, no build step. */
(function () {
  const C = window.LIB_CONFIG;
  const $ = (id) => document.getElementById(id);
  const REALM_BY_LETTER = { D: "decor", V: "volundr", P: "personal", S: "system" };
  const KEY_NAME = "librarianKey";
  const state = { inOutlook: false, email: "", profile: "staff", scope: "mail", demo: false, rpcId: 1 };

  // ---------- storage (mailbox roaming settings in Outlook, browser storage elsewhere) ----------
  function getKey() {
    try { if (state.inOutlook) return Office.context.roamingSettings.get(KEY_NAME) || ""; } catch (e) {}
    try { return localStorage.getItem(KEY_NAME) || ""; } catch (e) { return ""; }
  }
  function setKey(v) {
    return new Promise((done) => {
      if (state.inOutlook) {
        try { Office.context.roamingSettings.set(KEY_NAME, v); Office.context.roamingSettings.saveAsync(() => done()); return; } catch (e) {}
      }
      try { localStorage.setItem(KEY_NAME, v); } catch (e) {}
      done();
    });
  }

  // ---------- usage tracking ----------
  function track(event, detail) {
    if (!C.usage || !C.usage.on) return;
    const rec = { at: new Date().toISOString(), app: "outlook-librarian", v: C.version, who: state.email || "unknown", profile: state.profile, event, detail: detail || {} };
    try { const log = JSON.parse(localStorage.getItem("libUsage") || "[]"); log.push(rec); localStorage.setItem("libUsage", JSON.stringify(log.slice(-500))); } catch (e) {}
    if (C.usage.usageUrl) {
      try { navigator.sendBeacon(C.usage.usageUrl, JSON.stringify(rec)); } catch (e) {}
    }
  }

  // ---------- talking to the librarian (MCP JSON-RPC over HTTPS, one POST per call) ----------
  function backend() { return C.backends[C.backend]; }
  async function rpc(method, params) {
    const key = getKey();
    if (!key) throw new Error("No librarian key yet. Open settings (⚙) and paste it.");
    const res = await fetch(backend().url, {
      method: "POST",
      headers: { "Content-Type": "application/json", Accept: "application/json, text/event-stream", Authorization: "Bearer " + key, "Mcp-Protocol-Version": "2025-06-18" },
      body: JSON.stringify({ jsonrpc: "2.0", id: state.rpcId++, method, params }),
    });
    if (res.status === 401 || res.status === 403) throw new Error("The librarian turned the key away (" + res.status + ").");
    const ctype = res.headers.get("content-type") || "";
    let body;
    if (ctype.includes("text/event-stream")) {
      const txt = await res.text();
      const line = txt.split("\n").reverse().find((l) => l.startsWith("data:"));
      body = JSON.parse(line.slice(5));
    } else body = await res.json();
    if (body.error) throw new Error(body.error.message || "Librarian error");
    return body.result;
  }
  function parseTool(result) {
    if (!result) return null;
    if (result.structuredContent) return result.structuredContent;
    const t = (result.content || []).map((c) => c.text || "").join("\n");
    try { return JSON.parse(t); } catch (e) { return { text: t }; }
  }
  async function callTool(name, args, fallbackName) {
    try {
      const r = await rpc("tools/call", { name, arguments: args });
      if (r && r.isError && fallbackName) throw new Error("retry");
      return parseTool(r);
    } catch (e) {
      if (fallbackName) return parseTool(await rpc("tools/call", { name: fallbackName, arguments: args }));
      throw e;
    }
  }

  // ---------- demo cards (made up, no real data) ----------
  const DEMO = [
    { num: "D-900001", blurb: "Builder asks to reschedule a trim-out delivery for ORD000001", from: "Mail test chop (demo)", tags: ["email", "single family", "reschedule"], text: "From: CSR, Single Family. Builder super asked to move the hardware delivery for ORD000001 from Monday to Wednesday. Confirmed with dispatch." },
    { num: "D-900002", blurb: "AR sends the weekly aged trial balance for review", from: "Mail test chop (demo)", tags: ["email", "finance", "ar"], text: "From: AR Coordinator. Weekly aged trial balance attached for review. Two accounts past 60 days." },
    { num: "D-900003", blurb: "Coastal takeoff review: mullion count off by three", from: "Mail test chop (demo)", tags: ["email", "coastal", "takeoff"], text: "From: Preconstruction. Checked the AI takeoff against drawings; mullions over-counted by 3, otherwise accurate." },
    { num: "V-900004", blurb: "Volundr pitch outline (demo)", from: "Subject cards (demo)", tags: ["pitch"], text: "Demo Volundr card." },
  ];

  // ---------- search ----------
  function scopeById(id) { return C.scopes.find((s) => s.id === id); }
  function isMailCard(c) {
    const tags = (c.tags || []).map((t) => String(t).toLowerCase());
    return tags.includes("email") || /^mail/i.test(c.from || "");
  }
  async function search(question, why) {
    question = (question || "").trim();
    if (!question) return;
    const scope = scopeById(state.scope);
    $("status").textContent = "Asking the librarian…";
    $("results").innerHTML = "";
    $("go").disabled = true;
    const t0 = performance.now();
    try {
      let cards = [];
      if (state.demo) {
        const words = question.toLowerCase().split(/\W+/).filter(Boolean);
        cards = DEMO.filter((c) => scope.realms.includes(REALM_BY_LETTER[c.num[0]]))
          .map((c) => ({ ...c, meaning: words.filter((w) => (c.blurb + " " + c.text).toLowerCase().includes(w)).length }))
          .sort((a, b) => b.meaning - a.meaning);
      } else {
        const asked_by = "outlook-addin:" + state.profile;
        const per = await Promise.all(scope.realms.map((realm) =>
          callTool(backend().tool, { question, realm, limit: C.resultsPerRealm, asked_by }, "ask").catch((e) => ({ error: e.message, realm }))));
        const errs = per.filter((p) => p && p.error);
        if (errs.length === per.length) throw new Error(errs[0].error);
        const seen = new Set();
        const sketch = {};
        per.forEach((p) => String((p && p.answer_sketch) || "").split(/\n(?=\[[A-Z]-\d+\])/).forEach((line) => {
          const m = /^\[([A-Z]-\d+)\]\s*([\s\S]*)$/.exec(line.trim()); if (m) sketch[m[1]] = m[2];
        }));
        per.forEach((p) => (p && (p.cards || p.results || [])).forEach((c) => { if (!seen.has(c.num)) { seen.add(c.num); if (sketch[c.num]) c.excerpt = sketch[c.num]; cards.push(c); } }));
        cards.sort((a, b) => (b.meaning || 0) - (a.meaning || 0));
      }
      if (scope.mailOnly) cards = cards.filter(isMailCard);
      const ms = Math.round(performance.now() - t0);
      $("status").textContent = cards.length ? cards.length + " cards in " + ms + " ms · " + scope.label : "Nothing on the shelves for that in " + scope.label + ". Try other words or a wider scope.";
      cards.forEach(renderCard);
      track("search", { scope: state.scope, why: why || "typed", n: cards.length, ms });
    } catch (e) {
      $("status").innerHTML = '<span class="err"></span>';
      $("status").firstChild.textContent = friendly(e);
      track("error", { msg: String(e.message || e) });
    } finally { $("go").disabled = false; }
  }
  function friendly(e) {
    const m = String(e && e.message || e);
    if (/Failed to fetch|NetworkError|Load failed/i.test(m)) return "Couldn't reach the librarian from Outlook. The librarian needs to allow this add-in's address (CORS). " + m;
    return m;
  }

  function renderCard(c) {
    const li = document.createElement("li");
    li.className = "card realm-" + (REALM_BY_LETTER[(c.num || "D")[0]] || "decor");
    const num = document.createElement("div"); num.className = "num"; num.textContent = c.num;
    const blurb = document.createElement("div"); blurb.textContent = c.blurb || "";
    const from = document.createElement("div"); from.className = "from"; from.textContent = c.from || "";
    const tags = document.createElement("div"); tags.className = "tags"; tags.textContent = (c.tags || []).filter((t) => !/^fp:/.test(t)).slice(0, 6).join(" · ");
    li.append(num, blurb, from, tags);
    li.addEventListener("click", () => openCard(li, c));
    $("results").appendChild(li);
  }

  async function openCard(li, c) {
    if (li.dataset.open) return;
    li.dataset.open = "1";
    track("open_card", { num: c.num });
    const pre = document.createElement("pre");
    pre.textContent = "Reading the card…";
    li.appendChild(pre);
    try {
      let text = c.text;
      if (!state.demo) {
        const r = await callTool("no_clip", { num: c.num, asked_by: "outlook-addin:" + state.profile }, "read");
        text = r && (r.text || r.passage || r.body);
        if (!text) {
          // Librarian read came back without the passage: show what the search gave us.
          text = (c.excerpt ? c.excerpt + "\n\n" : "") + "(Full card text not available from the librarian right now.)";
          track("no_clip_empty", { num: c.num });
        }
      }
      pre.textContent = text || "(empty card)";
      const m = /Outlook id:\s*(\S+)/.exec(text || "");
      if (m) {
        const b = document.createElement("button");
        b.className = "ghost small"; b.textContent = "Open the email";
        b.addEventListener("click", (ev) => { ev.stopPropagation(); openEmail(m[1]); });
        li.appendChild(b);
      }
    } catch (e) { pre.textContent = friendly(e); }
  }

  function openEmail(restId) {
    track("open_email", {});
    try {
      if (state.inOutlook) {
        const ews = Office.context.mailbox.convertToEwsId(restId, Office.MailboxEnums.RestVersion.v2_0);
        Office.context.mailbox.displayMessageForm(ews);
        return;
      }
    } catch (e) {}
    window.open("https://outlook.office365.com/owa/?ItemID=" + encodeURIComponent(restId) + "&exvsurl=1&viewmodel=ReadMessageItem", "_blank", "noopener");
  }

  async function sha256hex(s) {
    const b = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s));
    return Array.from(new Uint8Array(b)).map((x) => x.toString(16).padStart(2, "0")).join("");
  }


  // ---------- chop this email (same card format as the test batch) ----------
  const SCRUB = [
    [/\b(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]\d{3}[\s.-]\d{4}\b/g, "[phone]"],
    [/\b(?:\d[ -]?){13,19}\b/g, "[number removed]"],
    [/\b\d{3}-\d{2}-\d{4}\b/g, "[number removed]"],
    [/(password|passcode|pin)\s*[:=]\s*\S+/gi, "$1: [removed]"],
    [/\b\d{2,6}\s+(?:[NSEW]\.?\s+)?(?:[A-Z][a-z]+\s+){1,3}(?:St|Street|Rd|Road|Dr|Drive|Ln|Lane|Ct|Court|Blvd|Ave|Avenue|Way|Trl|Trail|Pkwy|Cir|Circle|Pl|Place|Loop|Hwy)\b\.?/g, "[address]"],
  ];
  function scrub(t) { let o = String(t || ""); SCRUB.forEach(([rx, rep]) => { o = o.replace(rx, rep); }); return o; }
  function normSubject(s) { return String(s || "").replace(/^\s*((re|fw|fwd)\s*:\s*)+/gi, "").replace(/\s+/g, " ").trim(); }
  function whenCT(d) {
    try { return new Date(d).toLocaleString("en-US", { timeZone: "America/Chicago", weekday: "short", month: "short", day: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" }) + " CT"; }
    catch (e) { return String(d || ""); }
  }
  function people(list) { return (list || []).map((p) => p.displayName || p.emailAddress || "").filter(Boolean).join(", ").slice(0, 300); }
  function bodyText(item) {
    return new Promise((ok, bad) => item.body.getAsync(Office.CoercionType.Text, (r) => r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value || "") : bad(new Error("Couldn't read the email body."))));
  }
  function chopped() { try { return JSON.parse((state.inOutlook && Office.context.roamingSettings.get("chopped")) || localStorage.getItem("libChopped") || "{}"); } catch (e) { return {}; } }
  function rememberChop(fp, info) {
    const m = chopped(); m[fp] = info;
    const keys = Object.keys(m); while (keys.length > 300) delete m[keys.shift()];
    const s = JSON.stringify(m);
    try { if (state.inOutlook) { Office.context.roamingSettings.set("chopped", s); Office.context.roamingSettings.saveAsync(() => {}); } } catch (e) {}
    try { localStorage.setItem("libChopped", s); } catch (e) {}
  }

  async function prepChop() {
    const cfg = C.chop || {};
    const item = Office.context.mailbox.item;
    if (!item) throw new Error("Open an email first.");
    const subject = normSubject(item.subject) || "(no subject)";
    const sender = item.from ? (item.from.displayName || item.from.emailAddress) : "unknown";
    let restId = "";
    try { restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0); } catch (e) {}
    const raw = (await bodyText(item)).replace(/\r/g, "").replace(/\n{3,}/g, "\n\n").trim();
    if (!raw) throw new Error("This email has no text to chop.");
    const fp = await sha256hex(subject.toLowerCase() + "\n" + raw.replace(/\s+/g, " ").toLowerCase());
    let body = scrub(raw);
    const max = (cfg.cardChars || 1900) * (cfg.maxCards || 12);
    let cut = false;
    if (body.length > max) { body = body.slice(0, max); cut = true; }
    const head = ["EMAIL | " + whenCT(item.dateTimeCreated) + " | From: " + sender, "To: " + people(item.to)];
    if ((item.cc || []).length) head.push("Cc: " + people(item.cc));
    head.push("Subject: " + scrub(subject), "Context: Filed from Outlook with Chop this email by " + (state.email || "unknown") + ".");
    const tail = [];
    const att = (item.attachments || []).filter((a) => !a.isInline).map((a) => a.name);
    if (att.length) tail.push("Attachments: " + att.join(", ").slice(0, 300));
    if (cut) tail.push("(Long thread: the rest was left off.)");
    tail.push("Fingerprint: " + fp.slice(0, 16));
    if (restId) tail.push("Outlook id: " + restId);
    const size = cfg.cardChars || 1900;
    const parts = []; for (let i = 0; i < body.length; i += size) parts.push(body.slice(i, i + size));
    const first = String(sender).split(/\s+/)[0] || "Mail";
    const passages = parts.map((p, i) => ({
      blurb: (first + ": " + scrub(subject) + (parts.length > 1 ? " (part " + (i + 1) + " of " + parts.length + ")" : "")).slice(0, 140),
      text: head.join("\n") + "\n\n" + p + "\n\n" + tail.join("\n"),
      tags: (cfg.tags || ["email"]).concat(["from " + String(sender).toLowerCase()].map((t) => t.slice(0, 40)), ["fp:" + fp.slice(0, 12)]),
    }));
    return { fp: fp.slice(0, 16), subject, sender, passages, title: "Email: " + scrub(subject).slice(0, 80) + " (" + whenCT(item.dateTimeCreated).replace(/,? \d{1,2}:\d{2}.*$/, "") + ")" };
  }

  let pendingChop = null;
  async function startChop() {
    $("chopBox").hidden = false; $("chopGo").hidden = true;
    $("chopMsg").textContent = "Reading the email…"; $("chopPreview").textContent = "";
    try {
      if (!state.demo && !getKey()) throw new Error("No librarian key yet. Open settings (⚙) and paste it.");
      pendingChop = await prepChop();
      const prior = chopped()[pendingChop.fp];
      const n = pendingChop.passages.length;
      $("chopMsg").textContent = (prior ? "Already shelved " + prior.at.slice(0, 10) + " as " + prior.cards + ". Shelve again? " : "") +
        "This becomes " + n + " card" + (n > 1 ? "s" : "") + " on the " + ((C.chop || {}).realm || "decor") + " shelves. Phone numbers, street addresses and long numbers are taken out. Check it, then shelve.";
      $("chopPreview").textContent = pendingChop.passages[0].text.slice(0, 1500) + (n > 1 ? "\n\n…plus " + (n - 1) + " more" : "");
      $("chopGo").hidden = false; $("chopGo").disabled = false;
      track("chop_preview", { cards: n, again: !!prior });
    } catch (e) { $("chopMsg").innerHTML = '<span class="err"></span>'; $("chopMsg").firstChild.textContent = friendly(e); }
  }

  async function doChop() {
    if (!pendingChop) return;
    const job = pendingChop;
    $("chopGo").disabled = true; $("chopMsg").textContent = "Shelving…";
    try {
      const cfg = C.chop || {};
      const by = "outlook-addin:" + state.profile;
      let r = state.demo ? { room: "R-DEMO", first_card: "D-900100", pending: 0 } :
        await callTool("chop", { by, realm: cfg.realm || "decor", surface: "email", title: job.title, operators: [String(job.sender)], operator_said: false, tags: cfg.tags || ["email"], passages: job.passages });
      if (r && r.isError) throw new Error(r.text || "The librarian refused the chop.");
      let guard = 0;
      while (r && r.pending > 0 && guard++ < 10) {
        const f = await callTool("chop", { by, finish: true, room: r.room });
        r = Object.assign({}, r, { pending: f && f.pending != null ? f.pending : 0 });
      }
      const first = r && (r.first_card || (r.cards && r.cards[0] && (r.cards[0].num || r.cards[0])));
      const last = r && (r.last_card || (r.cards && r.cards.length && (r.cards[r.cards.length - 1].num || r.cards[r.cards.length - 1])));
      const label = first ? (last && last !== first ? first + " to " + last : first) : (r && r.room) || "the shelves";
      rememberChop(job.fp, { at: new Date().toISOString(), cards: label, room: r && r.room });
      $("chopMsg").innerHTML = '<span class="ok"></span>';
      $("chopMsg").firstChild.textContent = "Shelved: " + label + (r && r.room ? " in back room " + r.room : "") + ". Search finds it now.";
      $("chopPreview").textContent = (r && r.text) ? r.text.slice(0, 600) : "";
      $("chopGo").hidden = true; pendingChop = null;
      track("chop", { cards: job.passages.length, room: r && r.room });
    } catch (e) {
      $("chopGo").disabled = false;
      $("chopMsg").innerHTML = '<span class="err"></span>'; $("chopMsg").firstChild.textContent = friendly(e);
      track("chop_error", { msg: String(e.message || e) });
    }
  }

  // ---------- scopes by profile ----------
  function renderScopes() {
    const allowed = (C.profiles[state.profile] || C.profiles.staff).scopes;
    const nav = $("scopes"); nav.innerHTML = "";
    C.scopes.forEach((s) => {
      const b = document.createElement("button");
      b.className = "chip" + (allowed.includes(s.id) ? "" : " locked");
      b.textContent = s.label;
      b.setAttribute("aria-pressed", String(s.id === state.scope));
      b.title = allowed.includes(s.id) ? "Search " + s.label : "Your profile can't search " + s.label;
      b.disabled = !allowed.includes(s.id);
      b.addEventListener("click", () => { state.scope = s.id; track("scope", { scope: s.id }); renderScopes(); if ($("q").value) search($("q").value, "scope"); });
      nav.appendChild(b);
    });
  }

  function relatedQuestion() {
    try {
      const it = Office.context.mailbox.item;
      if (it && it.subject) return String(it.subject).replace(/^(re|fw|fwd)\s*:\s*/gi, "");
    } catch (e) {}
    return "";
  }

  // ---------- wire up ----------
  async function start() {
    $("ver").textContent = C.version;
    $("backendLabel").textContent = backend().label;
    try {
      if (window.Office && Office.context && Office.context.mailbox) {
        state.inOutlook = true;
        state.email = (Office.context.mailbox.userProfile.emailAddress || "").toLowerCase();
      }
    } catch (e) {}
    state.profile = (await sha256hex((state.email || "").toLowerCase()).then((k) => C.people[k]).catch(() => null)) || "staff";
    $("who").textContent = (state.email || "outside Outlook") + " · " + (C.profiles[state.profile] || {}).label;
    if (!state.inOutlook) $("related").hidden = true;
    if (!state.inOutlook || !(C.chop && C.chop.on)) $("chop").hidden = true;
    renderScopes();
    if (!getKey()) $("settings").hidden = false;

    $("gear").onclick = () => { $("settings").hidden = !$("settings").hidden; };
    $("saveKey").onclick = async () => { await setKey($("key").value.trim()); $("key").value = ""; state.demo = false; $("settingsMsg").textContent = "Saved."; track("key_saved"); };
    $("testKey").onclick = async () => {
      $("settingsMsg").textContent = "Testing…";
      try { await rpc("tools/list", {}); $("settingsMsg").textContent = "Connected to the librarian."; track("key_test", { ok: true }); }
      catch (e) { $("settingsMsg").textContent = friendly(e); track("key_test", { ok: false }); }
    };
    $("demo").onclick = () => { state.demo = true; $("settings").hidden = true; $("status").textContent = "Demo mode: made-up cards, nothing real."; track("demo"); };
    $("searchForm").onsubmit = (e) => { e.preventDefault(); search($("q").value, "typed"); };
    $("related").onclick = () => { const q = relatedQuestion(); if (q) { $("q").value = q; search(q, "related"); } };
    $("chop").onclick = () => startChop();
    $("chopGo").onclick = () => doChop();
    $("chopCancel").onclick = () => { pendingChop = null; $("chopBox").hidden = true; };
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { pendingChop = null; $("chopBox").hidden = true; }); } catch (e) {}
    track("open", { inOutlook: state.inOutlook });
  }

  if (window.Office && Office.onReady) Office.onReady(() => start()); else document.addEventListener("DOMContentLoaded", start);
})();
