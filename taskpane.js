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
    track("open", { inOutlook: state.inOutlook });
  }

  if (window.Office && Office.onReady) Office.onReady(() => start()); else document.addEventListener("DOMContentLoaded", start);
})();
