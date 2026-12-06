/* Fuse Clause Bank: Word task pane add-in
 *
 * Reads clause files (.docx) from a SharePoint document library through
 * Microsoft Graph, signed in as the current Word user, and inserts the chosen
 * clause at the cursor. Inserted clauses take on the destination document's
 * styles, so clauses saved in the firm's styles pick up the template numbering.
 */
(function () {
  "use strict";

  const cfg = window.CLAUSE_BANK_CONFIG || {};
  const DEMO = !!cfg.demoMode || !cfg.clientId || /^PASTE/i.test(cfg.clientId);
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const SCOPES = ["https://graph.microsoft.com/Sites.Read.All", "https://graph.microsoft.com/User.Read"];
  const LS_FAV = "fuseClauseBank.favourites";
  const LS_RECENT = "fuseClauseBank.recent";
  const LS_CACHE = "fuseClauseBank.listCache";
  const FILL_TAG = "fuse-clause-bank-fill";
  const MAX_RECENT = 15;

  const state = {
    clauses: [],
    view: "all",
    query: "",
    category: "",
    openId: null,
    inWord: false,
    pca: null,
    naa: false,
    siteId: null,
    listId: null,
    listWebUrl: "",
    driveId: null,
    pendingFill: null // { ccId, placeholders: [] }
  };
  const docCache = new Map();  // clause id -> ArrayBuffer
  const htmlCache = new Map(); // clause id -> preview HTML

  const $ = (id) => document.getElementById(id);

  /* ---------- small helpers ---------- */

  function store(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { /* storage unavailable */ }
  }
  function load(key, fallback) {
    try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : fallback; } catch (e) { return fallback; }
  }
  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  }
  function textOf(v) {
    if (v == null) return "";
    if (Array.isArray(v)) return v.map(textOf).filter(Boolean).join(", ");
    if (typeof v === "object") return v.Label || v.label || v.LookupValue || v.Value || "";
    return String(v);
  }
  function toBase64(buf) {
    const bytes = new Uint8Array(buf);
    let bin = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }
  function fmtDate(iso) {
    if (!iso) return "";
    try { return new Date(iso).toLocaleDateString("en-AU", { day: "numeric", month: "short", year: "numeric" }); }
    catch (e) { return ""; }
  }
  function setStatus(msg, isError) {
    const el = $("status");
    el.textContent = msg || "";
    el.classList.toggle("error", !!isError);
  }
  let toastTimer = null;
  function toast(msg) {
    const el = $("toast");
    el.textContent = msg;
    el.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.hidden = true; }, 3500);
  }
  function highlightPlaceholders(html) {
    // Only touch text between tags, never inside tag attributes.
    return html.replace(/>([^<]+)</g, (m, text) =>
      ">" + text.replace(/\[[^\]\[]{1,120}\]/g, (p) => '<span class="placeholder">' + p + "</span>") + "<");
  }

  /* ---------- favourites and recent ---------- */

  let favourites = new Set(load(LS_FAV, []));
  let recent = load(LS_RECENT, []);

  function toggleFav(id) {
    if (favourites.has(id)) favourites.delete(id); else favourites.add(id);
    store(LS_FAV, Array.from(favourites));
    render();
  }
  function markRecent(id) {
    recent = [id].concat(recent.filter((x) => x !== id)).slice(0, MAX_RECENT);
    store(LS_RECENT, recent);
  }

  /* ---------- sign-in (Microsoft 365 account already in Word) ---------- */

  class NeedsSignIn extends Error {}

  async function getToken(interactive) {
    if (!state.pca) {
      state.naa = !!(window.Office && Office.context && Office.context.requirements &&
        Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"));
      state.pca = await msal.createNestablePublicClientApplication({
        auth: {
          clientId: cfg.clientId,
          authority: "https://login.microsoftonline.com/" + cfg.tenantId,
          redirectUri: location.origin + location.pathname
        },
        cache: { cacheLocation: "localStorage" }
      });
    }
    const pca = state.pca;
    const account = pca.getActiveAccount() || pca.getAllAccounts()[0];
    const request = { scopes: SCOPES };
    if (account) request.account = account;

    try {
      const r = await pca.acquireTokenSilent(request);
      return r.accessToken;
    } catch (silentErr) {
      // Inside current Office builds (nested app auth) Office shows the prompt itself.
      // Elsewhere a popup needs a click, so ask the user to press Sign in.
      if (!state.naa && !interactive) throw new NeedsSignIn("Sign-in needed");
      const r = await pca.acquireTokenPopup({ scopes: SCOPES });
      if (r.account) pca.setActiveAccount(r.account);
      return r.accessToken;
    }
  }

  async function graph(pathOrUrl, interactive) {
    const token = await getToken(interactive);
    const url = pathOrUrl.indexOf("http") === 0 ? pathOrUrl : GRAPH + pathOrUrl;
    const res = await fetch(url, { headers: { Authorization: "Bearer " + token } });
    if (!res.ok) {
      let detail = "";
      try { const j = await res.json(); detail = (j.error && j.error.message) || ""; } catch (e) { /* ignore */ }
      const err = new Error("Microsoft Graph " + res.status + (detail ? ": " + detail : ""));
      err.status = res.status;
      throw err;
    }
    return res.json();
  }

  /* ---------- loading the clause list ---------- */

  async function resolveLibrary(interactive) {
    if (state.driveId) return;
    const rawPath = (cfg.sitePath || "").trim().replace(/\/+$/, "");
    // Empty or "/" means the root site, e.g. https://fuselaw.sharepoint.com/Clause%20Bank
    const siteUrl = rawPath
      ? "/sites/" + cfg.siteHostname + ":" + encodeURI(rawPath.startsWith("/") ? rawPath : "/" + rawPath) + "?$select=id"
      : "/sites/" + cfg.siteHostname + "?$select=id";
    const site = await graph(siteUrl, interactive);
    state.siteId = site.id;

    const lists = await graph("/sites/" + site.id + "/lists?$select=id,displayName,webUrl&$top=200");
    const wanted = (cfg.libraryName || "").trim().toLowerCase();
    const list = (lists.value || []).find((l) => (l.displayName || "").toLowerCase() === wanted);
    if (!list) throw new Error('Could not find a library called "' + cfg.libraryName + '" on that SharePoint site.');
    state.listId = list.id;
    state.listWebUrl = list.webUrl || "";

    const drive = await graph("/sites/" + site.id + "/lists/" + list.id + "/drive?$select=id");
    state.driveId = drive.id;
  }

  function folderFromUrl(itemUrl) {
    try {
      const base = decodeURIComponent(state.listWebUrl).replace(/\/+$/, "");
      const full = decodeURIComponent(itemUrl || "");
      if (!base || full.indexOf(base) !== 0) return "";
      const parts = full.slice(base.length + 1).split("/");
      return parts.length > 1 ? parts.slice(0, -1).join(" / ") : "";
    } catch (e) { return ""; }
  }

  async function loadFromSharePoint(interactive) {
    await resolveLibrary(interactive);
    let url = "/sites/" + state.siteId + "/lists/" + state.listId +
      "/items?$expand=fields,driveItem($select=id,name,file,lastModifiedDateTime)&$top=200";
    const items = [];
    while (url) {
      const page = await graph(url);
      items.push.apply(items, page.value || []);
      url = page["@odata.nextLink"] || null;
    }
    return items
      .filter((it) => it.driveItem && it.driveItem.file && /\.docx$/i.test(it.driveItem.name))
      .map((it) => {
        const f = it.fields || {};
        const fileTitle = it.driveItem.name.replace(/\.docx$/i, "");
        return {
          id: it.driveItem.id,
          title: textOf(f.Title) || fileTitle,
          fileName: it.driveItem.name,
          category: textOf(f.Category) || folderFromUrl(it.webUrl) || "Uncategorised",
          keywords: textOf(f.Keywords),
          notes: textOf(f.Notes) || textOf(f.Description) || textOf(f._ExtendedDescription),
          modified: it.driveItem.lastModifiedDateTime,
          webUrl: it.webUrl
        };
      })
      .sort((a, b) => a.title.localeCompare(b.title));
  }

  async function loadClauses(interactive) {
    setStatus("Loading clauses…");
    try {
      if (DEMO) {
        state.clauses = window.FUSE_DEMO_CLAUSES || [];
      } else {
        state.clauses = await loadFromSharePoint(interactive);
        store(LS_CACHE, { at: Date.now(), clauses: state.clauses });
      }
      htmlCache.clear();
      docCache.clear();
      fillCategories();
      setStatus(state.clauses.length + " clauses");
      render();
    } catch (e) {
      if (e instanceof NeedsSignIn) {
        showSignIn();
        return;
      }
      console.error(e);
      const cached = load(LS_CACHE, null);
      if (cached && cached.clauses && cached.clauses.length && !state.clauses.length) {
        state.clauses = cached.clauses;
        fillCategories();
        render();
      }
      setStatus("Couldn't load clauses. " + (e.message || e), true);
    }
  }

  function showSignIn() {
    const el = $("status");
    el.classList.remove("error");
    el.innerHTML = 'Sign in with your Fuse Law Microsoft account to load clauses. <button id="signInBtn" class="btn primary" type="button">Sign in</button>';
    $("signInBtn").addEventListener("click", () => loadClauses(true));
  }

  /* ---------- clause content ---------- */

  async function getDocx(c) {
    if (docCache.has(c.id)) return docCache.get(c.id);
    const meta = await graph("/drives/" + state.driveId + "/items/" + c.id);
    const dl = meta["@microsoft.graph.downloadUrl"];
    if (!dl) throw new Error("SharePoint did not return a download link for " + c.fileName);
    const res = await fetch(dl);
    if (!res.ok) throw new Error("Download failed (" + res.status + ")");
    const buf = await res.arrayBuffer();
    docCache.set(c.id, buf);
    return buf;
  }

  async function getPreviewHtml(c) {
    if (htmlCache.has(c.id)) return htmlCache.get(c.id);
    let html;
    if (DEMO) {
      html = c.html;
    } else {
      const buf = await getDocx(c);
      const result = await mammoth.convertToHtml({ arrayBuffer: buf.slice(0) });
      html = result.value || "<p><em>(empty clause)</em></p>";
    }
    html = highlightPlaceholders(html);
    htmlCache.set(c.id, html);
    return html;
  }

  /* ---------- inserting into Word ---------- */

  async function insertClause(c, btn) {
    if (!state.inWord) {
      toast("Open this pane inside Word to insert clauses.");
      return;
    }
    if (btn) btn.disabled = true;
    try {
      await finishPendingFill(false);
      const payload = DEMO ? null : toBase64(await getDocx(c));

      const result = await Word.run(async (ctx) => {
        const sel = ctx.document.getSelection();
        const range = payload
          ? sel.insertFileFromBase64(payload, Word.InsertLocation.replace)
          : sel.insertHtml(c.html, Word.InsertLocation.replace);
        await ctx.sync();

        // Wrap the new text in a hidden content control so we can fill its
        // [placeholders] afterwards without touching the rest of the document.
        let ccId = null;
        let placeholders = [];
        try {
          const cc = range.insertContentControl();
          cc.tag = FILL_TAG;
          cc.appearance = "Hidden";
          const found = cc.search("\\[*\\]", { matchWildcards: true });
          found.load("items/text");
          cc.load("id");
          await ctx.sync();
          placeholders = Array.from(new Set(found.items.map((r) => r.text.trim()).filter((t) => t.length > 2 && t.length < 200)));
          if (placeholders.length) {
            ccId = cc.id;
          } else {
            cc.delete(true);
            await ctx.sync();
          }
        } catch (e) {
          console.warn("Placeholder scan skipped:", e);
        }
        return { ccId, placeholders };
      });

      markRecent(c.id);
      if (result.ccId) {
        state.pendingFill = result;
        showFillPanel(result.placeholders);
      } else {
        toast("Inserted: " + c.title);
      }
    } catch (e) {
      console.error(e);
      toast("Couldn't insert the clause. " + (e.message || e));
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  function showFillPanel(placeholders) {
    const form = $("fillForm");
    form.innerHTML = placeholders.map((p, i) =>
      '<label for="ph' + i + '">' + esc(p) + '</label><input id="ph' + i + '" data-ph="' + esc(p) + '" type="text" />'
    ).join("");
    $("fillPanel").hidden = false;
    const first = form.querySelector("input");
    if (first) first.focus();
  }

  async function finishPendingFill(apply) {
    const pending = state.pendingFill;
    state.pendingFill = null;
    $("fillPanel").hidden = true;
    if (!pending || !pending.ccId) return;

    const values = [];
    if (apply) {
      $("fillForm").querySelectorAll("input").forEach((inp) => {
        const v = inp.value.trim();
        if (v) values.push([inp.getAttribute("data-ph"), v]);
      });
    }
    try {
      await Word.run(async (ctx) => {
        const cc = ctx.document.contentControls.getById(pending.ccId);
        for (const pair of values) {
          const hits = cc.search(pair[0], { matchCase: true });
          hits.load("items");
          await ctx.sync();
          hits.items.forEach((r) => r.insertText(pair[1], Word.InsertLocation.replace));
        }
        cc.delete(true); // remove the wrapper, keep the clause text
        await ctx.sync();
      });
      if (apply && values.length) toast("Blanks filled.");
    } catch (e) {
      console.warn(e);
      if (apply) toast("Couldn't fill the blanks automatically. Please edit them in the document.");
    }
  }

  /* ---------- rendering ---------- */

  function fillCategories() {
    const sel = $("category");
    const cats = Array.from(new Set(state.clauses.map((c) => c.category))).sort((a, b) => a.localeCompare(b));
    const current = state.category;
    sel.innerHTML = '<option value="">All categories</option>' +
      cats.map((c) => '<option value="' + esc(c) + '">' + esc(c) + "</option>").join("");
    if (cats.indexOf(current) >= 0) sel.value = current; else state.category = "";
  }

  function matches(c) {
    if (state.category && c.category !== state.category) return false;
    if (!state.query) return true;
    const hay = (c.title + " " + c.keywords + " " + c.category + " " + c.notes + " " + c.fileName).toLowerCase();
    return state.query.toLowerCase().split(/\s+/).filter(Boolean).every((t) => hay.indexOf(t) >= 0);
  }

  function visibleClauses() {
    const byId = new Map(state.clauses.map((c) => [c.id, c]));
    if (state.view === "recent") return recent.map((id) => byId.get(id)).filter(Boolean).filter(matches);
    let list = state.clauses.filter(matches);
    if (state.view === "fav") list = list.filter((c) => favourites.has(c.id));
    return list;
  }

  function itemHtml(c) {
    const open = state.openId === c.id;
    const meta = [c.category, c.modified ? "updated " + fmtDate(c.modified) : ""].filter(Boolean).join(" · ");
    return '<li class="item' + (open ? " open" : "") + '" data-id="' + esc(c.id) + '">' +
      '<div class="item-head">' +
        '<div class="item-title"><div class="name">' + esc(c.title) + '</div>' +
          '<div class="meta">' + esc(meta) + (c.notes ? "<br>" + esc(c.notes) : "") + "</div></div>" +
        '<button class="star' + (favourites.has(c.id) ? " on" : "") + '" data-star="' + esc(c.id) + '" title="Favourite" aria-label="Favourite">' +
          (favourites.has(c.id) ? "&#9733;" : "&#9734;") + "</button>" +
      "</div>" +
      (open
        ? '<div class="item-body"><div class="preview" id="pv-' + esc(c.id) + '">Loading preview…</div>' +
          '<div class="actions"><button class="btn primary" data-insert="' + esc(c.id) + '">Insert at cursor</button>' +
          (c.webUrl ? '<a class="btn" href="' + esc(c.webUrl) + '" target="_blank" rel="noopener">Open source</a>' : "") +
          "</div></div>"
        : "") +
      "</li>";
  }

  function render() {
    const list = visibleClauses();
    const ul = $("list");
    if (state.clauses.length && !$("status").classList.contains("error") && !$("signInBtn")) {
      const filtered = state.query || state.category || state.view !== "all";
      setStatus(filtered ? list.length + " of " + state.clauses.length + " clauses" : state.clauses.length + " clauses");
    }
    if (!list.length) {
      const msg = state.view === "fav" ? "No favourites yet. Tap the star on a clause to add it."
        : state.view === "recent" ? "Clauses you insert will show here."
        : state.clauses.length ? "No clauses match your search." : "";
      ul.innerHTML = msg ? '<li class="empty">' + esc(msg) + "</li>" : "";
      return;
    }
    if (state.view === "recent") {
      ul.innerHTML = list.map(itemHtml).join("");
    } else {
      const groups = new Map();
      list.forEach((c) => {
        if (!groups.has(c.category)) groups.set(c.category, []);
        groups.get(c.category).push(c);
      });
      const names = Array.from(groups.keys()).sort((a, b) => a.localeCompare(b));
      ul.innerHTML = names.map((g) =>
        (names.length > 1 || !state.category ? '<li class="group-label">' + esc(g) + "</li>" : "") +
        groups.get(g).map(itemHtml).join("")
      ).join("");
    }
    if (state.openId) loadPreview(state.openId);
  }

  async function loadPreview(id) {
    const c = state.clauses.find((x) => x.id === id);
    const el = document.getElementById("pv-" + id);
    if (!c || !el) return;
    try {
      const html = await getPreviewHtml(c);
      const still = document.getElementById("pv-" + id);
      if (still) still.innerHTML = html;
    } catch (e) {
      if (e instanceof NeedsSignIn) { showSignIn(); return; }
      el.textContent = "Preview unavailable. " + (e.message || e);
    }
  }

  /* ---------- events ---------- */

  function wire() {
    let t = null;
    $("search").addEventListener("input", (e) => {
      clearTimeout(t);
      t = setTimeout(() => { state.query = e.target.value.trim(); render(); }, 120);
    });
    $("category").addEventListener("change", (e) => { state.category = e.target.value; render(); });
    document.querySelectorAll(".tab").forEach((b) => b.addEventListener("click", () => {
      document.querySelectorAll(".tab").forEach((x) => x.classList.toggle("active", x === b));
      state.view = b.getAttribute("data-view");
      render();
    }));
    $("refreshBtn").addEventListener("click", () => loadClauses(true));

    $("list").addEventListener("click", (e) => {
      const star = e.target.closest("[data-star]");
      if (star) { e.stopPropagation(); toggleFav(star.getAttribute("data-star")); return; }
      const ins = e.target.closest("[data-insert]");
      if (ins) {
        const c = state.clauses.find((x) => x.id === ins.getAttribute("data-insert"));
        if (c) insertClause(c, ins);
        return;
      }
      const head = e.target.closest(".item-head");
      if (head) {
        const id = head.parentElement.getAttribute("data-id");
        state.openId = state.openId === id ? null : id;
        render();
      }
    });

    $("fillApply").addEventListener("click", () => finishPendingFill(true));
    $("fillSkip").addEventListener("click", () => finishPendingFill(false));
    $("fillForm").addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); finishPendingFill(true); }
    });
  }

  function start(host) {
    state.inWord = !!(window.Word && window.Office && host === Office.HostType.Word);
    $("demoBanner").hidden = !DEMO;
    wire();
    loadClauses(false);
  }

  if (window.Office && Office.onReady) {
    Office.onReady((info) => start(info && info.host));
  } else {
    document.addEventListener("DOMContentLoaded", () => start(null));
  }
})();
