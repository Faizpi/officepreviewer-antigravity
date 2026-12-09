import {
  App,
  applyDocumentTheme,
  applyHostFonts,
} from "@modelcontextprotocol/ext-apps";

const MAX_IN_FLIGHT = 2;
const MAX_PAGE_CACHE = 18;
const SUPPORTED_PATH_RE = /\.(docx|doc|rtf|pdf|xlsx|xlsm|xls|csv|tsv|pptx|ppt|ppsx|pps)$/i;

const state = {
  status: "loading", // loading | picker | ready | error
  loadingMessage: "Memindai berkas terbaru di PC ini...",
  errorMessage: "",
  recentFiles: [],
  recentCounts: { all: 0, docx: 0, sheet: 0, pdf: 0, ppt: 0 },
  recentLoading: false,
  quickFolders: [],
  fileFilter: "",
  kindFilter: "all", // all | docx | sheet | pdf | ppt
  pickerTab: "recent", // recent | browse
  fileModalOpen: false,
  pickingNative: false,
  browse: {
    loading: false,
    error: "",
    mode: "roots", // roots | directory
    currentPath: "",
    parentPath: "",
    breadcrumbs: [],
    quickFolders: [],
    drives: [],
    folders: [],
    files: [],
    totalFilesInDir: 0,
  },
  doc: null,
  mountedDocKey: "",
  outlineTree: [],
  collapsedIds: new Set(),
  currentPage: 1,
  zoomMode: "fit",
  pageSlots: new Map(),
  pageCache: new Map(),
  loadingPages: new Set(),
  pendingHighlightScrollPage: 0,
  usageClock: 0,
  scrollSuppressUntil: 0,
  navOpen: window.innerWidth >= 740,
  navTab: "headings", // headings | pages | results
  searchInput: "",
  searchQuery: "",
  searching: false,
  searchResult: null,
  activeHitIdx: -1,
  thumbs: [],
  thumbsLoadedUpTo: 0,
  thumbsLoading: false,
  sheetData: null,
  activeSheet: "",
  sheetSearch: "",
  sheetOffset: 0,
  themeOverride: "light",
  hostTheme: "light",
  canFullscreen: false,
  displayMode: "inline",
  lastTrigger: null,
  toastText: "",
};

const app = new App({ name: "Office Document Previewer", version: "2.0.0" }, {});

let shellMounted = false;
let toolbarMount;
let backdropMount;
let navMount;
let canvasEl;
let statusbarMount;
let modalMount;
let toastMount;
let observer = null;
let pagesStackEl = null;
let toastTimer = null;
let scrollRaf = 0;

const highQueue = [];
const lowQueue = [];
let inFlight = 0;

function pumpQueue() {
  while (inFlight < MAX_IN_FLIGHT) {
    const job = highQueue.shift() ?? lowQueue.shift();
    if (!job) break;
    inFlight++;
    job
      .fn()
      .then((res) => job.resolve(res))
      .catch((err) => job.reject(err))
      .finally(() => {
        inFlight--;
        pumpQueue();
      });
  }
}

function callTool(name, args = {}, priority = "high") {
  return new Promise((resolve, reject) => {
    const job = {
      fn: async () => {
        const res = await app.callServerTool({ name, arguments: args });
        if (res.isError) {
          const msg =
            res.structuredContent?.error ??
            res.content?.map((c) => ("text" in c ? c.text : "")).join(" ") ??
            "Terjadi kesalahan saat memproses berkas.";
          throw new Error(msg);
        }
        return res.structuredContent ?? {};
      },
      resolve,
      reject,
    };
    if (priority === "high") highQueue.push(job);
    else lowQueue.push(job);
    pumpQueue();
  });
}

function makeIcon(d1, d2) {
  const ns = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(ns, "svg");
  svg.setAttribute("viewBox", "0 0 16 16");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  svg.setAttribute("stroke-width", "1.5");
  svg.setAttribute("stroke-linecap", "round");
  svg.setAttribute("stroke-linejoin", "round");
  svg.setAttribute("class", "icon-svg");
  svg.setAttribute("aria-hidden", "true");
  const p1 = document.createElementNS(ns, "path");
  p1.setAttribute("d", d1);
  svg.append(p1);
  if (d2) {
    const p2 = document.createElementNS(ns, "path");
    p2.setAttribute("d", d2);
    svg.append(p2);
  }
  return svg;
}

const Icons = {
  sidebar: () => makeIcon("M2.25 3.25h11.5v9.5H2.25z", "M6 3.25v9.5"),
  folder: () => makeIcon("M2 4.25h4l1.2 1.5h6.8v6.5H2z"),
  folderOpen: () => makeIcon("M2 4.25h3.8l1.2 1.5H13v2H3.4L2 12.25z", "M2 12.25h10.5L14 7.75H3.4"),
  drive: () => makeIcon("M2.5 5.25h11v5.5h-11z", "M10.5 8h1"),
  search: () => makeIcon("M7 11.5a4.5 4.5 0 1 0 0-9 4.5 4.5 0 0 0 0 9z", "M10.4 10.4L14 14"),
  chevLeft: () => makeIcon("M10 3.5L5.5 8 10 12.5"),
  chevRight: () => makeIcon("M6 3.5L10.5 8 6 12.5"),
  chevDown: () => makeIcon("M3.5 6L8 10.5 12.5 6"),
  chevUp: () => makeIcon("M3.5 10L8 5.5 12.5 10"),
  refresh: () => makeIcon("M13 8a5 5 0 1 1-1.4-3.5", "M13 2.5v2.7h-2.7"),
  copy: () => makeIcon("M5.5 2.5h7v9h-7z", "M3.5 5.5v8h7"),
  sun: () => makeIcon("M8 5.2a2.8 2.8 0 1 0 0 5.6 2.8 2.8 0 0 0 0-5.6z", "M8 1.5v1.5M8 13v1.5M1.5 8H3M13 8h1.5"),
  moon: () => makeIcon("M12.6 10.2A5.2 5.2 0 0 1 5.8 3.4a5.5 5.5 0 1 0 6.8 6.8z"),
  expand: () => makeIcon("M9.5 2.5h4v4M6.5 13.5h-4v-4", "M13.5 2.5L9.2 6.8M2.5 13.5l4.3-4.3"),
  uploadLocal: () => makeIcon("M8 11V3.5M5 6.5L8 3.5l3 3", "M2.5 11.5v1.75h11V11.5"),
  upArrow: () => makeIcon("M8 12.5V4M4.5 7.5L8 4l3.5 3.5"),
};

function el(tag, attrs = {}, children = []) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === false) continue;
    if (v === true) node.setAttribute(k, "");
    else node.setAttribute(k, v);
  }
  for (const ch of children) {
    if (ch === null || ch === undefined || ch === false) continue;
    node.append(typeof ch === "string" ? document.createTextNode(ch) : ch);
  }
  return node;
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function badgeLabel(kind, ext) {
  if (ext) return ext.toUpperCase();
  if (kind === "docx") return "DOCX";
  if (kind === "pdf") return "PDF";
  if (kind === "ppt") return "PPTX";
  return "XLSX";
}

function isPagedDoc(doc) {
  return !!doc && (doc.kind === "docx" || doc.kind === "pdf" || doc.kind === "ppt");
}

function unitLabel(doc, cap = false) {
  const word = doc?.kind === "ppt" ? "slide" : "halaman";
  return cap ? word.charAt(0).toUpperCase() + word.slice(1) : word;
}

function showToast(text) {
  state.toastText = text;
  if (toastTimer !== null) window.clearTimeout(toastTimer);
  renderChrome();
  toastTimer = window.setTimeout(() => {
    state.toastText = "";
    renderChrome();
  }, 1900);
}

function copySelectedText() {
  const sel = window.getSelection();
  const txt = sel ? sel.toString() : "";
  if (!txt || !txt.trim()) return false;
  if (navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(txt).catch(() => {
      document.execCommand("copy");
    });
  } else {
    document.execCommand("copy");
  }
  showToast("Teks disalin ke papan klip");
  return true;
}

function buildOutlineTree(items) {
  const roots = [];
  const stack = [];
  items.forEach((item, idx) => {
    const node = { ...item, id: idx, children: [] };
    while (stack.length > 0 && stack[stack.length - 1].level >= node.level) {
      stack.pop();
    }
    if (stack.length === 0) roots.push(node);
    else stack[stack.length - 1].children.push(node);
    stack.push(node);
  });
  return roots;
}

function activeOutlineIndex(items, page) {
  let found = -1;
  for (let i = 0; i < items.length && items[i].page <= page; i++) {
    found = i;
  }
  return found;
}

function pageLabelFor(page) {
  const labels = state.doc?.pageLabels;
  return labels && page >= 1 && page <= labels.length ? labels[page - 1] : String(page);
}

function effectiveRenderScale() {
  if (state.zoomMode === "fit") return 1.55;
  return Math.min(2.4, Math.max(1, state.zoomMode * 1.55));
}

function applyThemeNow() {
  const active = state.themeOverride ?? state.hostTheme;
  document.documentElement.setAttribute("data-theme", active);
  applyDocumentTheme(active);
}

function applyHostContext(ctx) {
  if (ctx.theme === "dark" || ctx.theme === "light") {
    state.hostTheme = ctx.theme;
  }
  applyThemeNow();
  if (ctx.styles?.css?.fonts) applyHostFonts(ctx.styles.css.fonts);
  if (ctx.displayMode) {
    state.displayMode = ctx.displayMode;
    document.documentElement.dataset.displayMode = ctx.displayMode;
  }
  state.canFullscreen = !!ctx.availableDisplayModes?.includes("fullscreen");
  if (ctx.safeAreaInsets) {
    const { top, right, bottom, left } = ctx.safeAreaInsets;
    document.body.style.padding = `${top}px ${right}px ${bottom}px ${left}px`;
  }
  renderChrome();
}

function ensureShell() {
  if (shellMounted) return;
  const root = document.getElementById("app-root");
  if (!root) return;

  toolbarMount = el("div", { class: "slot-contents" });
  backdropMount = el("div", { class: "slot-contents" });
  navMount = el("div", { class: "slot-contents" });
  canvasEl = el("main", { class: "canvas-scroll", "aria-live": "polite" });
  statusbarMount = el("div", { class: "slot-contents" });
  modalMount = el("div", { class: "slot-contents" });
  toastMount = el("div", { class: "slot-contents" });

  canvasEl.addEventListener("scroll", () => {
    if (scrollRaf) return;
    scrollRaf = window.requestAnimationFrame(() => {
      scrollRaf = 0;
      syncPageFromScroll();
    });
  });

  canvasEl.addEventListener("copy", () => {
    if ((window.getSelection()?.toString() ?? "").trim()) {
      showToast("Teks disalin");
    }
  });

  const col = el("div", { class: "canvas-col" }, [canvasEl, statusbarMount, toastMount]);
  const split = el("div", { class: "mac-split" }, [backdropMount, navMount, col, modalMount]);
  const win = el("div", { class: "mac-window" }, [toolbarMount, split]);
  root.replaceChildren(win);
  shellMounted = true;
}

function pageSlotSizing(page) {
  const sizes = state.doc?.pageSizes;
  const pair = sizes && page >= 1 && page <= sizes.length ? sizes[page - 1] : [595.15, 842];
  const w = pair[0] || 595.15;
  const h = pair[1] || 842;
  const isLandscape = w > h * 1.1;
  const aspect = `${w} / ${h}`;
  if (state.zoomMode === "fit") {
    return {
      widthStyle: isLandscape ? "min(100%, 920px)" : "min(100%, 790px)",
      aspect,
    };
  }
  const baseWidth = isLandscape ? 860 : 760;
  return {
    widthStyle: `${Math.round(baseWidth * state.zoomMode)}px`,
    aspect,
  };
}

function resetPagesStack() {
  if (observer) {
    observer.disconnect();
    observer = null;
  }
  state.pageSlots.clear();
  state.pageCache.clear();
  state.loadingPages.clear();
  pagesStackEl = null;
  state.mountedDocKey = "";
}

function buildHighlightsLayer(page, highlights) {
  if (!state.searchQuery || !highlights || highlights.length === 0) return null;
  const activeHit =
    state.activeHitIdx >= 0 && state.searchResult
      ? state.searchResult.hits[state.activeHitIdx]
      : null;
  const activeOnPage = activeHit && activeHit.page === page ? activeHit.matchIndexOnPage : -1;
  const layer = el("div", { class: "hl-layer" });
  for (const h of highlights) {
    const box = el("div", {
      class: h.idx === activeOnPage ? "hl-box active" : "hl-box",
    });
    box.style.left = `${h.xPct}%`;
    box.style.top = `${h.yPct}%`;
    box.style.width = `${h.wPct}%`;
    box.style.height = `${h.hPct}%`;
    layer.append(box);
  }
  return layer;
}

function calibrateTextLayer(slot, linesMeta) {
  const slotW = slot.clientWidth;
  if (!slotW || !slot.isConnected) return;
  for (const { span, wPct } of linesMeta) {
    const targetW = (wPct / 100) * slotW;
    const actualW = span.offsetWidth;
    if (actualW > 2 && targetW > 2) {
      const ratio = targetW / actualW;
      if (ratio > 0.35 && ratio < 2.2) {
        span.style.transform = `scaleX(${ratio.toFixed(4)})`;
      }
    }
  }
}

function paintPageSlot(slot, payload) {
  const page = payload.page;
  const unit = unitLabel(state.doc, false);
  const children = [
    el("img", {
      class: "paper-img",
      src: payload.imageDataUrl,
      alt: `${state.doc?.name ?? "Dokumen"} ${unit} ${page}`,
      draggable: "false",
    }),
  ];
  const hl = buildHighlightsLayer(page, payload.highlights ?? []);
  if (hl) children.push(hl);

  const textLines = payload.textLines ?? [];
  if (textLines.length > 0) {
    const textLayer = el("div", { class: "text-layer" });
    const linesMeta = [];
    for (let i = 0; i < textLines.length; i++) {
      const ln = textLines[i];
      const sp = document.createElement("span");
      sp.className = "tl-line";
      sp.dataset.f = ln.f;
      sp.style.left = `${ln.x}%`;
      sp.style.top = `${ln.y}%`;
      sp.style.fontSize = `${ln.fs}cqw`;
      sp.textContent = ln.t;
      textLayer.append(sp);
      if (i < textLines.length - 1) textLayer.append(document.createTextNode("\n"));
      linesMeta.push({ span: sp, wPct: ln.w });
    }
    children.push(textLayer);
    slot.replaceChildren(...children);
    slot.dataset.loaded = "1";
    window.requestAnimationFrame(() => calibrateTextLayer(slot, linesMeta));
  } else {
    slot.replaceChildren(...children);
    slot.dataset.loaded = "1";
  }

  if (state.pendingHighlightScrollPage === page) {
    state.pendingHighlightScrollPage = 0;
    window.requestAnimationFrame(() => {
      const activeBox = slot.querySelector(".hl-box.active");
      if (activeBox) activeBox.scrollIntoView({ block: "center", behavior: "smooth" });
    });
  }
}

function refreshAllHighlights() {
  for (const [page, cached] of state.pageCache.entries()) {
    const slot = state.pageSlots.get(page);
    if (!slot || slot.dataset.loaded !== "1") continue;
    const old = slot.querySelector(".hl-layer");
    if (old) old.remove();
    const fresh = buildHighlightsLayer(page, cached.payload.highlights ?? []);
    if (fresh) {
      const tl = slot.querySelector(".text-layer");
      if (tl) slot.insertBefore(fresh, tl);
      else slot.append(fresh);
    }
  }
}

function paintPlaceholder(slot, page) {
  const lbl = pageLabelFor(page);
  const uCap = unitLabel(state.doc, true);
  const text = lbl !== String(page) ? `${uCap} ${lbl} (PDF ${page})` : `${uCap} ${page}`;
  slot.dataset.loaded = "0";
  slot.replaceChildren(el("div", { class: "page-placeholder" }, [text]));
}

function prunePageCache() {
  if (state.pageCache.size <= MAX_PAGE_CACHE) return;
  const entries = Array.from(state.pageCache.entries());
  entries.sort(
    (a, b) => Math.abs(b[0] - state.currentPage) - Math.abs(a[0] - state.currentPage)
  );
  while (state.pageCache.size > MAX_PAGE_CACHE && entries.length > 0) {
    const [pg] = entries.shift();
    if (Math.abs(pg - state.currentPage) <= 2) continue;
    state.pageCache.delete(pg);
    const slot = state.pageSlots.get(pg);
    if (slot) paintPlaceholder(slot, pg);
  }
}

async function loadPage(page, highPriority = false) {
  if (!isPagedDoc(state.doc) || state.doc.renderMode === "blocks_fallback") return;
  const total = state.doc.pageCount ?? 1;
  if (page < 1 || page > total) return;

  const docPath = state.doc.path;
  const scale = effectiveRenderScale();
  const q = state.searchQuery;
  const cached = state.pageCache.get(page);
  if (cached && cached.query === q && Math.abs(cached.scale - scale) < 0.05) {
    cached.lastUsed = ++state.usageClock;
    const slot = state.pageSlots.get(page);
    if (slot && slot.dataset.loaded !== "1") paintPageSlot(slot, cached.payload);
    return;
  }

  if (state.loadingPages.has(page)) return;
  state.loadingPages.add(page);
  try {
    const res = await callTool(
      "app_render_page",
      { path: docPath, page, scale, query: q },
      highPriority ? "high" : "low"
    );
    if (!state.doc || state.doc.path !== docPath) return;
    state.pageCache.set(page, {
      payload: res,
      query: q,
      scale,
      lastUsed: ++state.usageClock,
    });
    const slot = state.pageSlots.get(page);
    if (slot) paintPageSlot(slot, res);
    prunePageCache();
  } catch (err) {
    const slot = state.pageSlots.get(page);
    if (slot && slot.dataset.loaded !== "1") {
      const msg = err instanceof Error ? err.message : String(err);
      slot.replaceChildren(
        el("div", { class: "page-placeholder" }, [`Gagal memuat ${unitLabel(state.doc)} ${page}: ${msg}`])
      );
    }
  } finally {
    state.loadingPages.delete(page);
  }
}

function syncPageFromScroll() {
  if (!isPagedDoc(state.doc) || state.doc.renderMode === "blocks_fallback") return;
  if (!pagesStackEl || Date.now() < state.scrollSuppressUntil) return;
  const targetY = canvasEl.scrollTop + canvasEl.clientHeight * 0.34;
  let bestPage = state.currentPage;
  let bestDist = Number.POSITIVE_INFINITY;
  for (const [pg, slot] of state.pageSlots.entries()) {
    const top = slot.offsetTop;
    const bottom = top + slot.offsetHeight;
    const dist = targetY < top ? top - targetY : targetY > bottom ? targetY - bottom : 0;
    if (dist < bestDist) {
      bestDist = dist;
      bestPage = pg;
    }
  }
  if (bestPage !== state.currentPage) {
    state.currentPage = bestPage;
    syncActivePageIndicators();
  }
}

function mountPagesStack() {
  const doc = state.doc;
  if (!doc) return;
  const key = `${doc.path}|${doc.modifiedIso}|${doc.pageCount}`;
  if (state.mountedDocKey === key && pagesStackEl) {
    applyZoomToSlots();
    return;
  }
  resetPagesStack();
  state.mountedDocKey = key;
  const total = doc.pageCount ?? 1;
  const stack = el("div", {
    class: state.zoomMode === "fit" ? "pages-stack" : "pages-stack zoom-free",
  });
  pagesStackEl = stack;
  observer = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const pg = Number(entry.target.dataset.page || "0");
        if (pg >= 1) loadPage(pg, false);
      }
    },
    { root: canvasEl, rootMargin: "650px 0px", threshold: 0.01 }
  );

  for (let p = 1; p <= total; p++) {
    const { widthStyle, aspect } = pageSlotSizing(p);
    const slot = el("div", { class: "page-slot", "data-page": String(p) });
    slot.style.width = widthStyle;
    slot.style.aspectRatio = aspect;
    paintPlaceholder(slot, p);
    state.pageSlots.set(p, slot);
    stack.append(slot);
    observer.observe(slot);
  }
  canvasEl.replaceChildren(stack);
}

function applyZoomToSlots() {
  if (!pagesStackEl) return;
  pagesStackEl.className =
    state.zoomMode === "fit" ? "pages-stack" : "pages-stack zoom-free";
  for (const [pg, slot] of state.pageSlots.entries()) {
    const { widthStyle, aspect } = pageSlotSizing(pg);
    slot.style.width = widthStyle;
    slot.style.aspectRatio = aspect;
  }
  const curSlot = state.pageSlots.get(state.currentPage);
  if (curSlot) {
    state.scrollSuppressUntil = Date.now() + 140;
    canvasEl.scrollTop = Math.max(0, curSlot.offsetTop - 12);
  }
  for (let d = -1; d <= 1; d++) {
    loadPage(state.currentPage + d, d === 0);
  }
}

async function jumpToPage(page, scrollToHighlight = false) {
  if (!isPagedDoc(state.doc) || state.doc.renderMode === "blocks_fallback") return;
  const total = state.doc.pageCount ?? 1;
  const clamped = Math.max(1, Math.min(total, page));
  state.currentPage = clamped;
  if (scrollToHighlight) state.pendingHighlightScrollPage = clamped;

  const slot = state.pageSlots.get(clamped);
  if (slot) {
    state.scrollSuppressUntil = Date.now() + 180;
    canvasEl.scrollTop = Math.max(0, slot.offsetTop - 10);
  }
  syncActivePageIndicators();
  await loadPage(clamped, true);
  if (clamped + 1 <= total) loadPage(clamped + 1, false);
  if (clamped - 1 >= 1) loadPage(clamped - 1, false);
}

async function fetchRecentFiles(query = state.fileFilter, kind = state.kindFilter, refresh = false) {
  state.recentLoading = true;
  renderAll();
  try {
    const res = await callTool(
      "app_list_files",
      { query, kind, refresh, limit: 80 },
      "high"
    );
    state.recentFiles = res.files ?? [];
    if (res.counts) state.recentCounts = res.counts;
    if (state.status === "loading" && !state.doc) {
      state.status = "picker";
    }
  } catch (err) {
    state.errorMessage = err instanceof Error ? err.message : String(err);
    if (!state.doc) state.status = "error";
  } finally {
    state.recentLoading = false;
    renderAll();
  }
}

async function browseDirectory(path = "", kind = state.kindFilter, query = state.fileFilter) {
  state.browse.loading = true;
  state.browse.error = "";
  renderAll();
  try {
    const res = await callTool("app_browse_directory", { path, kind, query }, "high");
    state.browse = {
      loading: false,
      error: "",
      mode: res.mode ?? "roots",
      currentPath: res.currentPath ?? "",
      parentPath: res.parentPath ?? "",
      breadcrumbs: res.breadcrumbs ?? [],
      quickFolders: res.quickFolders ?? state.quickFolders,
      drives: res.drives ?? [],
      folders: res.folders ?? [],
      files: res.files ?? [],
      totalFilesInDir: res.totalFilesInDir ?? 0,
    };
    if (res.quickFolders?.length) state.quickFolders = res.quickFolders;
  } catch (err) {
    state.browse.loading = false;
    state.browse.error = err instanceof Error ? err.message : String(err);
  }
  renderAll();
}

async function pickFromLocalPcDialog() {
  if (state.pickingNative) return;
  state.pickingNative = true;
  renderAll();
  try {
    const initDir = state.browse.currentPath || "";
    const res = await callTool("app_pick_local_file", { initialDir: initDir }, "high");
    state.pickingNative = false;
    if (!res.cancelled && res.path) {
      await openDocumentByPath(res.path, 1, "");
      return;
    }
    renderAll();
  } catch (err) {
    state.pickingNative = false;
    showToast(`Gagal membuka pemilih berkas: ${err instanceof Error ? err.message : String(err)}`);
    renderAll();
  }
}

async function openDocumentByPath(rawPath, initPage = 1, initSheet = "") {
  const cleaned = rawPath.trim();
  if (!cleaned) return;
  state.fileModalOpen = false;
  state.status = "loading";
  const lower = cleaned.toLowerCase();
  if (lower.endsWith(".pptx") || lower.endsWith(".ppt") || lower.endsWith(".ppsx")) {
    state.loadingMessage = "Menyiapkan slide presentasi dari Microsoft PowerPoint...";
  } else if (lower.endsWith(".docx") || lower.endsWith(".doc") || lower.endsWith(".rtf")) {
    state.loadingMessage = "Menyiapkan halaman dan peta judul dari Microsoft Word...";
  } else if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm") || lower.endsWith(".xls") || lower.endsWith(".csv") || lower.endsWith(".tsv")) {
    state.loadingMessage = "Membaca lembar kerja Excel...";
  } else {
    state.loadingMessage = "Memuat dokumen PDF...";
  }
  state.errorMessage = "";
  resetPagesStack();
  renderAll();

  try {
    const res = await callTool("app_open_document", { path: cleaned }, "high");
    await hydrateOpenedDoc(res.document, initPage, initSheet);
    // Quietly refresh recent list so newly opened file moves to top
    callTool("app_list_files", { query: "", kind: state.kindFilter, refresh: true, limit: 60 }, "low")
      .then((listRes) => {
        if (listRes.files) state.recentFiles = listRes.files;
        if (listRes.counts) state.recentCounts = listRes.counts;
      })
      .catch(() => {});
  } catch (err) {
    state.status = "error";
    state.errorMessage = err instanceof Error ? err.message : String(err);
    renderAll();
  }
}

async function hydrateOpenedDoc(doc, initPage = 1, initSheet = "") {
  resetPagesStack();
  state.doc = doc;
  state.errorMessage = "";
  state.searchInput = "";
  state.searchQuery = "";
  state.searchResult = null;
  state.activeHitIdx = -1;
  state.thumbs = [];
  state.thumbsLoadedUpTo = 0;
  state.collapsedIds = new Set();
  state.outlineTree = buildOutlineTree(doc.outline ?? []);

  if (doc.kind === "sheet") {
    state.sheetData = null;
    state.activeSheet = initSheet || doc.defaultSheet || doc.sheets?.[0]?.name || "";
    state.sheetOffset = 0;
    state.sheetSearch = "";
    await loadSheetWindow();
    return;
  }

  state.sheetData = null;
  // For PowerPoint slides, default to visual slide rail thumbnails so it feels like PowerPoint
  if (doc.kind === "ppt") {
    state.navTab = "pages";
  } else {
    state.navTab = (doc.outline?.length ?? 0) > 0 ? "headings" : "pages";
  }
  state.status = "ready";
  state.currentPage = Math.max(1, Math.min(doc.pageCount ?? 1, initPage));
  renderAll();

  if (doc.renderMode !== "blocks_fallback") {
    await jumpToPage(state.currentPage, false);
    if (state.navTab === "pages" && state.navOpen) {
      loadNextThumbBatch();
    }
  }
}

async function runDocSearch(rawQuery) {
  if (!state.doc) return;
  const q = rawQuery.trim();
  state.searchInput = rawQuery;
  state.searchQuery = q;

  if (state.doc.kind === "sheet") {
    state.sheetSearch = q;
    state.sheetOffset = 0;
    await loadSheetWindow();
    return;
  }

  if (!q) {
    state.searchResult = null;
    state.activeHitIdx = -1;
    state.pageCache.clear();
    renderChrome();
    refreshAllHighlights();
    await loadPage(state.currentPage, true);
    return;
  }

  state.searching = true;
  state.navTab = "results";
  state.navOpen = true;
  renderChrome();
  try {
    const res = await callTool(
      "app_search_document",
      { path: state.doc.path, query: q, limit: 180 },
      "high"
    );
    state.searchResult = res;
    state.searching = false;
    state.pageCache.clear();
    if (res.hits.length > 0) {
      const nextIdx = res.hits.findIndex((h) => h.page >= state.currentPage);
      state.activeHitIdx = nextIdx >= 0 ? nextIdx : 0;
      const hit = res.hits[state.activeHitIdx];
      renderChrome();
      await jumpToPage(hit.page, true);
    } else {
      state.activeHitIdx = -1;
      renderChrome();
      refreshAllHighlights();
    }
  } catch (err) {
    state.searching = false;
    state.errorMessage = err instanceof Error ? err.message : String(err);
    renderChrome();
  }
}

async function selectSearchHit(idx) {
  const hits = state.searchResult?.hits;
  if (!hits || hits.length === 0) return;
  const wrapped = ((idx % hits.length) + hits.length) % hits.length;
  state.activeHitIdx = wrapped;
  const hit = hits[wrapped];
  renderChrome();
  refreshAllHighlights();
  if (window.innerWidth < 740) {
    state.navOpen = false;
    renderChrome();
  }
  const slot = state.pageSlots.get(hit.page);
  if (slot && slot.dataset.loaded === "1") {
    state.currentPage = hit.page;
    syncActivePageIndicators();
    const activeBox = slot.querySelector(".hl-box.active");
    if (activeBox) {
      state.scrollSuppressUntil = Date.now() + 180;
      activeBox.scrollIntoView({ block: "center", behavior: "smooth" });
      return;
    }
  }
  await jumpToPage(hit.page, true);
}

async function loadNextThumbBatch() {
  if (!isPagedDoc(state.doc) || state.thumbsLoading) return;
  const total = state.doc.pageCount ?? 0;
  if (state.thumbsLoadedUpTo >= total) return;
  state.thumbsLoading = true;
  renderChrome();
  try {
    const startPage = state.thumbsLoadedUpTo + 1;
    const res = await callTool(
      "app_render_thumbnails",
      { path: state.doc.path, startPage, count: 24 },
      "low"
    );
    state.thumbs = state.thumbs.concat(res.thumbnails ?? []);
    state.thumbsLoadedUpTo = res.endPage ?? state.thumbsLoadedUpTo;
  } finally {
    state.thumbsLoading = false;
    renderChrome();
  }
}

async function loadSheetWindow() {
  if (!state.doc) return;
  state.status = "loading";
  state.loadingMessage = `Memuat lembar kerja ${state.activeSheet || state.doc.name}...`;
  renderAll();
  try {
    const res = await callTool(
      "app_read_sheet",
      {
        path: state.doc.path,
        sheet: state.activeSheet,
        offset: state.sheetOffset,
        limit: 200,
        search: state.sheetSearch,
      },
      "high"
    );
    state.sheetData = res;
    state.activeSheet = res.sheet;
    state.status = "ready";
    renderAll();
  } catch (err) {
    state.status = "error";
    state.errorMessage = err instanceof Error ? err.message : String(err);
    renderAll();
  }
}

/* ---------- Toolbar ---------- */
function buildToolbar() {
  const doc = state.doc;
  const activeTheme = state.themeOverride ?? state.hostTheme;

  const navBtn = el(
    "button",
    {
      type: "button",
      class: "mac-btn mac-btn-icon",
      title: "Tampilkan atau sembunyikan Panel Navigasi",
      "aria-label": "Panel Navigasi",
      "aria-pressed": String(state.navOpen),
      disabled: !doc,
    },
    [Icons.sidebar()]
  );
  navBtn.addEventListener("click", () => {
    state.lastTrigger = navBtn;
    state.navOpen = !state.navOpen;
    renderChrome();
    if (state.navOpen && state.navTab === "pages" && state.thumbs.length === 0) {
      loadNextThumbBatch();
    }
  });

  const filesBtn = el(
    "button",
    {
      type: "button",
      class: "mac-btn",
      title: "Buka rekomendasi berkas terbaru atau jelajahi folder PC",
    },
    [Icons.folder(), "Berkas"]
  );
  filesBtn.addEventListener("click", () => {
    state.lastTrigger = filesBtn;
    state.fileModalOpen = true;
    renderModal();
    if (state.pickerTab === "browse" && state.browse.quickFolders.length === 0) {
      browseDirectory(state.browse.currentPath, state.kindFilter, state.fileFilter);
    } else if (state.recentFiles.length === 0) {
      fetchRecentFiles(state.fileFilter, state.kindFilter, false);
    }
  });

  const docTitle = doc ? doc.name : "Office Previewer";
  let docSub = "Buka Word, Excel, PDF, dan PowerPoint lokal di PC ini";
  if (doc) {
    if (doc.kind === "sheet") {
      docSub = `${formatBytes(doc.sizeBytes)} \u00B7 ${doc.sheets?.length ?? 1} lembar kerja \u00B7 ${doc.modifiedIso}`;
    } else {
      docSub = `${formatBytes(doc.sizeBytes)} \u00B7 ${doc.pageCount ?? 1} ${unitLabel(doc)} \u00B7 ${doc.modifiedIso}`;
    }
  }

  const center = el("div", { class: "tb-center" }, [
    el("span", { class: "kind-pill", "data-kind": doc?.kind ?? "docx" }, [
      doc ? badgeLabel(doc.kind, doc.ext) : "OFFICE",
    ]),
    el("div", { class: "title-stack" }, [
      el("h1", { class: "doc-name", title: doc?.path ?? docTitle }, [docTitle]),
      el("p", { class: "doc-sub" }, [docSub]),
    ]),
  ]);

  const rightControls = [];

  if (isPagedDoc(doc) && doc.renderMode !== "blocks_fallback") {
    const total = doc.pageCount ?? 1;
    const uCap = unitLabel(doc, true);
    const prevBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        disabled: state.currentPage <= 1,
        "aria-label": `${uCap} sebelumnya`,
        title: `${uCap} sebelumnya`,
      },
      [Icons.chevLeft()]
    );
    prevBtn.addEventListener("click", () => {
      if (state.currentPage > 1) jumpToPage(state.currentPage - 1);
    });

    const pageInput = el("input", {
      id: "tb-page-input",
      type: "number",
      class: "page-num-input",
      min: "1",
      max: String(total),
      value: String(state.currentPage),
      "aria-label": `Nomor ${unitLabel(doc)}`,
    });
    const commitPage = () => {
      const n = Number.parseInt(pageInput.value, 10);
      if (!Number.isNaN(n) && n !== state.currentPage) jumpToPage(n);
    };
    pageInput.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter") commitPage();
    });
    pageInput.addEventListener("change", commitPage);

    const nextBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        disabled: state.currentPage >= total,
        "aria-label": `${uCap} berikutnya`,
        title: `${uCap} berikutnya`,
      },
      [Icons.chevRight()]
    );
    nextBtn.addEventListener("click", () => {
      if (state.currentPage < total) jumpToPage(state.currentPage + 1);
    });

    rightControls.push(
      el("div", { class: "tb-pill-group" }, [
        prevBtn,
        el("span", { class: "page-box" }, [pageInput, `/ ${total}`]),
        nextBtn,
      ])
    );

    const zoomOutBtn = el(
      "button",
      { type: "button", class: "mac-btn mac-btn-icon", "aria-label": "Perkecil", title: "Perkecil" },
      ["-"]
    );
    zoomOutBtn.addEventListener("click", () => {
      const base = state.zoomMode === "fit" ? 1 : state.zoomMode;
      state.zoomMode = Math.max(0.65, Number((base - 0.2).toFixed(2)));
      renderChrome();
      applyZoomToSlots();
    });

    const fitBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn",
        "aria-pressed": String(state.zoomMode === "fit"),
        title: "Sesuaikan lebar atau ukuran asli",
      },
      [state.zoomMode === "fit" ? "Pas" : `${Math.round(state.zoomMode * 100)}%`]
    );
    fitBtn.addEventListener("click", () => {
      state.zoomMode = state.zoomMode === "fit" ? 1 : "fit";
      renderChrome();
      applyZoomToSlots();
    });

    const zoomInBtn = el(
      "button",
      { type: "button", class: "mac-btn mac-btn-icon", "aria-label": "Perbesar", title: "Perbesar" },
      ["+"]
    );
    zoomInBtn.addEventListener("click", () => {
      const base = state.zoomMode === "fit" ? 1 : state.zoomMode;
      state.zoomMode = Math.min(1.8, Number((base + 0.2).toFixed(2)));
      renderChrome();
      applyZoomToSlots();
    });

    rightControls.push(el("div", { class: "tb-pill-group" }, [zoomOutBtn, fitBtn, zoomInBtn]));

    const copyBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        title: "Salin teks yang sedang diseleksi (Ctrl+C)",
        "aria-label": "Salin teks terseleksi",
      },
      [Icons.copy()]
    );
    copyBtn.addEventListener("click", () => {
      if (!copySelectedText()) showToast("Blok teks di halaman terlebih dahulu");
    });
    rightControls.push(copyBtn);
  }

  if (doc) {
    const reloadBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        title: "Muat ulang dari penyimpanan",
        "aria-label": "Muat ulang",
      },
      [Icons.refresh()]
    );
    reloadBtn.addEventListener("click", () => {
      openDocumentByPath(doc.path, state.currentPage, state.activeSheet);
    });
    rightControls.push(reloadBtn);
  }

  const themeBtn = el(
    "button",
    {
      type: "button",
      class: "mac-btn mac-btn-icon",
      title: activeTheme === "dark" ? "Beralih ke tema terang" : "Beralih ke tema gelap",
      "aria-label": activeTheme === "dark" ? "Tema terang" : "Tema gelap",
    },
    [activeTheme === "dark" ? Icons.sun() : Icons.moon()]
  );
  themeBtn.addEventListener("click", () => {
    state.themeOverride = activeTheme === "dark" ? "light" : "dark";
    applyThemeNow();
    renderChrome();
  });
  rightControls.push(themeBtn);

  if (state.canFullscreen) {
    const isFs = state.displayMode === "fullscreen";
    const fsBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        title: isFs ? "Kecilkan tampilan" : "Buka layar penuh",
        "aria-label": isFs ? "Kecilkan" : "Layar penuh",
        "aria-pressed": String(isFs),
      },
      [Icons.expand()]
    );
    fsBtn.addEventListener("click", async () => {
      const res = await app.requestDisplayMode({ mode: isFs ? "inline" : "fullscreen" });
      state.displayMode = res.mode;
      document.documentElement.dataset.displayMode = res.mode;
      renderChrome();
    });
    rightControls.push(fsBtn);
  }

  return el("header", { class: "mac-toolbar" }, [
    el("div", { class: "tb-left" }, [navBtn, filesBtn]),
    center,
    el("div", { class: "tb-right" }, rightControls),
  ]);
}

/* ---------- Navigation Pane ---------- */
function appendOutlineNodes(nodes, activeId, ulEl) {
  for (const node of nodes) {
    const hasKids = node.children.length > 0;
    const isCollapsed = state.collapsedIds.has(node.id);
    const row = el("div", {
      class: "tree-row",
      "data-level": String(node.level),
      "data-heading-id": String(node.id),
      "data-active": node.id === activeId ? "true" : undefined,
    });

    const toggle = el(
      "button",
      {
        type: "button",
        class: hasKids ? "tree-toggle" : "tree-toggle spacer",
        "aria-label": hasKids ? (isCollapsed ? `Buka ${node.title}` : `Tutup ${node.title}`) : undefined,
        "aria-expanded": hasKids ? String(!isCollapsed) : undefined,
      },
      [hasKids ? (isCollapsed ? Icons.chevRight() : Icons.chevDown()) : ""]
    );
    if (hasKids) {
      toggle.addEventListener("click", (ev) => {
        ev.stopPropagation();
        if (state.collapsedIds.has(node.id)) state.collapsedIds.delete(node.id);
        else state.collapsedIds.add(node.id);
        renderChrome();
      });
    }

    const pgLbl = node.pageLabel ? node.pageLabel : String(node.page);
    const prefix = state.doc?.kind === "ppt" ? "Slide" : "hlm.";
    const linkBtn = el(
      "button",
      {
        type: "button",
        class: "tree-link",
        "aria-current": node.id === activeId ? "true" : undefined,
        title: `${node.title} (${prefix} ${pgLbl})`,
      },
      [el("span", { class: "tree-title" }, [node.title]), el("span", { class: "tree-pg" }, [pgLbl])]
    );
    linkBtn.addEventListener("click", () => {
      if (window.innerWidth < 740) {
        state.navOpen = false;
        renderChrome();
      }
      jumpToPage(node.page);
    });

    row.append(toggle, linkBtn);
    ulEl.append(el("li", {}, [row]));
    if (hasKids && !isCollapsed) {
      appendOutlineNodes(node.children, activeId, ulEl);
    }
  }
}

function buildNavPane() {
  const doc = state.doc;
  const open = !!(doc && state.navOpen);

  const backdrop = el("div", { class: "pane-backdrop", hidden: !open });
  backdrop.addEventListener("click", () => {
    state.navOpen = false;
    renderChrome();
    state.lastTrigger?.focus();
  });

  const closeMobileBtn = el(
    "button",
    { type: "button", class: "mac-btn pane-close-mobile", "aria-label": "Tutup panel navigasi" },
    ["Tutup"]
  );
  closeMobileBtn.addEventListener("click", () => {
    state.navOpen = false;
    renderChrome();
    state.lastTrigger?.focus();
  });

  const searchInput = el("input", {
    id: "nav-search-input",
    type: "text",
    placeholder:
      doc?.kind === "sheet"
        ? "Cari isi baris..."
        : doc?.kind === "ppt"
        ? "Cari teks di semua slide..."
        : "Cari dalam dokumen...",
    value: doc?.kind === "sheet" ? state.sheetSearch : state.searchInput,
    "aria-label": "Cari dalam dokumen",
  });
  searchInput.addEventListener("input", () => {
    if (doc?.kind === "sheet") state.sheetSearch = searchInput.value;
    else state.searchInput = searchInput.value;
  });
  searchInput.addEventListener("keydown", (ev) => {
    if (ev.key !== "Enter") return;
    ev.preventDefault();
    if (
      doc?.kind !== "sheet" &&
      searchInput.value.trim() === state.searchQuery &&
      state.searchResult &&
      state.searchResult.hits.length > 0
    ) {
      selectSearchHit(state.activeHitIdx + (ev.shiftKey ? -1 : 1));
    } else {
      runDocSearch(searchInput.value);
    }
  });

  const pillChildren = [Icons.search(), searchInput];
  if ((doc?.kind === "sheet" ? state.sheetSearch : state.searchInput) || state.searchQuery) {
    const clearBtn = el(
      "button",
      { type: "button", class: "search-clear-btn", "aria-label": "Hapus pencarian", title: "Hapus pencarian" },
      ["\u00D7"]
    );
    clearBtn.addEventListener("click", () => runDocSearch(""));
    pillChildren.push(clearBtn);
  }
  const searchPill = el("div", { class: "search-pill" }, pillChildren);

  const paneTitle =
    doc?.kind === "sheet" ? "Lembar Kerja" : doc?.kind === "ppt" ? "Navigasi Slide" : "Navigasi";
  const topBlocks = [
    el("div", { class: "nav-heading-row" }, [
      el("span", { class: "nav-pane-label" }, [paneTitle]),
      closeMobileBtn,
    ]),
    searchPill,
  ];

  if (doc && doc.kind !== "sheet" && (state.searching || state.searchResult)) {
    const res = state.searchResult;
    const unitShort = doc.kind === "ppt" ? "slide" : "hlm";
    const statusText = state.searching
      ? `Mencari di seluruh ${unitLabel(doc)}...`
      : res && res.totalMatches > 0
      ? `${state.activeHitIdx + 1} dari ${res.totalMatches} hasil (${res.matchedPages} ${unitShort})`
      : `0 hasil untuk "${state.searchQuery}"`;

    const prevHitBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        disabled: !res || res.hits.length === 0,
        "aria-label": "Hasil sebelumnya",
        title: "Hasil sebelumnya (Shift+Enter)",
      },
      [Icons.chevUp()]
    );
    prevHitBtn.addEventListener("click", () => selectSearchHit(state.activeHitIdx - 1));

    const nextHitBtn = el(
      "button",
      {
        type: "button",
        class: "mac-btn mac-btn-icon",
        disabled: !res || res.hits.length === 0,
        "aria-label": "Hasil berikutnya",
        title: "Hasil berikutnya (Enter)",
      },
      [Icons.chevDown()]
    );
    nextHitBtn.addEventListener("click", () => selectSearchHit(state.activeHitIdx + 1));

    topBlocks.push(
      el("div", { class: "search-status-row" }, [
        el("span", {}, [statusText]),
        el("div", { class: "search-nav-btns" }, [prevHitBtn, nextHitBtn]),
      ])
    );
  }

  if (doc && doc.kind !== "sheet") {
    const tabs = [
      { id: "headings", label: doc.kind === "ppt" ? "Daftar" : "Judul" },
      { id: "pages", label: doc.kind === "ppt" ? "Slide" : "Halaman" },
      { id: "results", label: state.searchResult ? `Hasil (${state.searchResult.totalMatches})` : "Hasil" },
    ];
    const seg = el("div", {
      class: "mac-segmented",
      role: "tablist",
      "aria-label": "Mode navigasi dokumen",
    });
    for (const tab of tabs) {
      const btn = el(
        "button",
        {
          type: "button",
          role: "tab",
          class: "seg-tab",
          "aria-selected": String(state.navTab === tab.id),
        },
        [tab.label]
      );
      btn.addEventListener("click", () => {
        state.navTab = tab.id;
        renderChrome();
        if (tab.id === "pages" && state.thumbs.length === 0) {
          loadNextThumbBatch();
        }
      });
      seg.append(btn);
    }
    topBlocks.push(seg);
  }

  const scrollBody = el("div", { class: "nav-scroll" });

  if (doc?.kind === "sheet") {
    const ul = el("ul", { class: "sheet-list" });
    for (const sh of doc.sheets ?? []) {
      const active = sh.name === state.activeSheet;
      const btn = el(
        "button",
        {
          type: "button",
          class: "sheet-item-btn",
          "aria-current": active ? "true" : undefined,
        },
        [
          el("span", { class: "file-row-name" }, [sh.name]),
          el("span", { class: "sheet-dims" }, [`${sh.maxRow} \u00D7 ${sh.maxCol}`]),
        ]
      );
      btn.addEventListener("click", () => {
        if (state.activeSheet !== sh.name) {
          state.activeSheet = sh.name;
          state.sheetOffset = 0;
          if (window.innerWidth < 740) state.navOpen = false;
          loadSheetWindow();
        }
      });
      ul.append(el("li", {}, [btn]));
    }
    scrollBody.append(ul);
  } else if (doc) {
    if (state.navTab === "headings") {
      const outline = doc.outline ?? [];
      if (outline.length === 0) {
        scrollBody.append(
          el("p", { class: "empty-note" }, [
            "Dokumen ini tidak memiliki penanda judul. Gunakan tab Halaman atau pencarian teks.",
          ])
        );
      } else {
        const expandableIds = [];
        const collect = (nodes) => {
          for (const nd of nodes) {
            if (nd.children.length > 0) expandableIds.push(nd.id);
            collect(nd.children);
          }
        };
        collect(state.outlineTree);
        const allCollapsed =
          expandableIds.length > 0 && expandableIds.every((id) => state.collapsedIds.has(id));
        const toggleAllBtn = el("button", { type: "button", class: "link-btn" }, [
          allCollapsed ? "Buka semua" : "Tutup semua",
        ]);
        toggleAllBtn.addEventListener("click", () => {
          if (allCollapsed) state.collapsedIds.clear();
          else expandableIds.forEach((id) => state.collapsedIds.add(id));
          renderChrome();
        });
        scrollBody.append(
          el("div", { class: "tree-tools" }, [
            el("span", {}, [`${outline.length} ${doc.kind === "ppt" ? "slide" : "judul"}`]),
            expandableIds.length > 0 ? toggleAllBtn : el("span"),
          ])
        );
        const activeId = activeOutlineIndex(outline, state.currentPage);
        const treeUl = el("ul", { class: "heading-tree" });
        appendOutlineNodes(state.outlineTree, activeId, treeUl);
        scrollBody.append(treeUl);
      }
    } else if (state.navTab === "pages") {
      if (state.thumbs.length === 0 && state.thumbsLoading) {
        scrollBody.append(
          el("p", { class: "empty-note" }, [
            `Membuat pratinjau ${unitLabel(doc)}...`,
          ])
        );
      } else {
        const grid = el("div", {
          class: doc.kind === "ppt" ? "thumb-grid is-slide" : "thumb-grid",
        });
        for (const th of state.thumbs) {
          const isCur = th.page === state.currentPage;
          const lblText =
            doc.kind === "ppt"
              ? `Slide ${th.page}`
              : th.pageLabel !== String(th.page)
              ? `hlm. ${th.pageLabel} (${th.page})`
              : `hlm. ${th.page}`;
          const btn = el(
            "button",
            {
              type: "button",
              class: "thumb-btn",
              "data-thumb-page": String(th.page),
              "aria-current": isCur ? "true" : undefined,
              title: `Buka ${unitLabel(doc)} ${th.pageLabel}`,
            },
            [
              el("img", {
                class: "thumb-img",
                src: th.imageDataUrl,
                alt: `${unitLabel(doc, true)} ${th.pageLabel}`,
              }),
              el("span", { class: "thumb-lbl" }, [lblText]),
            ]
          );
          btn.addEventListener("click", () => {
            if (window.innerWidth < 740) {
              state.navOpen = false;
              renderChrome();
            }
            jumpToPage(th.page);
          });
          grid.append(btn);
        }
        scrollBody.append(grid);
        const total = doc.pageCount ?? 0;
        if (state.thumbsLoadedUpTo < total) {
          const moreBtn = el(
            "button",
            { type: "button", class: "mac-btn", disabled: state.thumbsLoading },
            [
              state.thumbsLoading
                ? "Memuat..."
                : `Muat ${unitLabel(doc)} ${state.thumbsLoadedUpTo + 1} sampai ${Math.min(
                    total,
                    state.thumbsLoadedUpTo + 24
                  )}`,
            ]
          );
          moreBtn.addEventListener("click", () => loadNextThumbBatch());
          scrollBody.append(moreBtn);
        }
      }
    } else if (!state.searchQuery) {
      scrollBody.append(
        el("p", { class: "empty-note" }, [
          `Ketik kata kunci di kotak pencarian di atas lalu tekan Enter untuk mencari di seluruh ${unitLabel(doc)}.`,
        ])
      );
    } else if (state.searching) {
      scrollBody.append(el("p", { class: "empty-note" }, ["Sedang mencari teks di dokumen..."]));
    } else if (!state.searchResult || state.searchResult.hits.length === 0) {
      scrollBody.append(
        el("p", { class: "empty-note" }, [`Tidak ditemukan kecocokan untuk "${state.searchQuery}".`])
      );
    } else {
      const ul = el("ul", { class: "result-list" });
      state.searchResult.hits.forEach((hit, idx) => {
        const isCur = idx === state.activeHitIdx;
        const headLbl =
          doc.kind === "ppt"
            ? `Slide ${hit.page}`
            : hit.pageLabel !== String(hit.page)
            ? `hlm. ${hit.pageLabel} \u00B7 PDF ${hit.page}`
            : `hlm. ${hit.page}`;
        const card = el(
          "button",
          {
            type: "button",
            class: "result-card",
            "aria-current": isCur ? "true" : undefined,
          },
          [
            el("div", { class: "result-head" }, [
              el("span", {}, [headLbl]),
              el("span", {}, [`#${idx + 1}`]),
            ]),
            el("div", { class: "result-snippet" }, [
              hit.before,
              el("mark", {}, [hit.match]),
              hit.after,
            ]),
          ]
        );
        card.addEventListener("click", () => selectSearchHit(idx));
        ul.append(el("li", {}, [card]));
      });
      scrollBody.append(ul);
      if (state.searchResult.truncated) {
        scrollBody.append(
          el("p", { class: "empty-note" }, [
            `Menampilkan ${state.searchResult.hits.length} hasil pertama dari total ${state.searchResult.totalMatches} kecocokan.`,
          ])
        );
      }
    }
  }

  const pane = el(
    "aside",
    { class: "nav-pane", hidden: !open, "aria-label": "Panel Navigasi Dokumen" },
    [el("div", { class: "nav-top" }, topBlocks), scrollBody]
  );

  return { backdrop, pane };
}

/* ---------- Statusbar ---------- */
function buildStatusBar() {
  const doc = state.doc;
  if (!doc) return null;
  let sectionTitle = doc.name;
  let readout = "";
  if (doc.kind === "sheet") {
    sectionTitle = `Lembar: ${state.activeSheet}`;
    readout = state.sheetData ? `${state.sheetData.filteredRows} baris` : "";
  } else {
    const outline = doc.outline ?? [];
    const idx = activeOutlineIndex(outline, state.currentPage);
    sectionTitle = idx >= 0 ? outline[idx].title : doc.name;
    const lbl = pageLabelFor(state.currentPage);
    const total = doc.pageCount ?? 1;
    if (doc.kind === "ppt") {
      readout = `Slide ${state.currentPage} dari ${total}`;
    } else {
      readout =
        lbl !== String(state.currentPage)
          ? `Halaman cetak ${lbl} (PDF ${state.currentPage} dari ${total})`
          : `Halaman ${state.currentPage} dari ${total}`;
    }
  }
  return el("footer", { class: "mac-statusbar" }, [
    el("span", { class: "status-section", title: sectionTitle }, [sectionTitle]),
    el("span", { id: "status-page-readout" }, [readout]),
  ]);
}

/* ---------- Shared File Launcher / Browser Component ---------- */
function buildFileRow(file) {
  const sourceBadge =
    file.source === "history"
      ? el("span", { class: "source-tag" }, ["Terakhir dibuka"])
      : file.source === "recent"
      ? el("span", { class: "source-tag" }, ["Terbaru di PC"])
      : null;

  const btn = el(
    "button",
    {
      type: "button",
      class: "file-row-btn",
      "aria-current": state.doc?.path === file.path ? "true" : undefined,
      title: file.path,
    },
    [
      el("span", { class: "file-row-top" }, [
        el("span", { class: "kind-pill", "data-kind": file.kind }, [
          badgeLabel(file.kind, file.ext),
        ]),
        el("span", { class: "file-row-name" }, [file.name]),
        sourceBadge,
      ]),
      el("span", { class: "file-row-meta" }, [
        `${file.folderLabel} \u00B7 ${formatBytes(file.sizeBytes)} \u00B7 ${file.modifiedIso}`,
      ]),
    ]
  );
  btn.addEventListener("click", () => openDocumentByPath(file.path));
  return el("li", {}, [btn]);
}

function buildFileExplorerBody(inputId) {
  const frag = document.createDocumentFragment();

  // 1. Primary local PC picker button + path/search input
  const nativeBtn = el(
    "button",
    {
      type: "button",
      class: "mac-btn mac-btn-primary",
      disabled: state.pickingNative,
      title: "Buka jendela Explorer Windows untuk memilih berkas Word, Excel, PDF, atau PowerPoint",
    },
    [Icons.uploadLocal(), state.pickingNative ? "Membuka Explorer..." : "Pilih dari PC..."]
  );
  nativeBtn.addEventListener("click", () => pickFromLocalPcDialog());

  const input = el("input", {
    id: inputId,
    type: "text",
    placeholder: "Cari nama berkas atau tempel alamat C:/Users/...",
    value: state.fileFilter,
    "aria-label": "Cari nama berkas atau tempel alamat lengkap berkas lokal",
  });

  const submitInput = () => {
    const val = input.value.trim();
    state.fileFilter = val;
    if (SUPPORTED_PATH_RE.test(val) && (val.includes("/") || val.includes("\\"))) {
      openDocumentByPath(val);
      return;
    }
    if (state.pickerTab === "browse") {
      browseDirectory(state.browse.currentPath, state.kindFilter, val);
    } else {
      fetchRecentFiles(val, state.kindFilter, false);
    }
  };

  input.addEventListener("input", () => {
    state.fileFilter = input.value;
  });
  input.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter") {
      ev.preventDefault();
      submitInput();
    }
  });

  const pillItems = [Icons.search(), input];
  if (state.fileFilter) {
    const clr = el(
      "button",
      { type: "button", class: "search-clear-btn", "aria-label": "Bersihkan pencarian" },
      ["\u00D7"]
    );
    clr.addEventListener("click", () => {
      state.fileFilter = "";
      if (state.pickerTab === "browse") {
        browseDirectory(state.browse.currentPath, state.kindFilter, "");
      } else {
        fetchRecentFiles("", state.kindFilter, false);
      }
    });
    pillItems.push(clr);
  }

  const goBtn = el("button", { type: "button", class: "mac-btn" }, ["Cari / Buka"]);
  goBtn.addEventListener("click", submitInput);

  frag.append(
    el("div", { class: "file-open-row" }, [
      nativeBtn,
      el("div", { class: "search-pill" }, pillItems),
      goBtn,
    ])
  );

  // 2. Mode tabs: Terbaru di PC vs Jelajahi Folder PC
  const modeTabs = el("div", {
    class: "mac-segmented cols-2",
    role: "tablist",
    "aria-label": "Sumber berkas lokal",
  });
  const tabDefs = [
    { id: "recent", label: "Rekomendasi Terbaru di PC" },
    { id: "browse", label: "Jelajahi Folder PC" },
  ];
  for (const td of tabDefs) {
    const tbtn = el(
      "button",
      {
        type: "button",
        role: "tab",
        class: "seg-tab",
        "aria-selected": String(state.pickerTab === td.id),
      },
      [td.label]
    );
    tbtn.addEventListener("click", () => {
      if (state.pickerTab === td.id) return;
      state.pickerTab = td.id;
      if (td.id === "browse") {
        browseDirectory(state.browse.currentPath, state.kindFilter, state.fileFilter);
      } else {
        fetchRecentFiles(state.fileFilter, state.kindFilter, false);
      }
    });
    modeTabs.append(tbtn);
  }
  frag.append(modeTabs);

  // 3. Format filter chips: Semua, Word, Excel, PDF, PPT + Refresh button
  const counts = state.recentCounts;
  const filters = [
    { id: "all", label: "Semua", count: counts.all },
    { id: "docx", label: "Word", count: counts.docx },
    { id: "sheet", label: "Excel", count: counts.sheet },
    { id: "pdf", label: "PDF", count: counts.pdf },
    { id: "ppt", label: "PowerPoint", count: counts.ppt },
  ];
  const filterStrip = el("div", { class: "filter-strip", role: "group", "aria-label": "Filter jenis dokumen" });
  for (const f of filters) {
    const showCount = state.pickerTab === "recent" && typeof f.count === "number";
    const chip = el(
      "button",
      {
        type: "button",
        class: "filter-chip",
        "aria-pressed": String(state.kindFilter === f.id),
      },
      [showCount ? `${f.label} (${f.count})` : f.label]
    );
    chip.addEventListener("click", () => {
      state.kindFilter = f.id;
      if (state.pickerTab === "browse") {
        browseDirectory(state.browse.currentPath, f.id, state.fileFilter);
      } else {
        fetchRecentFiles(state.fileFilter, f.id, false);
      }
    });
    filterStrip.append(chip);
  }

  const refreshBtn = el(
    "button",
    {
      type: "button",
      class: "mac-btn mac-btn-icon",
      title: "Pindai ulang berkas terbaru di PC",
      "aria-label": "Segarkan daftar berkas",
    },
    [Icons.refresh()]
  );
  refreshBtn.addEventListener("click", () => {
    if (state.pickerTab === "browse") {
      browseDirectory(state.browse.currentPath, state.kindFilter, state.fileFilter);
    } else {
      fetchRecentFiles(state.fileFilter, state.kindFilter, true);
    }
  });
  filterStrip.append(refreshBtn);
  frag.append(filterStrip);

  // 4. Content area by active picker tab
  if (state.pickerTab === "recent") {
    if (state.recentLoading && state.recentFiles.length === 0) {
      frag.append(
        el("div", { class: "empty-box", role: "status" }, [
          el("p", { class: "empty-note" }, ["Memindai berkas Word, Excel, PDF, dan PowerPoint terbaru di PC..."]),
          el("div", { class: "progress-track" }, [el("div", { class: "progress-bar" })]),
        ])
      );
    } else if (state.recentFiles.length === 0) {
      const resetBtn = el("button", { type: "button", class: "mac-btn" }, ["Tampilkan Semua Format"]);
      resetBtn.addEventListener("click", () => {
        state.kindFilter = "all";
        state.fileFilter = "";
        fetchRecentFiles("", "all", true);
      });
      frag.append(
        el("div", { class: "empty-box" }, [
          el("p", { class: "empty-note" }, [
            state.fileFilter || state.kindFilter !== "all"
              ? "Tidak ada berkas terbaru yang cocok dengan pencarian atau filter format."
              : "Belum ada berkas Word, Excel, PDF, atau PowerPoint terbaru yang terdeteksi.",
          ]),
          el("div", { class: "launcher-actions" }, [resetBtn]),
        ])
      );
    } else {
      const ul = el("ul", { class: "file-list" });
      for (const file of state.recentFiles) {
        ul.append(buildFileRow(file));
      }
      frag.append(ul);
    }
    return frag;
  }

  // Browse Local PC Folder Tab
  const b = state.browse;
  if (b.loading) {
    frag.append(
      el("div", { class: "empty-box", role: "status" }, [
        el("p", { class: "empty-note" }, ["Membaca isi folder lokal..."]),
        el("div", { class: "progress-track" }, [el("div", { class: "progress-bar" })]),
      ])
    );
    return frag;
  }

  if (b.error) {
    const backRootBtn = el("button", { type: "button", class: "mac-btn" }, ["Kembali ke Daftar Folder PC"]);
    backRootBtn.addEventListener("click", () => browseDirectory("", state.kindFilter, state.fileFilter));
    frag.append(
      el("div", { class: "state-card error-card", role: "alert" }, [
        el("p", { class: "state-desc" }, [b.error]),
        el("div", { class: "launcher-actions" }, [backRootBtn]),
      ])
    );
    return frag;
  }

  if (b.mode === "roots" || !b.currentPath) {
    const qf = b.quickFolders.length > 0 ? b.quickFolders : state.quickFolders;
    if (qf.length > 0) {
      frag.append(el("p", { class: "section-mini-label" }, ["Folder Cepat PC"]));
      const grid = el("div", { class: "quick-grid" });
      for (const folder of qf) {
        const fbtn = el(
          "button",
          { type: "button", class: "folder-tile-btn", title: folder.path },
          [Icons.folder(), el("span", { class: "folder-tile-name" }, [folder.label])]
        );
        fbtn.addEventListener("click", () => browseDirectory(folder.path, state.kindFilter, state.fileFilter));
        grid.append(fbtn);
      }
      frag.append(grid);
    }

    if (b.drives.length > 0) {
      frag.append(el("p", { class: "section-mini-label" }, ["Drive Penyimpanan"]));
      const dgrid = el("div", { class: "quick-grid" });
      for (const drv of b.drives) {
        const dbtn = el(
          "button",
          { type: "button", class: "folder-tile-btn", title: drv.path },
          [Icons.drive(), el("span", { class: "folder-tile-name" }, [drv.label])]
        );
        dbtn.addEventListener("click", () => browseDirectory(drv.path, state.kindFilter, state.fileFilter));
        dgrid.append(dbtn);
      }
      frag.append(dgrid);
    }
    return frag;
  }

  // Inside a specific local folder
  const crumbBar = el("div", { class: "crumb-bar", "aria-label": "Lokasi folder saat ini" });
  const pcRootBtn = el("button", { type: "button", class: "crumb-btn" }, ["PC Ini"]);
  pcRootBtn.addEventListener("click", () => browseDirectory("", state.kindFilter, state.fileFilter));
  crumbBar.append(pcRootBtn);

  for (const cr of b.breadcrumbs) {
    crumbBar.append(el("span", { class: "crumb-sep", "aria-hidden": "true" }, ["/"]));
    const cb = el("button", { type: "button", class: "crumb-btn", title: cr.path }, [cr.label]);
    cb.addEventListener("click", () => browseDirectory(cr.path, state.kindFilter, state.fileFilter));
    crumbBar.append(cb);
  }

  const upBtn = el(
    "button",
    { type: "button", class: "mac-btn", style: "margin-left:auto", title: "Naik satu tingkat folder" },
    [Icons.upArrow(), "Naik"]
  );
  upBtn.addEventListener("click", () => browseDirectory(b.parentPath, state.kindFilter, state.fileFilter));
  crumbBar.append(upBtn);
  frag.append(crumbBar);

  if (b.folders.length > 0) {
    frag.append(el("p", { class: "section-mini-label" }, [`Folder (${b.folders.length})`]));
    const fgrid = el("div", { class: "quick-grid" });
    for (const sub of b.folders) {
      const sbtn = el(
        "button",
        { type: "button", class: "folder-tile-btn", title: sub.path },
        [Icons.folderOpen(), el("span", { class: "folder-tile-name" }, [sub.name])]
      );
      sbtn.addEventListener("click", () => browseDirectory(sub.path, state.kindFilter, state.fileFilter));
      fgrid.append(sbtn);
    }
    frag.append(fgrid);
  }

  frag.append(
    el("p", { class: "section-mini-label" }, [
      `Dokumen yang Didukung (${b.files.length})`,
    ])
  );

  if (b.files.length === 0) {
    frag.append(
      el("div", { class: "empty-box" }, [
        el("p", { class: "empty-note" }, [
          b.totalFilesInDir > 0
            ? "Tidak ada berkas yang cocok dengan filter format atau kata kunci di folder ini."
            : "Tidak ada berkas Word, Excel, PDF, atau PowerPoint langsung di folder ini. Buka subfolder di atas atau pilih lokasi lain.",
        ]),
      ])
    );
  } else {
    const ul = el("ul", { class: "file-list" });
    for (const f of b.files) {
      ul.append(buildFileRow(f));
    }
    frag.append(ul);
  }

  return frag;
}

/* ---------- Modal File Picker ---------- */
function renderModal() {
  ensureShell();
  const prevActiveId = document.activeElement?.id ?? "";
  const prevStart = prevActiveId ? document.activeElement?.selectionStart ?? null : null;
  const prevEnd = prevActiveId ? document.activeElement?.selectionEnd ?? null : null;

  const backdrop = el("div", { class: "modal-backdrop", hidden: !state.fileModalOpen });
  if (!state.fileModalOpen) {
    modalMount.replaceChildren(backdrop);
    return;
  }

  backdrop.addEventListener("click", (ev) => {
    if (ev.target === backdrop) {
      state.fileModalOpen = false;
      renderModal();
      state.lastTrigger?.focus();
    }
  });

  const closeBtn = el("button", { type: "button", class: "mac-btn" }, ["Tutup"]);
  closeBtn.addEventListener("click", () => {
    state.fileModalOpen = false;
    renderModal();
    state.lastTrigger?.focus();
  });

  const body = el("div", { class: "sheet-modal-body" }, [buildFileExplorerBody("modal-file-input")]);
  const modal = el(
    "div",
    { class: "mac-sheet-modal", role: "dialog", "aria-modal": "true", "aria-label": "Pilih Berkas Lokal" },
    [
      el("div", { class: "sheet-modal-head" }, [
        el("h2", { class: "sheet-modal-title" }, ["Buka Berkas Lokal (Word, Excel, PDF, PowerPoint)"]),
        closeBtn,
      ]),
      body,
    ]
  );

  backdrop.append(modal);
  modalMount.replaceChildren(backdrop);

  if (prevActiveId === "modal-file-input") {
    const inp = document.getElementById("modal-file-input");
    if (inp) {
      inp.focus();
      if (prevStart !== null && prevEnd !== null) inp.setSelectionRange(prevStart, prevEnd);
    }
  }
}

/* ---------- Chrome & Canvas Rendering ---------- */
function renderChrome() {
  ensureShell();
  const activeEl = document.activeElement;
  const activeId = activeEl?.id ?? "";
  const selStart = activeId ? activeEl?.selectionStart ?? null : null;
  const selEnd = activeId ? activeEl?.selectionEnd ?? null : null;

  toolbarMount.replaceChildren(buildToolbar());
  const { backdrop, pane } = buildNavPane();
  backdropMount.replaceChildren(backdrop);
  navMount.replaceChildren(pane);

  const sb = buildStatusBar();
  if (sb) statusbarMount.replaceChildren(sb);
  else statusbarMount.replaceChildren();

  if (state.toastText) {
    toastMount.replaceChildren(el("div", { class: "copy-toast", role: "status" }, [state.toastText]));
  } else {
    toastMount.replaceChildren();
  }

  renderModal();

  if (activeId === "nav-search-input") {
    const inp = document.getElementById("nav-search-input");
    if (inp) {
      inp.focus();
      if (selStart !== null && selEnd !== null) inp.setSelectionRange(selStart, selEnd);
    }
  }
}

function syncActivePageIndicators() {
  const doc = state.doc;
  if (!isPagedDoc(doc)) return;
  const total = doc.pageCount ?? 1;
  const uCap = unitLabel(doc, true);

  const pageInput = document.getElementById("tb-page-input");
  if (pageInput && document.activeElement !== pageInput) {
    pageInput.value = String(state.currentPage);
  }
  const prevBtn = toolbarMount.querySelector(`button[aria-label="${uCap} sebelumnya"]`);
  if (prevBtn) prevBtn.disabled = state.currentPage <= 1;
  const nextBtn = toolbarMount.querySelector(`button[aria-label="${uCap} berikutnya"]`);
  if (nextBtn) nextBtn.disabled = state.currentPage >= total;

  const outline = doc.outline ?? [];
  const activeIdx = activeOutlineIndex(outline, state.currentPage);
  const secEl = statusbarMount.querySelector(".status-section");
  if (secEl) {
    const title = activeIdx >= 0 ? outline[activeIdx].title : doc.name;
    secEl.textContent = title;
    secEl.title = title;
  }
  const readoutEl = document.getElementById("status-page-readout");
  if (readoutEl) {
    if (doc.kind === "ppt") {
      readoutEl.textContent = `Slide ${state.currentPage} dari ${total}`;
    } else {
      const lbl = pageLabelFor(state.currentPage);
      readoutEl.textContent =
        lbl !== String(state.currentPage)
          ? `Halaman cetak ${lbl} (PDF ${state.currentPage} dari ${total})`
          : `Halaman ${state.currentPage} dari ${total}`;
    }
  }

  navMount.querySelectorAll(".tree-row").forEach((row) => {
    if (Number(row.dataset.headingId ?? "-1") === activeIdx) row.setAttribute("data-active", "true");
    else row.removeAttribute("data-active");
  });
  navMount.querySelectorAll(".thumb-btn").forEach((btn) => {
    if (Number(btn.dataset.thumbPage ?? "0") === state.currentPage) btn.setAttribute("aria-current", "true");
    else btn.removeAttribute("aria-current");
  });
}

function renderCanvas() {
  ensureShell();
  const prevActiveId = document.activeElement?.id ?? "";
  const prevStart = prevActiveId ? document.activeElement?.selectionStart ?? null : null;
  const prevEnd = prevActiveId ? document.activeElement?.selectionEnd ?? null : null;

  if (state.status === "loading" && (!state.doc || state.doc.kind === "sheet" || !pagesStackEl)) {
    resetPagesStack();
    canvasEl.replaceChildren(
      el("section", { class: "state-card", role: "status" }, [
        el("h2", { class: "state-title" }, ["Memuat Pratinjau"]),
        el("p", { class: "state-desc" }, [state.loadingMessage]),
        el("div", { class: "progress-track" }, [el("div", { class: "progress-bar" })]),
      ])
    );
    return;
  }

  if (state.status === "error") {
    resetPagesStack();
    const backBtn = el("button", { type: "button", class: "mac-btn" }, ["Kembali ke Daftar Berkas"]);
    backBtn.addEventListener("click", () => {
      state.status = "picker";
      state.errorMessage = "";
      renderAll();
    });
    const pickBtn = el("button", { type: "button", class: "mac-btn mac-btn-primary" }, [
      Icons.uploadLocal(),
      "Pilih dari PC...",
    ]);
    pickBtn.addEventListener("click", () => pickFromLocalPcDialog());

    canvasEl.replaceChildren(
      el("section", { class: "state-card error-card", role: "alert" }, [
        el("h2", { class: "state-title" }, ["Gagal Membuka Dokumen"]),
        el("p", { class: "state-desc" }, [state.errorMessage]),
        el("div", { class: "launcher-actions" }, [pickBtn, backBtn]),
      ])
    );
    return;
  }

  if (state.status === "picker" || !state.doc) {
    resetPagesStack();
    const shell = el("section", { class: "launcher-shell", "aria-label": "Pilih Dokumen Lokal" }, [
      el("div", { class: "launcher-head" }, [
        el("div", {}, [
          el("h2", { class: "launcher-title" }, ["Buka Dokumen Lokal di PC"]),
          el("p", { class: "launcher-desc" }, [
            "Rekomendasi berkas Word, Excel, PDF, dan PowerPoint terbaru di PC ini, atau pilih langsung dari folder lokal.",
          ]),
        ]),
      ]),
      buildFileExplorerBody("home-file-input"),
    ]);
    canvasEl.replaceChildren(shell);

    if (prevActiveId === "home-file-input") {
      const inp = document.getElementById("home-file-input");
      if (inp) {
        inp.focus();
        if (prevStart !== null && prevEnd !== null) inp.setSelectionRange(prevStart, prevEnd);
      }
    }
    return;
  }

  if (isPagedDoc(state.doc) && state.doc.renderMode === "blocks_fallback") {
    resetPagesStack();
    const article = el("article", { class: "docx-fallback" });
    if (state.doc.fallbackReason) {
      article.append(el("div", { class: "fallback-banner" }, [state.doc.fallbackReason]));
    }
    for (const blk of state.doc.blocks ?? []) {
      const tag =
        blk.type === "heading" ? (blk.level === 1 ? "h2" : blk.level === 2 ? "h3" : "h4") : "p";
      article.append(el(tag, {}, [blk.text]));
    }
    canvasEl.replaceChildren(article);
    return;
  }

  if (isPagedDoc(state.doc)) {
    mountPagesStack();
    return;
  }

  // Spreadsheet view
  resetPagesStack();
  const data = state.sheetData;
  if (!data || data.rows.length === 0) {
    canvasEl.replaceChildren(
      el("section", { class: "state-card" }, [
        el("h2", { class: "state-title" }, ["Tidak Ada Baris Data"]),
        el("p", { class: "state-desc" }, [
          state.sheetSearch
            ? `Tidak ditemukan baris yang memuat "${state.sheetSearch}" pada lembar ${state.activeSheet}.`
            : "Lembar kerja ini kosong.",
        ]),
      ])
    );
    return;
  }

  const headRow = el("tr", {}, [el("th", { class: "row-num" }, ["#"])]);
  const headers = data.headers.length > 0 ? data.headers : data.columns;
  for (let i = 0; i < data.columns.length; i++) {
    const label = data.headers.length > 0 ? `${data.columns[i]} \u00B7 ${headers[i]}` : data.columns[i];
    headRow.append(el("th", { scope: "col" }, [label]));
  }

  const tbody = el("tbody");
  for (const row of data.rows) {
    const tr = el("tr", {}, [el("td", { class: "row-num" }, [String(row.rowNum)])]);
    for (const cell of row.cells) {
      tr.append(el("td", { class: cell.n ? "num-cell" : undefined }, [cell.v]));
    }
    tbody.append(tr);
  }

  const fromRow = data.offset + 1;
  const toRow = Math.min(data.filteredRows, data.offset + data.rows.length);

  const prevBtn = el("button", { type: "button", class: "mac-btn", disabled: data.offset <= 0 }, [
    "Sebelumnya",
  ]);
  prevBtn.addEventListener("click", () => {
    state.sheetOffset = Math.max(0, data.offset - data.limit);
    loadSheetWindow();
  });

  const nextBtn = el(
    "button",
    { type: "button", class: "mac-btn", disabled: data.offset + data.limit >= data.filteredRows },
    ["Berikutnya"]
  );
  nextBtn.addEventListener("click", () => {
    state.sheetOffset = data.offset + data.limit;
    loadSheetWindow();
  });

  canvasEl.replaceChildren(
    el("div", { class: "sheet-frame" }, [
      el("table", { class: "sheet-table" }, [el("thead", {}, [headRow]), tbody]),
    ]),
    el("div", { class: "sheet-pager" }, [
      el("span", {}, [`Baris ${fromRow} sampai ${toRow} dari ${data.filteredRows}`]),
      el("div", { class: "tb-left" }, [prevBtn, nextBtn]),
    ])
  );
}

function renderAll() {
  renderChrome();
  renderCanvas();
}

/* ---------- Keyboard Shortcuts ---------- */
window.addEventListener("keydown", (ev) => {
  if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === "f") {
    if (state.doc) {
      ev.preventDefault();
      state.navOpen = true;
      renderChrome();
      const inp = document.getElementById("nav-search-input");
      inp?.focus();
      inp?.select();
    }
    return;
  }

  if (ev.key === "Escape") {
    if (state.fileModalOpen) {
      ev.preventDefault();
      state.fileModalOpen = false;
      renderModal();
      state.lastTrigger?.focus();
      return;
    }
    if (state.navOpen && window.innerWidth < 740) {
      ev.preventDefault();
      state.navOpen = false;
      renderChrome();
      state.lastTrigger?.focus();
      return;
    }
  }

  const tag = ev.target?.tagName?.toLowerCase();
  if (tag === "input" || tag === "textarea") return;

  if (isPagedDoc(state.doc) && state.doc.renderMode !== "blocks_fallback") {
    const total = state.doc.pageCount ?? 1;
    if (ev.key === "PageUp" || (state.doc.kind === "ppt" && ev.key === "ArrowLeft")) {
      if (state.currentPage > 1) {
        ev.preventDefault();
        jumpToPage(state.currentPage - 1);
      }
    } else if (ev.key === "PageDown" || (state.doc.kind === "ppt" && ev.key === "ArrowRight")) {
      if (state.currentPage < total) {
        ev.preventDefault();
        jumpToPage(state.currentPage + 1);
      }
    }
  }
});

/* ---------- MCP App Lifecycle ---------- */
app.ontoolinput = ({ arguments: args }) => {
  const path = String(args?.path ?? "").trim();
  state.status = "loading";
  state.loadingMessage = path ? `Membuka ${path}...` : "Memindai berkas terbaru di PC ini...";
  resetPagesStack();
  renderAll();
};

app.ontoolresult = (result) => {
  if (result.isError) {
    state.status = "error";
    state.errorMessage =
      result.structuredContent?.error ??
      result.content?.map((c) => ("text" in c ? c.text : "")).join(" ") ??
      "Gagal memuat pratinjau dokumen.";
    renderAll();
    return;
  }
  const sc = result.structuredContent ?? {};
  if (sc.recentFiles) state.recentFiles = sc.recentFiles;
  if (sc.recentCounts) state.recentCounts = sc.recentCounts;
  if (sc.quickFolders) state.quickFolders = sc.quickFolders;

  if (sc.mode === "document" && sc.document) {
    hydrateOpenedDoc(sc.document, sc.initialPage ?? 1, sc.initialSheet ?? "");
  } else {
    state.status = "picker";
    renderAll();
  }
};

app.ontoolcancelled = () => {
  state.status = "picker";
  renderAll();
};

app.onhostcontextchanged = applyHostContext;
app.onteardown = async () => ({});

async function bootstrap() {
  applyThemeNow();
  renderAll();
  if (window.parent === window) {
    state.status = "picker";
    renderAll();
    return;
  }
  try {
    await app.connect();
    const ctx = app.getHostContext();
    if (ctx) applyHostContext(ctx);
    window.setTimeout(() => {
      if (state.status === "loading" && !state.doc && state.recentFiles.length === 0) {
        fetchRecentFiles("", "all", false);
      }
    }, 900);
  } catch (err) {
    state.status = "error";
    state.errorMessage = `Koneksi ke host Antigravity gagal: ${err instanceof Error ? err.message : String(err)}`;
    renderAll();
  }
}

bootstrap();
