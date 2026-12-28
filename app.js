(() => {
  "use strict";

  const SESSION_STORAGE_KEY = "ppt_offline_studio_session_v2";
  const MAX_TEXT_SESSION_BYTES = 1 * 1024 * 1024; // 1 MB cap for text & deck JSON in sessionStorage
  const MAX_IMAGE_RAM_BYTES = 10 * 1024 * 1024;   // 10 MB cap for compressed images in RAM

  const MIN_INTERVAL_SEC = 5;   // 5 seconds
  const MAX_INTERVAL_SEC = 240; // 4 minutes (240 seconds)

  /* =========================================================================
     0. IN-MEMORY IMAGE STORE (NEVER STORED IN SESSION STORAGE)
  ========================================================================= */
  const imageMemoryStore = new Map(); // id -> { dataUrl, byteSize, width, height, ext }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function pruneUnusedImages() {
    const referencedIds = new Set();
    slides.forEach((s) => {
      if (s.bgImage && s.bgImage.id) referencedIds.add(s.bgImage.id);
      (s.images || []).forEach((img) => {
        if (img.id) referencedIds.add(img.id);
      });
    });
    for (const key of imageMemoryStore.keys()) {
      if (!referencedIds.has(key)) {
        imageMemoryStore.delete(key);
      }
    }
  }

  function getTotalImageBytes() {
    pruneUnusedImages();
    let total = 0;
    for (const entry of imageMemoryStore.values()) {
      total += entry.byteSize || 0;
    }
    return total;
  }

  function getImageDataUrl(imgRef) {
    if (!imgRef || !imgRef.id) return null;
    const entry = imageMemoryStore.get(imgRef.id);
    return entry ? entry.dataUrl : null;
  }

  /* =========================================================================
     1. PERSISTENT MS OFFICE DESKTOP SCROLLBAR ENGINE
  ========================================================================= */
  const activeScrollbars = [];

  function isCssRotatedLandscape() {
    return (
      document.body.classList.contains("landscape-mode") &&
      window.matchMedia("(orientation: portrait)").matches
    );
  }

  function createOfficeScrollbar({ scrollEl, barEl, getOrientation }) {
    barEl.innerHTML = `
      <button type="button" class="office-sb-arrow sb-prev" aria-label="Scroll Backward"></button>
      <div class="office-sb-track">
        <div class="office-sb-thumb"></div>
      </div>
      <button type="button" class="office-sb-arrow sb-next" aria-label="Scroll Forward"></button>
    `;

    const btnPrev = barEl.querySelector(".sb-prev");
    const btnNext = barEl.querySelector(".sb-next");
    const track = barEl.querySelector(".office-sb-track");
    const thumb = barEl.querySelector(".office-sb-thumb");

    let currentDir = "h";
    let holdTimer = null;
    let holdInterval = null;
    let isDragging = false;
    let dragStartPointer = 0;
    let dragStartScroll = 0;

    const ARROW_ICONS = {
      h: {
        prev: `<svg width="8" height="8" viewBox="0 0 10 10"><polygon points="7,1 2,5 7,9" fill="currentColor"/></svg>`,
        next: `<svg width="8" height="8" viewBox="0 0 10 10"><polygon points="3,1 8,5 3,9" fill="currentColor"/></svg>`
      },
      v: {
        prev: `<svg width="8" height="8" viewBox="0 0 10 10"><polygon points="1,7 5,2 9,7" fill="currentColor"/></svg>`,
        next: `<svg width="8" height="8" viewBox="0 0 10 10"><polygon points="1,3 5,8 9,3" fill="currentColor"/></svg>`
      }
    };

    function getMetrics() {
      const dir = typeof getOrientation === "function" ? getOrientation() : "h";
      const clientSize = dir === "h" ? scrollEl.clientWidth : scrollEl.clientHeight;
      const scrollSize = dir === "h" ? scrollEl.scrollWidth : scrollEl.scrollHeight;
      const scrollPos = dir === "h" ? scrollEl.scrollLeft : scrollEl.scrollTop;
      const maxScroll = Math.max(0, scrollSize - clientSize);

      const rect = track.getBoundingClientRect();
      const rotated = isCssRotatedLandscape();
      const trackVisualLen = dir === "h"
        ? (rotated ? rect.height : rect.width)
        : (rotated ? rect.width : rect.height);

      return { dir, clientSize, scrollSize, scrollPos, maxScroll, trackVisualLen, rect, rotated };
    }

    function setScrollPosition(pos) {
      const { dir } = getMetrics();
      if (dir === "h") {
        scrollEl.scrollLeft = pos;
      } else {
        scrollEl.scrollTop = pos;
      }
    }

    function update() {
      const { dir, clientSize, scrollSize, scrollPos, maxScroll, trackVisualLen } = getMetrics();

      if (dir !== currentDir || !btnPrev.innerHTML) {
        currentDir = dir;
        barEl.classList.toggle("office-sb-h", dir === "h");
        barEl.classList.toggle("office-sb-v", dir === "v");
        btnPrev.innerHTML = ARROW_ICONS[dir].prev;
        btnNext.innerHTML = ARROW_ICONS[dir].next;
      }

      if (trackVisualLen <= 0) return;

      if (maxScroll <= 1 || scrollSize <= 0) {
        barEl.classList.add("is-disabled");
        if (dir === "h") {
          thumb.style.width = `${Math.max(24, trackVisualLen - 4)}px`;
          thumb.style.height = "";
          thumb.style.transform = "translateX(2px)";
        } else {
          thumb.style.height = `${Math.max(24, trackVisualLen - 4)}px`;
          thumb.style.width = "";
          thumb.style.transform = "translateY(2px)";
        }
        return;
      }

      barEl.classList.remove("is-disabled");
      const usableTrack = Math.max(24, trackVisualLen - 4);
      const thumbLen = Math.max(26, Math.min(usableTrack, Math.round((clientSize / scrollSize) * usableTrack)));
      const maxThumbTravel = Math.max(0, usableTrack - thumbLen);
      const thumbOffset = 2 + (scrollPos / maxScroll) * maxThumbTravel;

      if (dir === "h") {
        thumb.style.width = `${thumbLen}px`;
        thumb.style.height = "";
        thumb.style.transform = `translateX(${thumbOffset.toFixed(1)}px)`;
      } else {
        thumb.style.height = `${thumbLen}px`;
        thumb.style.width = "";
        thumb.style.transform = `translateY(${thumbOffset.toFixed(1)}px)`;
      }
    }

    function stepScroll(directionSign) {
      const { dir, scrollPos } = getMetrics();
      const step = dir === "h" ? 96 : 68;
      setScrollPosition(scrollPos + directionSign * step);
      update();
    }

    function bindArrowHold(btn, sign) {
      const stopHold = () => {
        if (holdTimer) clearTimeout(holdTimer);
        if (holdInterval) clearInterval(holdInterval);
        holdTimer = null;
        holdInterval = null;
      };

      btn.addEventListener("pointerdown", (e) => {
        e.preventDefault();
        e.stopPropagation();
        stepScroll(sign);
        stopHold();
        holdTimer = setTimeout(() => {
          holdInterval = setInterval(() => stepScroll(sign), 55);
        }, 300);
      });

      btn.addEventListener("pointerup", stopHold);
      btn.addEventListener("pointercancel", stopHold);
      btn.addEventListener("pointerleave", stopHold);
    }

    bindArrowHold(btnPrev, -1);
    bindArrowHold(btnNext, 1);

    track.addEventListener("pointerdown", (e) => {
      if (e.target === thumb) return;
      e.preventDefault();
      const { dir, maxScroll, trackVisualLen, rect, rotated } = getMetrics();
      if (maxScroll <= 0 || trackVisualLen <= 0) return;

      let clickOffset = 0;
      if (dir === "h") {
        clickOffset = rotated ? (e.clientY - rect.top) : (e.clientX - rect.left);
      } else {
        clickOffset = rotated ? (rect.right - e.clientX) : (e.clientY - rect.top);
      }
      const ratio = Math.max(0, Math.min(1, clickOffset / trackVisualLen));
      setScrollPosition(ratio * maxScroll);
      update();
    });

    thumb.addEventListener("pointerdown", (e) => {
      e.preventDefault();
      e.stopPropagation();
      const { dir, scrollPos, maxScroll } = getMetrics();
      if (maxScroll <= 0) return;

      isDragging = true;
      thumb.classList.add("dragging");
      thumb.setPointerCapture(e.pointerId);

      const rotated = isCssRotatedLandscape();
      if (dir === "h") {
        dragStartPointer = rotated ? e.clientY : e.clientX;
      } else {
        dragStartPointer = rotated ? -e.clientX : e.clientY;
      }
      dragStartScroll = scrollPos;
    });

    thumb.addEventListener("pointermove", (e) => {
      if (!isDragging) return;
      const { dir, clientSize, scrollSize, maxScroll, trackVisualLen, rotated } = getMetrics();
      if (maxScroll <= 0) return;

      let currentPointer = 0;
      if (dir === "h") {
        currentPointer = rotated ? e.clientY : e.clientX;
      } else {
        currentPointer = rotated ? -e.clientX : e.clientY;
      }

      const deltaPx = currentPointer - dragStartPointer;
      const usableTrack = Math.max(24, trackVisualLen - 4);
      const thumbLen = Math.max(26, Math.min(usableTrack, Math.round((clientSize / scrollSize) * usableTrack)));
      const maxThumbTravel = Math.max(1, usableTrack - thumbLen);

      const scrollDelta = (deltaPx / maxThumbTravel) * maxScroll;
      setScrollPosition(dragStartScroll + scrollDelta);
      update();
    });

    const endDrag = (e) => {
      if (!isDragging) return;
      isDragging = false;
      thumb.classList.remove("dragging");
      try {
        if (e && e.pointerId !== undefined) thumb.releasePointerCapture(e.pointerId);
      } catch (_) {}
    };

    thumb.addEventListener("pointerup", endDrag);
    thumb.addEventListener("pointercancel", endDrag);

    scrollEl.addEventListener("scroll", update, { passive: true });

    if (typeof ResizeObserver !== "undefined") {
      const ro = new ResizeObserver(update);
      ro.observe(scrollEl);
      ro.observe(barEl);
      Array.from(scrollEl.children).forEach((child) => ro.observe(child));
    }

    const instance = { update };
    activeScrollbars.push(instance);
    requestAnimationFrame(update);
    return instance;
  }

  function refreshAllScrollbars() {
    activeScrollbars.forEach((sb) => sb.update());
  }

  window.addEventListener("resize", refreshAllScrollbars);

  /* =========================================================================
     2. TRANSITIONS, LAYOUTS & THEMES CATALOG
  ========================================================================= */
  const TRANSITIONS = [
    {
      id: "none",
      name: "None",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><line x1="5" y1="19" x2="19" y2="5"/></svg>`
    },
    {
      id: "fade",
      name: "Fade",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2" stroke-dasharray="3 3"/></svg>`
    },
    {
      id: "push",
      name: "Push",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/></svg>`
    },
    {
      id: "wipe",
      name: "Wipe",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><line x1="12" y1="4" x2="12" y2="20"/></svg>`
    },
    {
      id: "split",
      name: "Split",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="8 7 3 12 8 17"/><polyline points="16 7 21 12 16 17"/></svg>`
    },
    {
      id: "reveal",
      name: "Reveal",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="6" y="6" width="12" height="12" rx="2"/><path d="M3 9V3h6M21 9V3h-6M3 15v6h6M21 15v6h-6"/></svg>`
    },
    {
      id: "cover",
      name: "Cover",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="12" y1="19" x2="12" y2="5"/><polyline points="5 12 12 5 19 12"/></svg>`
    },
    {
      id: "pixelate",
      name: "Pixelate",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><rect x="3" y="3" width="5" height="5"/><rect x="10" y="3" width="5" height="5" opacity="0.5"/><rect x="16" y="3" width="5" height="5"/><rect x="3" y="10" width="5" height="5" opacity="0.4"/><rect x="10" y="10" width="5" height="5"/><rect x="16" y="16" width="5" height="5"/><rect x="3" y="16" width="5" height="5"/></svg>`
    },
    {
      id: "flip",
      name: "3D Flip",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 7l9-4 9 4v10l-9 4-9-4V7z"/><line x1="12" y1="3" x2="12" y2="21"/></svg>`
    },
    {
      id: "page",
      name: "Page Turn",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>`
    },
    {
      id: "cube",
      name: "3D Cube",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polygon points="12 2 21 7 21 17 12 22 3 17 3 7 12 2"/><polyline points="3 7 12 12 21 7"/><line x1="12" y1="22" x2="12" y2="12"/></svg>`
    },
    {
      id: "blinds",
      name: "Blinds",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="16" rx="2"/><line x1="8" y1="4" x2="8" y2="20"/><line x1="12" y1="4" x2="12" y2="20"/><line x1="16" y1="4" x2="16" y2="20"/></svg>`
    },
    {
      id: "checkerboard",
      name: "Checkerboard",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor"><rect x="3" y="3" width="6" height="6"/><rect x="15" y="3" width="6" height="6"/><rect x="9" y="9" width="6" height="6"/><rect x="3" y="15" width="6" height="6"/><rect x="15" y="15" width="6" height="6"/></svg>`
    },
    {
      id: "doors",
      name: "Doors",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="8" height="18" rx="1"/><rect x="13" y="3" width="8" height="18" rx="1"/></svg>`
    },
    {
      id: "iris",
      name: "Iris Circle",
      icon: `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="4"/></svg>`
    }
  ];

  const LAYOUTS = [
    {
      id: "title",
      name: "Title Slide",
      zones: ["main"],
      wireframe: `<div class="wf-box accent" style="margin:14% 15% 0;height:28%"></div><div class="wf-box" style="margin:4% 25% 14%;height:18%"></div>`
    },
    {
      id: "title-content",
      name: "Title and Content",
      zones: ["top", "main"],
      wireframe: `<div class="wf-box accent" style="height:22%"></div><div class="wf-box" style="height:68%"></div>`
    },
    {
      id: "section-header",
      name: "Section Header",
      zones: ["main"],
      wireframe: `<div class="wf-box accent" style="margin-top:24%;height:26%;width:75%"></div><div class="wf-box" style="height:16%;width:55%"></div>`
    },
    {
      id: "two-content",
      name: "Two Content",
      zones: ["top", "left", "right"],
      wireframe: `<div class="wf-box accent" style="grid-column:1/-1;height:100%"></div><div class="wf-box"></div><div class="wf-box"></div>`,
      gridStyle: "grid-template-columns:1fr 1fr;grid-template-rows:24% 1fr;"
    },
    {
      id: "comparison",
      name: "Comparison",
      zones: ["top", "left", "right"],
      wireframe: `<div class="wf-box accent" style="grid-column:1/-1"></div><div class="wf-box accent"></div><div class="wf-box accent"></div><div class="wf-box"></div><div class="wf-box"></div>`,
      gridStyle: "grid-template-columns:1fr 1fr;grid-template-rows:22% 16% 1fr;"
    },
    {
      id: "title-only",
      name: "Title Only",
      zones: ["top"],
      wireframe: `<div class="wf-box accent" style="height:24%"></div><div></div>`
    },
    {
      id: "blank",
      name: "Blank",
      zones: ["main"],
      wireframe: `<div></div>`
    },
    {
      id: "content-caption",
      name: "Content with Caption",
      zones: ["left", "right"],
      wireframe: `<div class="wf-box accent"></div><div class="wf-box" style="grid-row:1/3;grid-column:2"></div><div class="wf-box"></div>`,
      gridStyle: "grid-template-columns:38% 1fr;grid-template-rows:32% 1fr;"
    },
    {
      id: "picture-caption",
      name: "Picture with Caption",
      zones: ["left", "right"],
      wireframe: `<div class="wf-box" style="grid-row:1/3"></div><div class="wf-box accent"></div><div class="wf-box"></div>`,
      gridStyle: "grid-template-columns:1fr 40%;grid-template-rows:32% 1fr;"
    }
  ];

  const THEMES = [
    { name: "Office", bg: "#ffffff", fg: "#1e293b", accent: "#b7472a" },
    { name: "Ion Dark", bg: "#111827", fg: "#f9fafb", accent: "#f97316" },
    { name: "Facet", bg: "#f0fdf4", fg: "#14532d", accent: "#15803d" },
    { name: "Integral", bg: "#1e1b4b", fg: "#eef2ff", accent: "#6366f1" },
    { name: "Slate", bg: "#f8fafc", fg: "#0f172a", accent: "#0284c7" },
    { name: "Warmth", bg: "#fffbeb", fg: "#451a03", accent: "#d97706" }
  ];

  /* =========================================================================
     3. APPLICATION STATE & SESSION STORAGE PERSISTENCE (1 MB TEXT CAP)
  ========================================================================= */
  let uidCounter = 1;
  const uid = (prefix = "id") => `${prefix}_${Date.now().toString(36)}_${uidCounter++}`;

  function createDefaultDeck() {
    return [
      {
        id: uid("slide"),
        layout: "title",
        bg: "#ffffff",
        fg: "#1e293b",
        accent: "#b7472a",
        bgImage: null,
        transition: "none",
        transitionDuration: 0.7,
        blocks: [
          { id: uid("blk"), zone: "main", type: "heading", text: "Click to Edit Presentation Title" },
          { id: uid("blk"), zone: "main", type: "paragraph", text: "Direct inline editing • Draggable & Resizable Pictures • Offline" }
        ],
        images: []
      },
      {
        id: uid("slide"),
        layout: "two-content",
        bg: "#ffffff",
        fg: "#1e293b",
        accent: "#b7472a",
        bgImage: null,
        transition: "none",
        transitionDuration: 0.7,
        blocks: [
          { id: uid("blk"), zone: "top", type: "heading", text: "Two Content Layout & Media Controls" },
          { id: uid("blk"), zone: "left", type: "heading", text: "Inline Block Editing" },
          { id: uid("blk"), zone: "left", type: "paragraph", text: "Hover any block to add (+H / +P) or remove (×) headings & paragraphs" },
          { id: uid("blk"), zone: "left", type: "paragraph", text: "Drag or Shift + Scroll thumbnails to reorder slides" },
          { id: uid("blk"), zone: "right", type: "heading", text: "Interactive Images" },
          { id: uid("blk"), zone: "right", type: "paragraph", text: "Drag any inserted image to reposition it anywhere on the slide" },
          { id: uid("blk"), zone: "right", type: "paragraph", text: "Drag corners or scroll over an image to resize it smoothly" }
        ],
        images: []
      }
    ];
  }

  let slides = createDefaultDeck();
  let currentIndex = 0;
  let presenterIndex = 0;
  let activeImageTargetZone = "main";
  let selectedImageId = null;
  let wheelNavLock = false;
  let saveTimer = null;
  let pendingModalAction = null;
  let lastSavedTextBytes = 0;

  function clamp(val, min, max) {
    return Math.min(max, Math.max(min, val));
  }

  function updateMemoryAndSessionUI(saveOk, statusMsg) {
    const imgBytes = getTotalImageBytes();
    const memEl = document.getElementById("statusMemUsage");
    if (memEl) {
      memEl.textContent = `Text: ${formatBytes(lastSavedTextBytes)}/1MB • Img: ${formatBytes(imgBytes)}/10MB`;
    }
    const pill = document.getElementById("statusSessionPill");
    if (pill && statusMsg) {
      pill.textContent = statusMsg;
      pill.classList.toggle("warn", !saveOk);
    }
  }

  function persistToSessionNow() {
    const imgBytes = getTotalImageBytes();
    const sessionSlides = slides.map((s) => ({
      id: s.id,
      layout: s.layout,
      bg: s.bg,
      fg: s.fg,
      accent: s.accent,
      transition: s.transition,
      transitionDuration: s.transitionDuration,
      blocks: s.blocks,
      bgImageMeta: s.bgImage ? { id: s.bgImage.id, byteSize: s.bgImage.byteSize } : null,
      imagesMeta: (s.images || []).map((im) => ({
        id: im.id,
        zone: im.zone,
        xPct: im.xPct,
        yPct: im.yPct,
        widthPct: im.widthPct,
        byteSize: im.byteSize
      }))
    }));

    const payload = {
      deckTitle: document.getElementById("deckTitle").value || "Presentation1",
      currentIndex,
      trackedImageBytes: imgBytes,
      maxImageCapBytes: MAX_IMAGE_RAM_BYTES,
      maxTextCapBytes: MAX_TEXT_SESSION_BYTES,
      slides: sessionSlides
    };

    const jsonStr = JSON.stringify(payload);
    const textByteLen = new TextEncoder().encode(jsonStr).length;
    lastSavedTextBytes = textByteLen;

    if (textByteLen > MAX_TEXT_SESSION_BYTES) {
      updateMemoryAndSessionUI(false, "● Text exceeds 1 MB session cap");
      showToast("Text data exceeds 1 MB sessionStorage limit. Trim text or export .pptx.");
      return;
    }

    try {
      sessionStorage.setItem(SESSION_STORAGE_KEY, jsonStr);
      updateMemoryAndSessionUI(true, "● Saved");
    } catch (_) {
      updateMemoryAndSessionUI(false, "● Session Storage Unavailable");
    }
  }

  function scheduleSessionSave() {
    if (saveTimer) clearTimeout(saveTimer);
    saveTimer = setTimeout(persistToSessionNow, 220);
  }

  function restoreFromSession() {
    try {
      const raw = sessionStorage.getItem(SESSION_STORAGE_KEY);
      if (!raw) return { restored: false, hadImagesCleared: false };
      lastSavedTextBytes = new TextEncoder().encode(raw).length;
      const parsed = JSON.parse(raw);
      if (parsed && Array.isArray(parsed.slides) && parsed.slides.length > 0) {
        let hadImagesCleared = false;
        slides = parsed.slides.map((s) => {
          const hadBg = Boolean(s.bgImageMeta && !imageMemoryStore.has(s.bgImageMeta.id));
          const hadSlideImgs = Array.isArray(s.imagesMeta) && s.imagesMeta.some((m) => !imageMemoryStore.has(m.id));
          if (hadBg || hadSlideImgs) hadImagesCleared = true;

          return {
            id: s.id || uid("slide"),
            layout: s.layout || "title-content",
            bg: s.bg || "#ffffff",
            fg: s.fg || "#1e293b",
            accent: s.accent || "#b7472a",
            bgImage: s.bgImageMeta && imageMemoryStore.has(s.bgImageMeta.id) ? s.bgImageMeta : null,
            transition: s.transition || "none",
            transitionDuration: typeof s.transitionDuration === "number" ? s.transitionDuration : 0.7,
            blocks: Array.isArray(s.blocks) ? s.blocks : [],
            images: Array.isArray(s.imagesMeta)
              ? s.imagesMeta
                  .filter((m) => imageMemoryStore.has(m.id))
                  .map((m) => ({
                    ...m,
                    xPct: typeof m.xPct === "number" ? m.xPct : 25,
                    yPct: typeof m.yPct === "number" ? m.yPct : 25,
                    widthPct: typeof m.widthPct === "number" ? m.widthPct : 40
                  }))
              : []
          };
        });

        currentIndex = Math.min(Math.max(0, parsed.currentIndex || 0), slides.length - 1);
        if (parsed.deckTitle) {
          document.getElementById("deckTitle").value = parsed.deckTitle;
        }
        return { restored: true, hadImagesCleared };
      }
    } catch (_) {}
    return { restored: false, hadImagesCleared: false };
  }

  window.addEventListener("beforeunload", persistToSessionNow);
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") persistToSessionNow();
  });

  /* =========================================================================
     4. PURE VANILLA JS ZIP ARCHIVER (STORE METHOD 0 + IEEE 802.3 CRC-32)
  ========================================================================= */
  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c;
  }

  function computeCrc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function buildZipBlob(filesMap, mimeType) {
    const encoder = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;
    const entries = Object.entries(filesMap);

    for (const [filename, content] of entries) {
      const nameBytes = encoder.encode(filename);
      const dataBytes = content instanceof Uint8Array ? content : encoder.encode(content);
      const crc = computeCrc32(dataBytes);
      const size = dataBytes.length;

      const localHeader = new ArrayBuffer(30 + nameBytes.length);
      const lv = new DataView(localHeader);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0x0021, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      new Uint8Array(localHeader, 30).set(nameBytes);

      localParts.push(localHeader, dataBytes);

      const centralHeader = new ArrayBuffer(46 + nameBytes.length);
      const cv = new DataView(centralHeader);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x0021, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      new Uint8Array(centralHeader, 46).set(nameBytes);

      centralParts.push(centralHeader);
      offset += localHeader.byteLength + size;
    }

    const centralDirSize = centralParts.reduce((acc, buf) => acc + buf.byteLength, 0);
    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralDirSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], { type: mimeType });
  }

  /* =========================================================================
     5. PURE VANILLA JS ZIP READER (FOR OPENING .PPTX FILES)
  ========================================================================= */
  async function readZipEntries(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const bytes = new Uint8Array(arrayBuffer);
    const decoder = new TextDecoder("utf-8");

    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset === -1) throw new Error("Invalid ZIP/PPTX file.");

    const totalEntries = view.getUint16(eocdOffset + 10, true);
    let cdOffset = view.getUint32(eocdOffset + 16, true);
    const files = {};

    for (let i = 0; i < totalEntries; i++) {
      if (view.getUint32(cdOffset, true) !== 0x02014b50) break;
      const compression = view.getUint16(cdOffset + 10, true);
      const compSize = view.getUint32(cdOffset + 20, true);
      const nameLen = view.getUint16(cdOffset + 28, true);
      const extraLen = view.getUint16(cdOffset + 30, true);
      const commentLen = view.getUint16(cdOffset + 32, true);
      const localHeaderOffset = view.getUint32(cdOffset + 42, true);

      const filename = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const compressedData = bytes.subarray(dataStart, dataStart + compSize);

      if (compression === 0) {
        files[filename] = compressedData;
      } else if (compression === 8 && typeof DecompressionStream !== "undefined") {
        const ds = new DecompressionStream("deflate-raw");
        const writer = ds.writable.getWriter();
        writer.write(compressedData);
        writer.close();
        const outBuf = await new Response(ds.readable).arrayBuffer();
        files[filename] = new Uint8Array(outBuf);
      }

      cdOffset += 46 + nameLen + extraLen + commentLen;
    }
    return files;
  }

  /* =========================================================================
     6. IMAGE COMPRESSION (10 MB RAM CAP) & OOXML (.PPTX) EXPORT ENGINE
  ========================================================================= */
  function estimateBase64Bytes(dataUrl) {
    const base64 = dataUrl.split(",")[1] || "";
    return Math.ceil((base64.length * 3) / 4);
  }

  function compressImageFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error("Could not read image file."));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error("Unsupported image format."));
        img.onload = () => {
          const maxDim = 1200;
          let w = img.naturalWidth || 800;
          let h = img.naturalHeight || 600;
          if (w > maxDim || h > maxDim) {
            const scale = maxDim / Math.max(w, h);
            w = Math.round(w * scale);
            h = Math.round(h * scale);
          }
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);

          let quality = 0.78;
          let compressedUrl = canvas.toDataURL("image/jpeg", quality);
          let byteSize = estimateBase64Bytes(compressedUrl);

          while (byteSize > 1.5 * 1024 * 1024 && quality > 0.42) {
            quality -= 0.12;
            compressedUrl = canvas.toDataURL("image/jpeg", quality);
            byteSize = estimateBase64Bytes(compressedUrl);
          }

          resolve({
            dataUrl: compressedUrl,
            byteSize,
            width: w,
            height: h,
            ext: "jpg"
          });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function registerImageInMemory(compressedObj, replacedId = null) {
    const existingBytes = getTotalImageBytes();
    const replacedBytes = replacedId && imageMemoryStore.has(replacedId)
      ? (imageMemoryStore.get(replacedId).byteSize || 0)
      : 0;

    const projectedTotal = existingBytes - replacedBytes + compressedObj.byteSize;
    if (projectedTotal > MAX_IMAGE_RAM_BYTES) {
      throw new Error(
        `Image memory limit reached (${formatBytes(projectedTotal)} > 10 MB cap). Remove existing images first.`
      );
    }

    if (replacedId) {
      imageMemoryStore.delete(replacedId);
    }

    const id = uid("img");
    imageMemoryStore.set(id, compressedObj);
    return {
      id,
      width: compressedObj.width,
      height: compressedObj.height,
      byteSize: compressedObj.byteSize
    };
  }

  function dataUrlToUint8Array(dataUrl) {
    const base64 = dataUrl.split(",")[1];
    const binStr = atob(base64);
    const bytes = new Uint8Array(binStr.length);
    for (let i = 0; i < binStr.length; i++) {
      bytes[i] = binStr.charCodeAt(i);
    }
    return bytes;
  }

  function escXml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function hexClean(hex) {
    return String(hex || "#000000").replace("#", "").toUpperCase().padEnd(6, "0").slice(0, 6);
  }

  function transitionToOoxml(trans, durationSec) {
    const durMs = Math.round((durationSec || 0.7) * 1000);
    const wrapP14 = (p14Tag, fallbackTag) =>
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">` +
      `<mc:Choice Requires="p14"><p:transition p14:dur="${durMs}">${p14Tag}</p:transition></mc:Choice>` +
      `<mc:Fallback><p:transition>${fallbackTag}</p:transition></mc:Fallback>` +
      `</mc:AlternateContent>`;

    switch (trans) {
      case "fade": return `<p:transition><p:fade/></p:transition>`;
      case "push": return `<p:transition><p:push dir="r"/></p:transition>`;
      case "wipe": return `<p:transition><p:wipe dir="r"/></p:transition>`;
      case "split": return `<p:transition><p:split/></p:transition>`;
      case "reveal": return wrapP14(`<p14:reveal dir="r"/>`, `<p:fade/>`);
      case "cover": return `<p:transition><p:cover dir="u"/></p:transition>`;
      case "pixelate": return `<p:transition><p:dissolve/></p:transition>`;
      case "flip": return wrapP14(`<p14:flip dir="r"/>`, `<p:fade/>`);
      case "page": return wrapP14(`<p14:pageCurl dir="r"/>`, `<p:wipe dir="l"/>`);
      case "cube": return wrapP14(`<p14:prism dir="r"/>`, `<p:push dir="r"/>`);
      case "blinds": return `<p:transition><p:blinds dir="vert"/></p:transition>`;
      case "checkerboard": return `<p:transition><p:checker dir="horz"/></p:transition>`;
      case "doors": return wrapP14(`<p14:doors dir="vert"/>`, `<p:split/>`);
      case "iris": return `<p:transition><p:circle/></p:transition>`;
      default: return "";
    }
  }

  function generatePptxFiles(slideDeck) {
    const files = {};
    let mediaCounter = 1;

    const slideOverrides = slideDeck
      .map((_, idx) => `<Override PartName="/ppt/slides/slide${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
      .join("");

    files["[Content_Types].xml"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Default Extension="jpg" ContentType="image/jpeg"/>` +
      `<Default Extension="png" ContentType="image/png"/>` +
      `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>` +
      `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>` +
      `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>` +
      `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
      slideOverrides +
      `</Types>`;

    files["_rels/.rels"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>` +
      `</Relationships>`;

    const presRels = slideDeck
      .map((_, idx) => `<Relationship Id="rId${idx + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${idx + 1}.xml"/>`)
      .join("");

    files["ppt/_rels/presentation.xml.rels"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` +
      presRels +
      `</Relationships>`;

    const sldIdList = slideDeck
      .map((_, idx) => `<p:sldId id="${256 + idx}" r:id="rId${idx + 3}"/>`)
      .join("");

    files["ppt/presentation.xml"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">` +
      `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
      `<p:sldIdLst>${sldIdList}</p:sldIdLst>` +
      `<p:sldSz cx="12192000" cy="6858000"/>` +
      `<p:notesSz cx="6858000" cy="9144000"/>` +
      `</p:presentation>`;

    files["ppt/slideMasters/_rels/slideMaster1.xml.rels"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>` +
      `</Relationships>`;

    files["ppt/slideMasters/slideMaster1.xml"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:spTree>` +
      `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
      `</p:spTree></p:cSld>` +
      `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
      `</p:sldMaster>`;

    files["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>` +
      `</Relationships>`;

    files["ppt/slideLayouts/slideLayout1.xml"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">` +
      `<p:cSld name="Blank"><p:spTree>` +
      `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
      `</p:spTree></p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
      `</p:sldLayout>`;

    files["ppt/theme/theme1.xml"] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">` +
      `<a:themeElements>` +
      `<a:clrScheme name="Office">` +
      `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>` +
      `<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>` +
      `<a:dk2><a:srgbClr val="1F497D"/></a:dk2>` +
      `<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>` +
      `<a:accent1><a:srgbClr val="B7472A"/></a:accent1>` +
      `<a:accent2><a:srgbClr val="C0504D"/></a:accent2>` +
      `<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>` +
      `<a:accent4><a:srgbClr val="8064A2"/></a:accent4>` +
      `<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>` +
      `<a:accent6><a:srgbClr val="F79646"/></a:accent6>` +
      `<a:hlink><a:srgbClr val="0000FF"/></a:hlink>` +
      `<a:folHlink><a:srgbClr val="800080"/></a:folHlink>` +
      `</a:clrScheme>` +
      `<a:fontScheme name="Office">` +
      `<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
      `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
      `</a:fontScheme>` +
      `<a:fmtScheme name="Office">` +
      `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
      `<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
      `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
      `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
      `</a:fmtScheme>` +
      `</a:themeElements>` +
      `</a:theme>`;

    const SLIDE_EMU_W = 12192000;
    const SLIDE_EMU_H = 6858000;

    slideDeck.forEach((slide, idx) => {
      const slideNum = idx + 1;
      const bgHex = hexClean(slide.bg);
      const fgHex = hexClean(slide.fg);
      const slideRelsList = [
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`
      ];
      let nextRid = 2;
      let shapeId = 2;

      let bgXml = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
      const bgMem = slide.bgImage ? imageMemoryStore.get(slide.bgImage.id) : null;
      if (bgMem && bgMem.dataUrl) {
        const ext = bgMem.ext || "jpg";
        const mediaName = `image${mediaCounter++}.${ext}`;
        files[`ppt/media/${mediaName}`] = dataUrlToUint8Array(bgMem.dataUrl);
        const rid = `rId${nextRid++}`;
        slideRelsList.push(
          `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`
        );
        bgXml =
          `<p:bg><p:bgPr>` +
          `<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>` +
          `<a:effectLst/>` +
          `</p:bgPr></p:bg>`;
      }

      const zonesPresent = getLayoutZones(slide.layout);
      const shapesXml = [];

      const buildTextShape = (zoneBlocks, box, isCenteredTitle) => {
        if (!zoneBlocks.length) return "";
        const parasXml = zoneBlocks
          .map((blk) => {
            const isH = blk.type === "heading";
            const sz = isH ? (isCenteredTitle ? 4400 : 2800) : 2000;
            const boldAttr = isH ? ` b="1"` : "";
            const pPr = isCenteredTitle
              ? `<a:pPr algn="ctr"/>`
              : isH
              ? `<a:pPr algn="l"/>`
              : `<a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>`;
            return (
              `<a:p>${pPr}` +
              `<a:r><a:rPr lang="en-US" sz="${sz}"${boldAttr} dirty="0"><a:solidFill><a:srgbClr val="${fgHex}"/></a:solidFill></a:rPr>` +
              `<a:t>${escXml(blk.text || "")}</a:t></a:r>` +
              `</a:p>`
            );
          })
          .join("");

        return (
          `<p:sp>` +
          `<p:nvSpPr><p:cNvPr id="${shapeId++}" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
          `<p:spPr><a:xfrm><a:off x="${box.x}" y="${box.y}"/><a:ext cx="${box.cx}" cy="${box.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
          `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${parasXml}</p:txBody>` +
          `</p:sp>`
        );
      };

      if (zonesPresent.includes("top") && zonesPresent.includes("left") && zonesPresent.includes("right")) {
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "top"), { x: 731520, y: 457200, cx: 10728960, cy: 914400 }, false));
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "left"), { x: 731520, y: 1554480, cx: 5181600, cy: 4663440 }, false));
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "right"), { x: 6278880, y: 1554480, cx: 5181600, cy: 4663440 }, false));
      } else if (zonesPresent.includes("left") && zonesPresent.includes("right")) {
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "left"), { x: 731520, y: 640080, cx: 5181600, cy: 5486400 }, false));
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "right"), { x: 6278880, y: 640080, cx: 5181600, cy: 5486400 }, false));
      } else if (zonesPresent.includes("top") && zonesPresent.includes("main")) {
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "top"), { x: 731520, y: 457200, cx: 10728960, cy: 950000 }, false));
        shapesXml.push(buildTextShape(slide.blocks.filter((b) => b.zone === "main"), { x: 731520, y: 1600000, cx: 10728960, cy: 4600000 }, false));
      } else {
        const isCentered = slide.layout === "title";
        const box = isCentered
          ? { x: 1097280, y: 1920240, cx: 9997440, cy: 3017520 }
          : { x: 731520, y: 640080, cx: 10728960, cy: 5486400 };
        shapesXml.push(buildTextShape(slide.blocks, box, isCentered));
      }

      // Export free-positioned & scaled slide images (<p:pic>) using exact xPct, yPct, widthPct
      (slide.images || []).forEach((imgObj, imgIdx) => {
        const imgMem = imageMemoryStore.get(imgObj.id);
        if (!imgMem || !imgMem.dataUrl) return;
        const ext = imgMem.ext || "jpg";
        const mediaName = `image${mediaCounter++}.${ext}`;
        files[`ppt/media/${mediaName}`] = dataUrlToUint8Array(imgMem.dataUrl);
        const rid = `rId${nextRid++}`;
        slideRelsList.push(
          `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mediaName}"/>`
        );

        const aspect = (imgMem.height || 600) / (imgMem.width || 800);
        const widthPct = typeof imgObj.widthPct === "number" ? imgObj.widthPct : 40;
        const xPct = typeof imgObj.xPct === "number" ? imgObj.xPct : 25;
        const yPct = typeof imgObj.yPct === "number" ? imgObj.yPct : 25;

        const cx = Math.max(457200, Math.round(SLIDE_EMU_W * (widthPct / 100)));
        const cy = Math.max(300000, Math.round(cx * aspect));
        const x = clamp(Math.round(SLIDE_EMU_W * (xPct / 100)), 0, Math.max(0, SLIDE_EMU_W - cx));
        const y = clamp(Math.round(SLIDE_EMU_H * (yPct / 100)), 0, Math.max(0, SLIDE_EMU_H - cy));

        shapesXml.push(
          `<p:pic>` +
          `<p:nvPicPr><p:cNvPr id="${shapeId++}" name="Picture ${imgIdx + 1}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
          `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
          `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
          `</p:pic>`
        );
      });

      files[`ppt/slides/_rels/slide${slideNum}.xml.rels`] =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        slideRelsList.join("") +
        `</Relationships>`;

      files[`ppt/slides/slide${slideNum}.xml`] =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
        `<p:cSld>${bgXml}<p:spTree>` +
        `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
        shapesXml.join("") +
        `</p:spTree></p:cSld>` +
        `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
        transitionToOoxml(slide.transition, slide.transitionDuration) +
        `</p:sld>`;
    });

    return files;
  }

  /* =========================================================================
     7. LAYOUT NORMALIZATION & INLINE EDITING HELPERS
  ========================================================================= */
  function getLayoutZones(layoutId) {
    const found = LAYOUTS.find((l) => l.id === layoutId);
    return found ? found.zones : ["main"];
  }

  function applyLayoutToSlide(slide, newLayoutId) {
    const oldBlocks = [...slide.blocks];
    slide.layout = newLayoutId;

    if (newLayoutId === "title" || newLayoutId === "section-header" || newLayoutId === "blank") {
      slide.blocks = oldBlocks.map((b) => ({ ...b, zone: "main" }));
    } else if (newLayoutId === "title-only") {
      const headings = oldBlocks.filter((b) => b.type === "heading");
      slide.blocks = headings.length
        ? headings.map((b, i) => ({ ...b, zone: i === 0 ? "top" : "main" }))
        : [{ id: uid("blk"), zone: "top", type: "heading", text: "Slide Title" }];
    } else if (newLayoutId === "title-content") {
      const firstHeadingIdx = oldBlocks.findIndex((b) => b.type === "heading");
      if (firstHeadingIdx !== -1) {
        slide.blocks = oldBlocks.map((b, idx) => ({
          ...b,
          zone: idx === firstHeadingIdx ? "top" : "main"
        }));
      } else {
        slide.blocks = [
          { id: uid("blk"), zone: "top", type: "heading", text: "Slide Title" },
          ...oldBlocks.map((b) => ({ ...b, zone: "main" }))
        ];
      }
    } else if (newLayoutId === "two-content" || newLayoutId === "comparison") {
      const firstHeadingIdx = oldBlocks.findIndex((b) => b.type === "heading");
      const topBlock = firstHeadingIdx !== -1
        ? { ...oldBlocks[firstHeadingIdx], zone: "top" }
        : { id: uid("blk"), zone: "top", type: "heading", text: "Slide Title" };

      const rest = oldBlocks.filter((_, idx) => idx !== firstHeadingIdx);
      const half = Math.ceil(rest.length / 2);
      let leftBlocks = rest.slice(0, half).map((b) => ({ ...b, zone: "left" }));
      let rightBlocks = rest.slice(half).map((b) => ({ ...b, zone: "right" }));

      if (newLayoutId === "comparison") {
        if (!leftBlocks.some((b) => b.type === "heading")) {
          leftBlocks.unshift({ id: uid("blk"), zone: "left", type: "heading", text: "Option A" });
        }
        if (!rightBlocks.some((b) => b.type === "heading")) {
          rightBlocks.unshift({ id: uid("blk"), zone: "right", type: "heading", text: "Option B" });
        }
      }
      if (!leftBlocks.length) leftBlocks.push({ id: uid("blk"), zone: "left", type: "paragraph", text: "Left column point" });
      if (!rightBlocks.length) rightBlocks.push({ id: uid("blk"), zone: "right", type: "paragraph", text: "Right column point" });

      slide.blocks = [topBlock, ...leftBlocks, ...rightBlocks];
    } else if (newLayoutId === "content-caption") {
      const half = Math.max(1, Math.ceil(oldBlocks.length / 2));
      slide.blocks = oldBlocks.map((b, idx) => ({
        ...b,
        zone: idx < half ? "left" : "right"
      }));
    } else if (newLayoutId === "picture-caption") {
      slide.blocks = oldBlocks.map((b) => ({ ...b, zone: "right" }));
      if (!slide.blocks.length) {
        slide.blocks.push(
          { id: uid("blk"), zone: "right", type: "heading", text: "Picture Caption" },
          { id: uid("blk"), zone: "right", type: "paragraph", text: "Describe the visual on the left" }
        );
      }
    }
  }

  function getCaretOffset(el) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return 0;
    const range = sel.getRangeAt(0);
    const pre = range.cloneRange();
    pre.selectNodeContents(el);
    pre.setEnd(range.endContainer, range.endOffset);
    return pre.toString().length;
  }

  function setCaretOffset(el, offset) {
    el.focus();
    const sel = window.getSelection();
    const range = document.createRange();
    if (!el.firstChild) {
      range.setStart(el, 0);
      range.collapse(true);
    } else {
      const node = el.firstChild;
      range.setStart(node, Math.min(offset, node.textContent.length));
      range.collapse(true);
    }
    sel.removeAllRanges();
    sel.addRange(range);
  }

  function showToast(msg) {
    const el = document.getElementById("toastBanner");
    el.textContent = msg;
    el.classList.add("show");
    setTimeout(() => el.classList.remove("show"), 2600);
  }

  /* =========================================================================
     8. RENDERING FILMSTRIP, SLIDE STAGE & FREE-MOVE/RESIZE IMAGES
  ========================================================================= */
  const elFilmstrip = document.getElementById("filmstripList");
  const elStage = document.getElementById("slideStage");
  const elStageInner = document.getElementById("slideInner");
  const elImagesLayer = document.getElementById("slideImagesLayer");
  const elBgScrim = document.getElementById("slideBgScrim");
  const elNumBadge = document.getElementById("slideNumBadge");

  function getSlideTitlePreview(slide) {
    const firstHeading = slide.blocks.find((b) => b.type === "heading" && b.text.trim());
    const firstPara = slide.blocks.find((b) => b.type === "paragraph" && b.text.trim());
    if (firstHeading) return firstHeading.text.trim();
    if (firstPara) return firstPara.text.trim();
    return "Untitled Slide";
  }

  function renderFilmstrip() {
    elFilmstrip.innerHTML = "";

    slides.forEach((slide, idx) => {
      const row = document.createElement("div");
      row.className = `slide-thumb-row ${idx === currentIndex ? "active" : ""}`;
      row.draggable = true;
      row.dataset.index = idx;

      const firstHeading = slide.blocks.find((b) => b.type === "heading");
      const firstPara = slide.blocks.find((b) => b.type === "paragraph");
      const titleTxt = firstHeading ? firstHeading.text : (firstPara ? firstPara.text : "Blank Slide");
      const subTxt = firstHeading && firstPara ? firstPara.text : "";

      const bgUrl = getImageDataUrl(slide.bgImage);
      const bgStyle = bgUrl
        ? `background-image:url('${bgUrl}'); background-color:${slide.bg};`
        : `background-color:${slide.bg};`;

      row.innerHTML = `
        <div class="slide-thumb-num">${idx + 1}</div>
        <div class="slide-thumb-card" style="${bgStyle} color:${slide.fg};">
          ${bgUrl ? `<div class="thumb-scrim"></div>` : ""}
          <div class="thumb-content">
            <div class="thumb-title">${escXml(titleTxt || "Untitled")}</div>
            <div class="thumb-sub">${escXml(subTxt)}</div>
          </div>
          ${slide.transition && slide.transition !== "none" ? `<span class="thumb-trans-dot">★</span>` : ""}
        </div>
      `;

      row.addEventListener("click", () => {
        currentIndex = idx;
        selectedImageId = null;
        renderAll();
      });

      row.addEventListener("wheel", (e) => {
        if (!e.shiftKey && !e.altKey) return;
        e.preventDefault();
        e.stopPropagation();
        const dir = e.deltaY > 0 ? 1 : -1;
        const targetIdx = idx + dir;
        if (targetIdx < 0 || targetIdx >= slides.length) return;
        const [moved] = slides.splice(idx, 1);
        slides.splice(targetIdx, 0, moved);
        currentIndex = targetIdx;
        renderAll();
      }, { passive: false });

      row.addEventListener("dragstart", (e) => {
        e.dataTransfer.effectAllowed = "move";
        e.dataTransfer.setData("text/plain", String(idx));
      });

      row.addEventListener("dragover", (e) => {
        e.preventDefault();
        row.classList.add("drag-over");
      });

      row.addEventListener("dragleave", () => {
        row.classList.remove("drag-over");
      });

      row.addEventListener("drop", (e) => {
        e.preventDefault();
        row.classList.remove("drag-over");
        const fromIdx = parseInt(e.dataTransfer.getData("text/plain"), 10);
        if (Number.isNaN(fromIdx) || fromIdx === idx) return;
        const [moved] = slides.splice(fromIdx, 1);
        slides.splice(idx, 0, moved);
        currentIndex = idx;
        renderAll();
      });

      elFilmstrip.appendChild(row);
    });
  }

  function createBlockElement(slide, block, focusBlockId, caretPos) {
    const wrap = document.createElement("div");
    wrap.className = `editable-block-wrap block-type-${block.type}`;

    const tools = document.createElement("div");
    tools.className = "block-tools";

    const btnAddH = document.createElement("button");
    btnAddH.type = "button";
    btnAddH.className = "block-tool-btn";
    btnAddH.textContent = "+H";
    btnAddH.title = "Insert Heading Below";
    btnAddH.addEventListener("mousedown", (e) => {
      e.preventDefault();
      const idx = slide.blocks.findIndex((b) => b.id === block.id);
      const newBlk = { id: uid("blk"), zone: block.zone, type: "heading", text: "" };
      slide.blocks.splice(idx + 1, 0, newBlk);
      renderAll(newBlk.id, 0);
    });

    const btnAddP = document.createElement("button");
    btnAddP.type = "button";
    btnAddP.className = "block-tool-btn";
    btnAddP.textContent = "+P";
    btnAddP.title = "Insert Paragraph Below";
    btnAddP.addEventListener("mousedown", (e) => {
      e.preventDefault();
      const idx = slide.blocks.findIndex((b) => b.id === block.id);
      const newBlk = { id: uid("blk"), zone: block.zone, type: "paragraph", text: "" };
      slide.blocks.splice(idx + 1, 0, newBlk);
      renderAll(newBlk.id, 0);
    });

    const btnDel = document.createElement("button");
    btnDel.type = "button";
    btnDel.className = "block-tool-btn del";
    btnDel.textContent = "×";
    btnDel.title = "Remove Block";
    btnDel.addEventListener("mousedown", (e) => {
      e.preventDefault();
      slide.blocks = slide.blocks.filter((b) => b.id !== block.id);
      renderAll();
    });

    tools.append(btnAddH, btnAddP, btnDel);

    const editor = document.createElement("div");
    editor.className = "block-editor";
    editor.contentEditable = "true";
    editor.spellcheck = true;
    editor.dataset.placeholder = block.type === "heading" ? "Click to add heading..." : "Click to add paragraph...";
    editor.textContent = block.text;

    editor.addEventListener("focus", () => {
      activeImageTargetZone = block.zone === "top" ? "main" : block.zone;
      if (selectedImageId) {
        selectedImageId = null;
        renderFreeImagesLayer(slide, elStage, elImagesLayer, true);
      }
    });

    editor.addEventListener("input", () => {
      block.text = editor.textContent;
      renderFilmstrip();
      refreshAllScrollbars();
      scheduleSessionSave();
    });

    editor.addEventListener("paste", (e) => {
      e.preventDefault();
      const plain = (e.clipboardData || window.clipboardData).getData("text/plain");
      const lines = plain.split(/\r?\n/).filter((l) => l.trim() !== "");
      if (lines.length <= 1) {
        document.execCommand("insertText", false, plain);
      } else {
        const idx = slide.blocks.findIndex((b) => b.id === block.id);
        const newBlocks = lines.map((line, i) => ({
          id: i === 0 ? block.id : uid("blk"),
          zone: block.zone,
          type: i === 0 ? block.type : "paragraph",
          text: line
        }));
        slide.blocks.splice(idx, 1, ...newBlocks);
        renderAll(newBlocks[newBlocks.length - 1].id, lines[lines.length - 1].length);
      }
    });

    editor.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        const offset = getCaretOffset(editor);
        const full = editor.textContent;
        block.text = full.slice(0, offset);
        const nextText = full.slice(offset);
        const idx = slide.blocks.findIndex((b) => b.id === block.id);
        const newBlk = {
          id: uid("blk"),
          zone: block.zone === "top" ? (getLayoutZones(slide.layout).includes("left") ? "left" : "main") : block.zone,
          type: "paragraph",
          text: nextText
        };
        slide.blocks.splice(idx + 1, 0, newBlk);
        renderAll(newBlk.id, 0);
      } else if (e.key === "Backspace" && editor.textContent === "" && slide.blocks.length > 1) {
        e.preventDefault();
        const idx = slide.blocks.findIndex((b) => b.id === block.id);
        const prevBlk = idx > 0 ? slide.blocks[idx - 1] : null;
        slide.blocks.splice(idx, 1);
        renderAll(prevBlk ? prevBlk.id : null, prevBlk ? prevBlk.text.length : 0);
      }
    });

    wrap.append(tools, editor);

    if (focusBlockId === block.id) {
      requestAnimationFrame(() => setCaretOffset(editor, caretPos));
    }

    return wrap;
  }

  /* Converts screen pointer delta into slide-local percentage delta (handles 90deg rotated landscape) */
  function clientDeltaToSlidePct(dxClient, dyClient, stageRect) {
    const rotated = isCssRotatedLandscape();
    const stageVisualW = rotated ? stageRect.height : stageRect.width;
    const stageVisualH = rotated ? stageRect.width : stageRect.height;

    const localDx = rotated ? dyClient : dxClient;
    const localDy = rotated ? -dxClient : dyClient;

    return {
      dxPct: stageVisualW > 0 ? (localDx / stageVisualW) * 100 : 0,
      dyPct: stageVisualH > 0 ? (localDy / stageVisualH) * 100 : 0
    };
  }

  function renderFreeImagesLayer(slide, stageEl, layerEl, interactive) {
    if (!layerEl) return;
    layerEl.innerHTML = "";

    const validImages = (slide.images || []).filter((img) => imageMemoryStore.has(img.id));

    validImages.forEach((imgObj, idx) => {
      const dataUrl = getImageDataUrl(imgObj);
      if (!dataUrl) return;

      if (typeof imgObj.xPct !== "number") imgObj.xPct = 20 + (idx * 5);
      if (typeof imgObj.yPct !== "number") imgObj.yPct = 22 + (idx * 5);
      if (typeof imgObj.widthPct !== "number") imgObj.widthPct = 40;

      const card = document.createElement("div");
      card.className = `slide-img-card ${interactive && selectedImageId === imgObj.id ? "selected" : ""}`;
      card.style.left = `${imgObj.xPct}%`;
      card.style.top = `${imgObj.yPct}%`;
      card.style.width = `${imgObj.widthPct}%`;
      card.style.zIndex = String(10 + idx);

      const imgEl = document.createElement("img");
      imgEl.src = dataUrl;
      imgEl.alt = "Slide picture";
      imgEl.draggable = false;
      card.appendChild(imgEl);

      if (interactive) {
        // Floating Toolbar: Live X/Y/Width readout + Quick Controls
        const ctrls = document.createElement("div");
        ctrls.className = "img-card-controls";

        const metaTag = document.createElement("span");
        metaTag.className = "img-meta-tag";
        const updateMetaLabel = () => {
          metaTag.textContent = `X:${Math.round(imgObj.xPct)}% Y:${Math.round(imgObj.yPct)}% • W:${Math.round(imgObj.widthPct)}%`;
        };
        updateMetaLabel();

        const btnSmaller = document.createElement("button");
        btnSmaller.type = "button";
        btnSmaller.className = "img-ctrl-btn";
        btnSmaller.textContent = "−";
        btnSmaller.title = "Shrink Image (-5%)";
        btnSmaller.addEventListener("pointerdown", (e) => e.stopPropagation());
        btnSmaller.addEventListener("click", (e) => {
          e.stopPropagation();
          imgObj.widthPct = clamp(Math.round(imgObj.widthPct - 5), 6, 98);
          card.style.width = `${imgObj.widthPct}%`;
          updateMetaLabel();
          scheduleSessionSave();
        });

        const btnLarger = document.createElement("button");
        btnLarger.type = "button";
        btnLarger.className = "img-ctrl-btn";
        btnLarger.textContent = "+";
        btnLarger.title = "Enlarge Image (+5%)";
        btnLarger.addEventListener("pointerdown", (e) => e.stopPropagation());
        btnLarger.addEventListener("click", (e) => {
          e.stopPropagation();
          imgObj.widthPct = clamp(Math.round(imgObj.widthPct + 5), 6, 98);
          card.style.width = `${imgObj.widthPct}%`;
          updateMetaLabel();
          scheduleSessionSave();
        });

        const btnCenter = document.createElement("button");
        btnCenter.type = "button";
        btnCenter.className = "img-ctrl-btn";
        btnCenter.textContent = "Center";
        btnCenter.title = "Center Image on Slide";
        btnCenter.addEventListener("pointerdown", (e) => e.stopPropagation());
        btnCenter.addEventListener("click", (e) => {
          e.stopPropagation();
          const mem = imageMemoryStore.get(imgObj.id);
          const aspect = mem ? (mem.height / mem.width) : 0.75;
          // Slide aspect is 16:9, so image height % of slide height = widthPct * aspect * (16 / 9)
          const hPct = imgObj.widthPct * aspect * (16 / 9);
          imgObj.xPct = clamp(Number(((100 - imgObj.widthPct) / 2).toFixed(1)), 0, 95);
          imgObj.yPct = clamp(Number(((100 - hPct) / 2).toFixed(1)), 0, 90);
          card.style.left = `${imgObj.xPct}%`;
          card.style.top = `${imgObj.yPct}%`;
          updateMetaLabel();
          scheduleSessionSave();
        });

        const btnFront = document.createElement("button");
        btnFront.type = "button";
        btnFront.className = "img-ctrl-btn";
        btnFront.textContent = "Front";
        btnFront.title = "Bring Image to Front";
        btnFront.addEventListener("pointerdown", (e) => e.stopPropagation());
        btnFront.addEventListener("click", (e) => {
          e.stopPropagation();
          const curIdx = slide.images.findIndex((im) => im.id === imgObj.id);
          if (curIdx > -1 && curIdx < slide.images.length - 1) {
            const [item] = slide.images.splice(curIdx, 1);
            slide.images.push(item);
            renderFreeImagesLayer(slide, stageEl, layerEl, true);
            scheduleSessionSave();
          }
        });

        const btnDel = document.createElement("button");
        btnDel.type = "button";
        btnDel.className = "img-ctrl-btn del";
        btnDel.textContent = "×";
        btnDel.title = "Remove Picture & Free RAM";
        btnDel.addEventListener("pointerdown", (e) => e.stopPropagation());
        btnDel.addEventListener("click", (e) => {
          e.stopPropagation();
          imageMemoryStore.delete(imgObj.id);
          slide.images = slide.images.filter((im) => im.id !== imgObj.id);
          if (selectedImageId === imgObj.id) selectedImageId = null;
          renderAll();
          showToast("Picture removed");
        });

        ctrls.append(metaTag, btnSmaller, btnLarger, btnCenter, btnFront, btnDel);
        card.appendChild(ctrls);

        // 4 Corner Resize Handles
        ["nw", "ne", "sw", "se"].forEach((corner) => {
          const handle = document.createElement("div");
          handle.className = `img-resize-handle ${corner}`;
          handle.title = "Drag corner to resize";

          handle.addEventListener("pointerdown", (e) => {
            e.preventDefault();
            e.stopPropagation();
            selectedImageId = imgObj.id;
            card.classList.add("selected", "resizing");
            handle.setPointerCapture(e.pointerId);

            const startX = e.clientX;
            const startY = e.clientY;
            const origX = imgObj.xPct;
            const origY = imgObj.yPct;
            const origW = imgObj.widthPct;
            const stageRect = stageEl.getBoundingClientRect();

            const mem = imageMemoryStore.get(imgObj.id);
            const aspect = mem ? (mem.height / mem.width) : 0.75;
            const origHPct = origW * aspect * (16 / 9);

            const onMove = (moveEvt) => {
              const { dxPct, dyPct } = clientDeltaToSlidePct(
                moveEvt.clientX - startX,
                moveEvt.clientY - startY,
                stageRect
              );

              let deltaW = 0;
              if (corner === "se" || corner === "ne") {
                deltaW = dxPct;
              } else {
                deltaW = -dxPct;
              }
              // Blend vertical drag contribution if horizontal movement is smaller
              if (Math.abs(dyPct) > Math.abs(dxPct)) {
                const verticalWDelta = (corner === "se" || corner === "sw") ? dyPct : -dyPct;
                deltaW = verticalWDelta * (9 / 16) / Math.max(0.2, aspect);
              }

              const newW = clamp(Number((origW + deltaW).toFixed(1)), 6, 98);
              const appliedDeltaW = newW - origW;
              const newHPct = newW * aspect * (16 / 9);
              const appliedDeltaH = newHPct - origHPct;

              let newX = origX;
              let newY = origY;
              if (corner === "nw" || corner === "sw") {
                newX = clamp(Number((origX - appliedDeltaW).toFixed(1)), -10, 96);
              }
              if (corner === "nw" || corner === "ne") {
                newY = clamp(Number((origY - appliedDeltaH).toFixed(1)), -10, 96);
              }

              imgObj.widthPct = newW;
              imgObj.xPct = newX;
              imgObj.yPct = newY;

              card.style.width = `${newW}%`;
              card.style.left = `${newX}%`;
              card.style.top = `${newY}%`;
              updateMetaLabel();
            };

            const onUp = (upEvt) => {
              card.classList.remove("resizing");
              try {
                handle.releasePointerCapture(upEvt.pointerId);
              } catch (_) {}
              handle.removeEventListener("pointermove", onMove);
              handle.removeEventListener("pointerup", onUp);
              handle.removeEventListener("pointercancel", onUp);
              scheduleSessionSave();
            };

            handle.addEventListener("pointermove", onMove);
            handle.addEventListener("pointerup", onUp);
            handle.addEventListener("pointercancel", onUp);
          });

          card.appendChild(handle);
        });

        // Drag Image Card to Reposition Anywhere on Slide
        card.addEventListener("pointerdown", (e) => {
          if (e.target.classList.contains("img-resize-handle")) return;
          e.preventDefault();
          e.stopPropagation();

          if (selectedImageId !== imgObj.id) {
            selectedImageId = imgObj.id;
            layerEl.querySelectorAll(".slide-img-card").forEach((c) => c.classList.remove("selected"));
          }
          card.classList.add("selected", "dragging");
          card.setPointerCapture(e.pointerId);

          const startX = e.clientX;
          const startY = e.clientY;
          const origX = imgObj.xPct;
          const origY = imgObj.yPct;
          const stageRect = stageEl.getBoundingClientRect();

          const onMove = (moveEvt) => {
            const { dxPct, dyPct } = clientDeltaToSlidePct(
              moveEvt.clientX - startX,
              moveEvt.clientY - startY,
              stageRect
            );
            const newX = clamp(Number((origX + dxPct).toFixed(1)), -15, 96);
            const newY = clamp(Number((origY + dyPct).toFixed(1)), -15, 96);
            imgObj.xPct = newX;
            imgObj.yPct = newY;
            card.style.left = `${newX}%`;
            card.style.top = `${newY}%`;
            updateMetaLabel();
          };

          const onUp = (upEvt) => {
            card.classList.remove("dragging");
            try {
              card.releasePointerCapture(upEvt.pointerId);
            } catch (_) {}
            card.removeEventListener("pointermove", onMove);
            card.removeEventListener("pointerup", onUp);
            card.removeEventListener("pointercancel", onUp);
            scheduleSessionSave();
          };

          card.addEventListener("pointermove", onMove);
          card.addEventListener("pointerup", onUp);
          card.addEventListener("pointercancel", onUp);
        });

        // Scroll Wheel Over Image: Scale Size (default), Shift+Scroll (Move X), Alt+Scroll (Move Y)
        card.addEventListener("wheel", (e) => {
          e.preventDefault();
          e.stopPropagation();

          selectedImageId = imgObj.id;
          layerEl.querySelectorAll(".slide-img-card").forEach((c) => c.classList.remove("selected"));
          card.classList.add("selected");

          const stepDir = e.deltaY < 0 ? 1 : -1;

          if (e.shiftKey) {
            imgObj.xPct = clamp(Number((imgObj.xPct - stepDir * 2.5).toFixed(1)), -15, 96);
            card.style.left = `${imgObj.xPct}%`;
          } else if (e.altKey) {
            imgObj.yPct = clamp(Number((imgObj.yPct - stepDir * 2.5).toFixed(1)), -15, 96);
            card.style.top = `${imgObj.yPct}%`;
          } else {
            const prevW = imgObj.widthPct;
            const nextW = clamp(Number((prevW + stepDir * 3).toFixed(1)), 6, 98);
            // Keep center anchored while scaling via scroll wheel
            const deltaW = nextW - prevW;
            imgObj.widthPct = nextW;
            imgObj.xPct = clamp(Number((imgObj.xPct - deltaW / 2).toFixed(1)), -15, 96);
            card.style.width = `${imgObj.widthPct}%`;
            card.style.left = `${imgObj.xPct}%`;
          }

          updateMetaLabel();
          scheduleSessionSave();
        }, { passive: false });
      }

      layerEl.appendChild(card);
    });
  }

  function renderSlideStage(stageEl, innerEl, imagesLayerEl, scrimEl, badgeEl, slide, index, focusBlockId = null, caretPos = 0, interactive = true) {
    stageEl.className = `slide-stage layout-${slide.layout}`;
    stageEl.style.backgroundColor = slide.bg;
    stageEl.style.color = slide.fg;
    stageEl.style.setProperty("--slide-accent", slide.accent || "#b7472a");

    const bgUrl = getImageDataUrl(slide.bgImage);
    if (bgUrl) {
      stageEl.style.backgroundImage = `url('${bgUrl}')`;
      scrimEl.style.display = "block";
    } else {
      stageEl.style.backgroundImage = "none";
      scrimEl.style.display = "none";
    }

    innerEl.innerHTML = "";
    const zones = getLayoutZones(slide.layout);

    if (zones.includes("top")) {
      const topBlocks = slide.blocks.filter((b) => b.zone === "top");
      topBlocks.forEach((blk) => {
        innerEl.appendChild(createBlockElement(slide, blk, focusBlockId, caretPos));
      });
    }

    const contentZones = zones.filter((z) => z !== "top");
    if (contentZones.length > 0) {
      const grid = document.createElement("div");
      grid.className = "slide-zones-grid";

      contentZones.forEach((zName) => {
        const zDiv = document.createElement("div");
        zDiv.className = `slide-zone zone-${zName}`;
        zDiv.addEventListener("click", () => {
          activeImageTargetZone = zName;
        });

        const zBlocks = slide.blocks.filter((b) => b.zone === zName);
        zBlocks.forEach((blk) => {
          zDiv.appendChild(createBlockElement(slide, blk, focusBlockId, caretPos));
        });

        // Show placeholder in Picture with Caption layout when no image is placed yet
        const hasImages = (slide.images || []).some((im) => imageMemoryStore.has(im.id));
        if (interactive && !hasImages && slide.layout === "picture-caption" && zName === "left") {
          const placeholder = document.createElement("div");
          placeholder.className = "picture-drop-placeholder";
          placeholder.innerHTML = `
            <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>
            <span>Click to Insert Picture</span>
          `;
          placeholder.addEventListener("click", () => {
            activeImageTargetZone = "left";
            document.getElementById("insertSlideImgInput").click();
          });
          zDiv.appendChild(placeholder);
        }

        grid.appendChild(zDiv);
      });

      innerEl.appendChild(grid);
    }

    renderFreeImagesLayer(slide, stageEl, imagesLayerEl, interactive);

    if (badgeEl) {
      badgeEl.textContent = `${index + 1}`;
    }
  }

  function syncRibbonAndStatus() {
    const current = slides[currentIndex];
    const layoutMeta = LAYOUTS.find((l) => l.id === current.layout) || LAYOUTS[0];
    const transMeta = TRANSITIONS.find((t) => t.id === (current.transition || "none")) || TRANSITIONS[0];

    document.getElementById("inpBgColor").value = current.bg;
    document.getElementById("inpFgColor").value = current.fg;
    document.getElementById("inpAccentColor").value = current.accent || "#b7472a";

    document.querySelectorAll("#transitionGallery .trans-tile").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.trans === transMeta.id);
    });
    document.getElementById("inpTransDuration").value = String(current.transitionDuration || 0.7);

    document.querySelectorAll("#layoutGrid .layout-option").forEach((opt) => {
      opt.classList.toggle("active", opt.dataset.layout === current.layout);
    });

    document.getElementById("statusSlideCount").textContent = `Slide ${currentIndex + 1} of ${slides.length}`;
    document.getElementById("statusLayoutName").textContent = `Layout: ${layoutMeta.name}`;
    document.getElementById("statusTransName").textContent = `Transition: ${transMeta.name}`;
    updateMemoryAndSessionUI(true, null);
  }

  function renderAll(focusBlockId = null, caretPos = 0, skipSave = false) {
    const current = slides[currentIndex];
    renderFilmstrip();
    renderSlideStage(
      elStage,
      elStageInner,
      elImagesLayer,
      elBgScrim,
      elNumBadge,
      current,
      currentIndex,
      focusBlockId,
      caretPos,
      true
    );
    syncRibbonAndStatus();
    requestAnimationFrame(refreshAllScrollbars);
    if (!skipSave) {
      scheduleSessionSave();
    }
  }

  // Deselect active image when clicking empty stage background
  elStage.addEventListener("pointerdown", (e) => {
    if (!e.target.closest(".slide-img-card") && selectedImageId) {
      selectedImageId = null;
      renderFreeImagesLayer(slides[currentIndex], elStage, elImagesLayer, true);
    }
  });

  /* =========================================================================
     9. RIBBON TABS, COLLAPSE, LANDSCAPE SWITCH & GALLERIES INIT
  ========================================================================= */
  document.querySelectorAll(".ribbon-tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      document.querySelectorAll(".ribbon-tab").forEach((t) => t.classList.remove("active"));
      document.querySelectorAll(".ribbon-panel").forEach((p) => p.classList.remove("active"));
      tab.classList.add("active");
      document.getElementById(`tab-${tab.dataset.tab}`).classList.add("active");
      if (document.body.classList.contains("ribbon-collapsed")) {
        document.body.classList.remove("ribbon-collapsed");
        document.getElementById("btnToggleRibbon").textContent = "▲";
      }
      requestAnimationFrame(refreshAllScrollbars);
    });
  });

  const btnToggleRibbon = document.getElementById("btnToggleRibbon");
  function toggleRibbonCollapse() {
    const collapsed = document.body.classList.toggle("ribbon-collapsed");
    btnToggleRibbon.textContent = collapsed ? "▼" : "▲";
    requestAnimationFrame(refreshAllScrollbars);
  }
  btnToggleRibbon.addEventListener("click", toggleRibbonCollapse);

  // Landscape Mode Switch
  const btnToggleLandscape = document.getElementById("btnToggleLandscape");
  const landscapeBtnLabel = document.getElementById("landscapeBtnLabel");

  btnToggleLandscape.addEventListener("click", async () => {
    const isNowLandscape = document.body.classList.toggle("landscape-mode");
    btnToggleLandscape.classList.toggle("active", isNowLandscape);
    landscapeBtnLabel.textContent = isNowLandscape ? "Portrait" : "Landscape";

    if (isNowLandscape) {
      try {
        if (screen.orientation && typeof screen.orientation.lock === "function") {
          await screen.orientation.lock("landscape");
        }
      } catch (_) {}
      showToast("Landscape Mode enabled");
    } else {
      try {
        if (screen.orientation && typeof screen.orientation.unlock === "function") {
          screen.orientation.unlock();
        }
      } catch (_) {}
      showToast("Returned to standard view");
    }
    requestAnimationFrame(refreshAllScrollbars);
  });

  document.getElementById("deckTitle").addEventListener("input", scheduleSessionSave);

  // Build Transition Gallery
  const elTransGallery = document.getElementById("transitionGallery");
  TRANSITIONS.forEach((tr) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "trans-tile";
    btn.dataset.trans = tr.id;
    btn.innerHTML = `${tr.icon}<span>${tr.name}</span>`;
    btn.addEventListener("click", () => {
      const cur = slides[currentIndex];
      cur.transition = tr.id;
      syncRibbonAndStatus();
      renderFilmstrip();
      scheduleSessionSave();
      triggerTransitionEffect(elStage, cur);
    });
    elTransGallery.appendChild(btn);
  });

  // Build Layout Picker Grid
  const elLayoutGrid = document.getElementById("layoutGrid");
  LAYOUTS.forEach((lay) => {
    const opt = document.createElement("div");
    opt.className = "layout-option";
    opt.dataset.layout = lay.id;
    opt.innerHTML = `
      <div class="layout-wireframe" style="${lay.gridStyle || ""}">${lay.wireframe}</div>
      <span>${lay.name}</span>
    `;
    opt.addEventListener("click", () => {
      applyLayoutToSlide(slides[currentIndex], lay.id);
      document.getElementById("layoutPopover").classList.remove("open");
      renderAll();
      showToast(`Layout: ${lay.name}`);
    });
    elLayoutGrid.appendChild(opt);
  });

  const layoutPopover = document.getElementById("layoutPopover");
  document.getElementById("btnOpenLayoutPicker").addEventListener("click", (e) => {
    e.stopPropagation();
    layoutPopover.classList.toggle("open");
  });
  document.getElementById("btnCloseLayoutPopover").addEventListener("click", () => {
    layoutPopover.classList.remove("open");
  });
  document.addEventListener("click", (e) => {
    if (!layoutPopover.contains(e.target) && e.target.id !== "btnOpenLayoutPicker") {
      layoutPopover.classList.remove("open");
    }
  });

  // Build Theme Swatches
  const elThemeStrip = document.getElementById("themeStrip");
  THEMES.forEach((th) => {
    const card = document.createElement("button");
    card.type = "button";
    card.className = "theme-card";
    card.style.background = th.bg;
    card.style.color = th.fg;
    card.innerHTML = `
      <div class="theme-card-bar" style="background:${th.accent};"></div>
      <div class="theme-card-name">${th.name}</div>
    `;
    card.addEventListener("click", () => {
      const s = slides[currentIndex];
      s.bg = th.bg;
      s.fg = th.fg;
      s.accent = th.accent;
      renderAll();
      showToast(`Applied ${th.name} theme`);
    });
    elThemeStrip.appendChild(card);
  });

  /* =========================================================================
     10. SLIDE & BLOCK ACTIONS + CUSTOM CONFIRMATION OVERLAY
  ========================================================================= */
  function addBlockToCurrentSlide(type) {
    const s = slides[currentIndex];
    const zones = getLayoutZones(s.layout);
    let targetZone = activeImageTargetZone;
    if (!zones.includes(targetZone)) {
      targetZone = zones.includes("left") ? "left" : (zones.includes("main") ? "main" : zones[0]);
    }
    const newBlk = { id: uid("blk"), zone: targetZone, type, text: "" };
    s.blocks.push(newBlk);
    renderAll(newBlk.id, 0);
  }

  function addNewSlide() {
    const prev = slides[currentIndex];
    const newSlide = {
      id: uid("slide"),
      layout: "title-content",
      bg: prev.bg,
      fg: prev.fg,
      accent: prev.accent,
      bgImage: null,
      transition: "none",
      transitionDuration: 0.7,
      blocks: [
        { id: uid("blk"), zone: "top", type: "heading", text: "Click to Add Slide Title" },
        { id: uid("blk"), zone: "main", type: "paragraph", text: "Click to add bullet paragraph" }
      ],
      images: []
    };
    slides.splice(currentIndex + 1, 0, newSlide);
    currentIndex++;
    selectedImageId = null;
    renderAll();
  }

  function duplicateCurrentSlide() {
    const src = slides[currentIndex];
    const clone = {
      ...src,
      id: uid("slide"),
      bgImage: src.bgImage ? { ...src.bgImage } : null,
      blocks: src.blocks.map((b) => ({ ...b, id: uid("blk") })),
      images: (src.images || []).map((im) => ({ ...im }))
    };
    slides.splice(currentIndex + 1, 0, clone);
    currentIndex++;
    selectedImageId = null;
    renderAll();
    showToast("Slide duplicated");
  }

  document.getElementById("btnAddHeadingHome").addEventListener("click", () => addBlockToCurrentSlide("heading"));
  document.getElementById("btnAddHeadingIns").addEventListener("click", () => addBlockToCurrentSlide("heading"));
  document.getElementById("btnAddParaHome").addEventListener("click", () => addBlockToCurrentSlide("paragraph"));
  document.getElementById("btnAddParaIns").addEventListener("click", () => addBlockToCurrentSlide("paragraph"));
  document.getElementById("btnNewSlide").addEventListener("click", addNewSlide);
  document.getElementById("btnDuplicateSlide").addEventListener("click", duplicateCurrentSlide);

  // Custom Modal Confirmation Overlay
  const confirmOverlay = document.getElementById("confirmOverlay");
  const modalTitle = document.getElementById("modalTitle");
  const modalMessage = document.getElementById("modalMessage");
  const modalSummary = document.getElementById("modalSummary");
  const btnConfirmModal = document.getElementById("btnConfirmModal");

  function openConfirmOverlay({ title, message, summary, confirmLabel, onConfirm }) {
    modalTitle.textContent = title;
    modalMessage.textContent = message;
    modalSummary.textContent = summary;
    btnConfirmModal.textContent = confirmLabel;
    pendingModalAction = onConfirm;
    confirmOverlay.classList.add("open");
    btnConfirmModal.focus();
  }

  function closeConfirmOverlay() {
    confirmOverlay.classList.remove("open");
    pendingModalAction = null;
  }

  function promptDeleteCurrentSlide() {
    if (slides.length <= 1) {
      showToast("At least one slide is required");
      return;
    }
    const targetSlide = slides[currentIndex];
    openConfirmOverlay({
      title: "Delete Slide",
      message: `Are you sure you want to delete Slide ${currentIndex + 1} of ${slides.length}?`,
      summary: `Slide ${currentIndex + 1}: ${getSlideTitlePreview(targetSlide)}`,
      confirmLabel: "Delete Slide",
      onConfirm: () => {
        if (slides.length > 1) {
          slides.splice(currentIndex, 1);
          pruneUnusedImages();
          currentIndex = Math.max(0, currentIndex - 1);
          selectedImageId = null;
          renderAll();
          showToast("Slide deleted");
        }
      }
    });
  }

  document.getElementById("btnDeleteSlide").addEventListener("click", promptDeleteCurrentSlide);

  document.getElementById("btnResetSession").addEventListener("click", () => {
    openConfirmOverlay({
      title: "Reset Presentation",
      message: "Clear all slides, images, transitions, and session storage to start a fresh presentation?",
      summary: `Current deck: "${document.getElementById("deckTitle").value || "Presentation1"}" (${slides.length} slide${slides.length > 1 ? "s" : ""})`,
      confirmLabel: "Reset Deck",
      onConfirm: () => {
        sessionStorage.removeItem(SESSION_STORAGE_KEY);
        imageMemoryStore.clear();
        slides = createDefaultDeck();
        currentIndex = 0;
        selectedImageId = null;
        document.getElementById("deckTitle").value = "Presentation1";
        renderAll();
        showToast("Session reset to new presentation");
      }
    });
  });

  document.getElementById("btnCancelModal").addEventListener("click", closeConfirmOverlay);
  document.getElementById("btnCloseModal").addEventListener("click", closeConfirmOverlay);
  btnConfirmModal.addEventListener("click", () => {
    const fn = pendingModalAction;
    closeConfirmOverlay();
    if (typeof fn === "function") fn();
  });

  confirmOverlay.addEventListener("click", (e) => {
    if (e.target === confirmOverlay) closeConfirmOverlay();
  });

  // Mouse-wheel scroll navigation on the slide stage well (outside images & scrollable text zones)
  document.getElementById("canvasWell").addEventListener("wheel", (e) => {
    if (e.target.closest(".slide-img-card")) return;
    const zone = e.target.closest(".slide-zone");
    if (zone && zone.scrollHeight > zone.clientHeight) return;
    if (wheelNavLock || Math.abs(e.deltaY) < 18) return;
    wheelNavLock = true;
    setTimeout(() => { wheelNavLock = false; }, 220);

    if (e.deltaY > 0 && currentIndex < slides.length - 1) {
      currentIndex++;
      selectedImageId = null;
      renderAll();
    } else if (e.deltaY < 0 && currentIndex > 0) {
      currentIndex--;
      selectedImageId = null;
      renderAll();
    }
  }, { passive: true });

  // Design Color Inputs
  document.getElementById("inpBgColor").addEventListener("input", (e) => {
    slides[currentIndex].bg = e.target.value;
    renderAll();
  });
  document.getElementById("inpFgColor").addEventListener("input", (e) => {
    slides[currentIndex].fg = e.target.value;
    renderAll();
  });
  document.getElementById("inpAccentColor").addEventListener("input", (e) => {
    slides[currentIndex].accent = e.target.value;
    renderAll();
  });
  document.getElementById("btnApplyThemeAll").addEventListener("click", () => {
    const cur = slides[currentIndex];
    slides.forEach((s) => {
      s.bg = cur.bg;
      s.fg = cur.fg;
      s.accent = cur.accent;
    });
    renderAll();
    showToast("Applied colors to all slides");
  });

  /* =========================================================================
     11. IMAGE INSERTION WITH COMPRESSION & 10 MB RAM CAP
  ========================================================================= */
  const slideImgInput = document.getElementById("insertSlideImgInput");
  const bgImgInput = document.getElementById("insertBgImgInput");

  document.getElementById("btnInsertImgHome").addEventListener("click", () => slideImgInput.click());
  document.getElementById("btnInsertImgTab").addEventListener("click", () => slideImgInput.click());

  slideImgInput.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const compressed = await compressImageFile(file);
      const imgMeta = registerImageInMemory(compressed);
      const s = slides[currentIndex];
      const countOffset = (s.images || []).length * 4;

      // Smart initial placement based on active layout
      let initX = 28 + countOffset;
      let initY = 24 + countOffset;
      let initW = 42;

      if (s.layout === "picture-caption") {
        initX = 5;
        initY = 14;
        initW = 50;
      } else if (s.layout === "two-content" || s.layout === "comparison") {
        initX = activeImageTargetZone === "right" ? 53 : 6;
        initY = 28;
        initW = 40;
      } else if (s.layout === "content-caption") {
        initX = 42;
        initY = 16;
        initW = 52;
      }

      s.images.push({
        id: imgMeta.id,
        zone: activeImageTargetZone,
        xPct: clamp(initX, 4, 85),
        yPct: clamp(initY, 6, 80),
        widthPct: initW,
        width: imgMeta.width,
        height: imgMeta.height,
        byteSize: imgMeta.byteSize
      });

      selectedImageId = imgMeta.id;
      renderAll();
      showToast(`Picture inserted (${formatBytes(imgMeta.byteSize)}) — Drag or scroll to adjust`);
    } catch (err) {
      showToast(err.message);
    } finally {
      slideImgInput.value = "";
    }
  });

  document.getElementById("btnInsertBgImgTab").addEventListener("click", () => bgImgInput.click());
  document.getElementById("btnDesignBgPic").addEventListener("click", () => bgImgInput.click());

  bgImgInput.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const s = slides[currentIndex];
      const oldBgId = s.bgImage ? s.bgImage.id : null;
      const compressed = await compressImageFile(file);
      const imgMeta = registerImageInMemory(compressed, oldBgId);
      s.bgImage = imgMeta;
      s.fg = "#ffffff";
      renderAll();
      showToast(`Background applied (${formatBytes(imgMeta.byteSize)})`);
    } catch (err) {
      showToast(err.message);
    } finally {
      bgImgInput.value = "";
    }
  });

  function clearBgImage() {
    const s = slides[currentIndex];
    if (s.bgImage && s.bgImage.id) {
      imageMemoryStore.delete(s.bgImage.id);
    }
    s.bgImage = null;
    pruneUnusedImages();
    renderAll();
    showToast("Background picture removed");
  }
  document.getElementById("btnClearBgImgTab").addEventListener("click", clearBgImage);
  document.getElementById("btnDesignClearBgPic").addEventListener("click", clearBgImage);

  /* =========================================================================
     12. ADVANCED TRANSITION ENGINE & 5s–4m AUTO-PLAY SLIDE SHOW PRESENTER
  ========================================================================= */
  const ALL_ANIM_CLASSES = TRANSITIONS.filter((t) => t.id !== "none").map((t) => `anim-${t.id}`);

  function triggerTransitionEffect(stageEl, slideObj) {
    stageEl.classList.remove(...ALL_ANIM_CLASSES);
    const existingFx = stageEl.querySelector(".fx-overlay");
    if (existingFx) existingFx.remove();
    if (stageEl._fxTimer) clearTimeout(stageEl._fxTimer);

    const trans = slideObj.transition || "none";
    if (trans === "none") return;

    const dur = slideObj.transitionDuration || 0.7;
    stageEl.style.setProperty("--trans-dur", `${dur}s`);
    void stageEl.offsetWidth;

    if (trans !== "blinds" && trans !== "checkerboard" && trans !== "doors") {
      stageEl.classList.add(`anim-${trans}`);
    }

    const overlay = document.createElement("div");
    overlay.className = "fx-overlay";
    let hasOverlay = false;

    const accentCol = slideObj.accent || "#b7472a";
    const baseCol = slideObj.bg && slideObj.bg.toLowerCase() !== "#ffffff" ? slideObj.bg : "#1e293b";

    if (trans === "pixelate") {
      hasOverlay = true;
      const grid = document.createElement("div");
      grid.className = "fx-pixel-grid";
      for (let i = 0; i < 84; i++) {
        const cell = document.createElement("div");
        cell.className = "fx-pixel-cell";
        cell.style.backgroundColor = i % 3 === 0 ? accentCol : baseCol;
        const pseudoRand = ((i * 37 + 13) % 29) / 29;
        cell.style.animationDelay = `${(pseudoRand * dur * 0.48).toFixed(3)}s`;
        grid.appendChild(cell);
      }
      overlay.appendChild(grid);
    } else if (trans === "blinds") {
      hasOverlay = true;
      const grid = document.createElement("div");
      grid.className = "fx-blinds-grid";
      for (let i = 0; i < 10; i++) {
        const slat = document.createElement("div");
        slat.className = "fx-blind-slat";
        slat.style.backgroundColor = i % 2 === 0 ? baseCol : accentCol;
        slat.style.animationDelay = `${(i * 0.025).toFixed(3)}s`;
        grid.appendChild(slat);
      }
      overlay.appendChild(grid);
    } else if (trans === "checkerboard") {
      hasOverlay = true;
      const grid = document.createElement("div");
      grid.className = "fx-checker-grid";
      for (let r = 0; r < 6; r++) {
        for (let c = 0; c < 10; c++) {
          const cell = document.createElement("div");
          cell.className = "fx-checker-cell";
          const isOdd = (r + c) % 2 === 1;
          cell.style.backgroundColor = isOdd ? accentCol : baseCol;
          cell.style.animationDelay = isOdd ? `${(dur * 0.28).toFixed(3)}s` : "0s";
          grid.appendChild(cell);
        }
      }
      overlay.appendChild(grid);
    } else if (trans === "doors") {
      hasOverlay = true;
      const wrap = document.createElement("div");
      wrap.className = "fx-doors-wrap";
      const leftDoor = document.createElement("div");
      leftDoor.className = "fx-door-half fx-door-left";
      leftDoor.style.background = `linear-gradient(135deg, ${baseCol}, ${accentCol})`;
      const rightDoor = document.createElement("div");
      rightDoor.className = "fx-door-half fx-door-right";
      rightDoor.style.background = `linear-gradient(225deg, ${baseCol}, ${accentCol})`;
      wrap.append(leftDoor, rightDoor);
      overlay.appendChild(wrap);
    } else if (trans === "page") {
      hasOverlay = true;
      const sheen = document.createElement("div");
      sheen.className = "fx-page-sheen";
      overlay.appendChild(sheen);
    }

    if (hasOverlay) {
      stageEl.appendChild(overlay);
    }

    stageEl._fxTimer = setTimeout(() => {
      stageEl.classList.remove(...ALL_ANIM_CLASSES);
      if (overlay.parentNode) overlay.remove();
    }, dur * 1000 + 80);
  }

  document.getElementById("inpTransDuration").addEventListener("change", (e) => {
    slides[currentIndex].transitionDuration = parseFloat(e.target.value) || 0.7;
    scheduleSessionSave();
  });

  document.getElementById("btnApplyTransAll").addEventListener("click", () => {
    const cur = slides[currentIndex];
    slides.forEach((s) => {
      s.transition = cur.transition;
      s.transitionDuration = cur.transitionDuration;
    });
    renderFilmstrip();
    scheduleSessionSave();
    const tMeta = TRANSITIONS.find((t) => t.id === cur.transition);
    showToast(`Applied "${tMeta ? tMeta.name : cur.transition}" to all slides`);
  });

  document.getElementById("btnPreviewTrans").addEventListener("click", () => {
    const cur = slides[currentIndex];
    if (!cur.transition || cur.transition === "none") {
      showToast("Transition is set to None");
      return;
    }
    triggerTransitionEffect(elStage, cur);
  });

  // Professional Presenter Mode with 5s–4m Adjustable Interval & Blackout Screen
  const presenterOverlay = document.getElementById("presenterOverlay");
  const presenterSlide = document.getElementById("presenterSlide");
  const presenterBlackout = document.getElementById("presenterBlackout");
  const presCounter = document.getElementById("presCounter");
  const btnPresAutoToggle = document.getElementById("btnPresAutoToggle");
  const presAutoLabel = document.getElementById("presAutoLabel");
  const rngPresInterval = document.getElementById("rngPresInterval");
  const presIntervalVal = document.getElementById("presIntervalVal");
  const btnPresBlackout = document.getElementById("btnPresBlackout");
  const progressFill = document.getElementById("presenterProgressFill");

  let autoPlayActive = false;
  let autoPlayTimer = null;

  function formatIntervalSeconds(sec) {
    if (sec < 60) return `${sec}s`;
    const mins = Math.floor(sec / 60);
    const rem = sec % 60;
    return `${mins}m ${String(rem).padStart(2, "0")}s`;
  }

  function getClampedIntervalSeconds() {
    const raw = parseInt(rngPresInterval.value, 10);
    const clamped = Number.isNaN(raw)
      ? 10
      : clamp(raw, MIN_INTERVAL_SEC, MAX_INTERVAL_SEC);
    rngPresInterval.value = String(clamped);
    presIntervalVal.textContent = formatIntervalSeconds(clamped);
    return clamped;
  }

  function resetProgressBar(durationMs = 0) {
    progressFill.style.transition = "none";
    progressFill.style.width = "0%";
    if (durationMs > 0) {
      void progressFill.offsetWidth;
      progressFill.style.transition = `width ${durationMs}ms linear`;
      progressFill.style.width = "100%";
    }
  }

  function stopAutoPlay() {
    autoPlayActive = false;
    if (autoPlayTimer) {
      clearInterval(autoPlayTimer);
      autoPlayTimer = null;
    }
    btnPresAutoToggle.classList.remove("active");
    presAutoLabel.textContent = "Auto Play";
    resetProgressBar(0);
  }

  function startAutoPlay() {
    stopAutoPlay();
    autoPlayActive = true;
    btnPresAutoToggle.classList.add("active");
    presAutoLabel.textContent = "Pause Auto";

    const intervalSec = getClampedIntervalSeconds();
    const intervalMs = intervalSec * 1000;
    resetProgressBar(intervalMs);

    autoPlayTimer = setInterval(() => {
      if (!presenterOverlay.classList.contains("active")) {
        stopAutoPlay();
        return;
      }
      if (presenterBlackout.classList.contains("active")) {
        presenterBlackout.classList.remove("active");
        btnPresBlackout.classList.remove("active");
      }
      if (presenterIndex < slides.length - 1) {
        showPresenterSlide(presenterIndex + 1, true, true);
      } else {
        showPresenterSlide(0, true, true);
      }
    }, intervalMs);
  }

  function toggleAutoPlay() {
    if (autoPlayActive) {
      stopAutoPlay();
    } else {
      startAutoPlay();
    }
  }

  function togglePresenterBlackout() {
    const isBlack = presenterBlackout.classList.toggle("active");
    btnPresBlackout.classList.toggle("active", isBlack);
  }

  function showPresenterSlide(idx, playTransition = true, keepAutoTimer = false) {
    presenterIndex = idx;
    const s = slides[presenterIndex];
    presenterSlide.innerHTML =
      `<div class="slide-bg-scrim" id="presScrim" style="display:none;"></div>` +
      `<div class="slide-inner" id="presInner"></div>` +
      `<div class="slide-images-layer" id="presImagesLayer"></div>` +
      `<div class="slide-number-badge">${presenterIndex + 1}</div>`;

    renderSlideStage(
      presenterSlide,
      presenterSlide.querySelector("#presInner"),
      presenterSlide.querySelector("#presImagesLayer"),
      presenterSlide.querySelector("#presScrim"),
      null,
      s,
      presenterIndex,
      null,
      0,
      false
    );
    presenterSlide.querySelectorAll('[contenteditable="true"]').forEach((el) => {
      el.removeAttribute("contenteditable");
    });
    presCounter.textContent = `${presenterIndex + 1} / ${slides.length}`;
    if (playTransition) {
      triggerTransitionEffect(presenterSlide, s);
    }
    if (autoPlayActive) {
      const intervalMs = getClampedIntervalSeconds() * 1000;
      if (!keepAutoTimer) {
        startAutoPlay();
      } else {
        resetProgressBar(intervalMs);
      }
    }
  }

  function startSlideShow(startIdx, autoStart = false) {
    presenterBlackout.classList.remove("active");
    btnPresBlackout.classList.remove("active");
    presenterOverlay.classList.add("active");
    getClampedIntervalSeconds();
    showPresenterSlide(startIdx, true, false);
    if (autoStart) {
      startAutoPlay();
    } else {
      stopAutoPlay();
    }
  }

  function exitSlideShow() {
    stopAutoPlay();
    presenterBlackout.classList.remove("active");
    btnPresBlackout.classList.remove("active");
    presenterOverlay.classList.remove("active");
  }

  document.getElementById("btnTopPresent").addEventListener("click", () => startSlideShow(0, false));
  document.getElementById("btnShowFromStart").addEventListener("click", () => startSlideShow(0, false));
  document.getElementById("btnShowFromCurrent").addEventListener("click", () => startSlideShow(currentIndex, false));
  document.getElementById("btnShowAutoStart").addEventListener("click", () => startSlideShow(currentIndex, true));
  document.getElementById("btnStatusPresent").addEventListener("click", () => startSlideShow(currentIndex, false));

  document.getElementById("btnPresExit").addEventListener("click", exitSlideShow);
  document.getElementById("btnPresFirst").addEventListener("click", () => showPresenterSlide(0, true, false));
  document.getElementById("btnPresPrev").addEventListener("click", () => {
    if (presenterIndex > 0) showPresenterSlide(presenterIndex - 1, true, false);
  });
  document.getElementById("btnPresNext").addEventListener("click", () => {
    if (presenterIndex < slides.length - 1) showPresenterSlide(presenterIndex + 1, true, false);
  });

  btnPresAutoToggle.addEventListener("click", toggleAutoPlay);

  rngPresInterval.addEventListener("input", () => {
    getClampedIntervalSeconds();
  });

  rngPresInterval.addEventListener("change", () => {
    getClampedIntervalSeconds();
    if (autoPlayActive) startAutoPlay();
  });

  document.getElementById("btnIntervalMinus").addEventListener("click", () => {
    const cur = getClampedIntervalSeconds();
    rngPresInterval.value = String(Math.max(MIN_INTERVAL_SEC, cur - 5));
    getClampedIntervalSeconds();
    if (autoPlayActive) startAutoPlay();
  });

  document.getElementById("btnIntervalPlus").addEventListener("click", () => {
    const cur = getClampedIntervalSeconds();
    rngPresInterval.value = String(Math.min(MAX_INTERVAL_SEC, cur + 5));
    getClampedIntervalSeconds();
    if (autoPlayActive) startAutoPlay();
  });

  btnPresBlackout.addEventListener("click", togglePresenterBlackout);

  /* =========================================================================
     13. MS OFFICE STANDARD KEYBOARD SHORTCUTS & SELECTED IMAGE NUDGING
  ========================================================================= */
  function isTypingInField(target) {
    if (!target) return false;
    return (
      target.isContentEditable ||
      target.tagName === "INPUT" ||
      target.tagName === "TEXTAREA" ||
      target.tagName === "SELECT"
    );
  }

  document.addEventListener("keydown", (e) => {
    const mod = e.ctrlKey || e.metaKey;

    if (confirmOverlay.classList.contains("open")) {
      if (e.key === "Escape") {
        e.preventDefault();
        closeConfirmOverlay();
      } else if (e.key === "Enter") {
        e.preventDefault();
        const fn = pendingModalAction;
        closeConfirmOverlay();
        if (typeof fn === "function") fn();
      }
      return;
    }

    if (presenterOverlay.classList.contains("active")) {
      if (e.key === "Escape") {
        e.preventDefault();
        exitSlideShow();
      } else if (e.key === "ArrowRight" || e.key === "ArrowDown" || e.key === " " || e.key === "Enter" || e.key === "PageDown") {
        e.preventDefault();
        if (presenterBlackout.classList.contains("active")) {
          togglePresenterBlackout();
        } else if (presenterIndex < slides.length - 1) {
          showPresenterSlide(presenterIndex + 1, true, false);
        }
      } else if (e.key === "ArrowLeft" || e.key === "ArrowUp" || e.key === "Backspace" || e.key === "PageUp") {
        e.preventDefault();
        if (presenterIndex > 0) showPresenterSlide(presenterIndex - 1, true, false);
      } else if (e.key === "Home") {
        e.preventDefault();
        showPresenterSlide(0, true, false);
      } else if (e.key === "End") {
        e.preventDefault();
        showPresenterSlide(slides.length - 1, true, false);
      } else if (e.key.toLowerCase() === "b" || e.key === ".") {
        e.preventDefault();
        togglePresenterBlackout();
      } else if (e.key.toLowerCase() === "a") {
        e.preventDefault();
        toggleAutoPlay();
      }
      return;
    }

    if (e.key === "F5") {
      e.preventDefault();
      if (e.shiftKey) {
        startSlideShow(currentIndex, false);
      } else {
        startSlideShow(0, false);
      }
      return;
    }

    if (mod && e.key === "F1") {
      e.preventDefault();
      toggleRibbonCollapse();
      return;
    }

    if (mod && e.key.toLowerCase() === "m") {
      e.preventDefault();
      addNewSlide();
      showToast("New slide added (Ctrl+M)");
      return;
    }

    if (mod && e.key.toLowerCase() === "d") {
      e.preventDefault();
      duplicateCurrentSlide();
      return;
    }

    if (mod && e.key.toLowerCase() === "s") {
      e.preventDefault();
      document.getElementById("btnExportPptx").click();
      return;
    }

    if (mod && e.key.toLowerCase() === "o") {
      e.preventDefault();
      document.getElementById("btnImportPptx").click();
      return;
    }

    // Selected Image Keyboard Move & Resize Controls (when not typing in a text block)
    if (!isTypingInField(e.target) && selectedImageId) {
      const curSlide = slides[currentIndex];
      const selImg = (curSlide.images || []).find((im) => im.id === selectedImageId);
      if (selImg) {
        const nudge = e.shiftKey ? 4 : 1;
        if (e.key === "ArrowLeft") {
          e.preventDefault();
          selImg.xPct = clamp(Number((selImg.xPct - nudge).toFixed(1)), -15, 96);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "ArrowRight") {
          e.preventDefault();
          selImg.xPct = clamp(Number((selImg.xPct + nudge).toFixed(1)), -15, 96);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "ArrowUp" && !e.altKey) {
          e.preventDefault();
          selImg.yPct = clamp(Number((selImg.yPct - nudge).toFixed(1)), -15, 96);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "ArrowDown" && !e.altKey) {
          e.preventDefault();
          selImg.yPct = clamp(Number((selImg.yPct + nudge).toFixed(1)), -15, 96);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "+" || e.key === "=") {
          e.preventDefault();
          selImg.widthPct = clamp(Number((selImg.widthPct + 3).toFixed(1)), 6, 98);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "-" || e.key === "_") {
          e.preventDefault();
          selImg.widthPct = clamp(Number((selImg.widthPct - 3).toFixed(1)), 6, 98);
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          scheduleSessionSave();
          return;
        }
        if (e.key === "Delete" || e.key === "Backspace") {
          e.preventDefault();
          imageMemoryStore.delete(selImg.id);
          curSlide.images = curSlide.images.filter((im) => im.id !== selImg.id);
          selectedImageId = null;
          renderAll();
          showToast("Picture removed");
          return;
        }
        if (e.key === "Escape") {
          e.preventDefault();
          selectedImageId = null;
          renderFreeImagesLayer(curSlide, elStage, elImagesLayer, true);
          return;
        }
      }
    }

    if (!isTypingInField(e.target)) {
      if (e.key === "PageDown" || (e.altKey && e.key === "ArrowDown")) {
        e.preventDefault();
        if (currentIndex < slides.length - 1) {
          currentIndex++;
          selectedImageId = null;
          renderAll();
        }
      } else if (e.key === "PageUp" || (e.altKey && e.key === "ArrowUp")) {
        e.preventDefault();
        if (currentIndex > 0) {
          currentIndex--;
          selectedImageId = null;
          renderAll();
        }
      } else if (e.key === "Delete") {
        e.preventDefault();
        promptDeleteCurrentSlide();
      }
    }
  });

  /* =========================================================================
     14. IMPORT & EXPORT .PPTX FILES
  ========================================================================= */
  document.getElementById("btnExportPptx").addEventListener("click", () => {
    const filesMap = generatePptxFiles(slides);
    const blob = buildZipBlob(
      filesMap,
      "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    );
    const raw = document.getElementById("deckTitle").value.trim() || "Presentation1";
    const filename = raw.replace(/[^a-z0-9_\- ]/gi, "_") + ".pptx";
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`Saved "${filename}"`);
  });

  const importInput = document.getElementById("importPptxInput");
  document.getElementById("btnImportPptx").addEventListener("click", () => importInput.click());

  function detectImportedTransition(doc) {
    const xml = new XMLSerializer().serializeToString(doc);
    if (xml.includes("p14:pageCurl")) return "page";
    if (xml.includes("p14:flip")) return "flip";
    if (xml.includes("p14:prism")) return "cube";
    if (xml.includes("p14:doors")) return "doors";
    if (xml.includes("p14:reveal")) return "reveal";
    if (xml.includes("<p:dissolve")) return "pixelate";
    if (xml.includes("<p:blinds")) return "blinds";
    if (xml.includes("<p:checker")) return "checkerboard";
    if (xml.includes("<p:circle")) return "iris";
    if (xml.includes("<p:push")) return "push";
    if (xml.includes("<p:wipe")) return "wipe";
    if (xml.includes("<p:split")) return "split";
    if (xml.includes("<p:cover")) return "cover";
    if (xml.includes("<p:fade")) return "fade";
    return "none";
  }

  importInput.addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const zipFiles = await readZipEntries(buf);
      const decoder = new TextDecoder("utf-8");
      const parser = new DOMParser();

      const slideKeys = Object.keys(zipFiles)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
        .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10));

      if (!slideKeys.length) throw new Error("No slides found in .pptx archive.");

      imageMemoryStore.clear();
      selectedImageId = null;

      const imported = slideKeys.map((key, idx) => {
        const xmlStr = decoder.decode(zipFiles[key]);
        const doc = parser.parseFromString(xmlStr, "application/xml");

        const bgNode = doc.querySelector("bg srgbClr, bgPr srgbClr");
        const bg = bgNode ? `#${bgNode.getAttribute("val")}` : "#ffffff";

        const shapes = Array.from(doc.getElementsByTagNameNS("*", "sp"));
        const blocks = [];
        shapes.forEach((sp, sIdx) => {
          const paras = Array.from(sp.getElementsByTagNameNS("*", "p"));
          paras.forEach((p, pIdx) => {
            const txt = Array.from(p.getElementsByTagNameNS("*", "t"))
              .map((t) => t.textContent)
              .join("")
              .trim();
            if (!txt) return;
            const rPr = p.getElementsByTagNameNS("*", "rPr")[0];
            const isBold = rPr && rPr.getAttribute("b") === "1";
            blocks.push({
              id: uid("blk"),
              zone: sIdx === 0 ? "top" : "main",
              type: (sIdx === 0 && pIdx === 0) || isBold ? "heading" : "paragraph",
              text: txt
            });
          });
        });

        if (!blocks.length) {
          blocks.push({ id: uid("blk"), zone: "main", type: "heading", text: `Slide ${idx + 1}` });
        }

        return {
          id: uid("slide"),
          layout: idx === 0 ? "title" : "title-content",
          bg,
          fg: bg.toLowerCase() === "#ffffff" ? "#1e293b" : "#f8fafc",
          accent: "#b7472a",
          bgImage: null,
          transition: detectImportedTransition(doc),
          transitionDuration: 0.7,
          blocks: idx === 0 ? blocks.map((b) => ({ ...b, zone: "main" })) : blocks,
          images: []
        };
      });

      slides = imported;
      currentIndex = 0;
      document.getElementById("deckTitle").value = file.name.replace(/\.pptx$/i, "");
      renderAll();
      showToast(`Opened ${slides.length} slide(s)`);
    } catch (err) {
      showToast("Open error: " + err.message);
    } finally {
      importInput.value = "";
    }
  });

  /* =========================================================================
     15. INITIALIZE PERSISTENT MS OFFICE SCROLLBARS & RESTORE SESSION
  ========================================================================= */
  createOfficeScrollbar({
    scrollEl: document.getElementById("ribbonPanels"),
    barEl: document.getElementById("sbRibbon"),
    getOrientation: () => "h"
  });

  createOfficeScrollbar({
    scrollEl: document.getElementById("transitionGallery"),
    barEl: document.getElementById("sbTransitions"),
    getOrientation: () => "h"
  });

  createOfficeScrollbar({
    scrollEl: document.getElementById("filmstripList"),
    barEl: document.getElementById("sbFilmstrip"),
    getOrientation: () => {
      const isLandscape = document.body.classList.contains("landscape-mode");
      return window.innerWidth <= 900 && !isLandscape ? "h" : "v";
    }
  });

  createOfficeScrollbar({
    scrollEl: document.getElementById("canvasWell"),
    barEl: document.getElementById("sbCanvasV"),
    getOrientation: () => "v"
  });

  createOfficeScrollbar({
    scrollEl: document.getElementById("canvasWell"),
    barEl: document.getElementById("sbCanvasH"),
    getOrientation: () => "h"
  });

  const { restored, hadImagesCleared } = restoreFromSession();
  renderAll(null, 0, true);
  if (restored) {
    updateMemoryAndSessionUI(true, "● Restored");
    if (hadImagesCleared) {
      showToast("Text & transitions restored (RAM images reset on reload)");
    }
  } else {
    persistToSessionNow();
  }
})();
