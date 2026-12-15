(function () {
  'use strict';

  const vscode = acquireVsCodeApi();

  const elFonts = document.getElementById('pptx-fonts');
  const elSidebar = document.getElementById('sidebar');
  const elViewport = document.getElementById('viewport');
  const elStage = document.getElementById('stage');
  const elOverlay = document.getElementById('overlay');
  const elOverlayText = document.getElementById('overlayText');
  const btnRetry = document.getElementById('btnRetry');

  const btnSidebar = document.getElementById('btnSidebar');
  const btnPrev = document.getElementById('btnPrev');
  const btnNext = document.getElementById('btnNext');
  const slideInput = document.getElementById('slideInput');
  const slideTotal = document.getElementById('slideTotal');

  const btnZoomOut = document.getElementById('btnZoomOut');
  const btnZoomIn = document.getElementById('btnZoomIn');
  const btnZoomMenu = document.getElementById('btnZoomMenu');
  const zoomValue = document.getElementById('zoomValue');
  const zoomMenu = document.getElementById('zoomMenu');
  const btnNotes = document.getElementById('btnNotes');
  const notesDrawer = document.getElementById('notesDrawer');
  const notesBody = document.getElementById('notesBody');
  const btnCloseNotes = document.getElementById('btnCloseNotes');
  const btnOpenPpt = document.getElementById('btnOpenPpt');
  const notesTitle = document.getElementById('notesTitle');
  const btnLang = document.getElementById('btnLang');
  const langMenu = document.getElementById('langMenu');
  const langCurrent = document.getElementById('langCurrent');
  const btnPresent = document.getElementById('btnPresent');
  const elPresenter = document.getElementById('presenter');
  const elPresStage = document.getElementById('presStage');
  const elPresCurtain = document.getElementById('presCurtain');
  const elPresEnd = document.getElementById('presEnd');
  const elPresCount = document.getElementById('presCount');

  // ---------- i18n ----------
  const I18N = window.PptxI18n;
  const root = document.documentElement;
  const i18n = {
    lang: root.dataset.lang || I18N.FALLBACK,
    setting: root.dataset.langSetting || 'auto',
    vscodeLang: root.dataset.vscodeLang || I18N.FALLBACK,
    overlayKey: 'loadingDeck',
  };
  const t = (key, vars) => I18N.t(i18n.lang, key, vars);
  const escapeHtml = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  function applyI18n() {
    root.lang = i18n.lang;
    document.querySelectorAll('[data-i18n]').forEach((el) => {
      el.textContent = t(el.dataset.i18n);
    });
    document.querySelectorAll('[data-i18n-title]').forEach((el) => {
      el.title = t(el.dataset.i18nTitle);
    });
    document.querySelectorAll('[data-i18n-aria]').forEach((el) => {
      el.setAttribute('aria-label', t(el.dataset.i18nAria));
    });
    document.querySelectorAll('.hidden-tag').forEach((el) => {
      el.textContent = t('hiddenTag');
    });
    document.querySelectorAll('.slide-badge').forEach((el) => {
      el.textContent = t('hiddenSlide');
    });
    if (i18n.overlayKey) elOverlayText.textContent = t(i18n.overlayKey);
    const meta = I18N.LANGUAGES.find((l) => l.code === i18n.lang);
    langCurrent.textContent = meta ? meta.short : i18n.lang.toUpperCase();
    buildLangMenu();
    updateNotesDrawer();
  }

  function buildLangMenu() {
    const auto = i18n.setting === 'auto';
    const vsMeta = I18N.LANGUAGES.find((l) => l.code === i18n.vscodeLang);
    const items = [{ value: 'auto', label: t('languageAuto'), hint: vsMeta ? vsMeta.short : '', selected: auto }].concat(
      I18N.LANGUAGES.map((l) => ({ value: l.code, label: l.name, hint: l.code.toUpperCase(), selected: !auto && i18n.setting === l.code }))
    );
    langMenu.innerHTML = items
      .map(
        (it) =>
          `<button role="option" data-lang="${it.value}" aria-selected="${it.selected}" class="${it.selected ? 'selected' : ''}${it.value === 'auto' ? ' auto' : ''}">` +
          `<span class="lang-check">${it.selected ? '\u2713' : ''}</span><span class="lang-name">${escapeHtml(it.label)}</span><span class="lang-code">${escapeHtml(it.hint)}</span></button>`
      )
      .join('');
  }

  function setLanguage(setting) {
    i18n.setting = setting;
    i18n.lang = I18N.resolve(setting, i18n.vscodeLang);
    applyI18n();
    vscode.postMessage({ type: 'setLanguage', language: setting });
  }

  function closeLangMenu() {
    langMenu.classList.add('hidden');
    btnLang.classList.remove('open');
    btnLang.setAttribute('aria-expanded', 'false');
  }

  btnLang.addEventListener('click', (e) => {
    e.stopPropagation();
    closeZoomMenu();
    const isHidden = langMenu.classList.toggle('hidden');
    btnLang.classList.toggle('open', !isHidden);
    btnLang.setAttribute('aria-expanded', String(!isHidden));
  });

  langMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-lang]');
    if (!btn) return;
    e.stopPropagation();
    closeLangMenu();
    setLanguage(btn.dataset.lang);
  });

  document.addEventListener('click', closeLangMenu);

  const state = {
    slides: [],
    current: 0,
    zoom: 1.0,
    widthPt: 960,
    heightPt: 540,
    aspectRatio: 16 / 9,
    sidebarOpen: true,
    notesOpen: false,
  };

  let spaceDown = false;
  let panState = null;
  let wheelLockUntil = 0;
  let lastWheelAt = 0;

  // ---------- Media (Blob URLs) & fonts ----------

  /** id -> blob: URL. Image bytes arrive once per content hash and are shared by every slide/thumbnail. */
  const mediaUrls = new Map();
  /** id -> FontFace for fonts embedded in the presentation */
  const embeddedFonts = new Map();
  const MEDIA_TOKEN_RE = /pptx-media:([0-9a-f]+_[0-9]+)/g;

  function registerMedia(list) {
    for (const m of list || []) {
      if (!m || mediaUrls.has(m.id) || !m.bytes) continue;
      mediaUrls.set(m.id, URL.createObjectURL(new Blob([m.bytes], { type: m.mime || 'image/png' })));
    }
  }

  function releaseUnusedMedia(inUse) {
    if (!Array.isArray(inUse)) return;
    const keep = new Set(inUse);
    for (const [id, url] of mediaUrls) {
      if (!keep.has(id)) {
        URL.revokeObjectURL(url);
        mediaUrls.delete(id);
      }
    }
  }

  function resolveMedia(svg) {
    return String(svg || '').replace(MEDIA_TOKEN_RE, (m, id) => mediaUrls.get(id) || m);
  }

  function syncEmbeddedFonts(fonts, newFonts) {
    if (!Array.isArray(fonts)) return;
    const bytesById = new Map((newFonts || []).map((f) => [f.id, f.bytes]));
    const keep = new Set();
    for (const f of fonts) {
      keep.add(f.id);
      if (embeddedFonts.has(f.id)) continue;
      const bytes = bytesById.get(f.id);
      if (!bytes) continue;
      try {
        const face = new FontFace(f.family, bytes, { weight: String(f.weight), style: f.style });
        embeddedFonts.set(f.id, face);
        face.load().then(() => document.fonts.add(face)).catch(() => {});
      } catch {
        // invalid font data: browser falls back to local fonts
      }
    }
    for (const [id, face] of embeddedFonts) {
      if (!keep.has(id)) {
        document.fonts.delete(face);
        embeddedFonts.delete(id);
      }
    }
  }

  function showLoading(key) {
    elOverlay.classList.remove('hidden', 'error');
    i18n.overlayKey = key || 'loadingDeck';
    elOverlayText.textContent = t(i18n.overlayKey);
    btnRetry.classList.add('hidden');
  }

  function showError(msg) {
    elOverlay.classList.remove('hidden');
    elOverlay.classList.add('error');
    if (msg) {
      i18n.overlayKey = null;
      elOverlayText.textContent = msg;
    } else {
      i18n.overlayKey = 'errorOpen';
      elOverlayText.textContent = t('errorOpen');
    }
    btnRetry.classList.remove('hidden');
  }

  function hideOverlay() {
    elOverlay.classList.add('hidden');
    elOverlay.classList.remove('error');
  }

  /** Prefixes the ids of a slide SVG so several copies (stage, thumbnails, slide show) never share gradients/clips. */
  function scopeSvg(svg, prefix) {
    return String(svg || '').replace(/\b(id|href|clip-path|marker-start|marker-end|fill|stroke|filter)="([^"]*)"/g, (m, attr, val) => {
      if (attr === 'id') return `id="${prefix}${val}"`;
      if (val.startsWith('url(#')) return `${attr}="url(#${prefix}${val.slice(5)}"`;
      if (attr === 'href' && val.startsWith('#')) return `href="#${prefix}${val.slice(1)}"`;
      return m;
    });
  }

  function scopeThumbSvg(svg) {
    return scopeSvg(svg, 'th_');
  }

  function computeSlideWidthPx() {
    const pad = 44;
    const availW = Math.max(200, elViewport.clientWidth - pad);
    const availH = Math.max(150, elViewport.clientHeight - pad);
    const baseFit = Math.min(availW, availH * state.aspectRatio);
    return Math.max(120, Math.floor(baseFit * state.zoom));
  }

  function applyZoomToCards(focalClientPoint = null) {
    const firstCard = elStage.querySelector('.slide-card');
    const oldW = firstCard ? firstCard.getBoundingClientRect().width : 0;

    let relX = 0;
    let relY = 0;
    if (focalClientPoint && oldW > 0) {
      const rect = elViewport.getBoundingClientRect();
      const vx = focalClientPoint.x - rect.left;
      const vy = focalClientPoint.y - rect.top;
      relX = (elViewport.scrollLeft + vx) / Math.max(1, elViewport.scrollWidth);
      relY = (elViewport.scrollTop + vy) / Math.max(1, elViewport.scrollHeight);
    }

    const wPx = computeSlideWidthPx();
    const hPx = Math.max(68, Math.round(wPx / state.aspectRatio));
    const cards = elStage.querySelectorAll('.slide-card');
    cards.forEach((card) => {
      card.style.width = `${wPx}px`;
      card.style.height = `${hPx}px`;
      const svg = card.querySelector('svg');
      if (svg) {
        svg.style.width = `${wPx}px`;
        svg.style.height = `${hPx}px`;
      }
    });

    if (focalClientPoint && oldW > 0) {
      const rect = elViewport.getBoundingClientRect();
      const vx = focalClientPoint.x - rect.left;
      const vy = focalClientPoint.y - rect.top;
      elViewport.scrollLeft = Math.max(0, relX * elViewport.scrollWidth - vx);
      elViewport.scrollTop = Math.max(0, relY * elViewport.scrollHeight - vy);
    }

    zoomValue.textContent = `${Math.round(state.zoom * 100)}%`;

    const menuItems = zoomMenu.querySelectorAll('button[data-zoom]');
    menuItems.forEach((item) => {
      const z = parseFloat(item.dataset.zoom);
      item.classList.toggle('selected', Number.isFinite(z) && Math.abs(z - state.zoom) < 0.01);
    });
  }

  function updateNotesDrawer() {
    const slide = state.slides[state.current];
    const hasNotes = !!(slide && slide.notes && slide.notes.trim().length > 0);
    btnNotes.classList.toggle('active', state.notesOpen);
    notesDrawer.classList.toggle('collapsed', !state.notesOpen);
    notesTitle.innerHTML = escapeHtml(t('notesTitle', { n: '\u0001' })).replace('\u0001', `<strong>${state.slides.length > 0 ? state.current + 1 : 0}</strong>`);
    if (hasNotes) {
      notesBody.textContent = slide.notes;
      notesBody.classList.remove('empty');
    } else {
      notesBody.textContent = t('noNotes');
      notesBody.classList.add('empty');
    }
  }

  function updateControls() {
    const total = state.slides.length;
    slideTotal.textContent = String(total);
    slideInput.max = String(Math.max(1, total));
    slideInput.value = total > 0 ? String(state.current + 1) : '0';
    // The field fits the widest page number exactly, so "1 / 8" and "128 / 240" both look balanced
    slideInput.style.width = `calc(${Math.max(1, String(total).length)}ch + 18px)`;
    btnPrev.disabled = total === 0 || state.current <= 0;
    btnNext.disabled = total === 0 || state.current >= total - 1;

    const thumbs = elSidebar.querySelectorAll('.thumb');
    thumbs.forEach((t, idx) => {
      const isAct = idx === state.current;
      t.classList.toggle('active', isAct);
      if (isAct) {
        t.scrollIntoView({ block: 'nearest' });
      }
    });

    updateNotesDrawer();
  }

  function createThumbElement(slide, idx) {
    const item = document.createElement('div');
    item.className = 'thumb' + (idx === state.current ? ' active' : '') + (slide.hidden ? ' is-hidden' : '');
    item.dataset.index = String(idx);
    item.addEventListener('click', () => goToSlide(idx));

    const preview = document.createElement('div');
    preview.className = 'thumb-preview';
    preview.style.aspectRatio = `${state.widthPt} / ${state.heightPt}`;
    preview.dataset.stale = '1';
    thumbObserver.observe(item);

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';

    const num = document.createElement('span');
    num.className = 'thumb-num';
    num.textContent = String(idx + 1);
    footer.appendChild(num);

    if (slide.hidden) {
      const tag = document.createElement('span');
      tag.className = 'hidden-tag';
      tag.textContent = t('hiddenTag');
      footer.appendChild(tag);
    }

    item.appendChild(preview);
    item.appendChild(footer);
    return item;
  }

  // Thumbnails are mounted lazily (only near the visible part of the sidebar) so 100+ slide decks stay fluid
  const visibleThumbs = new Set();
  const thumbObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        const idx = Number(entry.target.dataset.index);
        if (entry.isIntersecting) {
          visibleThumbs.add(entry.target);
          mountThumb(entry.target, idx);
        } else {
          visibleThumbs.delete(entry.target);
        }
      }
    },
    { root: elSidebar, rootMargin: '600px 0px' }
  );

  function mountThumb(item, idx) {
    const preview = item.querySelector('.thumb-preview');
    const slide = state.slides[idx];
    if (!preview || !slide || preview.dataset.stale !== '1') return;
    preview.innerHTML = scopeThumbSvg(resolveMedia(slide.svg));
    preview.dataset.stale = '0';
  }

  function syncSidebar(prevSlides, changedIndices) {
    const existing = elSidebar.querySelectorAll('.thumb');
    if (existing.length !== state.slides.length) {
      thumbObserver.disconnect();
      visibleThumbs.clear();
      elSidebar.innerHTML = '';
      state.slides.forEach((slide, idx) => {
        const el = createThumbElement(slide, idx);
        if (changedIndices.has(idx)) flashUpdated(el);
        elSidebar.appendChild(el);
      });
      return;
    }

    state.slides.forEach((slide, idx) => {
      const item = existing[idx];
      const prev = prevSlides[idx];
      item.classList.toggle('active', idx === state.current);
      item.classList.toggle('is-hidden', !!slide.hidden);
      const preview = item.querySelector('.thumb-preview');
      if (preview) preview.style.aspectRatio = `${state.widthPt} / ${state.heightPt}`;
      if (!prev || prev.svg !== slide.svg || prev.hidden !== slide.hidden) {
        if (preview) {
          preview.dataset.stale = '1';
          if (visibleThumbs.has(item)) mountThumb(item, idx);
        }
        const footerHidden = item.querySelector('.hidden-tag');
        if (slide.hidden && !footerHidden) {
          const tag = document.createElement('span');
          tag.className = 'hidden-tag';
          tag.textContent = t('hiddenTag');
          item.querySelector('.thumb-footer')?.appendChild(tag);
        } else if (!slide.hidden && footerHidden) {
          footerHidden.remove();
        }
        if (changedIndices.has(idx)) flashUpdated(item);
      }
    });
  }

  function flashUpdated(el) {
    if (!el) return;
    el.classList.remove('just-updated');
    void el.offsetWidth;
    el.classList.add('just-updated');
    setTimeout(() => el.classList.remove('just-updated'), 1600);
  }

  function renderStage({ preserveScroll = false, prevSlides = [], changedIndices = new Set() } = {}) {
    const prevTop = elViewport.scrollTop;
    const prevLeft = elViewport.scrollLeft;

    if (state.slides.length === 0) {
      elStage.innerHTML = '';
      updateControls();
      return;
    }

    const curSlide = state.slides[state.current];

    if (preserveScroll) {
      const existingCard = elStage.querySelector('.slide-card');
      if (existingCard && curSlide) {
        if (changedIndices.has(state.current) || !prevSlides[state.current] || prevSlides[state.current].svg !== curSlide.svg) {
          existingCard.innerHTML = resolveMedia(curSlide.svg);
          flashUpdated(existingCard);
        }
        let badge = elStage.querySelector('.slide-badge');
        if (curSlide.hidden) {
          if (!badge) {
            badge = document.createElement('div');
            badge.className = 'slide-badge';
            existingCard.parentElement.appendChild(badge);
          }
          badge.textContent = t('hiddenSlide');
        } else if (badge) {
          badge.remove();
        }
        applyZoomToCards();
        elViewport.scrollTop = prevTop;
        elViewport.scrollLeft = prevLeft;
        updateControls();
        return;
      }
    }

    elStage.innerHTML = '';
    const wrap = document.createElement('div');
    wrap.className = 'slide-wrap';

    const card = document.createElement('div');
    card.className = 'slide-card';
    card.innerHTML = resolveMedia(curSlide.svg);

    wrap.appendChild(card);
    if (curSlide.hidden) {
      const badge = document.createElement('div');
      badge.className = 'slide-badge';
      badge.textContent = t('hiddenSlide');
      wrap.appendChild(badge);
    }
    elStage.appendChild(wrap);

    applyZoomToCards();
    elViewport.scrollTop = preserveScroll ? prevTop : 0;
    elViewport.scrollLeft = preserveScroll ? prevLeft : 0;
    updateControls();
  }

  function goToSlide(idx) {
    if (state.slides.length === 0) return;
    const clamped = Math.max(0, Math.min(state.slides.length - 1, idx));
    if (clamped === state.current && elStage.querySelector('.slide-card')) return;
    state.current = clamped;

    const curSlide = state.slides[state.current];
    const card = elStage.querySelector('.slide-card');
    if (card) {
      card.innerHTML = resolveMedia(curSlide.svg);
      let badge = elStage.querySelector('.slide-badge');
      if (curSlide.hidden) {
        if (!badge) {
          badge = document.createElement('div');
          badge.className = 'slide-badge';
          card.parentElement.appendChild(badge);
        }
        badge.textContent = t('hiddenSlide');
      } else if (badge) {
        badge.remove();
      }
      applyZoomToCards();
    } else {
      renderStage();
    }
    elViewport.scrollTop = 0;
    elViewport.scrollLeft = 0;
    updateControls();
  }

  function setZoom(newZoom, focalClientPoint = null) {
    state.zoom = Math.max(0.25, Math.min(5.0, Math.round(newZoom * 100) / 100));
    applyZoomToCards(focalClientPoint);
  }

  function adjustZoom(deltaFactor, focalClientPoint = null) {
    setZoom(state.zoom + deltaFactor, focalClientPoint);
  }

  function closeZoomMenu() {
    zoomMenu.classList.add('hidden');
    btnZoomMenu.classList.remove('open');
  }

  btnZoomMenu.addEventListener('click', (e) => {
    e.stopPropagation();
    closeLangMenu();
    const isHidden = zoomMenu.classList.toggle('hidden');
    btnZoomMenu.classList.toggle('open', !isHidden);
  });

  zoomMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-zoom]');
    if (!btn) return;
    const num = parseFloat(btn.dataset.zoom);
    if (Number.isFinite(num)) setZoom(num);
    closeZoomMenu();
  });

  document.addEventListener('click', closeZoomMenu);

  btnSidebar.addEventListener('click', () => {
    state.sidebarOpen = !state.sidebarOpen;
    elSidebar.classList.toggle('collapsed', !state.sidebarOpen);
    applyZoomToCards();
  });

  btnNotes.addEventListener('click', () => {
    state.notesOpen = !state.notesOpen;
    updateNotesDrawer();
    applyZoomToCards();
  });

  btnCloseNotes.addEventListener('click', () => {
    state.notesOpen = false;
    updateNotesDrawer();
    applyZoomToCards();
  });

  btnPrev.addEventListener('click', () => goToSlide(state.current - 1));
  btnNext.addEventListener('click', () => goToSlide(state.current + 1));

  slideInput.addEventListener('focus', () => slideInput.select());
  slideInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') slideInput.blur();
    else if (e.key === 'Escape') {
      updateControls();
      slideInput.blur();
    }
  });
  slideInput.addEventListener('change', () => {
    const val = parseInt(slideInput.value, 10);
    if (!Number.isNaN(val)) goToSlide(val - 1);
    else updateControls();
  });

  btnZoomOut.addEventListener('click', () => adjustZoom(-0.15));
  btnZoomIn.addEventListener('click', () => adjustZoom(0.15));

  btnRetry.addEventListener('click', () => {
    showLoading('loadingSlides');
    vscode.postMessage({ type: 'reload' });
  });

  btnOpenPpt.addEventListener('click', () => {
    vscode.postMessage({ type: 'openExternal' });
  });

  // Open embedded presentation links safely through VS Code external URI handler
  elStage.addEventListener('click', (e) => {
    const link = e.target.closest('a.pptx-link[data-href]');
    if (link) {
      e.preventDefault();
      const url = link.getAttribute('data-href');
      if (url) vscode.postMessage({ type: 'openUrl', url });
    }
  });

  // Ctrl+Wheel zooms around pointer; plain vertical wheel switches 1 slide at a time (or pans when zoomed past boundary)
  elViewport.addEventListener(
    'wheel',
    (e) => {
      if (e.ctrlKey) {
        e.preventDefault();
        adjustZoom(e.deltaY < 0 ? 0.12 : -0.12, { x: e.clientX, y: e.clientY });
        return;
      }

      if (Math.abs(e.deltaY) >= Math.abs(e.deltaX) && Math.abs(e.deltaY) > 4) {
        const overflowsY = elViewport.scrollHeight > elViewport.clientHeight + 2;
        const atTop = elViewport.scrollTop <= 2;
        const atBottom = elViewport.scrollTop + elViewport.clientHeight >= elViewport.scrollHeight - 2;
        const goingNext = e.deltaY > 0;

        if (!overflowsY || (goingNext && atBottom) || (!goingNext && atTop)) {
          e.preventDefault();
          const now = Date.now();
          // Mouse wheels send discrete notches; trackpads send long inertial streams of small deltas.
          // A new slide change needs either the lock to expire (notches) or a pause in the stream (trackpads).
          const isNotch = e.deltaMode !== 0 || Math.abs(e.deltaY) >= 50;
          const gap = now - lastWheelAt;
          lastWheelAt = now;
          if (now >= wheelLockUntil && (isNotch || gap > 120)) {
            wheelLockUntil = now + (isNotch ? 200 : 450);
            goToSlide(state.current + (goingNext ? 1 : -1));
          } else if (!isNotch) {
            wheelLockUntil = Math.max(wheelLockUntil, now + 120);
          }
        }
      }
    },
    { passive: false }
  );

  // Hand panning via Middle Mouse or Space + Left Drag
  elViewport.addEventListener('mousedown', (e) => {
    if (e.button === 1 || (spaceDown && e.button === 0)) {
      e.preventDefault();
      panState = {
        startX: e.clientX,
        startY: e.clientY,
        scrollLeft: elViewport.scrollLeft,
        scrollTop: elViewport.scrollTop,
      };
      elViewport.classList.add('panning');
    }
  });

  window.addEventListener('mousemove', (e) => {
    if (!panState) return;
    elViewport.scrollLeft = panState.scrollLeft - (e.clientX - panState.startX);
    elViewport.scrollTop = panState.scrollTop - (e.clientY - panState.startY);
  });

  window.addEventListener('mouseup', () => {
    if (panState) {
      panState = null;
      elViewport.classList.remove('panning');
    }
  });

  // ---------- Slide show (full screen) ----------

  const show = { active: false, index: 0, ended: false, curtain: null, typed: '', idleTimer: null, wheelLock: 0, checkTimer: null };

  function nextVisible(from, dir) {
    for (let i = from; i >= 0 && i < state.slides.length; i += dir) {
      if (!state.slides[i].hidden) return i;
    }
    return -1;
  }

  function layoutShow() {
    if (!show.active) return;
    const W = elPresenter.clientWidth;
    const H = elPresenter.clientHeight;
    let w = W;
    let h = W / state.aspectRatio;
    if (h > H) {
      h = H;
      w = H * state.aspectRatio;
    }
    elPresStage.style.width = `${Math.round(w)}px`;
    elPresStage.style.height = `${Math.round(h)}px`;
  }

  function renderShowSlide() {
    const total = state.slides.length;
    const slide = state.slides[show.index];
    elPresEnd.classList.toggle('hidden', !show.ended);
    elPresStage.classList.toggle('hidden', show.ended);
    elPresStage.innerHTML = !show.ended && slide ? scopeSvg(resolveMedia(slide.svg), 'ps_') : '';
    elPresCount.textContent = `${Math.min(total, show.index + 1)} / ${total}`;
    layoutShow();
  }

  function setCurtain(kind) {
    show.curtain = show.curtain === kind ? null : kind;
    elPresCurtain.classList.toggle('hidden', !show.curtain);
    elPresCurtain.classList.toggle('white', show.curtain === 'white');
  }

  function clearCurtain() {
    if (!show.curtain) return false;
    setCurtain(show.curtain);
    return true;
  }

  function wakeCursor() {
    elPresenter.classList.remove('idle');
    clearTimeout(show.idleTimer);
    show.idleTimer = setTimeout(() => elPresenter.classList.add('idle'), 2200);
  }

  function startShow(from) {
    if (!state.slides.length) return;
    closeZoomMenu();
    closeLangMenu();
    let idx = from === 'beginning' ? nextVisible(0, 1) : state.current;
    if (idx < 0) idx = 0;
    const wasActive = show.active;
    show.active = true;
    show.index = idx;
    show.ended = false;
    show.typed = '';
    if (show.curtain) setCurtain(show.curtain);
    elPresenter.classList.remove('hidden');
    document.body.classList.add('presenting');
    renderShowSlide();
    elPresenter.focus();
    wakeCursor();
    if (wasActive) return;
    // The extension puts VS Code itself in full screen (webviews cannot use the Fullscreen API): tell it
    // whether the window already fills the screen, then check again once the window has settled
    vscode.postMessage({ type: 'presentation', active: true, windowFullScreen: windowFillsScreen() });
    clearTimeout(show.checkTimer);
    show.checkTimer = setTimeout(() => {
      if (show.active) vscode.postMessage({ type: 'presentationCheck', windowFullScreen: windowFillsScreen() });
    }, 1500);
  }

  /** True when the VS Code window covers the whole screen (outer size is the top-level window's size). */
  function windowFillsScreen() {
    const sw = window.screen.width;
    const sh = window.screen.height;
    return window.outerWidth >= sw - 2 && window.outerHeight >= sh - 2;
  }

  function endShow(notifyHost = true) {
    if (!show.active) return;
    show.active = false;
    clearTimeout(show.idleTimer);
    if (show.curtain) setCurtain(show.curtain);
    elPresenter.classList.add('hidden');
    elPresenter.classList.remove('idle');
    document.body.classList.remove('presenting');
    elPresStage.innerHTML = '';
    clearTimeout(show.checkTimer);
    if (notifyHost) vscode.postMessage({ type: 'presentation', active: false });
    // Like PowerPoint: the editor comes back on the slide the show ended on
    const target = Math.min(show.index, state.slides.length - 1);
    if (target >= 0 && target !== state.current) goToSlide(target);
    elViewport.focus();
  }

  function showNext() {
    if (clearCurtain()) return;
    if (show.ended) {
      endShow();
      return;
    }
    const j = nextVisible(show.index + 1, 1);
    if (j < 0) show.ended = true;
    else show.index = j;
    renderShowSlide();
  }

  function showPrev() {
    if (clearCurtain()) return;
    if (show.ended) {
      show.ended = false;
      renderShowSlide();
      return;
    }
    const j = nextVisible(show.index - 1, -1);
    if (j >= 0) {
      show.index = j;
      renderShowSlide();
    }
  }

  function showGoTo(idx) {
    if (!state.slides.length) return;
    clearCurtain();
    show.ended = false;
    show.index = Math.max(0, Math.min(state.slides.length - 1, idx));
    renderShowSlide();
  }

  function handleShowKey(e) {
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    const k = e.key;
    let handled = true;
    if (/^[0-9]$/.test(k)) {
      show.typed = (show.typed + k).slice(-4);
    } else if (k === 'Enter' && show.typed) {
      showGoTo(parseInt(show.typed, 10) - 1);
      show.typed = '';
    } else if (k === 'Escape' || k === 'Esc') {
      if (show.typed) show.typed = '';
      else endShow();
    } else if (k === 'ArrowRight' || k === 'ArrowDown' || k === 'PageDown' || k === ' ' || k === 'Enter' || k === 'n' || k === 'N') {
      show.typed = '';
      showNext();
    } else if (k === 'ArrowLeft' || k === 'ArrowUp' || k === 'PageUp' || k === 'Backspace' || k === 'p' || k === 'P') {
      show.typed = '';
      showPrev();
    } else if (k === 'Home') {
      showGoTo(nextVisible(0, 1));
    } else if (k === 'End') {
      const last = nextVisible(state.slides.length - 1, -1);
      showGoTo(last < 0 ? state.slides.length - 1 : last);
    } else if (k === 'b' || k === 'B' || k === '.') {
      setCurtain('black');
    } else if (k === 'w' || k === 'W' || k === ',') {
      setCurtain('white');
    } else {
      handled = false;
    }
    if (handled) e.preventDefault();
  }

  btnPresent.addEventListener('click', () => startShow('current'));
  document.getElementById('presPrev').addEventListener('click', (e) => {
    e.stopPropagation();
    showPrev();
  });
  document.getElementById('presNext').addEventListener('click', (e) => {
    e.stopPropagation();
    showNext();
  });
  document.getElementById('presExit').addEventListener('click', (e) => {
    e.stopPropagation();
    endShow();
  });
  document.getElementById('presBar').addEventListener('mousedown', (e) => e.stopPropagation());
  elPresenter.addEventListener('mousedown', (e) => {
    if (e.button === 0) {
      // Links on the slide open as usual; anywhere else advances, like PowerPoint
      const link = e.target.closest('a.pptx-link[data-href]');
      if (link) {
        const url = link.getAttribute('data-href');
        if (url) vscode.postMessage({ type: 'openUrl', url });
        return;
      }
      showNext();
    }
  });
  elPresenter.addEventListener('contextmenu', (e) => {
    e.preventDefault();
    showPrev();
  });
  elPresenter.addEventListener(
    'wheel',
    (e) => {
      e.preventDefault();
      const now = Date.now();
      if (now < show.wheelLock || Math.abs(e.deltaY) < 4) return;
      show.wheelLock = now + 350;
      if (e.deltaY > 0) showNext();
      else showPrev();
    },
    { passive: false }
  );
  elPresenter.addEventListener('mousemove', wakeCursor);
  new ResizeObserver(layoutShow).observe(elPresenter);

  window.addEventListener('keydown', (e) => {
    if (show.active) {
      handleShowKey(e);
      return;
    }
    if (document.activeElement === slideInput) return;
    // Leave Ctrl/Cmd/Alt shortcuts to VS Code (Ctrl+N, Ctrl+B, Ctrl+F, Ctrl+0, ...)
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.code === 'Space' && !spaceDown && !e.ctrlKey && !e.metaKey) {
      const canScroll =
        elViewport.scrollWidth > elViewport.clientWidth + 4 ||
        elViewport.scrollHeight > elViewport.clientHeight + 4;
      if (canScroll) {
        spaceDown = true;
        elViewport.classList.add('pan-ready');
        e.preventDefault();
        return;
      }
    }
    const overflowsY = elViewport.scrollHeight > elViewport.clientHeight + 2;
    if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ' || (e.key === 'ArrowDown' && !overflowsY)) {
      e.preventDefault();
      goToSlide(state.current + 1);
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp' || (e.key === 'ArrowUp' && !overflowsY)) {
      e.preventDefault();
      goToSlide(state.current - 1);
    } else if (e.key === 'Home') {
      e.preventDefault();
      goToSlide(0);
    } else if (e.key === 'End') {
      e.preventDefault();
      goToSlide(state.slides.length - 1);
    } else if (e.key === '+' || e.key === '=') {
      e.preventDefault();
      adjustZoom(0.15);
    } else if (e.key === '-') {
      e.preventDefault();
      adjustZoom(-0.15);
    } else if (e.key === '0' || e.key.toLowerCase() === 'f') {
      e.preventDefault();
      setZoom(1.0);
    } else if (e.key.toLowerCase() === 'b') {
      state.sidebarOpen = !state.sidebarOpen;
      elSidebar.classList.toggle('collapsed', !state.sidebarOpen);
      applyZoomToCards();
    } else if (e.key.toLowerCase() === 'n') {
      state.notesOpen = !state.notesOpen;
      updateNotesDrawer();
      applyZoomToCards();
    } else if (e.key === 'Escape') {
      closeZoomMenu();
      closeLangMenu();
    }
  });

  window.addEventListener('keyup', (e) => {
    if (e.code === 'Space') {
      spaceDown = false;
      elViewport.classList.remove('pan-ready');
    }
  });

  new ResizeObserver(() => {
    if (state.slides.length > 0) {
      applyZoomToCards();
    }
  }).observe(elViewport);

  window.addEventListener('message', (event) => {
    const msg = event.data;
    if (!msg || typeof msg !== 'object') return;

    if (msg.type === 'loading') {
      showLoading();
    } else if (msg.type === 'language') {
      i18n.setting = msg.setting || 'auto';
      i18n.lang = msg.lang || I18N.resolve(i18n.setting, i18n.vscodeLang);
      applyI18n();
    } else if (msg.type === 'startShow') {
      startShow(msg.from === 'beginning' ? 'beginning' : 'current');
    } else if (msg.type === 'endShow') {
      endShow(false);
    } else if (msg.type === 'error') {
      showError(msg.message);
    } else if (msg.type === 'slides') {
      applySlidesMessage(msg);
    }
  });

  function applySlidesMessage(msg) {
    if (typeof msg.localFontCss === 'string' && elFonts) {
      elFonts.textContent = msg.localFontCss;
    }
    registerMedia(msg.newMedia);
    syncEmbeddedFonts(msg.fonts, msg.newFonts);

    const prevSlides = state.slides;
    const incoming = Array.isArray(msg.slides) ? msg.slides : [];
    // null entries mean "unchanged since the last update": reuse what we already hold
    const nextSlides = incoming.map((s, idx) => s || prevSlides[idx] || { svg: '', hidden: false, notes: '' });
    const changedIndices = new Set();
    nextSlides.forEach((s, idx) => {
      const p = prevSlides[idx];
      if (!p || p.svg !== s.svg || p.hidden !== s.hidden) changedIndices.add(idx);
    });

    state.slides = nextSlides;
    if (typeof msg.widthPt === 'number' && typeof msg.heightPt === 'number' && msg.heightPt > 0) {
      state.widthPt = msg.widthPt;
      state.heightPt = msg.heightPt;
      state.aspectRatio = msg.widthPt / msg.heightPt;
    }

    // Follow the edit: when another slide was changed (e.g. by an AI agent or script), jump to it
    let jumpTo = null;
    if (msg.isLiveUpdate && msg.followEditedSlide && prevSlides.length > 0 && changedIndices.size > 0) {
      const firstChanged = Math.min(...changedIndices);
      if (nextSlides.length > prevSlides.length) {
        jumpTo = firstChanged; // a slide was inserted
      } else if (nextSlides.length === prevSlides.length && !changedIndices.has(state.current)) {
        jumpTo = firstChanged;
      }
    }

    if (state.current >= state.slides.length) {
      state.current = Math.max(0, state.slides.length - 1);
    }

    hideOverlay();
    syncSidebar(prevSlides, msg.isLiveUpdate ? changedIndices : new Set());
    renderStage({
      preserveScroll: !!msg.isLiveUpdate && prevSlides.length > 0,
      prevSlides,
      changedIndices,
    });
    if (jumpTo !== null && jumpTo !== state.current) {
      goToSlide(jumpTo);
      const card = elStage.querySelector('.slide-card');
      if (card) flashUpdated(card);
    }
    if (show.active) {
      // Live edits show up in the running slide show too
      if (show.index >= state.slides.length) show.index = Math.max(0, state.slides.length - 1);
      if (!show.ended) renderShowSlide();
    }
    releaseUnusedMedia(msg.mediaInUse);
  }

  applyI18n();
  vscode.postMessage({ type: 'ready' });
})();
