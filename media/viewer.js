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

  const btnModeSingle = document.getElementById('btnModeSingle');
  const btnModeScroll = document.getElementById('btnModeScroll');
  const btnFitPage = document.getElementById('btnFitPage');
  const btnFitWidth = document.getElementById('btnFitWidth');
  const btnZoomOut = document.getElementById('btnZoomOut');
  const btnZoomIn = document.getElementById('btnZoomIn');
  const btnZoomMenu = document.getElementById('btnZoomMenu');
  const zoomMenu = document.getElementById('zoomMenu');
  const renderBadge = document.getElementById('renderBadge');
  const liveIndicator = document.getElementById('liveIndicator');
  const liveText = document.getElementById('liveText');
  const btnNotes = document.getElementById('btnNotes');
  const notesDot = document.getElementById('notesDot');
  const notesDrawer = document.getElementById('notesDrawer');
  const notesSlideNum = document.getElementById('notesSlideNum');
  const notesBody = document.getElementById('notesBody');
  const btnCloseNotes = document.getElementById('btnCloseNotes');
  const btnReload = document.getElementById('btnReload');
  const btnOpenPpt = document.getElementById('btnOpenPpt');

  const state = {
    slides: [],
    current: 0,
    viewMode: 'single',
    zoomMode: 'fit-page',
    zoom: 1.0,
    widthPt: 960,
    heightPt: 540,
    aspectRatio: 16 / 9,
    sidebarOpen: true,
    notesOpen: false,
    elapsedMs: null,
    lastFontCss: '',
  };

  let scrollObserver = null;
  let liveTimer = null;
  let spaceDown = false;
  let panState = null;

  function showLoading(msg) {
    elOverlay.classList.remove('hidden', 'error');
    elOverlayText.textContent = msg || 'A renderizar apresentação...';
    btnRetry.classList.add('hidden');
  }

  function showError(msg) {
    elOverlay.classList.remove('hidden');
    elOverlay.classList.add('error');
    elOverlayText.textContent = msg || 'Erro ao abrir apresentação.';
    btnRetry.classList.remove('hidden');
  }

  function hideOverlay() {
    elOverlay.classList.add('hidden');
    elOverlay.classList.remove('error');
  }

  function setLivePill(mode, text) {
    if (liveTimer) {
      clearTimeout(liveTimer);
      liveTimer = null;
    }
    liveIndicator.classList.remove('syncing', 'updated', 'warn');
    if (mode === 'syncing') {
      liveIndicator.classList.add('syncing');
      liveText.textContent = text || 'A sincronizar...';
    } else if (mode === 'updated') {
      liveIndicator.classList.add('updated');
      liveText.textContent = text || 'Atualizado';
      liveTimer = setTimeout(() => {
        liveIndicator.classList.remove('updated');
        liveText.textContent = 'Live';
      }, 1800);
    } else if (mode === 'warn') {
      liveIndicator.classList.add('warn');
      liveText.textContent = text || 'Aviso';
    } else {
      liveText.textContent = 'Live';
    }
  }

  function scopeThumbSvg(svg) {
    return String(svg || '').replace(/\b(id|href|clip-path|marker-start|marker-end|fill|filter)="([^"]*)"/g, (m, attr, val) => {
      if (attr === 'id') return `id="th_${val}"`;
      if (val.startsWith('url(#')) return `${attr}="url(#th_${val.slice(5)}`;
      if (attr === 'href' && val.startsWith('#')) return `href="#th_${val.slice(1)}"`;
      return m;
    });
  }

  function computeSlideWidthPx() {
    const pad = 44;
    const availW = Math.max(200, elViewport.clientWidth - pad);
    const availH = Math.max(150, elViewport.clientHeight - pad);

    if (state.zoomMode === 'fit-page') {
      const wFromH = availH * state.aspectRatio;
      return Math.max(120, Math.floor(Math.min(availW, wFromH)));
    }
    if (state.zoomMode === 'fit-width') {
      return Math.max(120, Math.floor(availW));
    }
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

    btnFitPage.classList.toggle('active', state.zoomMode === 'fit-page');
    btnFitWidth.classList.toggle('active', state.zoomMode === 'fit-width');

    if (state.zoomMode === 'fit-page') {
      btnZoomMenu.textContent = 'Página ▾';
    } else if (state.zoomMode === 'fit-width') {
      btnZoomMenu.textContent = 'Largura ▾';
    } else {
      btnZoomMenu.textContent = `${Math.round(state.zoom * 100)}% ▾`;
    }
  }

  function updateNotesDrawer() {
    const slide = state.slides[state.current];
    const hasNotes = !!(slide && slide.notes && slide.notes.trim().length > 0);
    notesDot.classList.toggle('hidden', !hasNotes);
    btnNotes.classList.toggle('active', state.notesOpen);
    notesDrawer.classList.toggle('collapsed', !state.notesOpen);
    notesSlideNum.textContent = state.slides.length > 0 ? String(state.current + 1) : '0';
    if (hasNotes) {
      notesBody.textContent = slide.notes;
      notesBody.classList.remove('empty');
    } else {
      notesBody.textContent = 'Sem notas do orador neste slide.';
      notesBody.classList.add('empty');
    }
  }

  function updateControls() {
    const total = state.slides.length;
    slideTotal.textContent = `/ ${total}`;
    slideInput.max = String(Math.max(1, total));
    slideInput.value = total > 0 ? String(state.current + 1) : '0';
    btnPrev.disabled = total === 0 || state.current <= 0;
    btnNext.disabled = total === 0 || state.current >= total - 1;
    btnModeSingle.classList.toggle('active', state.viewMode === 'single');
    btnModeScroll.classList.toggle('active', state.viewMode === 'scroll');

    if (typeof state.elapsedMs === 'number' && total > 0) {
      renderBadge.textContent = `${Math.round(state.elapsedMs)} ms`;
      renderBadge.title = `${total} slides renderizados diretamente em ${state.elapsedMs} ms`;
    } else {
      renderBadge.textContent = '';
    }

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
    preview.innerHTML = scopeThumbSvg(slide.svg);

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';

    const num = document.createElement('span');
    num.className = 'thumb-num';
    num.textContent = String(idx + 1);
    footer.appendChild(num);

    if (slide.hidden) {
      const tag = document.createElement('span');
      tag.className = 'hidden-tag';
      tag.textContent = 'Oculto';
      footer.appendChild(tag);
    }

    item.appendChild(preview);
    item.appendChild(footer);
    return item;
  }

  function syncSidebar(prevSlides, changedIndices) {
    const existing = elSidebar.querySelectorAll('.thumb');
    if (existing.length !== state.slides.length) {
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
      if (!prev || prev.svg !== slide.svg || prev.hidden !== slide.hidden) {
        const preview = item.querySelector('.thumb-preview');
        if (preview) {
          preview.style.aspectRatio = `${state.widthPt} / ${state.heightPt}`;
          preview.innerHTML = scopeThumbSvg(slide.svg);
        }
        flashUpdated(item);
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

  function formatSlideBadge(slide, idx, total) {
    return slide.hidden ? `Slide ${idx + 1} / ${total} · Oculto` : `Slide ${idx + 1} / ${total}`;
  }

  function renderStage({ preserveScroll = false, prevSlides = [], changedIndices = new Set() } = {}) {
    const prevTop = elViewport.scrollTop;
    const prevLeft = elViewport.scrollLeft;

    if (state.slides.length === 0) {
      if (scrollObserver) {
        scrollObserver.disconnect();
        scrollObserver = null;
      }
      elStage.innerHTML = '';
      updateControls();
      return;
    }

    // In-place fast update for single mode when card already exists
    if (preserveScroll && state.viewMode === 'single') {
      const existingCard = elStage.querySelector('.slide-card');
      const curSlide = state.slides[state.current];
      if (existingCard && curSlide) {
        if (changedIndices.has(state.current) || !prevSlides[state.current] || prevSlides[state.current].svg !== curSlide.svg) {
          existingCard.innerHTML = curSlide.svg;
          flashUpdated(existingCard);
        }
        const singleBadge = elStage.querySelector('.slide-badge');
        if (singleBadge) singleBadge.textContent = formatSlideBadge(curSlide, state.current, state.slides.length);
        applyZoomToCards();
        elViewport.scrollTop = prevTop;
        elViewport.scrollLeft = prevLeft;
        updateControls();
        return;
      }
    }

    // In-place fast update for scroll mode when slide count is unchanged
    if (preserveScroll && state.viewMode === 'scroll') {
      const wraps = elStage.querySelectorAll('.slide-wrap');
      if (wraps.length === state.slides.length) {
        state.slides.forEach((slide, idx) => {
          const wrap = wraps[idx];
          const card = wrap.querySelector('.slide-card');
          const badge = wrap.querySelector('.slide-badge');
          if (badge) badge.textContent = formatSlideBadge(slide, idx, state.slides.length);
          if (card && (changedIndices.has(idx) || !prevSlides[idx] || prevSlides[idx].svg !== slide.svg)) {
            card.innerHTML = slide.svg;
            flashUpdated(card);
          }
        });
        applyZoomToCards();
        elViewport.scrollTop = prevTop;
        elViewport.scrollLeft = prevLeft;
        updateControls();
        return;
      }
    }

    if (scrollObserver) {
      scrollObserver.disconnect();
      scrollObserver = null;
    }

    elStage.innerHTML = '';
    elStage.classList.toggle('scroll-mode', state.viewMode === 'scroll');

    if (state.viewMode === 'single') {
      const wrap = document.createElement('div');
      wrap.className = 'slide-wrap';
      const curSlide = state.slides[state.current];

      const card = document.createElement('div');
      card.className = 'slide-card';
      card.innerHTML = curSlide.svg;

      wrap.appendChild(card);
      if (curSlide.hidden) {
        const badge = document.createElement('div');
        badge.className = 'slide-badge';
        badge.textContent = 'Slide oculto';
        wrap.appendChild(badge);
      }
      elStage.appendChild(wrap);
      applyZoomToCards();
      elViewport.scrollTop = preserveScroll ? prevTop : 0;
      elViewport.scrollLeft = preserveScroll ? prevLeft : 0;
    } else {
      const wraps = [];
      state.slides.forEach((slide, idx) => {
        const wrap = document.createElement('div');
        wrap.className = 'slide-wrap';
        wrap.dataset.index = String(idx);

        const card = document.createElement('div');
        card.className = 'slide-card';
        card.innerHTML = slide.svg;

        const badge = document.createElement('div');
        badge.className = 'slide-badge';
        badge.textContent = formatSlideBadge(slide, idx, state.slides.length);

        wrap.appendChild(card);
        wrap.appendChild(badge);
        elStage.appendChild(wrap);
        wraps.push(wrap);
      });

      applyZoomToCards();

      scrollObserver = new IntersectionObserver(
        (entries) => {
          let best = null;
          for (const e of entries) {
            if (e.isIntersecting && (!best || e.intersectionRatio > best.intersectionRatio)) {
              best = e;
            }
          }
          if (best) {
            const idx = parseInt(best.target.dataset.index, 10);
            if (!Number.isNaN(idx) && idx !== state.current) {
              state.current = idx;
              updateControls();
            }
          }
        },
        { root: elViewport, threshold: [0.35, 0.6] }
      );

      wraps.forEach((w) => scrollObserver.observe(w));

      if (preserveScroll) {
        elViewport.scrollTop = prevTop;
        elViewport.scrollLeft = prevLeft;
      } else {
        const target = wraps[state.current];
        if (target) target.scrollIntoView({ block: 'start' });
      }
    }

    updateControls();
  }

  function goToSlide(idx) {
    if (state.slides.length === 0) return;
    const clamped = Math.max(0, Math.min(state.slides.length - 1, idx));
    state.current = clamped;

    if (state.viewMode === 'single') {
      const curSlide = state.slides[state.current];
      const card = elStage.querySelector('.slide-card');
      if (card) {
        card.innerHTML = curSlide.svg;
        let badge = elStage.querySelector('.slide-badge');
        if (curSlide.hidden) {
          if (!badge) {
            badge = document.createElement('div');
            badge.className = 'slide-badge';
            card.parentElement.appendChild(badge);
          }
          badge.textContent = 'Slide oculto';
        } else if (badge) {
          badge.remove();
        }
        applyZoomToCards();
      } else {
        renderStage();
      }
      elViewport.scrollTop = 0;
    } else {
      const wrap = elStage.querySelector(`.slide-wrap[data-index="${clamped}"]`);
      if (wrap) {
        wrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    }
    updateControls();
  }

  function setManualZoom(newZoom, focalClientPoint = null) {
    state.zoomMode = 'manual';
    state.zoom = Math.max(0.25, Math.min(5.0, Math.round(newZoom * 100) / 100));
    applyZoomToCards(focalClientPoint);
  }

  function adjustManualZoom(deltaFactor, focalClientPoint = null) {
    if (state.zoomMode === 'fit-page') {
      state.zoom = 1.0;
    } else if (state.zoomMode === 'fit-width') {
      const pad = 44;
      const availW = Math.max(200, elViewport.clientWidth - pad);
      const availH = Math.max(150, elViewport.clientHeight - pad);
      const baseFit = Math.min(availW, availH * state.aspectRatio);
      state.zoom = baseFit > 0 ? availW / baseFit : 1.0;
    }
    setManualZoom(state.zoom + deltaFactor, focalClientPoint);
  }

  function closeZoomMenu() {
    zoomMenu.classList.add('hidden');
  }

  btnZoomMenu.addEventListener('click', (e) => {
    e.stopPropagation();
    zoomMenu.classList.toggle('hidden');
  });

  zoomMenu.addEventListener('click', (e) => {
    const btn = e.target.closest('button[data-zoom]');
    if (!btn) return;
    const val = btn.dataset.zoom;
    if (val === 'fit-page') {
      state.zoomMode = 'fit-page';
      state.zoom = 1.0;
      applyZoomToCards();
    } else if (val === 'fit-width') {
      state.zoomMode = 'fit-width';
      applyZoomToCards();
    } else {
      const num = parseFloat(val);
      if (Number.isFinite(num)) setManualZoom(num);
    }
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

  slideInput.addEventListener('change', () => {
    const val = parseInt(slideInput.value, 10);
    if (!Number.isNaN(val)) goToSlide(val - 1);
    else updateControls();
  });

  btnModeSingle.addEventListener('click', () => {
    if (state.viewMode !== 'single') {
      state.viewMode = 'single';
      renderStage();
    }
  });

  btnModeScroll.addEventListener('click', () => {
    if (state.viewMode !== 'scroll') {
      state.viewMode = 'scroll';
      renderStage();
    }
  });

  btnFitPage.addEventListener('click', () => {
    state.zoomMode = 'fit-page';
    state.zoom = 1.0;
    applyZoomToCards();
  });

  btnFitWidth.addEventListener('click', () => {
    state.zoomMode = 'fit-width';
    applyZoomToCards();
  });

  btnZoomOut.addEventListener('click', () => adjustManualZoom(-0.15));
  btnZoomIn.addEventListener('click', () => adjustManualZoom(0.15));

  btnReload.addEventListener('click', () => {
    setLivePill('syncing', 'A recarregar...');
    vscode.postMessage({ type: 'reload' });
  });

  btnRetry.addEventListener('click', () => {
    showLoading('A renderizar slides...');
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

  // Ctrl+Wheel zoom centered around pointer
  elViewport.addEventListener(
    'wheel',
    (e) => {
      if (e.ctrlKey) {
        e.preventDefault();
        adjustManualZoom(e.deltaY < 0 ? 0.12 : -0.12, { x: e.clientX, y: e.clientY });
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

  window.addEventListener('keydown', (e) => {
    if (document.activeElement === slideInput) return;
    if (e.code === 'Space' && !spaceDown && !e.ctrlKey && !e.metaKey) {
      // Allow Space to pan if overflowing horizontally/vertically, else advance slide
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
    if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
      if (state.viewMode === 'single') {
        e.preventDefault();
        goToSlide(state.current + 1);
      }
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      if (state.viewMode === 'single') {
        e.preventDefault();
        goToSlide(state.current - 1);
      }
    } else if (e.key === 'Home') {
      e.preventDefault();
      goToSlide(0);
    } else if (e.key === 'End') {
      e.preventDefault();
      goToSlide(state.slides.length - 1);
    } else if (e.key === '+' || e.key === '=') {
      e.preventDefault();
      adjustManualZoom(0.15);
    } else if (e.key === '-') {
      e.preventDefault();
      adjustManualZoom(-0.15);
    } else if (e.key === '0' || e.key.toLowerCase() === 'f') {
      e.preventDefault();
      state.zoomMode = 'fit-page';
      state.zoom = 1.0;
      applyZoomToCards();
    } else if (e.key.toLowerCase() === 'w') {
      e.preventDefault();
      state.zoomMode = 'fit-width';
      applyZoomToCards();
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
      showLoading(msg.message);
    } else if (msg.type === 'liveStatus') {
      setLivePill(msg.state, msg.text);
    } else if (msg.type === 'error') {
      setLivePill('warn', 'Erro');
      showError(msg.message);
    } else if (msg.type === 'slides') {
      if (typeof msg.fontCss === 'string' && msg.fontCss !== state.lastFontCss && elFonts) {
        elFonts.textContent = msg.fontCss;
        state.lastFontCss = msg.fontCss;
      }

      const prevSlides = state.slides;
      const nextSlides = Array.isArray(msg.slides) ? msg.slides : [];
      const changedIndices = new Set();
      nextSlides.forEach((s, idx) => {
        if (!prevSlides[idx] || prevSlides[idx].svg !== s.svg) {
          changedIndices.add(idx);
        }
      });

      state.slides = nextSlides;
      if (typeof msg.widthPt === 'number' && typeof msg.heightPt === 'number' && msg.heightPt > 0) {
        state.widthPt = msg.widthPt;
        state.heightPt = msg.heightPt;
        state.aspectRatio = msg.widthPt / msg.heightPt;
      }
      state.elapsedMs = typeof msg.elapsedMs === 'number' ? msg.elapsedMs : null;
      if (state.current >= state.slides.length) {
        state.current = Math.max(0, state.slides.length - 1);
      }

      hideOverlay();
      syncSidebar(prevSlides, changedIndices);
      renderStage({
        preserveScroll: !!msg.isLiveUpdate && prevSlides.length > 0,
        prevSlides,
        changedIndices,
      });

      if (msg.isLiveUpdate) {
        setLivePill('updated', 'Atualizado');
      } else {
        setLivePill('watching');
      }
    }
  });

  vscode.postMessage({ type: 'ready' });
})();
