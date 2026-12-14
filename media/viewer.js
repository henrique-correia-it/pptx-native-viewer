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
  const notesDot = document.getElementById('notesDot');
  const notesDrawer = document.getElementById('notesDrawer');
  const notesSlideNum = document.getElementById('notesSlideNum');
  const notesBody = document.getElementById('notesBody');
  const btnCloseNotes = document.getElementById('btnCloseNotes');
  const btnOpenPpt = document.getElementById('btnOpenPpt');

  const state = {
    slides: [],
    current: 0,
    zoomMode: 'fit-page',
    zoom: 1.0,
    widthPt: 960,
    heightPt: 540,
    aspectRatio: 16 / 9,
    sidebarOpen: true,
    notesOpen: false,
    lastFontCss: '',
  };

  let spaceDown = false;
  let panState = null;
  let wheelLockUntil = 0;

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

    if (state.zoomMode === 'fit-page') {
      zoomValue.textContent = 'Ajustar';
    } else if (state.zoomMode === 'fit-width') {
      zoomValue.textContent = 'Largura';
    } else {
      zoomValue.textContent = `${Math.round(state.zoom * 100)}%`;
    }

    const menuItems = zoomMenu.querySelectorAll('button[data-zoom]');
    menuItems.forEach((item) => {
      const z = item.dataset.zoom;
      const isSelected =
        (state.zoomMode === 'fit-page' && z === 'fit-page') ||
        (state.zoomMode === 'fit-width' && z === 'fit-width') ||
        (state.zoomMode === 'manual' && Math.abs(parseFloat(z) - state.zoom) < 0.01);
      item.classList.toggle('selected', isSelected);
    });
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
          existingCard.innerHTML = curSlide.svg;
          flashUpdated(existingCard);
        }
        let badge = elStage.querySelector('.slide-badge');
        if (curSlide.hidden) {
          if (!badge) {
            badge = document.createElement('div');
            badge.className = 'slide-badge';
            existingCard.parentElement.appendChild(badge);
          }
          badge.textContent = 'Slide oculto';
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
    elViewport.scrollLeft = 0;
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
    btnZoomMenu.classList.remove('open');
  }

  btnZoomMenu.addEventListener('click', (e) => {
    e.stopPropagation();
    const isHidden = zoomMenu.classList.toggle('hidden');
    btnZoomMenu.classList.toggle('open', !isHidden);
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

  btnZoomOut.addEventListener('click', () => adjustManualZoom(-0.15));
  btnZoomIn.addEventListener('click', () => adjustManualZoom(0.15));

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

  // Ctrl+Wheel zooms around pointer; plain vertical wheel switches 1 slide at a time (or pans when zoomed past boundary)
  elViewport.addEventListener(
    'wheel',
    (e) => {
      if (e.ctrlKey) {
        e.preventDefault();
        adjustManualZoom(e.deltaY < 0 ? 0.12 : -0.12, { x: e.clientX, y: e.clientY });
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
          if (now >= wheelLockUntil) {
            wheelLockUntil = now + 240;
            goToSlide(state.current + (goingNext ? 1 : -1));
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

  window.addEventListener('keydown', (e) => {
    if (document.activeElement === slideInput) return;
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
    } else if (msg.type === 'error') {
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
    }
  });

  vscode.postMessage({ type: 'ready' });
})();
