'use strict';

const vscode = require('vscode');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { getLocalFonts, cssString } = require('./lib/fonts');
const I18n = require('./media/i18n');

function getNonce() {
  return crypto.randomBytes(16).toString('hex');
}

// Fast retries while PowerPoint / a script is still writing the file (atomic saves, partial ZIPs, locks)
const RETRY_DELAYS_MS = [50, 120, 250, 500, 900, 1500];
const RELOAD_DEBOUNCE_MS = 45;
const POLL_INTERVAL_MS = 1500;
const WORKER_IDLE_MS = 5 * 60 * 1000;
const TRANSIENT_CODES = new Set(['EBUSY', 'EACCES', 'EPERM', 'ENOENT', 'EMPTY']);

let localFontsCache = null;
function getLocalFontsCached() {
  if (!localFontsCache) {
    try {
      localFontsCache = getLocalFonts();
    } catch {
      localFontsCache = [];
    }
  }
  return localFontsCache;
}

/**
 * One worker thread shared by every open presentation, started as soon as the extension activates so it is
 * already warm when the first deck is opened. Falls back to in-process rendering if workers are unavailable.
 * Requests are processed in order and every result is handed back (never dropped), which keeps each
 * document's delta-delivery state in sync with its webview.
 */
class RenderPool {
  constructor() {
    this.worker = null;
    this.pending = new Map();
    this.seq = 0;
    this.workerDocs = new Set();
    this.openDocs = new Set();
    this.localDocs = new Map();
    this.workerFailed = false;
    this.idleTimer = null;
  }

  warm() {
    this._ensureWorker();
  }

  _ensureWorker() {
    if (this.worker || this.workerFailed) return;
    try {
      const { Worker } = require('worker_threads');
      const w = new Worker(path.join(__dirname, 'lib', 'render_worker.js'));
      w.on('message', (msg) => {
        const p = this.pending.get(msg.id);
        if (!p) return;
        if (msg.ok && msg.partial) {
          if (p.onPartial) p.onPartial(msg.result);
          return;
        }
        this.pending.delete(msg.id);
        if (msg.ok) p.resolve(msg.result);
        else {
          const err = new Error(msg.error.message);
          err.code = msg.error.code;
          p.reject(err);
        }
      });
      const failAll = (reason) => {
        if (this.worker !== w) return;
        this.worker = null;
        this.workerDocs.clear();
        for (const p of this.pending.values()) {
          const err = new Error(reason);
          err.code = 'EWORKER';
          p.reject(err);
        }
        this.pending.clear();
      };
      w.on('error', (err) => failAll(I18n.t(currentLang(), 'renderFailed', { message: err && err.message ? err.message : String(err) })));
      w.on('exit', (code) => failAll(`Processo de renderização terminou (código ${code}).`));
      // Must come after the listeners (adding a 'message' listener re-refs the port): never keep the host alive
      w.unref();
      this.worker = w;
    } catch {
      this.workerFailed = true;
    }
  }

  open(docId) {
    this.openDocs.add(docId);
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
    this._ensureWorker();
  }

  /**
   * @param {string} docId
   * @param {{ fsPath: string, force?: boolean, resetDelivery?: boolean, progressive?: boolean }} req
   * @param {(partial: object) => void} [onPartial] receives the first-slide result of a progressive render
   * @returns {Promise<object>}
   */
  render(docId, req, onPartial) {
    this._ensureWorker();
    if (!this.worker) {
      let local = this.localDocs.get(docId);
      if (!local) {
        const { DocumentRenderer } = require('./lib/render_core');
        local = new DocumentRenderer();
        this.localDocs.set(docId, local);
      }
      return local.renderFile({ fsPath: req.fsPath, bytes: req.bytes, force: req.force, resetDelivery: req.resetDelivery });
    }
    const id = ++this.seq;
    // A (re)started worker knows nothing about what this document's webview already holds
    const fresh = !this.workerDocs.has(docId);
    this.workerDocs.add(docId);
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject, onPartial });
      this.worker.postMessage({ ...req, op: 'render', id, docId, resetDelivery: req.resetDelivery || fresh });
    });
  }

  close(docId) {
    this.openDocs.delete(docId);
    this.localDocs.delete(docId);
    this.workerDocs.delete(docId);
    if (this.worker) this.worker.postMessage({ op: 'close', docId });
    this.scheduleIdleShutdown();
  }

  /** Keep the warm worker around for a while in case a deck is opened soon, then free it. */
  scheduleIdleShutdown() {
    if (!this.openDocs.size && !this.idleTimer) {
      this.idleTimer = setTimeout(() => {
        this.idleTimer = null;
        if (!this.openDocs.size) this.dispose();
      }, WORKER_IDLE_MS);
      if (this.idleTimer.unref) this.idleTimer.unref();
    }
  }

  dispose() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = null;
    const w = this.worker;
    this.worker = null;
    this.workerDocs.clear();
    this.pending.clear();
    if (w) w.terminate().catch(() => {});
  }
}

const renderPool = new RenderPool();

/** Every open viewer, so the slide show commands can reach the one in the active tab. */
const openPanels = new Set();

/**
 * Full-screen slide show. VS Code webviews cannot use the browser Fullscreen API, so:
 *  - the window itself is switched to full screen (View: Toggle Full Screen) when the webview reports it is
 *    not already, and switched back afterwards; the webview re-checks once the window has settled;
 *  - Zen Mode hides tabs, centring and every bar (its own full-screen switch is turned off: we handle that).
 * The user's Zen Mode settings are changed only for the duration of the show and restored afterwards
 * (also after a crash, on next start).
 */
const ZEN_OVERRIDES = [
  ['fullScreen', false],
  ['centerLayout', false],
  ['showTabs', 'none'],
  ['hideTabs', true],
  ['hideStatusBar', true],
  ['hideActivityBar', true],
  ['hideLineNumbers', true],
];

class FullScreenShow {
  constructor() {
    this.context = null;
    this.active = false;
    this.maximized = false;
    this.windowToggled = false;
    this.busy = Promise.resolve();
  }

  init(context) {
    this.context = context;
    const pending = context.globalState.get('pptxNativeViewer.zenRestore');
    if (pending) this.busy = this.busy.then(() => this._restore(pending));
  }

  /** @param {boolean} windowFullScreen whether the VS Code window already fills the screen */
  enter(windowFullScreen) {
    this.busy = this.busy.then(() => this._enter(windowFullScreen)).catch(() => {});
    return this.busy;
  }

  /** Second look from the webview once the layout settled: make sure the window really is full screen. */
  verify(windowFullScreen) {
    this.busy = this.busy
      .then(async () => {
        if (this.active && !windowFullScreen && !this.windowToggled) {
          await vscode.commands.executeCommand('workbench.action.toggleFullScreen');
          this.windowToggled = true;
        }
      })
      .catch(() => {});
    return this.busy;
  }

  exit() {
    this.busy = this.busy.then(() => this._exit()).catch(() => {});
    return this.busy;
  }

  async _enter(windowFullScreen) {
    if (this.active) return;
    this.active = true;
    this.windowToggled = false;
    const zen = vscode.workspace.getConfiguration('zenMode');
    const saved = {};
    for (const [key, value] of ZEN_OVERRIDES) {
      const info = zen.inspect(key);
      if (!info || info.defaultValue === undefined) continue; // setting unknown to this VS Code version
      saved[key] = info.globalValue === undefined ? null : info.globalValue;
      if (info.globalValue !== value) {
        try {
          await zen.update(key, value, vscode.ConfigurationTarget.Global);
        } catch {
          // read-only settings: Zen Mode still hides most of the window
        }
      }
    }
    if (this.context) await this.context.globalState.update('pptxNativeViewer.zenRestore', saved);
    this.maximized = false;
    if (vscode.window.tabGroups && vscode.window.tabGroups.all.length > 1) {
      try {
        await vscode.commands.executeCommand('workbench.action.toggleMaximizeEditorGroup');
        this.maximized = true;
      } catch {
        // older VS Code: the other editor groups stay visible
      }
    }
    await vscode.commands.executeCommand('workbench.action.toggleZenMode');
    if (!windowFullScreen) {
      await vscode.commands.executeCommand('workbench.action.toggleFullScreen');
      this.windowToggled = true;
    }
  }

  async _exit() {
    if (!this.active) return;
    this.active = false;
    if (this.windowToggled) {
      this.windowToggled = false;
      await vscode.commands.executeCommand('workbench.action.toggleFullScreen');
    }
    await vscode.commands.executeCommand('workbench.action.toggleZenMode');
    if (this.maximized) {
      this.maximized = false;
      try {
        await vscode.commands.executeCommand('workbench.action.toggleMaximizeEditorGroup');
      } catch {
        // ignore
      }
    }
    const saved = this.context && this.context.globalState.get('pptxNativeViewer.zenRestore');
    if (saved) await this._restore(saved);
  }

  async _restore(saved) {
    const zen = vscode.workspace.getConfiguration('zenMode');
    for (const [key, value] of Object.entries(saved || {})) {
      try {
        await zen.update(key, value === null ? undefined : value, vscode.ConfigurationTarget.Global);
      } catch {
        // ignore
      }
    }
    if (this.context) await this.context.globalState.update('pptxNativeViewer.zenRestore', undefined);
  }
}

const fullScreen = new FullScreenShow();
let docSeq = 0;

class PptxNativeViewerProvider {
  constructor(context) {
    this.context = context;
  }

  openCustomDocument(uri) {
    return { uri, dispose() {} };
  }

  async resolveCustomEditor(document, webviewPanel) {
    const uri = document.uri;
    const fsPath = uri.fsPath;
    // Anything but a plain file (e.g. git:/ on the left side of a diff, remote file systems) is read through
    // VS Code: reading fsPath from disk would show the working copy on both sides of a diff
    const isLocalFile = uri.scheme === 'file';
    const webview = webviewPanel.webview;

    const localFonts = getLocalFontsCached();
    const fontDirs = Array.from(new Set(localFonts.map((f) => path.dirname(f.filePath))));

    webview.options = {
      enableScripts: true,
      localResourceRoots: [
        this.context.extensionUri,
        ...fontDirs.map((dir) => vscode.Uri.file(dir)),
      ],
    };

    const localFontCss = localFonts
      .map((f) => {
        const fontUri = webview.asWebviewUri(vscode.Uri.file(f.filePath)).toString();
        return `@font-face { font-family: '${cssString(f.family)}'; font-weight: ${Number(f.weight) || 400}; font-style: ${f.style === 'italic' ? 'italic' : 'normal'}; src: url('${fontUri.replace(/'/g, '%27')}'); }`;
      })
      .join('\n');

    webview.html = this.getHtml(webview, path.basename(fsPath));
    const panelEntry = { panel: webviewPanel, post: (m) => post(m), presenting: false };
    openPanels.add(panelEntry);

    const docId = `d${++docSeq}`;
    renderPool.open(docId);
    const config = () => vscode.workspace.getConfiguration('pptxNativeViewer');

    // Rendering starts right away, in parallel with the webview booting; messages wait until it is ready
    let webviewReady = false;
    let outbox = [];
    let fontCssPending = true;
    const post = (msg) => {
      if (msg.type === 'slides' && fontCssPending) {
        msg.localFontCss = localFontCss;
        fontCssPending = false;
      }
      if (webviewReady) webview.postMessage(msg);
      else outbox.push(msg);
    };
    const slidesMessage = (result, isLiveUpdate) => ({
      type: 'slides',
      fileName: path.basename(fsPath),
      widthPt: result.widthPt,
      heightPt: result.heightPt,
      slides: result.slides,
      mediaInUse: result.mediaInUse,
      newMedia: result.newMedia,
      fonts: result.fonts,
      newFonts: result.newFonts,
      partial: !!result.partial,
      isLiveUpdate: !!isLiveUpdate,
      followEditedSlide: config().get('followEditedSlide', true),
      stats: result.stats,
    });

    let disposed = false;
    let hasRenderedOnce = false;
    let lastStat = null;
    let inFlight = false;
    let queued = null;
    let retryTimer = null;
    let reloadTimer = null;
    let pollTimer = null;
    let needsReset = true;

    const mergeOpts = (a, b) => ({
      force: !!(a && a.force) || !!(b && b.force),
      isLiveUpdate: !!(a ? a.isLiveUpdate : true) && !!(b ? b.isLiveUpdate : true),
      attempt: 0,
    });

    const request = (opts) => {
      if (disposed) return;
      if (retryTimer) {
        clearTimeout(retryTimer);
        retryTimer = null;
      }
      if (inFlight) {
        queued = mergeOpts(queued, opts);
        return;
      }
      run(opts);
    };

    const run = async (opts) => {
      inFlight = true;
      const attempt = opts.attempt || 0;
      let retryOpts = null;
      try {
        const resetDelivery = needsReset;
        needsReset = false;
        if (resetDelivery) fontCssPending = true;
        // Full (re)loads paint the first slide first, then stream the rest of the deck
        const progressive = resetDelivery && !opts.isLiveUpdate;
        const result = await renderPool.render(
          docId,
          {
            fsPath,
            bytes: isLocalFile ? undefined : await vscode.workspace.fs.readFile(uri),
            force: opts.force || resetDelivery,
            resetDelivery,
            progressive,
          },
          (partial) => {
            if (disposed) return;
            hasRenderedOnce = true;
            post(slidesMessage(partial, false));
          }
        );
        if (disposed) return;
        lastStat = result.stat;
        if (!result.unchanged) {
          hasRenderedOnce = true;
          post(slidesMessage(result, opts.isLiveUpdate));
        }
      } catch (err) {
        if (disposed) return;
        const msg = err && err.message ? err.message : String(err);
        const transient =
          (err && (TRANSIENT_CODES.has(err.code) || err.code === 'EWORKER')) ||
          /EOCD|truncated|truncada|invalid zip|Unexpected end|unexpected end of file|incorrect header|invalid (block|distance|stored)/i.test(msg);
        if (err && err.code === 'EWORKER') needsReset = true;

        if (transient && attempt < RETRY_DELAYS_MS.length) {
          retryOpts = { ...opts, attempt: attempt + 1, delay: RETRY_DELAYS_MS[attempt] };
        } else if (!(hasRenderedOnce && opts.isLiveUpdate)) {
          // Keep showing the last good render during live edits; only surface errors otherwise
          post({ type: 'error', message: msg });
        }
      } finally {
        inFlight = false;
      }
      if (disposed) return;
      if (queued) {
        const next = queued;
        queued = null;
        run(next);
      } else if (retryOpts) {
        retryTimer = setTimeout(() => {
          retryTimer = null;
          if (!inFlight) run(retryOpts);
          else queued = mergeOpts(queued, retryOpts);
        }, retryOpts.delay);
      }
    };

    const scheduleReload = () => {
      if (!isLocalFile || !config().get('autoReload', true) || disposed) return;
      if (reloadTimer) clearTimeout(reloadTimer);
      reloadTimer = setTimeout(() => {
        reloadTimer = null;
        request({ force: false, isLiveUpdate: true });
      }, RELOAD_DEBOUNCE_MS);
    };

    // Cheap safety net for missed watcher events (OneDrive / network drives / WSL, hidden tabs)
    const checkStat = async () => {
      if (disposed || !hasRenderedOnce || !config().get('autoReload', true)) return;
      try {
        const st = await fs.promises.stat(fsPath);
        if (!lastStat || st.size !== lastStat.size || st.mtimeMs !== lastStat.mtimeMs) scheduleReload();
      } catch {
        // file temporarily missing during an atomic save: the watcher / next poll will catch up
      }
    };

    const updatePolling = () => {
      const want = isLocalFile && !disposed && webviewPanel.visible && config().get('autoReload', true);
      if (want && !pollTimer) pollTimer = setInterval(checkStat, POLL_INTERVAL_MS);
      else if (!want && pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
      }
    };

    const msgSub = webview.onDidReceiveMessage(async (msg) => {
      if (!msg || typeof msg !== 'object') return;
      if (msg.type === 'ready') {
        if (!webviewReady) {
          // First boot: the render started at open time; hand over whatever is already done
          webviewReady = true;
          const queuedMsgs = outbox;
          outbox = [];
          for (const m of queuedMsgs) webview.postMessage(m);
        } else {
          // The webview was reloaded and holds nothing anymore: deliver everything again
          needsReset = true;
          request({ force: true, isLiveUpdate: false });
        }
      } else if (msg.type === 'setLanguage' && typeof msg.language === 'string') {
        const allowed = ['auto', ...I18n.LANGUAGES.map((l) => l.code)];
        if (allowed.includes(msg.language)) {
          try {
            await config().update('language', msg.language, vscode.ConfigurationTarget.Global);
          } catch {
            // settings not writable: the webview already switched for this session
          }
        }
      } else if (msg.type === 'presentation') {
        const active = !!msg.active;
        if (active === panelEntry.presenting) return;
        panelEntry.presenting = active;
        if (active) await fullScreen.enter(!!msg.windowFullScreen);
        else await fullScreen.exit();
      } else if (msg.type === 'presentationCheck') {
        if (panelEntry.presenting) await fullScreen.verify(!!msg.windowFullScreen);
      } else if (msg.type === 'reload') {
        needsReset = true;
        request({ force: true, isLiveUpdate: false });
      } else if (msg.type === 'openExternal') {
        await vscode.env.openExternal(uri);
      } else if (msg.type === 'openUrl' && typeof msg.url === 'string' && /^(https?:|mailto:)/i.test(msg.url)) {
        await vscode.env.openExternal(vscode.Uri.parse(msg.url));
      }
    });

    const viewStateSub = webviewPanel.onDidChangeViewState(() => {
      // Switching away from a running slide show ends it (and gives the window back). Layout changes while
      // entering full screen can report the panel hidden for an instant: only act if it stays hidden.
      if (panelEntry.presenting && !webviewPanel.visible) {
        setTimeout(() => {
          if (disposed || !panelEntry.presenting || webviewPanel.visible) return;
          panelEntry.presenting = false;
          post({ type: 'endShow' });
          fullScreen.exit();
        }, 400);
      }
      updatePolling();
      if (webviewPanel.visible) checkStat();
    });
    const configSub = vscode.workspace.onDidChangeConfiguration((e) => {
      if (e.affectsConfiguration('pptxNativeViewer')) updatePolling();
      if (e.affectsConfiguration('pptxNativeViewer.language')) {
        const setting = getLanguageSetting();
        post({ type: 'language', setting, lang: I18n.resolve(setting, vscode.env.language) });
      }
    });
    updatePolling();
    request({ force: true, isLiveUpdate: false });

    const dirPath = path.dirname(fsPath);
    const baseName = path.basename(fsPath);
    const pattern = new vscode.RelativePattern(vscode.Uri.file(dirPath), baseName);
    const noop = { dispose() {} };
    const watcher = isLocalFile ? vscode.workspace.createFileSystemWatcher(pattern) : noop;
    const wChange = isLocalFile ? watcher.onDidChange(scheduleReload) : noop;
    const wCreate = isLocalFile ? watcher.onDidCreate(scheduleReload) : noop;
    const wDelete = isLocalFile ? watcher.onDidDelete(scheduleReload) : noop;

    // Fallback directory watcher catches atomic renames & files outside workspace folders
    let fsWatcher = null;
    try {
      if (!isLocalFile) throw new Error('not a local file');
      fsWatcher = fs.watch(dirPath, { persistent: false }, (_eventType, changedFile) => {
        if (!changedFile) {
          scheduleReload();
          return;
        }
        const match =
          process.platform === 'win32'
            ? String(changedFile).toLowerCase() === baseName.toLowerCase()
            : String(changedFile) === baseName;
        if (match) scheduleReload();
      });
      fsWatcher.on('error', () => {});
    } catch {
      fsWatcher = null;
    }

    webviewPanel.onDidDispose(() => {
      disposed = true;
      openPanels.delete(panelEntry);
      if (panelEntry.presenting) fullScreen.exit();
      if (reloadTimer) clearTimeout(reloadTimer);
      if (retryTimer) clearTimeout(retryTimer);
      if (pollTimer) clearInterval(pollTimer);
      renderPool.close(docId);
      msgSub.dispose();
      viewStateSub.dispose();
      configSub.dispose();
      wChange.dispose();
      wCreate.dispose();
      wDelete.dispose();
      watcher.dispose();
      if (fsWatcher) {
        try {
          fsWatcher.close();
        } catch {
          // ignore
        }
      }
    });
  }

  getHtml(webview, fileName) {
    const nonce = getNonce();
    const cssUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'viewer.css'));
    const jsUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'viewer.js'));
    const i18nUri = webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, 'media', 'i18n.js'));
    const langSetting = getLanguageSetting();
    const lang = I18n.resolve(langSetting, vscode.env.language);
    const vscodeLang = I18n.fromLocale(vscode.env.language);
    const csp = [
      `default-src 'none'`,
      `img-src ${webview.cspSource} data: blob:`,
      `font-src ${webview.cspSource} data:`,
      `style-src ${webview.cspSource} 'unsafe-inline'`,
      `script-src 'nonce-${nonce}'`,
    ].join('; ');

    const safeTitle = fileName.replace(/[&<>"']/g, (c) => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;',
    }[c]));

    return `<!DOCTYPE html>
<html lang="${lang}" data-lang="${lang}" data-lang-setting="${langSetting}" data-vscode-lang="${vscodeLang}">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="${csp}" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>${safeTitle}</title>
  <link rel="stylesheet" href="${cssUri}" />
  <style id="pptx-fonts"></style>
</head>
<body>
  <header class="toolbar">
    <div class="group group-left">
      <button id="btnSidebar" class="icon-btn ghost-btn" data-i18n-title="sidebarTip" data-i18n-aria="sidebarAria">
        <svg viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2" y="2.5" width="12" height="11" rx="1.8"/><line x1="6" y1="2.5" x2="6" y2="13.5"/></svg>
      </button>
      <div class="nav-pill">
        <button id="btnPrev" class="icon-btn ghost-btn" data-i18n-title="prevTip" data-i18n-aria="prevAria">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="9.5 3.5 5 8 9.5 12.5"/></svg>
        </button>
        <label class="slide-counter" for="slideInput">
          <input id="slideInput" type="number" min="1" value="1" inputmode="numeric" data-i18n-aria="slideNumberAria" />
          <span class="counter-sep" aria-hidden="true"></span>
          <span id="slideTotal" class="counter-total">0</span>
        </label>
        <button id="btnNext" class="icon-btn ghost-btn" data-i18n-title="nextTip" data-i18n-aria="nextAria">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="6.5 3.5 11 8 6.5 12.5"/></svg>
        </button>
      </div>
    </div>

    <div class="group group-center">
      <div class="zoom-control">
        <button id="btnZoomOut" class="icon-btn ghost-btn" data-i18n-title="zoomOutTip" data-i18n-aria="zoomOutAria">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/></svg>
        </button>
        <div class="zoom-menu-wrap">
          <button id="btnZoomMenu" class="ghost-btn zoom-trigger" data-i18n-title="zoomMenuTip">
            <span id="zoomValue">100%</span>
            <svg class="chev" viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 4.5 6 7.5 9 4.5"/></svg>
          </button>
          <div id="zoomMenu" class="zoom-menu hidden">
            <button data-zoom="0.5"><span>50%</span></button>
            <button data-zoom="0.75"><span>75%</span></button>
            <button data-zoom="1"><span>100%</span></button>
            <button data-zoom="1.25"><span>125%</span></button>
            <button data-zoom="1.5"><span>150%</span></button>
            <button data-zoom="2"><span>200%</span></button>
            <button data-zoom="3"><span>300%</span></button>
          </div>
        </div>
        <button id="btnZoomIn" class="icon-btn ghost-btn" data-i18n-title="zoomInTip" data-i18n-aria="zoomInAria">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/><line x1="8" y1="3.5" x2="8" y2="12.5"/></svg>
        </button>
      </div>
    </div>

    <div class="group group-right">
      <div class="lang-wrap">
        <button id="btnLang" class="ghost-btn lang-trigger" data-i18n-title="language" aria-haspopup="listbox" aria-expanded="false">
          <svg class="globe" viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"><circle cx="8" cy="8" r="6"/><ellipse cx="8" cy="8" rx="2.6" ry="6"/><line x1="2" y1="8" x2="14" y2="8"/></svg>
          <span id="langCurrent" class="lang-current">EN</span>
          <svg class="chev" viewBox="0 0 12 12" width="10" height="10" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 4.5 6 7.5 9 4.5"/></svg>
        </button>
        <div id="langMenu" class="lang-menu hidden" role="listbox"></div>
      </div>
      <button id="btnPresent" class="ghost-btn present-btn" data-i18n-title="presentTip">
        <span class="present-icon" aria-hidden="true"><svg viewBox="0 0 10 10" width="7" height="7" fill="currentColor"><path d="M2 1.2v7.6c0 .4.45.65.8.43l5.9-3.8a.5.5 0 0 0 0-.86L2.8.77C2.45.55 2 .8 2 1.2z"/></svg></span>
        <span data-i18n="presentButton"></span>
      </button>
      <button id="btnNotes" class="ghost-btn" data-i18n-title="notesButtonTip">
        <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><rect x="2.5" y="2.5" width="11" height="11" rx="1.6"/><line x1="5" y1="6" x2="11" y2="6"/><line x1="5" y1="8.7" x2="11" y2="8.7"/><line x1="5" y1="11.3" x2="8.5" y2="11.3"/></svg>
        <span data-i18n="notesButton"></span>
      </button>
      <button id="btnOpenPpt" class="ghost-btn accent-link" data-i18n-title="openPptTip">
        <span>PowerPoint</span>
        <svg viewBox="0 0 16 16" width="12.5" height="12.5" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><line x1="4.5" y1="11.5" x2="11.5" y2="4.5"/><polyline points="6 4.5 11.5 4.5 11.5 10"/></svg>
      </button>
    </div>
  </header>

  <div class="workspace">
    <aside id="sidebar" class="sidebar"></aside>
    <div class="main-col">
      <main id="viewport" class="viewport" tabindex="0">
        <div id="stage" class="stage"></div>
        <div id="overlay" class="overlay">
          <div class="spinner"></div>
          <div id="overlayText" class="overlay-text" data-i18n="loadingDeck"></div>
          <button id="btnRetry" class="retry-btn hidden" data-i18n="retry"></button>
        </div>
      </main>
      <section id="notesDrawer" class="notes-drawer collapsed" data-i18n-aria="notesAria">
        <div class="notes-header">
          <span id="notesTitle"></span>
          <button id="btnCloseNotes" class="icon-btn" data-i18n-title="closeNotesTip" data-i18n-aria="closeNotesAria">✕</button>
        </div>
        <div id="notesBody" class="notes-body"></div>
      </section>
    </div>
  </div>

  <div id="presenter" class="presenter hidden" tabindex="-1">
    <div id="presStage" class="pres-stage"></div>
    <div id="presCurtain" class="pres-curtain hidden"></div>
    <div id="presEnd" class="pres-end hidden" data-i18n="endOfShow"></div>
    <div id="presBar" class="pres-bar">
      <button id="presPrev" data-i18n-title="prevTip" data-i18n-aria="prevAria">
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><polyline points="9.5 3.5 5 8 9.5 12.5"/></svg>
      </button>
      <span id="presCount" class="pres-count"></span>
      <button id="presNext" data-i18n-title="nextTip" data-i18n-aria="nextAria">
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><polyline points="6.5 3.5 11 8 6.5 12.5"/></svg>
      </button>
      <span class="pres-sep"></span>
      <button id="presExit" data-i18n-title="exitShowTip" data-i18n-aria="exitShowTip">
        <svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"><line x1="4" y1="4" x2="12" y2="12"/><line x1="12" y1="4" x2="4" y2="12"/></svg>
      </button>
    </div>
  </div>

  <script nonce="${nonce}" src="${i18nUri}"></script>
  <script nonce="${nonce}" src="${jsUri}"></script>
</body>
</html>`;
  }
}

function activate(context) {
  // Start the render worker immediately so it is warm by the time the first deck is resolved
  renderPool.warm();
  renderPool.scheduleIdleShutdown();
  context.subscriptions.push({ dispose: () => renderPool.dispose() });
  const provider = new PptxNativeViewerProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider('pptxNativeViewer.editor', provider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false,
    })
  );

  fullScreen.init(context);
  const startShow = (from) => {
    const entry = [...openPanels].find((e) => e.panel.active) || [...openPanels].find((e) => e.panel.visible);
    if (entry) entry.post({ type: 'startShow', from });
    else vscode.window.showInformationMessage(I18n.t(currentLang(), 'openFirst'));
  };
  context.subscriptions.push(
    vscode.commands.registerCommand('pptxNativeViewer.startSlideShow', () => startShow('beginning')),
    vscode.commands.registerCommand('pptxNativeViewer.startSlideShowFromCurrent', () => startShow('current'))
  );

  context.subscriptions.push(
    vscode.commands.registerCommand('pptxNativeViewer.openInPowerPoint', async (uri) => {
      const target = uri instanceof vscode.Uri ? uri : getActivePresentationUri();
      if (target) {
        await vscode.env.openExternal(target);
      } else {
        vscode.window.showInformationMessage(I18n.t(currentLang(), 'openFirst'));
      }
    })
  );
}

function getLanguageSetting() {
  return vscode.workspace.getConfiguration('pptxNativeViewer').get('language', 'auto');
}

/** UI language currently in effect: the user's setting, else the VS Code display language, else English. */
function currentLang() {
  return I18n.resolve(getLanguageSetting(), vscode.env.language);
}

/** URI of the presentation in the active tab (custom editors are not text editors). */
function getActivePresentationUri() {
  const tab = vscode.window.tabGroups && vscode.window.tabGroups.activeTabGroup.activeTab;
  const input = tab && tab.input;
  if (input && input.uri instanceof vscode.Uri && /\.pptx$/i.test(input.uri.fsPath)) return input.uri;
  const editor = vscode.window.activeTextEditor;
  return editor ? editor.document.uri : null;
}

function deactivate() {}

module.exports = { activate, deactivate };
