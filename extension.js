'use strict';

const vscode = require('vscode');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { renderPptxToSvgs, getLocalFonts } = require('./lib/pptx_renderer');

function getNonce() {
  return crypto.randomBytes(16).toString('hex');
}

const RETRY_DELAYS_MS = [100, 200, 350, 600, 900];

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
    const webview = webviewPanel.webview;

    const localFonts = getLocalFonts();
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
        return `@font-face { font-family: '${f.family}'; font-weight: ${f.weight}; font-style: ${f.style}; src: url('${fontUri}'); }`;
      })
      .join('\n');

    webview.html = this.getHtml(webview, path.basename(fsPath));

    let disposed = false;
    let hasRenderedOnce = false;
    let lastBufferHash = '';
    let retryTimer = null;
    let reloadTimer = null;
    let activeGeneration = 0;

    const postLiveStatus = (state, text = '') => {
      if (!disposed) {
        webview.postMessage({ type: 'liveStatus', state, text });
      }
    };

    const attemptRender = (gen, attempt, force, isLiveUpdate) => {
      if (disposed || gen !== activeGeneration) return;

      const scheduleRetry = (err) => {
        if (attempt < RETRY_DELAYS_MS.length) {
          if (hasRenderedOnce) postLiveStatus('syncing', 'A sincronizar...');
          retryTimer = setTimeout(
            () => attemptRender(gen, attempt + 1, force, isLiveUpdate),
            RETRY_DELAYS_MS[attempt]
          );
          return true;
        }
        return false;
      };

      try {
        if (!fs.existsSync(fsPath)) {
          if (hasRenderedOnce && scheduleRetry(new Error('File missing during atomic save'))) return;
          throw new Error(`Ficheiro não encontrado: ${fsPath}`);
        }

        const buf = fs.readFileSync(fsPath);
        if (buf.length === 0) {
          if (scheduleRetry(new Error('Empty file during write'))) return;
          throw new Error('Ficheiro vazio (0 bytes).');
        }

        if (fsPath.toLowerCase().endsWith('.ppt')) {
          throw new Error(
            'Este ficheiro está no formato binário legado (.ppt). A renderização direta suporta .pptx (OpenXML). Use "PowerPoint ↗" ou guarde como .pptx.'
          );
        }

        const bufHash = crypto.createHash('sha1').update(buf).digest('hex');
        if (!force && hasRenderedOnce && bufHash === lastBufferHash) {
          postLiveStatus('watching', '');
          return;
        }

        const result = renderPptxToSvgs(buf);
        if (disposed || gen !== activeGeneration) return;

        lastBufferHash = bufHash;
        hasRenderedOnce = true;

        const combinedFontCss = result.embeddedFontCss
          ? `${localFontCss}\n${result.embeddedFontCss}`
          : localFontCss;

        webview.postMessage({
          type: 'slides',
          fileName: path.basename(fsPath),
          widthPt: result.widthPt,
          heightPt: result.heightPt,
          elapsedMs: result.elapsedMs,
          fontCss: combinedFontCss,
          slides: result.slides,
          isLiveUpdate,
        });
      } catch (err) {
        const msg = err && err.message ? err.message : String(err);
        const isTransient =
          err &&
          (err.code === 'EBUSY' ||
            err.code === 'EACCES' ||
            err.code === 'ENOENT' ||
            /EOCD|truncada|invalid zip|Unexpected end/i.test(msg));

        if (isTransient && scheduleRetry(err)) {
          return;
        }

        if (hasRenderedOnce && isLiveUpdate) {
          // Keep existing valid slides visible while signaling non-fatal sync warning
          postLiveStatus('warn', 'Erro temporário ao reler o ficheiro');
          return;
        }

        if (!disposed && gen === activeGeneration) {
          webview.postMessage({ type: 'error', message: msg });
        }
      }
    };

    const triggerRender = ({ force = false, isLiveUpdate = false } = {}) => {
      if (disposed) return;
      if (retryTimer) {
        clearTimeout(retryTimer);
        retryTimer = null;
      }
      activeGeneration += 1;
      attemptRender(activeGeneration, 0, force, isLiveUpdate);
    };

    const msgSub = webview.onDidReceiveMessage(async (msg) => {
      if (!msg || typeof msg !== 'object') return;
      if (msg.type === 'ready') {
        triggerRender({ force: true, isLiveUpdate: false });
      } else if (msg.type === 'reload') {
        triggerRender({ force: true, isLiveUpdate: false });
      } else if (msg.type === 'openExternal') {
        await vscode.env.openExternal(uri);
      } else if (msg.type === 'openUrl' && typeof msg.url === 'string' && /^https?:|^mailto:/i.test(msg.url)) {
        await vscode.env.openExternal(vscode.Uri.parse(msg.url));
      }
    });

    const scheduleReload = () => {
      const autoReload = vscode.workspace.getConfiguration('pptxNativeViewer').get('autoReload', true);
      if (!autoReload || disposed) return;
      if (reloadTimer) clearTimeout(reloadTimer);
      reloadTimer = setTimeout(() => {
        reloadTimer = null;
        if (!disposed) triggerRender({ force: false, isLiveUpdate: true });
      }, 140);
    };

    const dirPath = path.dirname(fsPath);
    const baseName = path.basename(fsPath);
    const pattern = new vscode.RelativePattern(dirPath, baseName);
    const watcher = vscode.workspace.createFileSystemWatcher(pattern);
    const wChange = watcher.onDidChange(scheduleReload);
    const wCreate = watcher.onDidCreate(scheduleReload);
    const wDelete = watcher.onDidDelete(scheduleReload);

    // Fallback directory watcher catches atomic renames & files outside workspace folders
    let fsWatcher = null;
    try {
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
    } catch {
      fsWatcher = null;
    }

    webviewPanel.onDidDispose(() => {
      disposed = true;
      if (reloadTimer) clearTimeout(reloadTimer);
      if (retryTimer) clearTimeout(retryTimer);
      msgSub.dispose();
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
<html lang="pt">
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
      <button id="btnSidebar" class="icon-btn ghost-btn" title="Mostrar/ocultar miniaturas (B)" aria-label="Miniaturas">
        <svg viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.4"><rect x="2" y="2.5" width="12" height="11" rx="1.8"/><line x1="6" y1="2.5" x2="6" y2="13.5"/></svg>
      </button>
      <div class="nav-pill">
        <button id="btnPrev" class="icon-btn ghost-btn" title="Slide anterior (←)" aria-label="Slide anterior">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="9.5 3.5 5 8 9.5 12.5"/></svg>
        </button>
        <div class="slide-counter">
          <input id="slideInput" type="number" min="1" value="1" aria-label="Número do slide" />
          <span id="slideTotal">/ 0</span>
        </div>
        <button id="btnNext" class="icon-btn ghost-btn" title="Próximo slide (→)" aria-label="Próximo slide">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="6.5 3.5 11 8 6.5 12.5"/></svg>
        </button>
      </div>
    </div>

    <div class="group group-center">
      <div class="segmented" role="group" aria-label="Modo de visualização">
        <button id="btnModeSingle" class="active" title="Ver um slide de cada vez">Slide</button>
        <button id="btnModeScroll" title="Ver todos os slides em scroll contínuo">Scroll</button>
      </div>
      <span class="sep"></span>
      <div class="zoom-pill">
        <button id="btnZoomOut" class="icon-btn ghost-btn" title="Reduzir zoom (− / Ctrl+roda)" aria-label="Reduzir zoom">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/></svg>
        </button>
        <div class="zoom-menu-wrap">
          <button id="btnZoomMenu" class="ghost-btn zoom-label" title="Escolher nível de zoom">Página ▾</button>
          <div id="zoomMenu" class="zoom-menu hidden">
            <button data-zoom="fit-page">Ajustar página</button>
            <button data-zoom="fit-width">Ajustar à largura</button>
            <div class="menu-sep"></div>
            <button data-zoom="0.5">50%</button>
            <button data-zoom="0.75">75%</button>
            <button data-zoom="1">100%</button>
            <button data-zoom="1.25">125%</button>
            <button data-zoom="1.5">150%</button>
            <button data-zoom="2">200%</button>
            <button data-zoom="3">300%</button>
          </div>
        </div>
        <button id="btnZoomIn" class="icon-btn ghost-btn" title="Aumentar zoom (+ / Ctrl+roda)" aria-label="Aumentar zoom">
          <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><line x1="3.5" y1="8" x2="12.5" y2="8"/><line x1="8" y1="3.5" x2="8" y2="12.5"/></svg>
        </button>
      </div>
      <button id="btnFitPage" class="icon-btn ghost-btn active" title="Ajustar à página (0 / F)" aria-label="Ajustar à página">
        <svg viewBox="0 0 16 16" width="14.5" height="14.5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="5.5 2.5 2.5 2.5 2.5 5.5"/><polyline points="10.5 2.5 13.5 2.5 13.5 5.5"/><polyline points="5.5 13.5 2.5 13.5 2.5 10.5"/><polyline points="10.5 13.5 13.5 13.5 13.5 10.5"/><rect x="5.2" y="5.5" width="5.6" height="5" rx="0.8"/></svg>
      </button>
    </div>

    <div class="group group-right">
      <div id="liveIndicator" class="live-pill" title="Atualização automática em tempo real ativa">
        <span class="live-dot"></span>
        <span id="liveText">Live</span>
      </div>
      <button id="btnNotes" class="ghost-btn" title="Notas do orador (N)">
        <svg viewBox="0 0 16 16" width="13.5" height="13.5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"><rect x="2.5" y="2.5" width="11" height="11" rx="1.6"/><line x1="5" y1="6" x2="11" y2="6"/><line x1="5" y1="8.7" x2="11" y2="8.7"/><line x1="5" y1="11.3" x2="8.5" y2="11.3"/></svg>
        <span>Notas</span>
        <span id="notesDot" class="notes-dot hidden"></span>
      </button>
      <button id="btnOpenPpt" class="ghost-btn accent-link" title="Abrir ficheiro no Microsoft PowerPoint">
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
          <div id="overlayText" class="overlay-text">A renderizar apresentação...</div>
          <button id="btnRetry" class="retry-btn hidden">Tentar novamente</button>
        </div>
      </main>
      <section id="notesDrawer" class="notes-drawer collapsed" aria-label="Notas do orador">
        <div class="notes-header">
          <span>Notas do orador — Slide <strong id="notesSlideNum">1</strong></span>
          <button id="btnCloseNotes" class="icon-btn" title="Fechar notas (N)" aria-label="Fechar notas">✕</button>
        </div>
        <div id="notesBody" class="notes-body"></div>
      </section>
    </div>
  </div>

  <script nonce="${nonce}" src="${jsUri}"></script>
</body>
</html>`;
  }
}

function activate(context) {
  const provider = new PptxNativeViewerProvider(context);
  context.subscriptions.push(
    vscode.window.registerCustomEditorProvider('pptxNativeViewer.editor', provider, {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false,
    })
  );

  context.subscriptions.push(
    vscode.commands.registerCommand('pptxNativeViewer.openInPowerPoint', async (uri) => {
      const target = uri || (vscode.window.activeTextEditor && vscode.window.activeTextEditor.document.uri);
      if (target) {
        await vscode.env.openExternal(target);
      }
    })
  );
}

function deactivate() {}

module.exports = { activate, deactivate };
