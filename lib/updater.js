'use strict';

/**
 * Self-updater: every push to main publishes a GitHub Release with the .vsix (see
 * .github/workflows/release.yml). This checks the latest release and installs it in place, so the
 * extension stays current without the VS Code Marketplace.
 */
const https = require('https');
const fs = require('fs');
const path = require('path');

const REPO = 'henrique-correia-it/pptx-native-viewer';
const CHECK_INTERVAL_MS = 30 * 60 * 1000;
const MIN_GAP_MS = 5 * 60 * 1000; // across windows: don't hit GitHub more often than this
const ALLOWED_HOSTS = /^(api\.github\.com|github\.com|objects\.githubusercontent\.com|release-assets\.githubusercontent\.com)$/;

function request(url, { json = false, redirects = 5 } = {}) {
  return new Promise((resolve, reject) => {
    const u = new URL(url);
    if (u.protocol !== 'https:' || !ALLOWED_HOSTS.test(u.hostname)) {
      reject(new Error(`Blocked update URL: ${u.hostname}`));
      return;
    }
    const req = https.get(
      u,
      {
        headers: {
          'User-Agent': 'pptx-native-viewer-updater',
          Accept: json ? 'application/vnd.github+json' : 'application/octet-stream',
        },
        timeout: 20000,
      },
      (res) => {
        if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location && redirects > 0) {
          res.resume();
          resolve(request(new URL(res.headers.location, u).toString(), { json, redirects: redirects - 1 }));
          return;
        }
        if (res.statusCode !== 200) {
          res.resume();
          reject(new Error(`HTTP ${res.statusCode} for ${u.hostname}${u.pathname}`));
          return;
        }
        const chunks = [];
        res.on('data', (c) => chunks.push(c));
        res.on('end', () => {
          const buf = Buffer.concat(chunks);
          try {
            resolve(json ? JSON.parse(buf.toString('utf8')) : buf);
          } catch (err) {
            reject(err);
          }
        });
        res.on('error', reject);
      }
    );
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.on('error', reject);
  });
}

function compareVersions(a, b) {
  const pa = String(a).replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b).replace(/^v/, '').split('.').map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const d = (pa[i] || 0) - (pb[i] || 0);
    if (d !== 0) return d;
  }
  return 0;
}

function setupAutoUpdate(context, vscode) {
  // Never replace the code being developed (F5 / Extension Development Host) or tests
  if (context.extensionMode !== vscode.ExtensionMode.Production) return;

  const current = context.extension.packageJSON.version;
  let busy = false;

  const check = async (manual = false) => {
    if (busy) return;
    if (!manual && !vscode.workspace.getConfiguration('pptxNativeViewer').get('autoUpdate', true)) return;
    const last = context.globalState.get('updater.lastCheck', 0);
    if (!manual && Date.now() - last < MIN_GAP_MS) return;
    busy = true;
    try {
      await context.globalState.update('updater.lastCheck', Date.now());
      const rel = await request(`https://api.github.com/repos/${REPO}/releases/latest`, { json: true });
      const latest = String(rel.tag_name || '').replace(/^v/, '');
      const installedPending = context.globalState.get('updater.installed');
      if (!latest || compareVersions(latest, current) <= 0 || installedPending === latest) {
        if (manual) vscode.window.showInformationMessage(`PowerPoint Native Viewer está atualizado (v${current}).`);
        return;
      }
      const asset = (rel.assets || []).find((a) => /\.vsix$/i.test(a.name));
      if (!asset) return;

      const data = await request(asset.browser_download_url);
      if (data.length < 1024 || data[0] !== 0x50 || data[1] !== 0x4b) throw new Error('Invalid VSIX download');
      const dir = context.globalStorageUri.fsPath;
      await fs.promises.mkdir(dir, { recursive: true });
      const file = path.join(dir, `pptx-native-viewer-${latest}.vsix`);
      await fs.promises.writeFile(file, data);

      await vscode.commands.executeCommand('workbench.extensions.installExtension', vscode.Uri.file(file));
      await context.globalState.update('updater.installed', latest);
      fs.promises.unlink(file).catch(() => {});

      const choice = await vscode.window.showInformationMessage(
        `PowerPoint Native Viewer atualizado para v${latest}.`,
        'Recarregar'
      );
      if (choice === 'Recarregar') vscode.commands.executeCommand('workbench.action.reloadWindow');
    } catch (err) {
      if (manual) vscode.window.showWarningMessage(`Não foi possível verificar atualizações: ${err && err.message ? err.message : err}`);
    } finally {
      busy = false;
    }
  };

  context.subscriptions.push(vscode.commands.registerCommand('pptxNativeViewer.checkForUpdates', () => check(true)));
  const first = setTimeout(() => check(false), 3000);
  const timer = setInterval(() => check(false), CHECK_INTERVAL_MS);
  context.subscriptions.push({ dispose: () => (clearTimeout(first), clearInterval(timer)) });
}

module.exports = { setupAutoUpdate, compareVersions };
