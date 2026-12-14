'use strict';

// Lightweight helpers shared by the extension host and the renderer. Kept separate so the extension host
// does not need to load the whole OOXML renderer (which runs in a worker thread).
const fs = require('fs');
const os = require('os');
const path = require('path');

/** Escapes a value for use inside a single-quoted CSS string (e.g. font-family:'...'). */
function cssString(s) {
  return String(s).replace(/[\\'"<>&\n\r]/g, ' ');
}

function parseFontFilenameMeta(fileName) {
  const base = path.basename(fileName, path.extname(fileName));
  const parts = base.split(/[-_]/);
  const suffixRaw = parts.length > 1 ? parts.slice(1).join('') : '';
  const suffix = suffixRaw.toLowerCase();

  let style = suffix.includes('italic') || suffix.includes('oblique') ? 'italic' : 'normal';
  let weight = 400;
  if (suffix.includes('thin') || suffix.includes('hairline')) weight = 100;
  else if (suffix.includes('extralight') || suffix.includes('ultralight')) weight = 200;
  else if (suffix.includes('light')) weight = 300;
  else if (suffix.includes('medium')) weight = 500;
  else if (suffix.includes('semibold') || suffix.includes('demibold')) weight = 600;
  else if (suffix.includes('extrabold') || suffix.includes('ultrabold')) weight = 800;
  else if (suffix.includes('black') || suffix.includes('heavy')) weight = 900;
  else if (suffix.includes('bold')) weight = 700;

  // Turn PascalCase/CamelCase stem like "IBMPlexSans" into "IBM Plex Sans"
  const stem = parts[0]
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2')
    .replace(/\s+/g, ' ')
    .trim();

  return { family: stem, weight, style };
}

/**
 * Cross-platform user font discovery (Windows user fonts, macOS ~/Library/Fonts, Linux ~/.local/share/fonts).
 * Also loads standard DejaVu fallback from system Windows Fonts if present.
 */
function getLocalFonts() {
  const results = [];
  const seen = new Set();
  const userDirs = [];

  if (process.platform === 'win32') {
    if (process.env.LOCALAPPDATA) {
      userDirs.push(path.join(process.env.LOCALAPPDATA, 'Microsoft', 'Windows', 'Fonts'));
    }
  } else if (process.platform === 'darwin') {
    userDirs.push(path.join(os.homedir(), 'Library', 'Fonts'));
  } else {
    userDirs.push(path.join(os.homedir(), '.local', 'share', 'fonts'));
    userDirs.push(path.join(os.homedir(), '.fonts'));
  }

  const scanDir = (dir, filterFn = null) => {
    if (!dir || !fs.existsSync(dir)) return;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        scanDir(full, filterFn);
        continue;
      }
      if (!/\.(ttf|otf|woff2)$/i.test(entry.name)) continue;
      if (filterFn && !filterFn(entry.name)) continue;
      const meta = parseFontFilenameMeta(entry.name);
      if (!meta.family) continue;
      const key = `${meta.family.toLowerCase()}|${meta.weight}|${meta.style}`;
      if (!seen.has(key)) {
        seen.add(key);
        results.push({
          family: meta.family,
          weight: meta.weight,
          style: meta.style,
          filePath: full,
        });
      }
    }
  };

  for (const d of userDirs) scanDir(d);
  if (process.platform === 'win32' && process.env.WINDIR) {
    scanDir(path.join(process.env.WINDIR, 'Fonts'), (fn) => /^(IBMPlex|DejaVu)/i.test(fn));
  }

  return results;
}

module.exports = { cssString, getLocalFonts, parseFontFilenameMeta };
