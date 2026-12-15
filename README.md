<div align="center">
  <img src="https://raw.githubusercontent.com/henrique-correia-it/pptx-native-viewer/main/media/icon.png" alt="PowerPoint Native Viewer" width="112" height="112" />
  <h1>PowerPoint Native Viewer</h1>
  <p><strong>Open <code>.pptx</code> files right inside VS Code: sharp, instant and always up to date.</strong></p>
  <p>
    <img src="https://img.shields.io/badge/VS%20Code-1.75%2B-007ACC?style=flat-square&logo=visualstudiocode" alt="VS Code 1.75+" />
    <img src="https://img.shields.io/badge/No%20Office%20required-✓-D74322?style=flat-square" alt="No Office required" />
    <img src="https://img.shields.io/badge/Dependencies-0-2EA44F?style=flat-square" alt="Zero dependencies" />
    <img src="https://img.shields.io/badge/License-MIT-blue?style=flat-square" alt="MIT License" />
  </p>
  <p><a href="https://github.com/henrique-correia-it/pptx-native-viewer/blob/main/README.pt-PT.md">Ler em Português</a></p>
</div>

<p align="center">
  <img src="https://raw.githubusercontent.com/henrique-correia-it/pptx-native-viewer/main/docs/screenshot.png" alt="PowerPoint Native Viewer showing a slide with a native chart, thumbnails and speaker notes" width="100%" />
</p>

## Your slides, one click away

Stop switching windows to check a presentation. **PowerPoint Native Viewer** opens any `.pptx` in a VS Code tab and draws every slide as crisp vector graphics. You don't need PowerPoint, LibreOffice or an internet connection.

It is ideal when you **generate or edit decks with AI agents, Python or scripts**: save the file and the slide updates in a fraction of a second, right next to your code.

## Why you'll love it

**⚡ Instant**
Decks open in a blink and rendering runs in the background, so VS Code never freezes.

**🔄 Live as you edit**
Every save is reflected immediately. Only the slides that changed are redrawn, and the viewer jumps straight to the slide that was just edited.

**🔍 Sharp at any zoom**
Vector rendering from 25% to 500%. Text stays crisp and selectable and the charts stay sharp.

**📊 Real charts, not blank boxes**
Column, bar, line, area, pie, doughnut and scatter charts are drawn from the presentation's own data, together with SmartArt, tables, images and shapes.

**🎬 Present full screen**
Press **Present** (or `F5`) and the slide show takes over the whole screen, just like PowerPoint: black background, no tabs or bars, the cursor hides itself. Click, use the arrows or the mouse wheel to move on, `B`/`W` for a black or white screen, type a number + `Enter` to jump, `Esc` to finish.

**🗒️ Speaker notes and thumbnails**
Browse with the thumbnail strip, read the speaker notes in a side drawer and spot hidden slides at a glance.

**🔒 Private by design**
Your files never leave your machine, and the viewer works fully offline.

**🌍 Speaks your language**
The interface follows your VS Code display language and falls back to English. It is available in English, Português, Español, Français, Deutsch, Italiano, 中文, 日本語, 한국어 and Русский, and you can switch at any time from the language picker in the toolbar.

## What it shows faithfully

- Themes, slide masters, layouts and placeholders
- Text formatting, bullets, numbering, tabs and links
- Shapes, connectors, arrows, gradients and shadows
- Pictures (including SVG icons), cropping and shape masks
- Tables with built-in and custom styles
- Native charts, SmartArt and modern Office content
- Fonts embedded in the presentation, plus your installed fonts

## Shortcuts

| Action | Shortcut |
| --- | --- |
| Start the slide show (from the beginning / from this slide) | `F5` / `Shift+F5` |
| Next / previous slide | `→` `←` · `PageDown` `PageUp` · mouse wheel |
| First / last slide | `Home` / `End` |
| Zoom at the pointer | `Ctrl` + mouse wheel |
| Zoom in / out / fit | `+` / `-` / `0` |
| Toggle thumbnails | `B` |
| Toggle speaker notes | `N` |
| Pan when zoomed in | `Space` + drag, or middle mouse button |

The **Open in PowerPoint** button (also in the editor title bar and in the Explorer right-click menu) hands the file over to the desktop app whenever you want to edit it.

### In the slide show

| Action | Shortcut |
| --- | --- |
| Next slide | click · `→` `↓` `Space` `Enter` `PageDown` `N` · wheel down |
| Previous slide | right-click · `←` `↑` `Backspace` `PageUp` `P` · wheel up |
| First / last slide | `Home` / `End` |
| Go to slide *n* | type the number, then `Enter` |
| Black / white screen | `B` or `.` / `W` or `,` |
| End the show | `Esc` |

During the show the VS Code window switches to full screen and Zen Mode hides the tabs and every bar; both are undone when the show ends, and your Zen Mode settings are put back exactly as they were. Hidden slides are skipped, as in PowerPoint.

## Settings

| Setting | Default | What it does |
| --- | --- | --- |
| `pptxNativeViewer.autoReload` | `true` | Refresh the slides automatically when the file changes on disk. |
| `pptxNativeViewer.followEditedSlide` | `true` | When another slide is edited, jump to it automatically. |
| `pptxNativeViewer.language` | `auto` | Interface language. `auto` follows the VS Code display language (English if it isn't supported). Also set from the language picker in the viewer's toolbar. |

## Getting started

1. Install **PowerPoint Native Viewer** from the [VS Code Marketplace](https://marketplace.visualstudio.com/items?itemName=henrique-correia-it.pptx-native-viewer), or search for it in the **Extensions** view (`Ctrl+Shift+X`).
2. Open any `.pptx` file. That's it.

Want it to be the default for presentations? Add this to your `settings.json`:

```json
"workbench.editorAssociations": {
  "*.pptx": "pptxNativeViewer.editor"
}
```

## Good to know

- Legacy binary `.ppt` files (PowerPoint 97–2003) aren't supported. Save them as `.pptx` first.
- 3D and radar charts are shown in their closest 2D form.
- Old Windows metafile pictures (EMF/WMF) appear as a neat placeholder.

## Build from source

```bash
git clone https://github.com/henrique-correia-it/pptx-native-viewer.git
cd pptx-native-viewer
npm test                       # run the test suite (Node.js 22+)
python scripts/build_vsix.py   # creates dist/pptx-native-viewer-<version>.vsix
```

The icon is generated by code: edit `scripts/make_icon.py` and run it (it needs Pillow and NumPy).

## License

[MIT](LICENSE). Free for personal and commercial use.
