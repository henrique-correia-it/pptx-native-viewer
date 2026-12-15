# Changelog

## 3.2.1

- **The slide show is now truly full screen.** The VS Code window itself switches to full screen (and back when the show ends) instead of relying on Zen Mode, which left the window in its normal size on some setups. Zen Mode is still used to hide tabs and bars.
- **Diffs show both versions.** In a git diff (Source Control, timeline, …) the left side now shows the older version of the presentation instead of the current file twice. Any file that is not on the local disk is read through VS Code.
- **Smoother speaker notes**: the notes drawer slides open and closed, and the slide resizes along with it.
- **A cleaner Present button** with a PowerPoint-style play icon, in line with the other toolbar buttons.

## 3.2.0

### Full-screen slide show
- **Present like in PowerPoint**: a new **Present** button (and `F5` from the beginning / `Shift+F5` from the current slide) starts a slide show that fills the whole screen. VS Code goes full screen with every bar and tab hidden, and the slide is fitted on a black background.
- **Familiar controls**: click, arrows, `Space`, `Enter`, `PageDown` or the mouse wheel to advance; right-click, `Backspace` or `PageUp` to go back; type a slide number and press `Enter` to jump; `B`/`W` for a black or white screen; `Esc` to finish. A discreet control bar appears when you move the mouse and the cursor hides itself.
- Hidden slides are skipped, the show ends on an "End of slide show" screen, and the editor returns to the slide you finished on.
- Live edits appear in the running show too.
- Your Zen Mode settings are only changed during the show and are restored afterwards, even if VS Code is closed mid-show.

## 3.1.2

- **Cleaner page selector**: the current slide sits in a small, clearly editable box (`‹ [ 2 ] / 8 ›`) that fits the page count exactly, with even spacing and a proper focus ring. Click it, type a number and press Enter to jump.

## 3.1.1

- **Charts show every category label when there is room.** Column and line charts used to skip every other label (e.g. showing Norte, Lisboa, Algarve but not Centro, Alentejo) because label widths were overestimated.

## 3.1.0

### Speaks your language
- **The interface is no longer hard-coded in Portuguese.** It now follows the VS Code display language and falls back to English.
- **10 languages**: English, 中文, Español, Português, Français, Deutsch, 日本語, 한국어, Русский and Italiano.
- **Language picker in the toolbar**: switch instantly, or choose *Automatic* to follow VS Code. Also available as the `pptxNativeViewer.language` setting.
- The command, the editor name and the settings descriptions are translated too.

### Nicer to use
- **A cleaner page selector**: the current-page box now grows with the page count, highlights the whole control on focus, selects its content when clicked and no longer looks cramped on long decks.

### Under the hood
- Error messages from the renderer are now in English.

## 3.0.0

The biggest update yet: faster, smarter and far more faithful to PowerPoint.

### Faster
- **Near-instant first open**: the first slide appears as soon as the viewer is ready and the rest of the deck follows.
- **Live reload that only redraws what changed**: save in PowerPoint and just the edited slide refreshes, in milliseconds.
- **Rendering runs in a background worker**, so VS Code stays responsive even with huge decks.
- **Thumbnails load lazily** and images and fonts are sent only once.

### Renders more of your deck
- **Native charts**: bar, column (clustered, stacked, 100%), line, area, pie, doughnut, scatter and radar, with legends, titles, data labels and a secondary axis.
- **SmartArt** diagrams.
- **Embedded objects** (OLE) shown with their preview image.
- **Embedded fonts** used when the deck carries them.
- Better handling of compatibility content (`mc:AlternateContent`).

### More reliable
- A single broken shape no longer breaks the whole slide.
- Saves that are still being written are retried quietly.
- Protection against malformed and oversized ("zip bomb") files.

### Nicer to use
- **Follows the slide you are editing** in PowerPoint (setting `pptxNativeViewer.followEditedSlide`).
- **Open in PowerPoint** button in the editor title bar and the Explorer context menu.
- Keyboard and mouse-wheel navigation that no longer clashes with VS Code shortcuts or trackpads.
- New icon and a cleaner header.

## 2.2.x

- First release on the VS Code Marketplace.
