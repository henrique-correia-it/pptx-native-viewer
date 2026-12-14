# Changelog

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
