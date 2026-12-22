# @extend-ai/react-pptx

## 0.8.0

- Keep slides and thumbnails mounted when an open presentation is updated. Text changes redraw only the text that changed, and changes to notes, timing or transitions no longer redraw the slide.
- Add optional `placeholderType` to the presentation model.
- Use the published `@extend-ai/slides` 0.6.4 parser runtime and update the bundled fallback fonts to Office Fonts 0.2.1.

## 0.7.0

- Add a `@extend-ai/react-pptx/vanilla` entry for applications that do not use React. `createPptxViewer` mounts the viewer in an existing element on a bundled Preact renderer and returns an instance with `getController()`, `subscribe()`, `setOptions()`, `reload()` and `destroy()`.
- Add `createPptxBlockHighlights` to the vanilla entry to draw block and word citation highlights without React.
- Make `react` and `react-dom` optional peer dependencies. The React entry still requires them.
- Stop passing `onPerformanceMeasurement` to the viewer's root element.

## 0.6.5

- Update the bundled Rust parser to Duke Slides 0.6.3. A table that names no style is drawn without one, text outside a placeholder takes the presentation default text style instead of the master's other style, a shape's own list style supplies its bullets and run defaults, and runs report their highlight colour.
- Draw run highlight colours behind the text.
- Draw Wingdings, Wingdings 2 and Symbol bullets as their Unicode glyphs in the text font instead of the raw character.
- Draw no bullet or number on an empty paragraph, so numbering skips blank lines as in PowerPoint.
- Draw superscript and subscript runs at two thirds of their size when the run sets its own size.
- Keep text readable inside horizontally flipped shapes and groups. A vertical flip turns the text upside down, as PowerPoint draws it.

## 0.6.4

- Update the bundled Rust parser to Duke Slides 0.6.2. A shape whose line names no fill, such as every text box written by PptxGenJS, no longer draws a black outline, and a placeholder line inherits each property from its layout and master.

## 0.6.3

- Limit audio and video playback to embedded media and inline only local resources in slide thumbnails.

## 0.6.2

- Update the bundled Rust parser to Duke Slides 0.6.1, with Duke Office Art 0.3.0, Office Charts 0.4.0, and ODF 0.4.0.

## 0.6.1

### Patch Changes

- Update to Duke Slides 0.5.9 for external picture relationships, sparse chart data and presentation parsing.

## 0.6.0

### Minor Changes

- fbb6e5e: Add experimental support for OpenDocument presentations and drawings (`.odp`, `.otp`, `.fodp`, `.odg`, `.otg`, `.fodg`). They are detected from their bytes, parsed by the bundled Rust parser into the same presentation model as PowerPoint files, and reported as the new `odp` and `odg` values of `PresentationFormat`. They are view only, and rendering fidelity varies, especially for charts and custom drawing geometry. See `docs/opendocument.md` for supported features and limitations.

  `PresentationFormat` gains `'odp'` and `'odg'`; code that switches on it exhaustively needs the new cases. `isPresentationFormat` and `PRESENTATION_FORMATS` are exported for checking a format value.

### Patch Changes

- Update the bundled Rust PPTX/WASM runtime to 0.4.1 with OpenDocument 0.2.0, Office Art 0.1.9 and Office Charts 0.2.0. Render supported OpenDocument charts and enhanced drawing geometry while retaining chart styles, scatter/bubble domains and cached data for downstream extraction.

## 0.5.0

### Minor Changes

- Bundle the published rust-pptx and rust-pptx-wasm 0.3.0 crates, with rust-office-art 0.1.8 and rust-office-charts 0.1.10, including corrected gradients, connector geometry, text styles, script fonts, and bullet inheritance.

  Expand EMF/WMF rendering for compound paths, curves, transforms, pen styles, brush fills, and RGB bitmap transfers. Improve font fallback and bullet layout, and expose slide-scoped parser warnings.

  Update compatible presentations in place and preserve scroll position when rebuilding, keeping the viewer stable as edited content is applied.

## 0.4.1

- Fix parsing with default options when Web Workers are unavailable, including server-side parsing. Pass the same explicit boolean defaults used by the worker path.

## 0.4.0

- Bundle rust-pptx 0.2.0 and expose document-scoped object, paragraph, table-cell and UTF-16 word references.
- Add `extractPresentationBlocks`, `flattenPresentationBlocks`, source/block/word geometry resolvers, `PptxBlockHighlights`, `PptxWordHighlights`, and `revealPptxSource`.
- Resolve citations on mounted slide content, with explicit mismatch, invisibility and unsupported-range states. Exclude thumbnails and preserve references across zoom and nested transforms.
- Add a virtualized playground Blocks panel with text, word and JSON views, type and text filters, hover highlighting, click-to-reveal, and a show-all toggle.

## 0.3.0

- Update the bundled Rust parser to `rust-pptx` 0.1.7 (`rust-office-art` 0.1.6, `rust-office-charts` 0.1.8).
- Expose the parser's presentation metadata in the model: slide, layout and master `transition` and `timing` (animation timelines and build lists), Office Math runs (`TextRun.math` with MathML), text fields (`TextRun.field`), merged table cells (`TableCell.merge`), click and hover actions, editing locks and connector endpoints, ink drawings, media playback trims, bookmarks and poster frames, embedded OLE objects and controls, modern comments, and accessibility titles, descriptions and decorative flags.
- Render Office Math runs as sanitized MathML, skip merged table cells, turn presentation jump and slide-link actions into in-viewer navigation, show media poster frames with a play control and honour trim points, offer embedded objects as downloads, and paint `fallbackPicture` artwork when the primary picture is unavailable.
- Add the hand-written `model-features.pptx` fixture and parser contract tests for the new fields.
- Remove the TypeScript chart fallback renderer. Charts are rendered to SVG by the bundled Rust parser (`rust-office-charts`), so `d3-*`, `regl`, `topojson-client`, and the TopoJSON atlas chunk are gone from the package.
- Bundle TanStack Virtual; the package now has no runtime dependencies beyond its React peers.
- Accept picture fills, `<desc>` notes, markers, and filter primitives in parser-rendered chart SVG instead of dropping to a placeholder.
- Chart nodes without parser SVG fall back to the built-in series placeholder, whose bars and lines now carry `data-rpv-chart-series` / `data-rpv-chart-point` attributes.
- Excel map charts render from the geometry PowerPoint saves in the chart part (`cx:geoCache`); a map chart saved without it shows the placeholder instead of the former TopoJSON approximation.

## 0.2.5

- Refresh the shared Rust parser and OfficeArt renderer for cached SmartArt shapes, pictures, effects, and charts.
- Render saved SmartArt text frames independently, preserve authoritative cached labels, and resolve cached drawings across relationship scopes.
- Add the opt-in `include3dModels` parser option for original 3D model assets and scene metadata while retaining cached preview rendering.

## 0.2.3

- Use the Rust Office crates by Extend and refresh the bundled WebAssembly.

## 0.2.2

### Patch Changes

- f4cb3b0: Fix paragraph styling in placeholders and render PowerPoint's default table style.

  - Slide paragraphs no longer take their `lvl`/`marL` from the layout placeholder's prompt paragraphs ("Click to edit Master text styles", "Second level", …). They inherit only through `a:lstStyle`, which stops plain bullet lists from stair-stepping.
  - A placeholder without a `type` (e.g. `<p:ph idx="1"/>`) defaults to `obj` per ECMA-376 and now uses the master's `bodyStyle` instead of `otherStyle`, restoring its bullets, indents and size.
  - When `ppt/tableStyles.xml` doesn't define the requested style, the built-in "Medium Style 2 - Accent 1" (`{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}`, PowerPoint's default) is used, so its fills, banding and borders render.

## 0.2.1

### Patch Changes

- Add first-class controlled and uncontrolled responsive zoom modes, resize-aware resolved zoom,
  and controller APIs for consumer-owned zoom controls while preserving `fitMode` compatibility.

## 0.1.1

### Patch Changes

- Improve PowerPoint import fidelity for word spacing, hyperlink styling, diagonal stripe shapes, and straight connectors, including zero-width vertical timeline stems.

## 0.3.0

- Add a cold-start `createPptxThumbnailRenderer` API with package-owned PNG, canvas, ImageBitmap,
  and SVG outputs, explicit thumbnail font policy, cancellation, bounded concurrency, shared
  presentation assets, and phase-level performance measurements.
- Make slide navigation observable before off-window rendering completes, isolate resource
  readiness per slide mount, update zoom and fit geometry without rebuilding mounted slide DOM,
  and reduce thumbnail work outside the visible rail.
- Expose consumer-owned slide thumbnail rails through `usePptxViewerThumbnails`, including stable
  container refs, resolution bounds, render status, imperative rendering, and cleanup. Add
  DOCX-style visible/prefetch render windows and virtualize the built-in thumbnail scrollport.

## 0.1.0

Initial public release of the React PowerPoint viewer, including:

- Browser-native PPTX and legacy PPT parsing through Rust and WebAssembly.
- A normalized presentation model and virtualized React viewer.
- Embedded and host-provided font support with missing-font diagnostics.
- Native legacy PowerPoint slide, drawing, text, and image fallback support.
- Fidelity improvements for placeholders, backgrounds, text layout, gradients, and image fills.
