# @extend-ai/react-pptx

[![npm version](https://img.shields.io/npm/v/@extend-ai/react-pptx.svg)](https://www.npmjs.com/package/@extend-ai/react-pptx)

Browser-native PowerPoint viewing for React and plain JavaScript, with **experimental OpenDocument support**.

```bash
npm install @extend-ai/react-pptx
```

For the React entry, install `react` and `react-dom` as well. They are optional peer dependencies. The [`/vanilla` entry](#vanilla-javascript) bundles Preact and does not require React.

## Main API

- `ReactPptxViewer` renders URLs, `Blob`, `ArrayBuffer`, `Uint8Array`, parsed presentations, or normalized documents.
- `createPptxViewer` from `@extend-ai/react-pptx/vanilla` mounts the same viewer from plain JavaScript.
- `parsePresentation` performs native parsing and returns the same normalized model the viewer renders.
- `initWasm` and `setWasmSource` support eager initialization and custom Wasm/CDN hosting.
- `PptxViewerController` provides navigation, zoom, fit, text search, highlighting, model access,
  and detached thumbnail rendering.

Import `@extend-ai/react-pptx/styles.css` alongside the component; the stylesheet is emitted as
a separate package asset. Parsing and rendering are client-side; importing the JavaScript package
during SSR is safe.

Unknown or degraded content is surfaced through `onWarning` and `showDiagnostics` rather
than silently removed.

## Agent SDK

Import `@extend-ai/react-pptx/agent` in a browser or Node process. A session owns the current PPTX bytes, parsed model and undo history. Supply the tool definitions to your harness, include the kit's instructions in its system prompt, and dispatch calls through the same kit.

```ts
import {
  openPptxSession, createPptxAgent,
} from '@extend-ai/react-pptx/agent';

const session = await openPptxSession(bytes);
const kit = createPptxAgent(session, { edits: 'propose' });
const { tools } = kit.listTools();
const system = kit.instructions;

async function runTool(name: string, input: unknown, toolCallId: string) {
  return kit.callTool(name, input, toolCallId);
}
```

Create a kit per assistant turn and give each call a distinct ID. Repeating an ID within a turn returns the same result. For a lower-level integration, use `createPptxTools`, `listAgentTools` and `callAgentTool`. Each definition has a name, description and JSON Schema. Each result has MCP-style `content`, optional `structuredContent` and an error flag on failure. The SDK has no React or model-provider dependency. In Node, supply the parser bytes once before opening a session.

```ts
import { readFile } from 'node:fs/promises';
import { setWasmSource } from '@extend-ai/react-pptx/agent';

setWasmSource(await readFile(new URL(import.meta.resolve('@extend-ai/react-pptx/pptx_wasm_bg.wasm'))));
```

| Tool | PowerPoint behavior |
| --- | --- |
| `pptx_read` | Read a slide, the outline, or the deck in order. Results include slide size, object bounds, paragraph and cell targets, and speaker notes. Run styles are included by default. Pass `formatting: false` for a shorter read. Continue a bounded read with `next` as `from`. |
| `pptx_find` | Search for text and return matching block IDs, excerpts and slide numbers. |
| `pptx_edit` | Send an ordered `ops` array. The kit checks the last observed revision automatically. You can also supply `revision` explicitly. Slides are numbered from one and bounds use integer EMUs (914,400 per inch). |

### Agent contract

`createPptxAgent(session, options)` and `createPptxTools(session, options)` follow the same tool design as the DOCX agent. All 44 built-in operations share the flat `pptx_edit` schema. Supply `operations` to advertise and run just the named operations. The same selection limits streaming previews. An empty list disables writes. Supplying a list also omits host extensions.

```ts
const agent = createPptxAgent(session, {
  operations: ['replaceText', 'formatText', 'insertParagraphs'],
  edits: 'propose',
  streaming: false,
});
await agent.callTool('pptx_read', { slide: 1 });
const result = await agent.callTool('pptx_edit', {
  ops: [
    { op: 'formatText', block: paragraphId, find: 'Revenue', style: { bold: true } },
    { op: 'insertParagraphs', after: paragraphId, paragraphs: [{ text: 'Quarterly results' }] },
  ],
});
```

Send `result.content` to the model. It reports successful changes, current block text and refusals. Use `result.structuredContent` for the application, including `touched`, `results`, `refused`, `applied`, `proposed` and `revision`. Each result gives the original operation index and its `created`, `changed` and `removed` block IDs. Optional null arguments are treated as omitted.

For isolated editing, `await runPptxEdit(bytes, { ops }, options)` returns `{ model, bytes, result }` without changing the source. PowerPoint operations are asynchronous because the SDK updates and reopens the presentation package.

### Built-in edits

| Target | Operations | Inputs and behavior |
| --- | --- | --- |
| Paragraph or cell | `setText`, `replaceText`, `insertAtOffset` | Use the paragraph ID as `block`. Replace an exact `find` quote with `replace`. Supply a one-based `occurrence` for repeated text. Offset insertion checks `expectedText` against the whole paragraph and uses a zero-based UTF-16 offset. |
| Paragraph order | `insertParagraphs`, `splitParagraph`, `joinParagraphs`, `deleteBlock` | Supply `before` or `after` with a paragraph ID and an array of `{ text, align? }` entries. Split before an exact quote. Join adjacent paragraphs with `block`, `next` and optional separator `text`. Keep one paragraph per text body. |
| Comments | `addComment` | Target a slide, object or paragraph with `block` and `text`. A quote checks the text at that target. The SDK writes a classic slide comment at the object's position. The host sets `commentAuthor`, which defaults to Assistant. |
| Formatting | `formatText`, `setParagraphStyle` | Text style supports bold, italic, underline, strike, fontFamily, fontSizePt, RGB color and highlight. Give `highlight` a six-digit RGB value or `"none"` to clear mixed colors. Optional `find` and `occurrence` limit formatting to a quote. Paragraph style accepts `align` directly or a `style` with align, bullet and level. |
| Shapes | `addTextBox`, `addShape`, `setShapeStyle`, `deleteBlock` | Add an object with slide, bounds, optional text style and text. Shapes use a preset from the tool schema. Fill and stroke accept six-digit RGB or `none`. Delete supports top-level shapes, connectors, pictures, tables and charts. Remove incoming links and references first. |
| Layout | `setBounds`, `alignObjects`, `distributeObjects` | Set one object's bounds or pass a list of object IDs as `blocks`. Align relative to the selection or slide. Distribute at least three objects horizontally or vertically with equal gaps and fixed endpoints. Group children use group coordinates. |
| Slides | `addSlide`, `duplicateSlide`, `moveSlide`, `deleteSlide` | Append using an optional `layoutFrom`, duplicate after the source, move to a numbered position or delete. Duplicates have independent notes and retain links to shared assets. Keep at least one slide. Slides referenced by other parts may require removing those links first. |
| Speaker notes | `setSpeakerNotes` | Replace the slide's notes with plain text, create missing notes, or clear with an empty string. Multiple text areas and protected notes are refused. |
| Images | `addImage`, `replaceImage`, `cropImage` | Add with `slide` and `bounds` or target an image `block`. Supply base64 PNG, JPEG or GIF as `data`, or reuse another embedded picture by `sourceBlock`. Optional `altText` and `crop` specify the description and fractions trimmed from each edge. |
| Tables | `insertTable`, `editTable` | Create a rectangle of string `rows` with `slide` and `bounds`. Edit a table `block` with a one-based `index` and `action` of insertRow, deleteRow, insertColumn or deleteColumn. Inserts take optional string `values` and go before that index. Use the current count plus one to append. Split merged cells before resizing. |
| Cells | `mergeTableCells`, `splitTableCell`, `setCellStyle` | Address the top-left cell with `block`, `row`, `column`. Merge through inclusive `endRow` and `endColumn`. Merged text becomes separate paragraphs in the first cell and stays there on split. Set `fill`, border `stroke`, `vertical` or text `style`. |
| Charts | `addChart`, `setChartData` | Supply string `categories` and `series` of `{name, values}` with one number per category. Add with `slide`, `bounds`, `chartType` and optional `title`. Replace a chart's dataset by `block`. Supports single-plot column, bar, line, area, pie and doughnut charts. Pie takes one series. |
| Shared design | `setTheme`, `setMaster`, `setLayout`, `setSlideLayout` | Use `slide` to select a theme, master or layout. Change theme `colors` by slot, `majorFont` or `minorFont`. Masters and layouts accept `name` and RGB `background` or `inherit`. To reassign one slide, use an existing `layoutId`. |
| Placeholders | `addPlaceholder`, `setPlaceholder` | Choose `slide` and `scope` of `layout` or `master`. Add a `placeholderType` with `bounds`, or edit a `placeholder` ID from a slide read. Set position, `text`, `fill` or text `style`. |
| Transitions | `setTransition` | Set `slide` and `effect` to fade, push, wipe, split, cut, dissolve, cover, uncover or none. Optional `durationMs`, `advanceAfterMs`, `advanceOnClick` and `direction` control timing and movement. |
| Animations | `setAnimations` | Replace a slide's sequence with ordered `animations` or clear with `[]`. Each entry takes an object `block` and `effect` of appear, disappear, fadeIn, fadeOut, wipeIn or wipeOut. Optional `trigger` is onClick, withPrevious or afterPrevious. Times use `delayMs` and `durationMs`. |
| Groups | `groupObjects`, `ungroupObjects` | Group top-level `blocks` on a slide or ungroup a `block` and restore its children's coordinates. Rotated, flipped, referenced or styled groups may be refused. |
| Connectors | `addConnector`, `setConnector` | Supply two unrotated top-level shape `blocks` and optional `connector` of straight, elbow or curved. Set `stroke`, `arrow`, `startSite` and `endSite`. Sites 0–3 correspond to top, left, bottom and right. To reconnect, also pass the connector's `block`. |
| Links | `setHyperlink` | Choose an object or a paragraph `block`, optionally with `find` and `occurrence` for a quote. Supply one of `url` (HTTP, HTTPS or mailto), `targetSlide` or `remove: true`. |

Batches apply in order, so later edits use the positions left by earlier edits. Read again to get new IDs. The earlier spellings `setTextStyle`, `deleteParagraph`, `deleteObject`, `addTable` and the four row and column commands remain accepted for compatibility. PPT and OpenDocument sessions expose read and find.

Read a single slide to get its `design` with layouts, shared placeholders and theme values. **Shared design changes affect every slide that uses that part.** Chart blocks expose up to 25 series and 100 values each, with `truncated` indicating a partial result. Supply the complete dataset to `setChartData`. It writes chart caches and a corresponding embedded worksheet. Shared charts and workbooks are copied before changes. Existing workbooks with additional content retain the source sheets and receive a new data sheet. External, pivot and combination charts are unsupported.

Native operations use the same revision, review and undo APIs. Non-text changes appear after the complete operation arrives. The viewer preserves timing information for PowerPoint playback and displays a static slide. Removing a picture or chart from a slide is not a secure purge of the underlying assets.

```ts
const result = await session.apply([
  { op: 'formatText', block: paragraphId, find: 'Revenue', style: { bold: true } },
  { op: 'alignObjects', blocks: shapeIds, align: 'top', relativeTo: 'selection' },
  { op: 'setSpeakerNotes', slide: 1, text: 'Discuss the forecast.' },
], { expectedRevision: revision, onRefusal: 'skip', group: turnId });
```

The agent tool skips individual refusals by default. Set `onRefusal: 'abort'` for all-or-nothing writes. Direct `session.apply` calls default to abort. `PptxEditError.error` and tool `structuredContent.refused` identify the zero-based operation index, name, code and reason. With `onRefusal: 'skip'`, accepted operations commit together and the response includes `results` and `refused`. A stale revision, cancellation or a read-only session still blocks the transaction. Hosts can enforce a refusal mode when creating the agent.

Choose `edits: 'apply'` for direct edits, `'propose'` for a draft the user can review, or `'off'` for a read-only tool list. The exported PowerPoint presentation contains ordinary slide edits.

### Review individual edits

In proposal mode, subsequent reads see the draft and the viewer keeps showing the saved deck. New `createPptxAgent` turns on the same session continue the open review when the comment author, operations and refusal policy match. Tool call IDs and abort signals stay local to each turn. Use `getProposal()` to inspect the pending review and `onProposal` to detect new edits. A follow-up read refreshes the draft with independent changes to the live deck. Conflicts leave the original review open. Accept or discard it before starting over.

Use `createPptxTools` for an isolated review. Turns with custom edit tools also use isolated reviews. Use `PptxProposalReview` from `@extend-ai/react-pptx` with the `proposal` prop for a React review card. Supply `renderReview` for custom controls. Other hosts can subscribe to `proposal.subscribe` and read `proposal.getSnapshot()` for the status, before/after values, selection and accepted indices.

```ts
const proposal = kit.getProposal();
if (proposal) {
  proposal.setSelected(0, false);
  if (proposal.getSnapshot().selected.length) await proposal.accept();
  else proposal.discard();
}
```

All edits start selected. `accept()` applies the selection and rejects unchecked edits. An explicit `await proposal.accept({ only: [0, 2] })` overrides the checkboxes. Indices are zero-based and each edit runs once. Empty or invalid selections reject the promise without committing any changes. Operations that made no change have no review entry. The selected edits commit in their original order as one undo step. Acceptance automatically merges independent changes made since review began. Use `proposal.status`, `proposal.ops`, `proposal.preview` and `proposal.touched` to inspect the draft. Call `await proposal.add(ops)` to extend it or `await proposal.refresh()` to rebase before accepting. Changes to the same paragraph, conflicting object IDs, ambiguous structural edits and excluded dependencies can prevent acceptance. In that case the live deck stays intact and the proposal remains open.

### Stream direct edits

Enable `streaming: true` and forward tool events from the harness to `kit.stream.handle`. Keep the same ID for input deltas and execution. If supplying a revision, send it first. Put `text` or `replace` after the target fields, including bounds for a new text box. A provider that sends only complete inputs can still execute the tools.

Use a fresh ID for each new call. Retrying a completed ID returns the cached result. After `tool-abandoned`, the same ID cannot start an edit. Calling `settle()` closes the turn to further calls.

```ts
const liveKit = createPptxAgent(session, { streaming: true, signal });
const stream = liveKit.stream;
stream?.subscribe(() => {
  const parsed = session.getParsed();
  render({ ...parsed, document: stream.getPreview() ?? parsed.document });
});
try {
  for await (const event of events) {
    stream?.handle(event);
    if (event.type === 'tool-input') {
      const result = await liveKit.callTool(toolNameFor(event.id), event.input, event.id);
      await sendResult(event.id, result);
    }
  }
} finally {
  stream?.settle();
}
```

Continue subscribing to the session for committed edits. `getWriting()` identifies active calls and targets. `onStreamText` reports additions and their UTF-16 offsets. For new boxes the target is the containing slide until PowerPoint object IDs are assigned. The preview covers paragraph and table-cell text, quoted replacements, inserted paragraphs, new shapes, text boxes and notes. Incoming words appear progressively, including when a provider returns one complete input. Set `animateWords: false` for immediate display or call `stream.flush()` to catch up. Geometry and slide order update on completion. Abandoning a call, aborting the turn or replacing the current revision clears unfinished previews. Only successful execution updates the saved bytes and undo history.

### Selection and history

Consecutive direct calls with the same turn ID undo together. `session.canRevert(turnId)` checks if the turn is in retained history. `await session.revert(turnId)` removes its edits while preserving later changes elsewhere. Conflicts fail without replacing the live presentation. Reverting is itself undoable. The history retains up to 20 undo steps with a 64 MiB budget and always keeps the latest step.

`session.subscribe(event => ...)` supplies revision, origin, group, label, previous and current models, and the affected block IDs in `event.touched`. Use `diffPptxBlocks(previous, model)` to separate created, removed and changed blocks. A view can provide the current slide, visible block IDs and selected quote targets. `kit.getViewContext()` reads that context, `kit.getContext()` formats it for the model, and `kit.reveal(target)` and `kit.select(target)` delegate to the viewer. The DOM helpers `getPptxViewContext` and `revealPptxTarget` work on mounted slides.

Use `session.undo()`, `session.redo()`, and `await session.exportBytes()` to save. To attach an editor, construct a session with `createPptxSession(bytes, parsed, { view, isReadOnly })`, subscribe to changes, and render `session.getParsed()`. The optional view supplies current slide or selection context to the harness. Close the session when the presentation is replaced.

### Add an editor

Pass trusted application code through `editTools` to add a named operation backed by a different PowerPoint writer. The SDK adds a required revision to the tool schema. The handler receives the declared arguments, a private copy of the deck and the turn's abort signal. Return complete PPTX bytes, a target block ID, a label and accurate before/after descriptions for review.

```ts
const agent = createPptxAgent(session, {
  edits: 'propose',
  editTools: [{
    name: 'update_chart',
    description: 'Refresh an existing chart from a saved dataset.',
    inputSchema: {
      type: 'object',
      properties: { block: { type: 'string' }, dataset: { type: 'string' } },
      required: ['block', 'dataset'],
    },
    async edit(input, bytes, signal) {
      const block = String(input.block);
      const updated = await chartWriter.refresh(bytes, block, String(input.dataset), signal);
      return { bytes: updated.bytes, block, label: 'Refresh chart',
        before: updated.previousSummary, after: updated.summary };
    },
  }],
});
```

The application provides `chartWriter` and controls access to data. Validate domain-specific arguments in the handler and keep it free of external side effects. The SDK reparses the output and participates in revision checks, proposal review and undo. Accepting a proposal reuses the staged result. Read-only agents omit edit tools. The model only receives the tool definition and result metadata. The built-in chart operations accept data directly. An extension can integrate an application-specific data source.

The playground's **Open agent** button opens Clippy. Choose a harness and provider in **Settings**. Provider keys stay in page memory. Requests, including tool results, go to the configured provider or custom API address.

## Vanilla JavaScript

Use `@extend-ai/react-pptx/vanilla` to mount the viewer in an existing element without React or JSX. The entry runs the same viewer component on a bundled Preact renderer and creates a `div` in the regular DOM, so application styles and focus behavior continue to apply. It needs a browser bundler such as Vite.

Run `pnpm dev` from the repository root and open `/vanilla.html` on the local playground URL to try the standalone demo.

### Open a presentation from a URL

```html
<div id="viewer"></div>
<script type="module" src="/main.js"></script>
```

```js
import { createPptxViewer } from '@extend-ai/react-pptx/vanilla';
import '@extend-ai/react-pptx/styles.css';

const viewer = createPptxViewer(document.getElementById('viewer'), {
  source: '/deck.pptx',
  defaultZoom: 'fit-width',
  showThumbnails: true,
  showToolbar: true,
});
```

The URL must be accessible to the browser. A presentation on another origin needs appropriate CORS headers. You can also construct an instance directly:

```js
import { PptxViewer } from '@extend-ai/react-pptx/vanilla';

const viewer = new PptxViewer(document.getElementById('viewer'), { source: '/deck.pptx' });
```

### Open a local presentation

This example starts with an empty viewer and loads a file selected by the user:

```html
<input id="file" type="file" accept=".pptx,.ppt,.odp" />
<div id="viewer"></div>
<script type="module" src="/main.js"></script>
```

```js
import { createPptxViewer } from '@extend-ai/react-pptx/vanilla';
import '@extend-ai/react-pptx/styles.css';

const viewer = createPptxViewer(document.getElementById('viewer'), {
  emptyState: 'Choose a presentation to preview.',
});

document.getElementById('file').addEventListener('change', (event) => {
  const file = event.currentTarget.files?.[0];
  if (file) viewer.setOptions({ source: file });
});
```

`source` accepts everything the React `source` prop accepts: a URL, `File`, `Blob`, `ArrayBuffer`, `Uint8Array`, a parsed presentation, or a normalized document. Omit it or pass `null` for an empty viewer.

### Read state and control the viewer

Subscribe to loading, errors, navigation, and zoom updates:

```js
const unsubscribe = viewer.subscribe((controller) => {
  if (controller.isLoading) {
    console.log('Opening presentation');
  } else if (controller.error) {
    console.error(controller.error);
  } else if (controller.hasPresentation) {
    const slideCount = controller.getDocument().slides.length;
    console.log(controller.getSlideIndex() + 1, slideCount, controller.getResolvedZoom());
  }
});
```

Read the current controller when invoking commands:

```js
const controller = viewer.getController();
if (controller?.hasPresentation) {
  await controller.goToSlide(4);
  await controller.setZoom('fit-page');
}
```

Change options or load another presentation with `setOptions`:

```js
viewer.setOptions({ mode: 'slide', showNotes: true });
viewer.setOptions({ searchQuery: 'revenue', activeSearchResult: 0 });
viewer.setOptions({ source: '/another-deck.pptx' });
```

A new `source` or new `parseOptions` starts a fresh viewer at `initialSlide` and `defaultZoom`. Replacing one parsed presentation with another updates the mounted viewer in place and keeps its scroll position. Other options update the existing viewer, and an explicit `undefined` clears an option.

When the viewer is no longer needed, unsubscribe and release its resources:

```js
unsubscribe();
viewer.destroy();
```

`createPptxViewer` returns an instance with these methods:

- `getController()` returns the latest `PptxVanillaViewerController`, or `null` before the first render and after destruction. It has every `PptxViewerController` method, plus `isLoading`, `error`, and `hasPresentation`.
- `subscribe(listener)` reports controller updates and immediately calls the listener when a controller is available. It returns an unsubscribe function; updates can be coalesced.
- `setOptions(options)` merges new options into the current configuration.
- `reload()` discards the current viewer state and loads the configured source again.
- `destroy()` unmounts the viewer, removes its element, and releases listeners. It is safe to call more than once.

`PptxVanillaViewerOptions` supports the viewer's display, virtualization, font, parsing, search, and callback options. Slide and zoom are set once through `initialSlide` and `defaultZoom`, then changed through the controller. `emptyState`, `loadingState`, `errorState`, and `renderThumbnail` accept text or DOM nodes, and `style`, `toolbarStyle`, and `viewportStyle` take plain objects with camelCase keys. React hooks and the `PptxBlockHighlights` components belong to the React entry.

The vanilla entry also exports `parsePresentation`, `createPptxThumbnailRenderer`, `extractPresentationBlocks`, `flattenPresentationBlocks`, the citation geometry resolvers, `setWasmSource`, `initWasm`, and the model types. The same WASM, worker, and font files need to be served as in the React integration.

### Block and word highlights

`createPptxBlockHighlights(root, options)` draws [citation highlights](#block-and-word-citations) without React. `root` is the element that encloses one viewer.

```js
import {
  createPptxBlockHighlights,
  createPptxViewer,
  extractPresentationBlocks,
  flattenPresentationBlocks,
  parsePresentation,
} from '@extend-ai/react-pptx/vanilla';

const root = document.getElementById('viewer');
const parsed = await parsePresentation(file);
const viewer = createPptxViewer(root, { source: parsed });

const structured = await extractPresentationBlocks(parsed.document, { includeWords: true });
const blocks = flattenPresentationBlocks(structured.blocks).filter((block) => block.type === 'text');
const highlights = createPptxBlockHighlights(root, { blocks, color: '#2563eb' });

highlights.setOptions({ block: blocks[0] });
highlights.destroy();
```

It accepts `block`, `blocks`, `color`, `colorForBlock`, `onGeometry`, and `onGeometries`, the same options as the `PptxBlockHighlights` component. Words are accepted wherever blocks are. Call `setOptions` to change the targets and `destroy()` before destroying the viewer.

## Responsive zoom

The viewer accepts the same responsive zoom shape as `@extend-ai/react-docx`. Numeric values are
percentages, while `automatic`, `fit-page`, and `fit-width` remain active as the viewport changes.
For example, the shared API can be expressed as:

```tsx
<Viewer defaultZoom="fit-width" />
```

With this package's component and required source, use:

```tsx
<ReactPptxViewer
  source={file}
  defaultZoom="fit-width"
  onZoomChange={({ level, resolvedZoom }) => {
    console.log(level, resolvedZoom);
  }}
/>
```

`automatic` shrinks slides that are wider than the viewport without enlarging them. `fit-width`
may enlarge or shrink to fill the available width, and `fit-page` uses both viewport dimensions.
The controller exposes `setZoom(level)`, `getZoom()`, and `getResolvedZoom()`, so a custom toolbar
can retain the semantic mode while displaying its current percentage. Zooming in or out from a
responsive mode should pass `getResolvedZoom() + delta` to `setZoom()`, which switches to a numeric
level. The older `fitMode` prop remains supported for compatibility; `contain` maps to `automatic`
when the new zoom props are absent.

## Supported presentation formats

`.pptx` and legacy PowerPoint 97–2003 `.ppt` files are both accepted by the same `source`
prop and `parsePresentation()` API. Legacy files are opened natively from OLE compound
storage by the Rust/Wasm parser; the browser does not need LibreOffice, a server-side
conversion endpoint, or a temporary `.pptx` copy.

For `.ppt`, the parser follows the `Current User`/`UserEditAtom` edit chain and live
persist-object directory to recover the actual slide list. Supported OfficeArt group and
shape anchors, text, pictures, and referenced master drawing content are normalized into
the same `PresentationDocument` consumed by the React viewer. PNG/JPEG pictures render
directly, while decoded EMF/WMF records use a bounded browser-side image conversion for
static previews.

Legacy rendering is static, not full PowerPoint emulation. Advanced effects, editable
binary charts and tables, animations, transitions, active OLE objects, and timed media may
degrade to a static picture or remain unsupported. Inspect `onWarning` or enable
`showDiagnostics` to receive explicit `degraded-rendering` warnings:

```tsx
<ReactPptxViewer
  source={file}
  showDiagnostics
  onWarning={(warning) => {
    if (warning.code === 'degraded-rendering') {
      console.warn(warning.message, warning.slideIndex);
    }
  }}
/>
```

The repository regression suite opens a real three-slide PowerPoint 97–2003 file at
`tests/fixtures/legacy/file-example-250kb.ppt` directly in Rust and the playground. It
checks slide order, text, normalized nodes, thumbnail navigation, and diagnostics without
a conversion step.

### Experimental OpenDocument support

OpenDocument presentations (`.odp`, `.otp`, `.fodp`) and drawings (`.odg`, `.otg`, `.fodg`)
are accepted by the same `source` prop and `parsePresentation()` API. The Rust/Wasm parser
detects the format from the bytes and returns `document.format` as `odp` or `odg`. Drawing
pages are displayed as slides. These formats are view only.

Supported charts render from their data, and custom drawing shapes use enhanced geometry
where supported. **Support is experimental:** rendering fidelity varies, especially for
chart layouts and custom shapes, and some content remains unsupported. See the
[OpenDocument support guide](https://github.com/extend-hq/react-pptx/blob/main/docs/opendocument.md)
for details.

## WebAssembly asset

Native PowerPoint parsing runs through a WebAssembly module that loads lazily. Most apps can
use the default loader. If your bundler or deployment needs to host the binary explicitly,
configure it before the first presentation is parsed:

```ts
import { setWasmSource } from '@extend-ai/react-pptx';

setWasmSource('https://cdn.example.com/pptx_wasm_bg.wasm');
// A URL, Request, Response, ArrayBuffer/TypedArray, or WebAssembly.Module also works.
```

The binary is also available as a package subpath for bundlers that support asset URL imports:

```ts
import wasmUrl from '@extend-ai/react-pptx/pptx_wasm_bg.wasm?url';
import { setWasmSource } from '@extend-ai/react-pptx';

setWasmSource(wasmUrl);
```

Configured strings, URLs, request URLs, bytes, and `WebAssembly.Module` values are forwarded to
the parser worker. A `Response` is supported on the main thread because it cannot be forwarded
reliably to a worker. `initWasm()` optionally accepts the same source when eager initialization
is useful.

Vanilla applications import `setWasmSource` and `initWasm` from `@extend-ai/react-pptx/vanilla`.
The React and vanilla entries share the same WASM configuration.

## Examples

See `@extend-ai/react-pptx` in action in these live [Extend UI](https://www.extend.ai/ui) examples. Click a screenshot to open the demo and integration docs.

### [PowerPoint Viewer](https://www.extend.ai/ui/docs/components/pptx-viewer)

Explore slide navigation, zoom, and presentation previews.

[![PowerPoint viewer with a presentation slide and navigation controls](https://raw.githubusercontent.com/extend-hq/react-pptx/main/docs/readme-assets/extend-ui-pptx-viewer.png)](https://www.extend.ai/ui/docs/components/pptx-viewer)

## Fonts

Fonts embedded in a `.pptx` are decoded by the Rust parser and registered before the first
slide is rendered. Applications can also provide licensed/self-hosted fonts. The viewer
preserves the requested PowerPoint family, then appends Office-compatible and script-complete
fallbacks for Latin, CJK, Arabic, Hebrew, emoji, and math glyphs.

```tsx
<ReactPptxViewer
  source={file}
  fonts={{
    sources: [
      { family: 'Brand Sans', source: '/fonts/brand-sans.woff2' },
      {
        family: 'Brand Sans',
        source: '/fonts/brand-sans-bold.woff2',
        descriptors: { weight: '700' },
      },
    ],
    fallbacks: { 'Brand Sans': ['Inter', 'Arial'] },
    fallbackFamilies: ['Noto Sans', 'Noto Sans CJK SC', 'Noto Sans Arabic'],
  }}
  onWarning={(warning) => {
    if (warning.code === 'missing-font') console.warn(warning.message);
  }}
/>
```

The viewer bundles shared fallbacks for Calibri, Arial, Times New Roman, Courier New, Aptos and Aptos Narrow. It loads requested families before layout and prefers embedded, caller-provided and installed originals. Each family is a lazy chunk; deploy all generated chunks alongside the viewer. Set `fonts.useOfficeFallbacks` to `false` to disable automatic fallback loading. Redistribution notices are in `dist/Office-Font-Licenses.txt`.

The package does not redistribute proprietary Microsoft fonts. Other families depend on embedded fonts or fonts supplied by the host. `resolvePptxFontFamily()` and `OFFICE_FONT_FALLBACKS` are exported for applications that render presentation text outside the viewer.

## Custom scroll areas and hooks

Pass the actual scrolling viewport through `virtualization.scrollElement`. This works with
Radix, Base UI, coss, or any host-owned scroll area and makes that element the observer root.

```tsx
const [scrollElement, setScrollElement] = useState<HTMLDivElement | null>(null);
const viewer = usePptxViewer();
const parsed = usePptxPresentation(file);

return (
  <ScrollArea.Root>
    <ScrollArea.Viewport ref={setScrollElement}>
      {parsed.presentation ? (
        <ReactPptxViewer
          ref={viewer.ref}
          source={parsed.presentation}
          virtualization={{ enabled: true, overscanViewport: 2, scrollElement }}
        />
      ) : null}
    </ScrollArea.Viewport>
  </ScrollArea.Root>
);
```

`usePptxPresentation` (`usePptxModel` alias) separates parsing from rendering, while
`usePptxViewer` exposes the reactive navigation/search/zoom controller. `onViewportReady`
provides the internal slide surface for advanced integrations and test harnesses.

## OfficeArt visuals

Pictures, supported shapes, connectors, and saved SmartArt drawings use the shared Rust OfficeArt renderer. SmartArt text retains its saved text frame separately from the shape frame, including independent offsets, dimensions, rotation, and flips. Semantic data without a supported saved drawing remains an explicit layout fallback.

### Presentation metadata

The model carries PowerPoint data beyond the drawn slide so hosts can build their own
behaviour on it. Slides, layouts and masters expose `transition` and `timing` (the parsed
`p:transition` and `p:timing` parts, including animation nodes, targets and build lists),
text runs expose `math` (Office Math with a MathML rendering) and `field` (slide numbers,
dates and other fields with their cached text), table cells expose `merge`, and every node
may carry `clickAction`, `hoverAction`, `editing` (locks and connector endpoints),
`accessibilityTitle`, `description` and `decorative`. Media nodes expose `playback` trims
and bookmarks, a `poster` frame, and `embeddedObject` details for OLE objects and
controls. The viewer renders math as MathML, skips merged cells, navigates presentation
jump and slide-link actions in place, and shows poster frames with a play control; it
does not play transitions or animation timelines.

`parsePresentation(source, { include3dModels: true })` includes original embedded 3D model bytes and content type, model and preview relationships, and scene XML in `ImageNode.model3d`. The option also works through `ReactPptxViewer`'s `parseOptions` and the parsing hook. It defaults to `false`; cached Office raster previews remain the rendered appearance. This metadata does not add an interactive 3D renderer.

## Cold-start thumbnails

`createPptxThumbnailRenderer` renders directly from a `ParsedPresentation`; it does not mount or
initialize `ReactPptxViewer`. One renderer reuses its font manager, DOM/SVG rendering context, and
presentation asset cache across slide requests. The parsed presentation can later be passed to
`ReactPptxViewer` without fetching or parsing it again.

```ts
import { createPptxThumbnailRenderer, parsePresentation } from '@extend-ai/react-pptx';

const presentation = await parsePresentation(source, {
  onPerformanceMeasurement: recordMeasurement,
});
const renderer = createPptxThumbnailRenderer(presentation, {
  fonts: {
    loadEmbeddedFonts: false,
    waitForFonts: false,
  },
  concurrency: 2,
  onPerformanceMeasurement: recordMeasurement,
});

const thumbnail = await renderer.renderSlide(0, {
  maxWidth: 240,
  maxHeight: 135,
  output: 'blob',
  signal: abortController.signal,
});

image.src = URL.createObjectURL(thumbnail.data);
renderer.destroy();
```

The output can be `blob` (PNG, the default), `canvas`, `imageBitmap`, or `svg`. `renderSlides()`
accepts an explicit index list, preserves its order, and never initializes other slides. Both
single and batch requests use the renderer's bounded queue. By default, the thumbnail-specific
font policy skips embedded fonts, global font readiness, and missing-font probing; callers can opt
back into any of those behaviors through `fonts`.

Performance observers receive `download`, `wasm-parsing`, `embedded-font-preparation`,
`slide-dom-svg-rendering`, `image-decoding`, and `raster-encoding` measurements as applicable. Each
render result also contains its slide-specific measurements.

## Thumbnail hook

`usePptxViewerThumbnails` exposes detached slide previews for a consumer-owned filmstrip. PPTX
thumbnails use the same live DOM/SVG renderer and loaded fonts as the main viewer, so attach each
stable `containerRef` to a regular element rather than a canvas.

```tsx
import { ReactPptxViewer, usePptxViewer, usePptxViewerThumbnails } from '@extend-ai/react-pptx';

export function PresentationWithThumbnails({ file }: { file: ArrayBuffer }) {
  const viewer = usePptxViewer();
  const { thumbnails } = usePptxViewerThumbnails(viewer.controller, {
    resolution: { maxWidth: 180, maxHeight: 120 },
    renderWindow: {
      visibleSlideIndexes: [0, 1, 2],
      prefetchSlideIndexes: [3, 4, 5],
    },
  });

  return (
    <div style={{ display: 'grid', gridTemplateColumns: '200px 1fr', gap: 16 }}>
      <aside style={{ display: 'grid', gap: 12, alignContent: 'start' }}>
        {thumbnails.map((thumbnail) => (
          <button
            key={thumbnail.slideIndex}
            type="button"
            onClick={() => void viewer.controller?.goToSlide(thumbnail.slideIndex)}
          >
            <div
              ref={thumbnail.containerRef}
              style={{
                width: thumbnail.width,
                height: thumbnail.height,
                overflow: 'hidden',
              }}
            />
          </button>
        ))}
      </aside>
      <ReactPptxViewer ref={viewer.ref} source={file} mode="slide" />
    </div>
  );
}
```

The result also provides `renderThumbnail(slideIndex, element)` for imperative integrations and
`rerenderAttachedThumbnails()` for refreshing every currently attached preview. `disabled` keeps
the metadata stable while pausing and disposing thumbnail rendering. For large decks, virtualize
the rail against its actual scroll element: mount `containerRef` only for virtual rows, pass those
rows through `renderWindow.visibleSlideIndexes`, and use `prefetchSlideIndexes` to warm nearby
slides. The built-in `showThumbnails` filmstrip follows the same windowed behavior.

## Block and word citations

The bundled runtime uses the Duke Slides 0.6.3 parser and block extractor, with Duke ODF 0.4.0, Office Art 0.3.0 and Office Charts 0.4.0. Call `extractPresentationBlocks(parsed.document, { includeWords: true })`, then pass its blocks or words to `PptxBlockHighlights` or `PptxWordHighlights`. The components accept a viewer `rootRef`, selected target, optional multiple targets, color and an `onGeometry` callback for the selected target, following the React DOCX API.

`resolvePptxSourceGeometry`, `resolvePptxBlockGeometries` and `resolvePptxWordGeometries` return axis-aligned slide-relative fragments with explicit rendered, unmounted, invisible or unresolved states. `revealPptxSource(controller, root, ref)` mounts and navigates to the referenced slide. `normalizedPptxBoundingBox` converts a fragment to fractional slide coordinates.

References carry document identity, slide and node paths, optional cell/paragraph indices and UTF-16 text offsets. Preserve them with extracted content; matching visible text alone cannot distinguish repeated occurrences. Geometry is limited to mounted slide content. Notes, chart-label subranges and mathematical subranges do not receive invented rectangles.

See the [citation guide](https://github.com/extend-hq/react-pptx/blob/main/docs/citations.md) for usage and the playground Blocks view.
