# The four editors – the contract

MatOffice is one app with four editors: **Docs** (like Word), **Sheets** (like Excel), **Slides** (like PowerPoint) and **Base** (like Access).
They share one frame (title bar, ribbon, backstage "File", status bar, saving) so the suite feels like one product, and each one owns its work area,
its content format and its file conversions. This file is the contract between the frame and an editor. Keep it in sync with the code.

## Who owns what

| Part | Files | Owner |
|---|---|---|
| Frame (title bar, ribbon builder, backstage, status bar, popovers, palette) | `wwwroot/js/editor/frame.js`, `wwwroot/css/editor.css`, `Pages/Shared/_LayoutEditor.cshtml` | shared – change only with care, all editors use it |
| Session (load, autosave, conflicts, offline queue, polling) | `wwwroot/js/editor/session.js` | shared |
| Helpers (`t`, `el`, `icon`, `request`, `dialog`, `History`, `shrinkImage` …) | `wwwroot/js/editor/util.js` | shared |
| The editor of an app | `wwwroot/js/<slug>/*.js` (entry `app.js`), `wwwroot/css/<slug>.css`, `wwwroot/img/icons-<slug>.svg` | the app |
| Content check, templates, file formats | `Services/Formats/<Kind>/*.cs` (`<Kind>Handler : IKindHandler`), `Resources/Templates/<slug>/*` | the app |
| Texts | `Resources/Texts/<Kind>.json` (server keys `<Kind>.*`), `Resources/Texts/Js<Kind>.json` (script keys `Js.<Kind>.*`) | the app |
| Tests | `tests/MatOffice.Tests/<Kind>*Tests.cs` | the app |

`<slug>` is `docs`, `sheets`, `slides`, `base`; `<Kind>` is `Docs`, `Sheets`, `Slides`, `Base`. CSS classes of an editor use the prefix `mo-<slug>-`
(`mo-sheets-grid`), the icons of its ribbon the ids `mat-i-<slug>-<name>` in `img/icons-<slug>.svg` (24 × 24, stroke 2, round ends, colour =
`currentColor`, drawn like the toolkit's; the layout puts the sprite into the page of that editor only). The toolkit's icons (`matui/matui-icons.svg`) and the
app's (`img/app-icons.svg`: undo, redo, zoom-in/out/fit, print, comment, text, share, history …) can be used as they are.

## The page

`/docs/12`, `/sheets/12`, `/slides/12`, `/base/12` (a document; `?v=<id>` a version, read-only), `/s/<secret>` (a link), `/h/<secret>` (a file of a
connected app such as MatDrive). All of them render `_LayoutEditor`: the title bar, `#mo-ribbon`, `#mo-banner`, `#mo-work` (the work area, `overflow: hidden`:
the editor scrolls inside it), `#mo-statusbar`, `#mo-backstage`, and load `/js/<slug>/app.js` as an ES module. The CSP of these pages allows inline
**styles** (`style-src 'unsafe-inline'`, the content of a document carries styles) but never inline script, `eval` or anything from another site.

## The entry module

```js
import { startEditor } from '../editor/frame.js';

startEditor({
  async mount(ctx) { /* build the UI into ctx.work, the ribbon with ctx.ribbon.set([...]), the status bar with ctx.status */ },
  getContent() { return content; },            // the whole content as a JSON-able object (saved as it is)
  setContent(content, info) { /* show another content: a conflict resolved with "theirs", a change of somebody else (info.remote) */ },
  async thumbnail() { return pngBlob; },       // optional: ~ 480 × 360 PNG of the first page/sheet/slide for the gallery (≤ 512 KB)
  print() { /* optional: prepare a print view, then window.print() */ },
  info() { return node; },                     // optional: more lines for File → Info (words, cells, slides, records …)
  downloads() { return [{ ext: 'PDF', label: '…', run() {} }]; }, // optional: downloads made in the browser (File → Download as)
});
```

`ctx`:

| Field | What it is |
|---|---|
| `ctx.doc` | the JSON of the server: `{ mode: document|version|host, id, kind, name, fileName?, revision, role, canEdit, signedIn, owner, api, formats: [{ ext, label, mime }], user: { id, name }, content }` |
| `ctx.readOnly` | `!doc.canEdit` (a viewer, a version, a link without edit right, a read-only file of a host): the editor must not change anything then |
| `ctx.changed()` | call after EVERY change of the content: the session saves the whole content ~1.2 s later (PUT `{ revision, content }`), Ctrl+S saves at once |
| `ctx.work` | the element of the work area |
| `ctx.ribbon` | `set(tabs)`, `select(id)`, `refresh()` (call after the selection changed: buttons show their state) – see below |
| `ctx.status` | `left(...texts or nodes)`, `right(...nodes)`, `zoom({ value, min, max, change(f), fit() })`, `setZoom(f)` |
| `ctx.backstage(section)` | opens File at `info`, `download`, `print`, `share` … |
| `ctx.session` | events `saved`, `remote`, `state`; `flush()` |
| `ctx.t, ctx.el, ctx.icon, ctx.request, ctx.toast, ctx.dialog, ctx.download` | the helpers of `util.js` |

Undo/redo, the clipboard, keyboard handling inside the work area and the selection are the editor's own. `util.js` has a snapshot `History` that is enough
for most cases. Never use `window.alert/confirm/prompt` (DIALOG-01): `ctx.dialog({ title, icon, body: Node, buttons })`, `MatUi.confirm`, `MatUi.prompt`.
Put text into the page with `textContent` or through the sanitizer of the editor; never put content of a document into `innerHTML` unsanitized.

### The ribbon

```js
ctx.ribbon.set([
  { id: 'home', label: t('Docs.Tab.Home'), groups: [
    { label: t('Docs.Group.Clipboard'), items: [
      { type: 'button', id: 'paste', label: t('Docs.Paste'), icon: 'clipboard', size: 'large', run: paste },
      { type: 'stack', rows: [
        [{ type: 'button', label: t('Docs.Cut'), icon: 'docs-cut', run: cut, key: 'Mod+X', global: false }],
        [{ type: 'button', label: t('Docs.Copy'), icon: 'copy', run: copy, edit: false }],
      ] },
    ] },
    { label: t('Docs.Group.Font'), items: [
      { type: 'select', label: t('Docs.Font'), options: FONTS, value: () => sel.font, change: setFont, width: 150 },
      { type: 'combo', label: t('Docs.Size'), options: ['8','9','10','11','12','14','18','24','36'], value: () => sel.size, change: setSize, width: 56 },
      { type: 'toggle', label: t('Docs.Bold'), icon: 'docs-bold', key: 'Mod+B', active: () => sel.bold, run: toggleBold },
      { type: 'color', label: t('Docs.FontColour'), icon: 'docs-font-colour', auto: t('Docs.Automatic'), change: setColour },
      { type: 'menu', label: t('Docs.Lists'), icon: 'list', items: [{ label: '…', icon: '…', run, checked: () => … }, '-', { heading: '…' }] },
      { type: 'split', label: …, icon: …, run, items: [...] },
      { type: 'gallery', label: t('Docs.Styles'), items: [{ label, render: () => node, run, active: () => bool }] },
      { type: 'number', label, value, change, min, max, step, width },
      { type: 'custom', render: () => node, refresh: (node, readOnly) => {} },
    ] },
  ] },
]);
```

Every item takes `label` (the tooltip and the accessible name), `icon`, `tip`, `key` (`'Mod+B'`, `'Mod+Shift+Z'`, `'F5'`: the frame handles the key
everywhere on the page; `global: false` leaves it to inputs while one has the focus), `edit` (default `true`: disabled when read-only; `false` for
actions that change nothing – copy, zoom, print, find), `disabled()`, `hidden()`. `size: 'large'` is the big button with its label below the icon.
The tab **File** comes first by itself (the backstage). The tab labels and group labels are words of the app (`Home`, `Insert`, `Layout` …).

**The menus in a shell's bar.** When MatOS shows the editor in a window, the ribbon is also its menus in MatOS's status bar, like the menu bar of a Mac
(`editor/shellmenus.js`, MatDesign docs/PLATFORM.md "The menus of the window in front"): *MatOffice* (about, the start, back), *File* (save, print, the
sections of the backstage), then one menu per tab with its `button`s and `toggle`s (a toggle as a check item: `active()`), its `menu`s, `split`s and `gallery`s as
submenus, a line between the groups (a tab with more than 40 entries gets a submenu per group). `select`, `combo`, `number`, `color` and `custom` stay in the
ribbon. An entry is disabled by the ribbon's own rule (`edit`, `disabled()`), carries the `key` as its shortcut, and runs as a click on the ribbon would. The menus are
sent again after every `ribbon.refresh()` (only when they changed): an app needs nothing for it but a `label` on what it wants in the menus.

## The content and the server

The content is one JSON object; its shape is the app's (documented in the handler and here below when it is built). The server never trusts it:
`IKindHandler.Normalize(json)` checks the shape and the limits (`Kinds.MaxContentBytes` = 40 MB, pictures are inside as `data:` addresses) and **removes
everything that could run script** (Docs: an HTML allowlist through `HtmlSanitizer`; no `javascript:` links, no event attributes, no `<script>`, `<iframe>`, `<object>`, no external images);
it returns the canonical JSON that is stored. The same check runs for imports and for the files of hosts.

| Method | Purpose |
|---|---|
| `Create(templateId, language)` | the content of a new document; `Templates` lists the templates of the start page (`blank` first; `Name`/`Description` are text keys) |
| `Normalize(json)` | the check above |
| `Formats` | the foreign formats, `FileFormat(".xlsx", mime, label, CanImport, CanExport)`; the own format (`.matdoc`, `.matsheet`, `.matslides`, `.matbase`) is handled by `NativeFile` |
| `Import(stream, ext)` / `Export(content, ext, name)` | conversions (throw `Formats.FormatException` with a worded message); used by File → Download as, by the import on the start page and for the files of hosts (MatDrive opens `.docx`, saves `.docx`) |
| `PlainText(content, max)` | the text (search, description of a file) |

Libraries in the project for the conversions: **DocumentFormat.OpenXml** (docx, pptx, also xlsx), **ClosedXML** (xlsx), **HtmlSanitizer** (Docs).
Formats that cannot be written well are import-only (`CanExport: false`); a host then opens such a file read-only.

## Saving, versions, conflicts (the frame does it)

- Autosave: `ctx.changed()` → PUT `{api}` `{ revision, content }` → `{ revision }`. 409 → the person chooses theirs/mine. 412 (host file changed at the host) → reload or download. 502 (host down) → kept, retried.
- Every 20 s the session asks `{api}/revision`; a newer revision of somebody else is loaded with `setContent(content, { remote: true })` while nothing waits to be saved.
- Offline: the content waits in `localStorage` (`mo.pending.<api>`) and is sent when the network is back.
- Snapshots for the version history are made by the server (at most one per 10 minutes).

## Checks

- `dotnet build MatOffice.slnx` (0 warnings), `dotnet test` (TextCatalogTests checks every `t('Docs.X')` against `Js.Docs.X` in English and German, and every server key).
- Pure logic (formula engine, layout, converters) gets unit tests: C# in `tests/MatOffice.Tests`, JavaScript modules that do not touch the DOM can be tested in Node (`node --test`).
- In the browser: `./scripts/redeploy.ps1`, sign in with `admin@example.com` / `Start12345`, create a document of the app on `/home`, use it with mouse and keyboard, reload (saved?), a phone width (390 px), dark mode, read-only (a version), print preview. Look at the screenshots.

## Conversions while an editor is open

Two endpoints convert without reading or writing a document (a signed-in person, or `?host=<secret>` of an open host session; anti-forgery header):

- `POST /live/convert/<slug>/read?ext=.xlsx` – body: the bytes of a file → the content of that app as JSON (`IKindHandler.Import` + `Normalize`). Base uses it to take
  the sheets of an Excel file as tables, Slides to take the slides of a PowerPoint file, Docs to insert a Word file.
- `POST /live/convert/<slug>/write?ext=.xlsx&name=…` – body: content JSON → the file (`Export`), e.g. the state on the screen, or one table of a database.

The secret of a host session is the last part of `ctx.doc.api` (`/live/host/<secret>`).

## Slides content

The content of a presentation (version 1; the full comment is in `Services/Formats/Slides/SlidesHandler.cs`). Coordinates are px of a slide at 96 dpi
(16:9 = 1280 × 720, 4:3 = 960 × 720; 1 px = 9525 EMU), font sizes and line widths pt. Text is structured – paragraphs of runs, never HTML – so the server
checks it field by field and writes it as DrawingML.

```js
{
  version: 1,
  size: { w: 1280, h: 720 },
  theme: {                                  // the design, kept whole in the file (an imported pptx brings its own)
    id, name, variant?, fonts: { major, minor }, colors: { dk1, lt1, dk2, lt2, accent1 … accent6, hlink },   // #rrggbb
    background: Fill, heading: Color, text: Color,
    groups?: { cover|content|other: { background?, heading?, text? } },               // per layout group
    decor: [{ on: ['all'|group|layout], shape, x, y, w, h /* fractions */, fill: Color | src: picture, opacity?, flipH?, flipV?, rot? }],
  },
  footer: { number, date, dateText /* '' = today */, text, skipTitle },
  slides: [{
    id, layout: 'title|titleContent|section|twoContent|comparison|titleOnly|blank|pictureCaption',
    hidden?, background?: Fill, notes?: 'plain text',
    transition?: { type: 'none|fade|push|wipe|split|zoom|cover', dir?: 'left|right|up|down', duration /* s */, auto? /* s */ },
    elements: [Element],                    // back to front
    animations?: [{ el, effect: 'appear|fade|fly|zoom|wipe', trigger: 'click|with|after', dir?: 'bottom|top|left|right', duration, delay? }],
  }],
}
// Element: { id, type, x, y, w, h, rot?, flipH?, flipV?, ph? (placeholder slot: title, subtitle, body, left, right, leftHead, rightHead, picture, caption),
//            group? (id shared by the members), name? } and by type:
//   text   { text: TextBody, fill?, line?, shadow?, opacity? }
//   shape  { shape: 'rect|roundRect|ellipse|triangle|…' (PowerPoint preset names), adj?, fill?, line?, shadow?, opacity?, text? }
//   line   { line: Line, arrowStart, arrowEnd: 'none|triangle|arrow|stealth|oval|diamond' }   from (x, y) to (x + w, y + h), mirrored by flipH/flipV
//   image  { src: 'data:image/(png|jpeg|gif|webp);base64,…' (never SVG), crop?: { l, t, r, b }, line?, shadow?, opacity?, alt? }
//   table  { cols: [px], rows: [{ h, cells: [{ text: TextBody, fill? }] }], tableStyle: 'none|light|medium|dark', accent, header, banded, firstCol, lastRow }
// TextBody: { paras: [{ runs: [{ t, b?, i?, u?, s?, font?, size?, color?, hl? }], align?, level? (0–8), bullet? ('none', '•', '1.', 'a)' …),
//             lineSpacing?, spaceBefore?, spaceAfter? }], anchor?: 'top|middle|bottom', autofit?: 'none|shrink|grow', inset?: [l, t, r, b], wrap?: false }
// Fill: { type: 'none' } | { type: 'solid', color } | { type: 'gradient', from, to, angle } | { type: 'image', src }
// Line: { color, width /* pt */, dash: 'solid|dash|dot|dashDot|longDash' }
// Color: '#rrggbb' or a colour of the design 'dk1|lt1|dk2|lt2|accent1..6|hlink' with an optional ':+40' (lighter) / ':-25' (darker)
```

What a run or paragraph does not say comes from the layout slot and the design (title 44 pt in the major font, body 28/24/20/18 pt with bullets …).
The layouts and the designs are data shared by both sides: `Resources/Templates/slides/layouts.json` + `themes.json` on the server,
`wwwroot/js/slides/layouts-data.js` + `themes-data.js` in the editor (`SlidesFormatTests` checks that they agree). `SlidesNormalizer` copies only what it
knows (unknown fields are dropped, numbers clamped, colours and fonts checked, control characters removed, pictures only as PNG/JPEG/GIF/WebP data
addresses); `PptxWriter`/`PptxReader` convert to and from PowerPoint, `.pdf` is printing in the browser.

## Docs content

The content of a Docs document (`Services/Formats/Docs/DocsHandler.cs` checks it, `wwwroot/js/docs/` edits it). Lengths of the page are millimetres.

```json
{
  "version": 1,
  "page": { "size": "A4", "width": 210, "height": 297, "orientation": "portrait",
            "margins": { "top": 25, "right": 25, "bottom": 20, "left": 25 }, "header": 12.5, "footer": 12.5,
            "columns": 1, "differentFirst": false },
  "html": "<h1 id=\"h-intro\">Introduction</h1><p>Text …</p>",
  "header": "<p>…</p>", "footer": "<p style=\"text-align: center\"><span data-field=\"page\"></span></p>",
  "firstHeader": "", "firstFooter": "",
  "notes": [ { "id": "n1", "html": "<p>The text of the note</p>" } ],
  "comments": [ { "id": "c1", "author": "Ada", "date": "2026-11-07T10:00:00Z", "text": "Check this", "done": false,
                  "replies": [ { "id": "r1", "author": "Bob", "date": "2026-11-07T11:00:00Z", "text": "Done" } ] } ],
  "settings": { "language": "en", "spellcheck": true }
}
```

- `page.size`: `A4`, `A5`, `A3`, `Letter`, `Legal` or `Custom`; `width`/`height` are the portrait size in mm (they decide for `Custom`, the named sizes
  have their own). `orientation`: `portrait`/`landscape` (landscape swaps width and height). `margins` from the edges of the paper; `header`/`footer` = the
  distance of the header from the top edge and of the footer from the bottom edge. `columns`: 1, 2 or 3. `differentFirst`: the first page uses
  `firstHeader`/`firstFooter`.
- `html` (the body), `header`, `footer`, `firstHeader`, `firstFooter` and `notes[].html` are **Docs HTML** (below), always sanitized by the server.
- `notes`: footnotes/endnotes, referenced in the text by `<sup data-fn="n1"></sup>` (the number is the position of the first reference; the editor shows
  them at the end of the document). Notes without a reference are dropped.
- `comments`: comments on text, anchored by `<span data-comment="c1">` (several ids separated by spaces when comments overlap; a comment over several
  paragraphs has one span in each). `text` is plain text. `done` = resolved.
- `settings.language`: the language of the text (spelling, `lang`), `en`, `de`, `en-US` …; `spellcheck`: the browser underlines spelling mistakes.

### Docs HTML

A flat list of blocks (no `div`, `ul`, `ol`, `section` …); lists are paragraphs with list attributes, so a block is never inside another block
(except the paragraphs inside table cells).

| Block | Meaning |
|---|---|
| `<p>` | a paragraph of the style Normal; `data-style` names another paragraph style: `NoSpacing`, `Title`, `Subtitle`, `ListParagraph`, `Caption`, `TOCHeading`, `TOC1`, `TOC2`, `TOC3` |
| `<h1>` … `<h6>` | Heading 1 … 6 (they carry an `id` like `h-xxxxxx` when the table of contents or a link points to them) |
| `<blockquote>` | Quote; `data-style="IntenseQuote"` Intense Quote (phrasing content only, like a paragraph) |
| `<pre>` | Code (phrasing content, spaces and line breaks kept) |
| `data-list` on `p`/`h1`–`h6` | a list item: `bullet`, `circle`, `square`, `dash`, `check`, `arrow` (bullets), `decimal`, `lower-alpha`, `upper-alpha`, `lower-roman`, `upper-roman`, `outline` (1., 1.1., 1.1.1.). `data-level` 0 … 8 (deeper levels: bullets • ◦ ▪, numbers 1. a. i.), `data-start="5"` starts the numbering anew at 5. Consecutive list paragraphs form one list; any other block ends it. |
| `<table>` | `data-table-style` = `grid`, `plain`, `light`, `striped`, `accent1`, `accent2`, `accent6`; `style="width: 100%"`; `<colgroup><col style="width: 30%">…`; `<thead>` with `<th>` cells = the header row; `<tbody>`/`<tr>`/`<td>` with `colspan`/`rowspan`, cell styles `background-color`, `vertical-align`, `border-*`; a cell holds paragraphs (and lists, rarely a table) |
| `<hr>` | a horizontal line |
| `<div data-break="page"></div>` | a manual page break (`data-break="column"`: a column break) |

Paragraph formatting is inline CSS on the block: `text-align` (left, center, right, justify), `line-height` (a number L = Word's "multiple" × 1.2:
1.2 = single, 1.38 = 1.15, 1.8 = 1.5 lines, 2.4 = double; or `pt` for "exactly"), `margin-top`/`margin-bottom` (space before/after, pt),
`margin-left`/`margin-right` (indents, pt), `text-indent` (first line, pt; negative = hanging), `background-color`, `border*`, `padding*`.
The styles themselves (Normal: Calibri 11 pt, line 1.3, 8 pt after; Heading 1: Calibri Light 16 pt #2f5496, 12 pt before …) are defined once in
`wwwroot/css/docs.css` (class `mo-docs-content`) and in the converters (`Services/Formats/Docs`).

Inline content: text (spaces and tabs are kept: `white-space: pre-wrap`; a tab is `\t`), `<strong>`, `<em>`, `<u>`, `<s>`, `<sub>`, `<sup>`,
`<span style="…">` with `font-family`, `font-size` (pt), `color`, `background-color` (highlight), `<a href>` (`http:`, `https:`, `mailto:` or `#id`),
`<br>`, `<img src="data:image/png|jpeg|gif|webp;base64,…" alt style="width: …px; height: …px" data-align="left|right|center">` (no `data-align`:
inline with the text), `<sup data-fn="n1"></sup>` (a note reference), `<span data-comment="c1"></span>` (a comment anchor around text),
`<span data-field="page|pages|date|time|title"></span>` (fields, mostly in header and footer). The editor writes the formatting in this canonical
nesting: `a` › `span[data-comment]` › `span[style]` › `strong` › `em` › `u` › `s` › `sub`/`sup` › text.

The server keeps only this allowlist (HtmlSanitizer): no `class`, no other `data-*`, no `script`/`style`/`iframe`/`object`/`form`/event attributes,
no `url(…)` in styles, links only `http(s):`/`mailto:`/`#`, images only `data:image/(png|jpeg|gif|webp)`.

The last `<br>` of a paragraph is the placeholder a browser needs for an empty line, never content: `<p>a<br><br></p>` is "a" and an empty
second line, as the browser shows it. A list level whose kind changes (numbers, then bullets, then numbers again) starts again at 1.

### The Docs editor

- **Pages**: the body is one editing host inside a "flow" that the browser paginates itself: CSS multi-column with `column-height` = the text
  height of a page and `column-wrap: wrap` (every row of columns is one page, `row-gap` = the margins plus the gap between the sheets); the white
  sheets with their header and footer are drawn behind it at the same distances. Lines continue on the next sheet without any change of the DOM;
  caret, selection, IME and spelling stay native. Browsers without `column-wrap` show one long page with page lines. Zoom is a transform, so page
  breaks never depend on it.
- **Editing** (`editor.js`): typing inside a paragraph is the browser's; Enter, Backspace/Delete at the border of a paragraph, deleting over
  several paragraphs, paste, drop, formatting, styles and lists read the blocks into the model (`model.js`, `htmlio.js`), change them, render them
  again and put the selection back by character offsets. Undo/redo are snapshots whose unchanged blocks share their strings (pictures kept once).
- **Print**: `@page` with the size and margins of the document; header and footer as margin boxes (their text, page fields as counters).
- **Tests**: the modules without the DOM are tested in Node: `node --test "tests/js/docs/*.test.mjs"`.

## Base content

The content of a database (`.matbase`), checked by `BaseNormalizer` (`Services/Formats/Base`, documented in `BaseHandler`), edited by `wwwroot/js/base` (entry
`app.js`). The engine – `values.js`, `expr.js`, `criteria.js`, `sql.js`, `engine.js`, `qbe.js`, `model.js`, `layout.js` – has no DOM and is tested with
`node --test "tests/js/base/*.test.mjs"`.

```
{ version: 1, settings: { currency: "EUR" },
  tables: [{ id: "t1", name, description,
             fields: [{ id: "f1", name, type: text|memo|number|currency|datetime|yesno|autonumber|hyperlink, size (text), numberSize (number: byte|integer|long|
                        single|double|decimal), next (autonumber), description, format (Access names: Currency, Short Date, Yes/No …), decimals, default (an
                        expression), required, indexed: no|dup|unique, caption, validationRule, validationText, inputMask,
                        lookup: null | { kind: "table", table, bound, display } | { kind: "values", values: [], limit } }],
             primaryKey: [field ids], rows: [{ id, v: { fieldId: value } }], nextId,
             datasheet: { sort, filter, filterOn, frozen, totals, totalsOn, hidden, widths, order } }],
  relationships: [{ id, parent: { table, field }, child: { table, field }, integrity, cascadeUpdate, cascadeDelete, join: 1|2|3 }],
  queries: [{ id, name, description, sql (Access SQL; the design grid is read from it), layout: { tables: [{ name, x, y, w, h }], grid }, datasheet }],
  forms: [{ id, name, source (a table or query id, "" = unbound), caption, kind: single|continuous|datasheet|split, width, allowEdits, allowAdditions,
            allowDeletions, sections: { header, detail, footer } }],
  reports: [{ id, name, source, caption, orientation: portrait|landscape, paper: a4|letter, width, grouping: [{ field, header, footer, desc, keepTogether }],
              sorting: [{ field, desc }], sections: { reportHeader, pageHeader, groupHeaders: [], detail, groupFooters: [], pageFooter, reportFooter } }],
  ui: { nav: { collapsed: [], width, hidden }, relationships: { tableId: { x, y } } } }
Section = { height, visible, back, controls: [Control] }
Control = { id, type: label|textbox|combobox|checkbox|button|subform|line|rect, x, y, w, h, name, caption, source (a field, or "=expression"), format,
            decimals, fontSize (pt), bold, italic, align, color, back, border, locked, visible, hideDuplicates, runningSum: no|group|all,
            action: first|previous|next|last|new|save|delete|undo|close|print, rowSource (combo box), subform: { source, linkMaster, linkChild } }
```

Dates are ISO text, Yes/No is true/false, numbers and currency are JSON numbers; empty values are left out of `v`. The server checks the shape, the values of the
records against their types and sizes, unique primary keys and indexes, required fields, enforced referential integrity and at most 200,000 records, and it
removes markup. Records are saved one by one (like Access); design changes can be undone (snapshots without the records). Excel: `read` makes every sheet a
table (the first row gives the field names, the types are guessed), `write` every table a sheet; to export one table or one query result the editor sends a
content with only that table. The tabs that are open are kept per device (`localStorage`, `mo.base.tabs.<api>`), not in the content.

#### Access files (`.accdb`, `.mdb`)

`BaseAccess` reads and writes them with ThixData's engine (package `ThixData.Core` from ThixOffice). An Access file holds more than Base shows (forms, reports, macros,
hidden tables), so a host's file is never written anew: a save reads the version the editor started from, compares it with the content, writes only what differs
and reads the result back; when that is not what the editor has, the file stays as it was. Nothing changed: nothing is written.

- `source` in the content says which part of the file is which part of the content: `{ kept, tables: { t1: { name, fields: { f1: "ID" }, rows: [[1, 40], [42, 50]] } },
  queries: { q1: "Name" } }` (`BaseSource`; the ids of the rows as ranges, in the order of the file; `kept` = the objects Base does not show). Each save answers the new
  one (`fileSaved(source)`); an import into MatOffice's own library has none.
- Fields whose values Base cannot show unchanged are `locked`: rich text, GUIDs, OLE objects, attachments, large numbers beyond 2^53. They can be read, not changed.
- Forms, reports and lookups cannot be saved into such a file and are not offered (`app.inFile`).
- Another version of the file cannot be overwritten (its rows are others): reload it or save a copy.
- Access 97 opens to read; files up to 60 MB. SQLite files are not opened yet.

## Sheets content

The content of a spreadsheet (`Services/Formats/Sheets/SheetsHandler.cs` checks it, `wwwroot/js/sheets/model.js` reads and writes it). Everything that is
not needed is left out (a sparse format): an empty cell is not there, a default is not written. Sizes are pixels at 100 % zoom, font sizes points.

```jsonc
{
  "version": 1,
  "active": 0,                                  // index of the sheet that is shown
  "styles": [ {}, { "b": true, "fill": "#fff2cc", "nf": "#,##0.00" } ],   // the style table; cells, rows and columns refer to it by index ("s"); 0 is the default ({})
  "names": [ { "name": "Rate", "ref": "Sheet1!$B$2" } ],                   // defined names: a reference or formula without "="
  "sheets": [ {
    "id": "s1", "name": "Sheet1",               // stable id [A-Za-z0-9_-]{1,32}; name 1-31 characters, unique, none of : \ / ? * [ ]
    "color": "#c00000", "hidden": true,         // tab colour, hidden sheet (optional)
    "cells": {
      "A1": { "v": "Text" },                    // v: number | string | boolean
      "B2": { "v": 46000, "s": 3 },             // a date is a number (Excel serial: 1 = 1900-01-01) with a date format in its style
      "C2": { "f": "SUM(B2:B9)", "v": 42 },     // f: the formula, canonical (English names, "," between arguments, "." decimals), without "="; v: its last value
      "D2": { "f": "1/0", "v": "#DIV/0!", "t": "e" },   // t "e": v is an error (#DIV/0! #N/A #NAME? #NULL! #NUM! #REF! #VALUE! #SPILL! #CALC! #CIRC!)
      "E2": { "s": 2 },                         // an empty cell with a format
      "F2": { "v": "Site", "link": "https://example.com", "note": "A note" }  // link: http(s), mailto or "#Sheet1!A1"; note: plain text
    },
    "cols": { "A": { "w": 120 }, "C": { "hidden": true }, "D": { "s": 2 } },  // width, hidden, style of the whole column
    "rows": { "1": { "h": 30 }, "5": { "hidden": true }, "7": { "s": 4 } },   // height, hidden, style of the whole row (rows count from 1)
    "colW": 64, "rowH": 20,                     // default width / height (optional, 64 / 20)
    "merges": [ "A1:C1" ],
    "freeze": { "rows": 1, "cols": 0 },          // frozen rows at the top / columns at the left
    "filter": { "range": "A1:D20", "cols": {    // AutoFilter (the header row is the first row of the range); key = column letter
      "B": { "values": ["North", "South", ""] }, // only these values are shown ("" = blanks)
      "C": { "cond": { "op": "gt", "v": "100", "op2": "lt", "v2": "500", "or": false } } } },  // ops: eq ne gt ge lt le begins ends contains notContains
    "cf": [                                     // conditional formats, in order of priority
      { "range": "B2:B20", "type": "cell", "op": "gt", "v1": "100", "style": { "color": "#9c0006", "fill": "#ffc7ce" } },  // ops: gt ge lt le eq ne between notBetween (v2)
      { "range": "A2:A20", "type": "text", "op": "contains", "v1": "late", "style": { "b": true } },   // contains notContains begins ends
      { "range": "A2:A20", "type": "dup", "style": { … } },        // also "unique"
      { "range": "C2:C20", "type": "top", "n": 3, "percent": false, "style": { … } },   // also "bottom"
      { "range": "C2:C20", "type": "above", "style": { … } },      // above / below the average
      { "range": "A2:D20", "type": "formula", "v1": "$D2>100", "style": { … } },
      { "range": "C2:C20", "type": "bar", "color": "#638ec6" },    // data bars
      { "range": "C2:C20", "type": "scale", "colors": ["#f8696b", "#ffeb84", "#63be7b"] }   // 2 or 3 colours, minimum → (midpoint) → maximum
    ],                                          // style of a rule: color, fill, b, i, u, strike
    "validations": [ { "range": "C2:C50", "type": "list", "v1": "Open,Done", "blank": true, "dropdown": true,
                       "error": "…", "errorTitle": "…", "errorStyle": "stop", "prompt": "…" } ],
                                                // type: list (v1 = items separated by "," or "=$E$1:$E$5"), whole, decimal, date, time, length, custom (v1 = formula);
                                                // op (not for list/custom): between notBetween eq ne gt ge lt le with v1 / v2; errorStyle: stop warning info
    "charts": [ { "id": "c1", "type": "column", "range": "A1:C6", "x": 400, "y": 40, "w": 480, "h": 300,   // type: column bar line area pie doughnut scatter
                  "title": "Sales", "legend": "right", "xTitle": "", "yTitle": "", "colors": ["#4472c4"], "byRows": false, "stacked": false, "labels": false } ],
    "images": [ { "id": "i1", "src": "data:image/png;base64,…", "x": 10, "y": 10, "w": 200, "h": 150, "alt": "" } ],   // png, jpeg, gif, webp only
    "grid": false, "headings": false,           // gridlines / row and column headings hidden (shown when left out)
    "zoom": 1.25,
    "print": { "landscape": true, "fit": "width", "gridlines": true, "headings": false, "titles": "1:1" },  // fit: width page none; titles: rows repeated on every page
    "protected": true,                          // locked cells cannot be changed (style "unlocked": true opens a cell)
    "sel": "B3"                                 // the active cell when it was saved
  } ]
}
```

A style (in `styles` and, as a subset, in conditional formats): `font` (family), `size` (pt), `b`, `i`, `u`, `strike`, `color`, `fill` (`#rrggbb`), `ha`
(`left center right justify`), `va` (`top middle bottom`), `wrap`, `indent` (0-15), `nf` (an Excel number format code: `0.00`, `#,##0 "€"`, `0%`, `dd.mm.yyyy`,
`[Red]-#,##0`, `@` …; General when left out), `bt` `bb` `bl` `br` (borders top, bottom, left, right: `"thin|medium|thick|dashed|dotted|double|hair #rrggbb"`),
`unlocked`. The style of a cell is its own `s`, else the one of its row, else the one of its column.

The server (`Normalize`) keeps only these fields, drops what does not fit (colours, fonts, links other than http/https/mailto/#, pictures other than
`data:image/png|jpeg|gif|webp`), and limits sizes: 200 sheets, 2,000,000 cells, 1,048,576 rows × 16,384 columns (A1 … XFD1048576), 32,767 characters
of text, 8,192 of a formula. Formulas are text for the server: it never runs them, the editor calculates (`wwwroot/js/sheets/engine/`).
Files: `.xlsx` (ClosedXML: values, formulas with their cached values, formats, sizes, merges, frozen panes, hidden rows/columns, tab colours, notes, links;
charts are not written), `.csv` and `.tsv` (UTF-8 with BOM; the import detects `,` `;` or tab and a decimal comma).

The editor (`wwwroot/js/sheets/`): the pure modules have no DOM and are tested with `node --test "tests/js/sheets/*.test.mjs"` – `engine/` (addresses,
dates, values, lexer, parser, evaluator, `calc.js` = dependency index, incremental recalculation, circles, spills; `numfmt.js` = number formats and typed
input; `transform.js` = references after inserted/deleted rows, copies, moves, renamed sheets; `functions/` = the function library, its descriptions in
`Resources/Texts/JsSheetsFunctions.json`), `model.js` + `axis.js` (the workbook in memory, undo/redo by transactions), `selection.js`, `look.js` (how a
cell looks: formats, conditional formats, validation), `commands.js` (what the ribbon and the keys do). The screen: `grid.js` (a canvas under a native
scroll area), `editor.js` (cell editor, formula bar, point mode), `pointer.js`, `keys.js`, `clipboard.js`, `dialogs.js`, `ribbon.js`, `charts.js` (SVG),
`objects.js`, `tabs.js`, `filter.js`, `notes.js`, `print.js`; `app.js` ties them together. The browser tests reach the editor of a page as `window.__sheets`.
