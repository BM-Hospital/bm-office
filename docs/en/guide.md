# BM Office guide

Install the single `bm-office` package and choose an import path for your task.

| Task                                                        | Import                                                        |
| ----------------------------------------------------------- | ------------------------------------------------------------- |
| [Embed an editor](#editor)                                  | `bm-office/editor`                                            |
| [Convert RTF and DOCX](#rtf)                                | `bm-office/word/rtf`                                          |
| [Extract text, rows or slides](#extensions)                 | `bm-office` + extensions                                      |
| [Word](#word) · [Excel](#excel) · [PowerPoint](#powerpoint) | `bm-office/word` · `bm-office/excel` · `bm-office/powerpoint` |

[Try the Playground →](./playground) · [Set up with AI using SKILL.md →](./skill)

Use a sample or a local file in the Playground. Press **Ctrl+S** after editing an RTF file to download a new `.rtf` copy. The original file stays untouched.

## Installation

::: code-group

```sh [pnpm]
pnpm add bm-office
```

```sh [npm]
npm install bm-office
```

```sh [yarn]
yarn add bm-office
```

:::

The `open` functions accept a `Blob` (including a browser `File`), `ArrayBuffer` or `Uint8Array`. The examples below use a `file` from a file picker.

## Embed an editor {#editor}

The UI requires `react` and `react-dom` 18 or later, including when embedded in Vue. If missing, run `pnpm add react react-dom`. In SSR apps, mount only in the browser.

```html
<input id="pick" type="file" accept=".docx,.rtf,.xlsx,.pptx" />
<div id="office" style="height: 75vh"></div>
```

```ts
import type { MountedViewer } from 'bm-office/editor'

const input = document.querySelector<HTMLInputElement>('#pick')!
const host = document.getElementById('office')!
let viewer: MountedViewer | undefined
let dirty = false

input.onchange = async () => {
  const file = input.files?.[0]
  input.value = ''
  if (!file || (dirty && !confirm('Discard unsaved changes?'))) return
  input.disabled = true
  try {
    const { mount } = await import('bm-office/editor')
    viewer?.destroy()
    dirty = false
    viewer = mount(host, {
      src: file,
      name: file.name,
      editable: true,
      locale: 'en-US',
      onDirtyChange: (value) => {
        dirty = value
      },
    })
  } finally {
    input.disabled = false
  }
}
```

Press **Ctrl+S** to download a copy. Call `viewer?.destroy()` on unmount. React apps can render `DocViewer` from the same module. For custom storage, pass `onSave: async (file, name) => { ... }` to `mount`. Await the server response and throw if the write fails.

### Control Word from your app

Once Word is ready, use `viewer.controller` from the example above. Here `imageBlob` and `otherImageBlob` are images selected by the user.

```ts
const editor = viewer!.controller
const unsubscribe = editor.onChange(() => {
  dirty = true
})
editor.replaceText('<#NAME;>', 'Alex Lee')
editor.insertText('Text at the cursor')
await editor.insertImage(imageBlob)
const selected = editor.getImages().find((image) => image.selected)
if (selected) await editor.replaceImage(selected.id, otherImageBlob)
const text = editor.getText()
const raw = await editor.getRTF()
// Only when replacing the entire document
// await editor.setRTF(raw)
unsubscribe()
```

`getRTF()` returns a byte string with one character per byte. Use `getRTFBlob()` for downloads or binary uploads. Both preserve the unsaved state and skip `onSave`. If the document changes during export, retry the read. Save your edits before calling `setRTF()` because it replaces the entire document.

`replaceText` is case-sensitive. It matches across formatting runs within one paragraph, including table cells. Its scope is the document body, excluding headers, footers and text boxes. Image dimensions use points. Refresh image IDs after edits.

### Edit Word tables

Click a cell to edit it, including in nested tables. Hover over the table and drag the bottom-right handle to resize it, or drag a column divider to adjust one column. Content sets the minimum row height. The corner handle appears only when the table fits on one page.

### RTF and DOCX {#rtf}

Choose **Open file** in the Playground and pick an RTF or DOCX file. Use the File menu to download in another format. For conversion alone you can skip React.

```ts
import { toDocx, toRtf } from 'bm-office/word/rtf'

const docx = await toDocx(rtfFile)
const rtf = await toRtf(docx, (warning) => console.warn(warning))
```

Both functions take a `Blob`, `File`, `ArrayBuffer` or `Uint8Array` and return a `Promise<Blob>`. If you already have a Word document, call `toRtf(docxFile)` directly.

An untouched RTF file retains its original bytes. After edits, the writer rebuilds RTF from the Word document model. It supports Unicode text, formatting, colors, paragraph alignment, links, nested tables and PNG/JPEG images. Lists may become static text. Comments, revision history, embedded objects, equations and complex layouts may change or disappear. Keep the original and consider exporting DOCX as well.

## Extensions

Register only the features you need. `open` detects the format from the file contents and initializes matching extensions. It throws when no registered extension supports the file. Each document has independent state.

```ts
import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'
import { WordComments } from 'bm-office/word/comments'
import { ExcelRows } from 'bm-office/excel/rows'
import { SlideText } from 'bm-office/powerpoint/text'

const office = createOffice({ extensions: [WordText, WordComments, ExcelRows, SlideText] })
const doc = await office.open(file)
if (doc.kind === 'docx') {
  console.log(await doc.text(), await doc.comments())
} else if (doc.kind === 'xlsx') {
  console.log(await doc.rows(0))
} else {
  console.log(await doc.slideText(0))
}
```

For Word text alone, use `extensions: [WordText]` and remove the other imports. TypeScript infers `doc.text()` without a `kind` check. Every registered extension contributes to the bundle.

- `text()` reads body text in XML order and skips deleted content. `comments()` returns the comment list.
- `rows(i)` reads a worksheet. Each row has `index` and `cells` with `column` and `value`. Zero-based indices may skip blanks. Formulas return cached values or `null`. Numeric dates stay numeric.
- `slideText(i)` reads text directly on the slide in XML order, excluding notes and inherited master content. Both index arguments default to zero.

For editing, saving, recalculation and layout use the full modules below.

### Write an extension

`setup` receives the open OPC package and the main part path. Return a function to defer reading until called. Use a unique name within each format. Extensions have access to file contents, so only register trusted code.

```ts
import { createOffice, defineExtension } from 'bm-office'

const HasFootnotes = defineExtension({
  format: 'docx',
  name: 'hasFootnotes',
  setup:
    ({ pkg, path }) =>
    async () => {
      const rels = await pkg.rels(path)
      return [...rels.values()].some((r) => !r.external && r.type.endsWith('/footnotes') && pkg.has(r.target))
    },
})
const doc = await createOffice({ extensions: [HasFootnotes] }).open(file)
console.log(await doc.hasFootnotes())
```

## Tree shaking

Import named functions so Vite and Rolldown can remove unused code during production builds.

```ts
import { colName } from 'bm-office/excel'

console.log(colName(26)) // AA
```

Load code on demand with `const { open } = await import('bm-office/word')` when a user selects a DOCX file. Dynamic lookups such as `excel[key]` can force the bundler to retain the entire module.

## Create a blank file

All three modules export `newFile()` for a `Blob` and `create()` for an open document. This example creates an A4 DOCX file and a separate Word document.

```ts
import { create, newFile } from 'bm-office/word'

const blob = await newFile({ language: 'en-US', paper: 'a4' })
const doc = await create({ language: 'en-US' })
```

Download the DOCX newsletter, XLSX budget or PPTX plan from the [Playground](./playground).

## Word · DOCX {#word}

Read paragraphs and tables, lay out the document and preview its first page.

```ts
import { open, readDocx, docxPages, FontBook, canvasMeasurer, pageToSvg } from 'bm-office/word'

const doc = await open(file)
const input = await readDocx(doc)
const pages = await docxPages(input, {
  fonts: new FontBook([]).forPlatform(canvasMeasurer()),
  part: (name) => doc.pkg.zip.bytes(name),
})
if (pages.length) {
  const svg = pageToSvg(pages[0], { words: true })
  const img = new Image()
  img.src = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }))
  img.onload = img.onerror = () => URL.revokeObjectURL(img.src)
  document.body.append(img)
}
```

Display SVG from external documents in an `img` element. Avoid injecting SVG markup into the page.

### Optional Word comments

`bm-office/word` skips comment processing by default. `doc.comments` is `undefined`. Saving an unedited document preserves the comments and their anchors.

For reading comments, changing them or editing annotated text, start with `bm-office/word/comments`. It has the same Word API and enables comment handling for `open()` and `create()`.

```ts
import { open, readDocx, saveDocx } from 'bm-office/word/comments'

const doc = await open(file)
await readDocx(doc)
const [first] = doc.comments.list()
if (first) doc.comments.put(first.id, { ...first, text: 'Approved' })
const saved = await saveDocx(doc)
```

You can dynamically import `bm-office/word/comments` when entering review mode. Reopen the original file if you previously opened it with the default module.

## Excel · XLSX {#excel}

Sheets, rows and columns are zero-based. This example reads A1 on the first sheet.

```ts
import { open } from 'bm-office/excel'

const workbook = await open(file)
console.log(workbook.sheets.map((sheet) => sheet.name))
if (workbook.sheets.length) {
  await workbook.loadSheet(0, () => {})
  const cell = await workbook.cell(0, 0, 0)
  console.log(cell?.value, cell?.validation?.prompt, cell?.filled)
}
```

`validation.prompt` holds the input hint when enabled. `filled` describes the array formula, anchor and result range when visible.

When using a spreadsheet editor, call `await editor.setCells(0, inputs, { validate: true })` to validate user input. A violation of a required formula or list rule rejects the batch. Use `await editor.refused(0, inputs, { validate: true })` to inspect rejected cells before writing. Bulk writes skip validation by default.

## PowerPoint · PPTX {#powerpoint}

Read the slide count and load the first slide only if the presentation contains one.

```ts
import { open } from 'bm-office/powerpoint'

const deck = await open(file)
console.log(deck.meta.count)
if (deck.meta.count) console.log(await deck.slide(0))
```
