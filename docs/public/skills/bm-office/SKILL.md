---
name: bm-office
description: Install and integrate bm-office in a web project for Word, RTF, Excel or PowerPoint editing, document extraction and RTF conversion. Use when adding BM Office, wiring its save or zoom controls, or reducing its bundle size.
---

# BM Office integration

Implement the requested integration in the current project. Follow its framework, package manager, workspace boundaries and existing UI. If the user only asks to get started, add a small local file picker and editable preview with download in an appropriate page. Report the route and how to run it.

## Choose the smallest module

Inspect package.json and the lockfile first. Install the single npm package `bm-office` in the consuming workspace. Use the existing package manager, for example `pnpm add bm-office` or `npm install bm-office`. Check the installed exports and types. These examples target 0.1.1.

- For interactive editing, import `bm-office/editor` dynamically in the browser. It requires react and react-dom 18+ even with Vue or vanilla JavaScript. Keep compatible existing versions or install both with the same major version. Include matching React types for TypeScript as needed.
- For data only, skip React. Choose `bm-office/word`, `bm-office/excel` or `bm-office/powerpoint` for full document APIs. Use `bm-office/word/comments` from the first open if comments are required.
- For text or rows, register only needed extensions. Other available imports include ExcelRows from `bm-office/excel/rows` and SlideText from `bm-office/powerpoint/text`.

```ts
import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'

export async function readWord(file: File) {
  const doc = await createOffice({ extensions: [WordText] }).open(file)
  return doc.text()
}
```

## Embed the editor

Use a dedicated empty element with a visible height, e.g. 75vh. Accept .docx, .rtf, .xlsx and .pptx in the file picker. Run after mount and after selecting a File. In SSR apps keep this code on the client.

```ts
export async function openOffice(host: HTMLElement, file: File) {
  const { mount } = await import('bm-office/editor')
  return mount(host, { src: file, name: file.name, editable: true })
}
```

Keep one mounted viewer per host. Guard unsaved edits with onDirtyChange. Destroy the old viewer before replacement and call viewer.destroy() on unmount. Ignore stale async loads. In React, DocViewer and createViewerController from the same entry point can replace mount. Keep the controller and source File stable across renders.

## Save and verify

- By default Ctrl+S downloads a copy. For an existing persistence API, pass an async onSave(file, name) to mount. Await the write and throw on failure. Keep files local unless upload is requested.
- After Word loads, use viewer.controller.getText(), replaceText(key, value), or await viewer.controller.getRTFBlob(). For a raw RTF byte string use await viewer.controller.getRTF(). These reads do not trigger onSave. Avoid serializing on every keystroke. Unsubscribe from onChange when done. setRTF replaces the entire document.
- For conversion import toDocx and toRtf from `bm-office/word/rtf`. Both accept file bytes or a Blob and return a Promise of a Blob. Keep the original when round-tripping complex layouts.
- Use controller.zoomIn(), zoomOut() and setZoom('fit') for custom zoom controls.
- Run focused type checks, tests and a production build. With a synthetic sample, verify open, edit, save and reopen. For extraction verify known text or cell values. Report what was actually tested and remaining limitations.

Guide: https://bm-hospital.github.io/bm-office/en/guide.html
Source: https://github.com/BM-Hospital/bm-office
