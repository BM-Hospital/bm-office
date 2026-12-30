# Hướng dẫn BM Office

Cài một gói `bm-office` và chọn đường dẫn import theo nhu cầu.

| Bạn muốn                                                    | Import                                                        |
| ----------------------------------------------------------- | ------------------------------------------------------------- |
| [Nhúng giao diện chỉnh sửa](#editor)                        | `bm-office/editor`                                            |
| [Chuyển đổi RTF và DOCX](#rtf)                              | `bm-office/word/rtf`                                          |
| [Chỉ đọc chữ, dòng dữ liệu hoặc slide](#extensions)         | `bm-office` + extensions                                      |
| [Word](#word) · [Excel](#excel) · [PowerPoint](#powerpoint) | `bm-office/word` · `bm-office/excel` · `bm-office/powerpoint` |

[Thử trong Playground →](./playground) · [Cài bằng AI với SKILL.md →](./skill)

Trong Playground, bạn có thể chỉnh sửa tệp mẫu hoặc mở tệp từ máy. Khi mở RTF, nhấn **Ctrl+S** để tải xuống bản đã sửa dưới dạng `.rtf`. Tệp gốc trên máy vẫn giữ nguyên.

## Cài đặt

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

Hàm `open` nhận `Blob` (bao gồm `File` của trình duyệt), `ArrayBuffer` hoặc `Uint8Array`. Các ví dụ bên dưới dùng biến `file` lấy từ ô chọn tệp.

## Nhúng trình soạn thảo {#editor}

Giao diện cần `react` và `react-dom` phiên bản 18 trở lên, kể cả khi nhúng trong Vue. Nếu chưa có, chạy `pnpm add react react-dom`. Trong ứng dụng SSR, chỉ khởi tạo trên trình duyệt.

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
  if (!file || (dirty && !confirm('Bỏ thay đổi chưa lưu?'))) return
  input.disabled = true
  try {
    const { mount } = await import('bm-office/editor')
    viewer?.destroy()
    dirty = false
    viewer = mount(host, {
      src: file,
      name: file.name,
      editable: true,
      locale: 'vi-VN',
      onDirtyChange: (value) => {
        dirty = value
      },
    })
  } finally {
    input.disabled = false
  }
}
```

Nhấn **Ctrl+S** để tải bản sao. Khi rời màn hình, gọi `viewer?.destroy()`. Với React, dùng `DocViewer` từ cùng module. Để tự lưu, truyền `onSave: async (file, name) => { ... }` cho `mount`. Đợi máy chủ phản hồi và báo lỗi bằng `throw` nếu lưu thất bại.

### Điều khiển Word từ ứng dụng

Khi Word đã mở xong, dùng `viewer.controller` từ ví dụ trên. Trong ví dụ này, `imageBlob` và `otherImageBlob` là hai ảnh do người dùng chọn.

```ts
const editor = viewer!.controller
const unsubscribe = editor.onChange(() => {
  dirty = true
})
editor.replaceText('<#NAME;>', 'Nguyễn An')
editor.insertText('Nội dung tại con trỏ')
await editor.insertImage(imageBlob)
const selected = editor.getImages().find((image) => image.selected)
if (selected) await editor.replaceImage(selected.id, otherImageBlob)
const text = editor.getText()
const raw = await editor.getRTF()
// Chỉ gọi khi cần thay toàn bộ tài liệu
// await editor.setRTF(raw)
unsubscribe()
```

`getRTF()` trả về chuỗi byte RTF, mỗi ký tự ứng với một byte. Dùng `getRTFBlob()` để tải tệp hoặc gửi nhị phân. Cả hai giữ trạng thái chưa lưu và không gọi `onSave`. Nếu tài liệu thay đổi trong khi xuất, hãy đọc lại. `setRTF()` thay toàn bộ tài liệu, kể cả chỉnh sửa chưa lưu. Lưu trước nếu cần giữ bản cũ.

`replaceText` phân biệt hoa thường, hỗ trợ cả ô bảng và chuỗi nằm trên nhiều đoạn định dạng trong một đoạn văn. Phạm vi là thân tài liệu, chưa gồm đầu trang, chân trang hoặc hộp chữ. Kích thước ảnh tính bằng point. Lấy lại ID ảnh sau khi thay đổi nội dung.

### Chỉnh sửa bảng trong Word

Bấm vào ô để nhập nội dung, kể cả trong bảng lồng nhau. Di chuột lên bảng rồi kéo ô vuông ở góc dưới bên phải để thay đổi chiều rộng và chiều cao. Kéo đường phân cách giữa các cột để chỉnh riêng chiều rộng cột. Chiều cao hàng tối thiểu phụ thuộc vào nội dung. Tay nắm ở góc chỉ hiện khi bảng nằm trọn trên một trang.

### RTF và DOCX {#rtf}

Trong Playground, chọn **Mở tệp** và chọn tệp `.rtf` hoặc `.docx`. Mở **Tệp → Tải xuống dưới dạng** để chọn định dạng khác. Khi chỉ cần chuyển đổi, có thể bỏ qua bước cài React.

```ts
import { toDocx, toRtf } from 'bm-office/word/rtf'

const docx = await toDocx(rtfFile)
const rtf = await toRtf(docx, (warning) => console.warn(warning))
```

Hai hàm nhận `Blob`, `File`, `ArrayBuffer` hoặc `Uint8Array` và trả về `Promise<Blob>`. Nếu đã có tệp Word, gọi thẳng `toRtf(docxFile)`.

Editor dùng mô hình Word để chỉnh sửa. Nếu chưa sửa RTF, bản RTF tải xuống giữ nguyên từng byte. Sau khi sửa, editor tạo lại RTF từ nội dung hiện tại. Bộ ghi hỗ trợ tiếng Việt, kiểu chữ, màu, căn đoạn, liên kết, bảng lồng nhau và ảnh PNG/JPEG. Danh sách có thể thành văn bản tĩnh. Bình luận, lịch sử sửa, đối tượng nhúng, công thức và bố cục phức tạp có thể bị mất hoặc thay đổi. Nên giữ bản gốc và tải thêm bản DOCX nếu cần tiếp tục chỉnh sửa những thành phần này.

## Extensions

Đăng ký từng tính năng theo nhu cầu. `open` nhận dạng tệp từ nội dung và chỉ khởi tạo extension khớp định dạng. Nếu chưa đăng ký extension nào cho định dạng đó, `open` báo lỗi. Mỗi lần mở có trạng thái riêng.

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

Nếu chỉ cần nội dung Word, giữ `extensions: [WordText]` và bỏ các import khác. TypeScript suy ra `doc.text()` ngay, không cần kiểm tra `kind`. Mỗi extension đã đăng ký đều chiếm chỗ trong bundle kể cả khi chưa gọi phương thức.

- `text()` lấy văn bản trong phần thân Word theo thứ tự XML, bỏ nội dung đã xóa. `comments()` trả về danh sách bình luận.
- `rows(i)` đọc một worksheet. Mỗi dòng có `index` và `cells`, mỗi ô có `column` và `value`. Các chỉ số bắt đầu từ 0 và có thể nhảy qua vị trí trống. Công thức dùng kết quả lưu trong tệp hoặc `null` nếu thiếu. Ngày lưu dạng số vẫn là số.
- `slideText(i)` lấy văn bản trực tiếp trên slide theo thứ tự XML, không gồm ghi chú và nội dung kế thừa từ slide chủ. Cả hai hàm nhận chỉ số mặc định là 0.

Để chỉnh sửa, lưu, tính lại công thức hay hiển thị bố cục, dùng các module đầy đủ bên dưới.

### Viết extension riêng

`setup` nhận gói OPC đã mở cùng đường dẫn phần chính. Trả về một hàm để trì hoãn việc đọc tới lúc gọi. Tên phải duy nhất trong cùng định dạng. Chỉ đăng ký mã đáng tin cậy vì extension có quyền truy cập nội dung tệp.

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

Import trực tiếp hàm cần dùng để Vite và Rolldown loại bỏ các module dư khi build production.

```ts
import { colName } from 'bm-office/excel'

console.log(colName(26)) // AA
```

Để tải thư viện theo nhu cầu, dùng `const { open } = await import('bm-office/word')` trong hàm xử lý khi người dùng chọn DOCX. Nếu ứng dụng truy cập các hàm bằng tên động như `excel[key]`, bundler có thể phải giữ toàn bộ module.

## Tạo tệp trống

Cả ba module đều có `newFile()` để tạo `Blob` và `create()` để nhận tài liệu đã mở. Ví dụ này tạo một tệp DOCX khổ A4 và một tài liệu Word độc lập.

```ts
import { create, newFile } from 'bm-office/word'

const blob = await newFile({ language: 'vi-VN', paper: 'a4' })
const doc = await create({ language: 'vi-VN' })
```

Bạn cũng có thể tải bản tin DOCX, bảng chi phí XLSX hoặc kế hoạch PPTX từ [Playground](./playground).

## Word · DOCX {#word}

Đọc nội dung thành các khối văn bản và bảng, sau đó dàn trang để xem trước.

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

Khi xem tài liệu từ nguồn bên ngoài, hãy hiển thị SVG bằng thẻ `img`. Tránh chèn trực tiếp chuỗi SVG vào HTML.

### Bình luận Word (tùy chọn)

`bm-office/word` mặc định bỏ qua nội dung bình luận. `doc.comments` là `undefined`. Khi mở và lưu lại tài liệu chưa chỉnh sửa, bình luận và vị trí đánh dấu vẫn được giữ trong tệp.

Nếu cần đọc, sửa bình luận hoặc chỉnh sửa văn bản có bình luận, mở tệp ngay từ đầu bằng `bm-office/word/comments`. Đường dẫn này có cùng API Word và bật xử lý bình luận cho `open()` và `create()`.

```ts
import { open, readDocx, saveDocx } from 'bm-office/word/comments'

const doc = await open(file)
await readDocx(doc)
const [first] = doc.comments.list()
if (first) doc.comments.put(first.id, { ...first, text: 'Đã duyệt' })
const saved = await saveDocx(doc)
```

Có thể dùng `await import('bm-office/word/comments')` khi người dùng chọn chế độ duyệt tài liệu. Nếu tệp đã mở ở chế độ mặc định, hãy mở lại từ tệp gốc bằng module này.

## Excel · XLSX {#excel}

Chỉ số trang tính, hàng và cột bắt đầu từ 0. Ví dụ này đọc ô A1 trên trang tính đầu tiên.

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

`validation.prompt` chứa hướng dẫn nhập liệu khi tệp bật tùy chọn này. `filled` cho biết công thức mảng, ô gốc và vùng kết quả nếu công thức được phép hiển thị.

Khi nhận dữ liệu người dùng nhập, gọi `await editor.setCells(0, inputs, { validate: true })`. Nếu một ô vi phạm giới hạn công thức hoặc quy tắc danh sách bắt buộc, cả lần ghi bị từ chối. Có thể dùng `await editor.refused(0, inputs, { validate: true })` để lấy vị trí và thông báo trước khi ghi. Mặc định không bật kiểm tra này khi nhập dữ liệu hàng loạt.

## PowerPoint · PPTX {#powerpoint}

Đọc số trang chiếu và chỉ lấy nội dung trang đầu tiên khi có dữ liệu.

```ts
import { open } from 'bm-office/powerpoint'

const deck = await open(file)
console.log(deck.meta.count)
if (deck.meta.count) console.log(await deck.slide(0))
```
