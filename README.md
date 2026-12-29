# BM Office

[GitHub Pages](https://bm-hospital.github.io/bm-office/) · [Playground](https://bm-hospital.github.io/bm-office/playground.html) · [Releases](https://github.com/BM-Hospital/bm-office/releases)

CI kiểm tra các pull request vào `main`, các lần đẩy lên `main` và tag mới. Sau khi kiểm tra thành công, `main` cập nhật GitHub Pages. Mỗi tag mới tạo GitHub Release hoặc đính kèm gói `.tgz` vào release đã có.

Để phát hành lên npm, tạo tag mới trên `main` trong GitHub Releases. CI dùng secret `NPM_TOKEN` để phát hành chính gói `.tgz` đã kiểm tra. Phiên bản lấy từ tag và chỉ được cập nhật trong môi trường CI.

- `v0.1.0` hoặc `0.1.0` phát hành `bm-office@0.1.0` với nhãn `latest`.
- `v0.2.0-beta.1` phát hành bản thử nghiệm với nhãn `next`.
- Tag không theo mẫu phiên bản chỉ tạo GitHub Release. Chỉnh sửa release mà không tạo tag mới không kích hoạt phát hành.

Gói npm `bm-office` cung cấp ba module ESM cho trình duyệt và Node.js, kèm kiểu TypeScript. Cài bằng `pnpm add bm-office` và import theo định dạng cần dùng.

| Import                 | Định dạng | Đọc và lưu                                                               |
| ---------------------- | --------- | ------------------------------------------------------------------------ |
| `bm-office/word`       | DOCX      | `readDocx(doc)` trước khi gọi `saveDocx(doc)`                            |
| `bm-office/excel`      | XLSX      | `book.loadSheet`, `book.block`, `XlsxEditor.setCells`, `XlsxEditor.save` |
| `bm-office/powerpoint` | PPTX      | `deck.slide`, `deck.setText`, `deck.save`                                |

Mỗi module có `open(input)` nhận Blob, Uint8Array hoặc ArrayBuffer, `newFile(options?)` tạo Blob trống và `create(options?)` mở tài liệu mới. Xem [ví dụ](docs/guide.md) và [kiểm thử API](tests/packages.test.ts).

### Trình chỉnh sửa trên trình duyệt

Cài thêm `react` và `react-dom` khi dùng giao diện. `bm-office/editor` có thanh công cụ, bảng tính tương tác, chỉnh sửa slide, bình luận, hoàn tác và lưu bản sao. Worker được đóng gói cùng editor. Các module chỉ đọc vẫn hoạt động độc lập.

```ts
const { mount } = await import('bm-office/editor')
const editor = mount(container, { src: file, name: file.name, editable: true })
// Khi gỡ giao diện, gọi editor.destroy()
```

Mở RTF rồi nhấn **Ctrl+S** để lưu bản sao `.rtf`. Menu **Tệp → Tải xuống dưới dạng** cho phép chọn RTF hoặc DOCX. Dùng `toDocx(rtf)` và `toRtf(docx)` từ `bm-office/word/rtf` để chuyển đổi hai chiều mà không cần React. Xem [giới hạn khi lưu RTF](docs/guide.md#rtf).

## Chỉ nạp tính năng cần dùng

```ts
import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'

const office = createOffice({ extensions: [WordText] })
const doc = await office.open(file)
console.log(await doc.text())
```

Để đọc thêm bình luận, import `WordComments` từ `bm-office/word/comments` và thêm vào mảng `extensions`. Mỗi cấu hình có danh sách riêng. Xem [cách ghép extension và viết extension riêng](docs/guide.md#extensions) và [số đo bundle](bench/README.md).

## Cấu trúc mã nguồn

`bm-office` là gói npm phát hành từ thư mục gốc. Ba workspace định dạng đều phụ thuộc vào `bm-office-core` qua `workspace:*`. Rolldown đưa mã dùng chung vào bản phát hành, người dùng chỉ cần cài `bm-office`.

```text
packages/
  editor/
    index.ts          bm-office/editor
    rtf.ts            bm-office/word/rtf
    src/              giao diện React, worker, chuyển đổi và các lệnh chỉnh sửa
  core/
    index.ts          bm-office (createOffice, defineExtension)
    src/              ZIP, OPC, XML, OOXML, DrawingML, biểu đồ, font, SVG
  word/
    index.ts          bm-office/word
    text.ts           bm-office/word/text
    comments.ts       bm-office/word/comments (tùy chọn)
    src/              parser, writer, text, fields, tables, layout, drawing
  excel/
    index.ts          bm-office/excel
    rows.ts           bm-office/excel/rows
    src/              workbook, formula, edit, data, format, io, layout, drawing
  powerpoint/
    index.ts          bm-office/powerpoint
    text.ts           bm-office/powerpoint/text
    src/              parser, presentation-xml, comments, fit, draw, prune
docs/                 VitePress và Playground
tests/                Kiểm thử API, định dạng và ranh giới workspace
bench/                Đo tốc độ đọc, độ phức tạp và kích thước bundle
scripts/              Build JavaScript và khai báo TypeScript
```

### Bình luận Word

Mặc định `bm-office/word` bỏ qua bình luận và `doc.comments` là `undefined`. Khi cần đọc bình luận hoặc sửa văn bản có bình luận, dùng `open` từ `bm-office/word/comments`. Không cần cài thêm gói. Xem [ví dụ](docs/index.md).

### Đặt mã mới ở đâu?

- Logic của một định dạng nằm trong `packages/<định dạng>/src`. Mỗi `index.ts` chỉ khai báo API công khai của định dạng đó.
- Module được ít nhất hai định dạng cùng sử dụng có thể đưa vào `packages/core/src`. Ví dụ Word và Excel đều đọc hình vẽ qua `bm-office-core/drawingml/renderer`. Mã đọc slide, chỉnh sửa nội dung và lưu PPTX nằm trong `packages/powerpoint`.
- Dùng import tương đối trong cùng workspace. Từ một định dạng, import thẳng module dùng chung qua `bm-office-core/...`. Giữ các phụ thuộc một chiều để từng định dạng có thể build độc lập.
- `tests/workspaces.test.ts` kiểm tra đồ thị import và re-export, kể cả kiểu TypeScript. Chạy `pnpm test` để phát hiện phụ thuộc chéo và tệp không còn được dùng.

## Phát triển

Dùng Node 24.21 và pnpm 10.34.9. Chạy tại thư mục gốc.

```sh
pnpm install --frozen-lockfile
pnpm docs:dev
```

Workspace riêng `bm-office-docs` quản lý VitePress và Vue trong `docs/package.json`. Chạy `pnpm docs:dev` từ thư mục gốc hoặc `pnpm dev` trong `docs`. Muốn thêm thư viện chỉ dùng cho tài liệu, chạy `pnpm --filter bm-office-docs add <tên-gói>`.

Mở `/playground` trên máy chủ VitePress để sửa tệp mẫu hoặc tệp cục bộ. Chạy `pnpm build` rồi `pnpm test:editor` khi máy chủ đang chạy để thử lưu và đọc lại tệp bằng Chrome. Có thể đặt `EDITOR_URL` để kiểm thử máy chủ khác. Bản tĩnh của tài liệu nằm ở `docs/dist`.

```sh
pnpm typecheck
pnpm test
pnpm lint
pnpm format:check
pnpm build
pnpm docs:build
pnpm bench
pnpm bench:scale
pnpm bench:bundle
```

Chạy `pnpm pack` ở thư mục gốc để build và đóng gói cả ba module từ `dist`. Oxfmt giữ nguyên định dạng mã fork trong `packages/*/src` để dễ so sánh với nguồn. Oxlint có ngoại lệ riêng cho các quy ước viết mã trong các thư mục này.

## Kết quả mở và đọc tài liệu

Đo ngày 29/12/2026 trên Windows x64, Intel Core i5-1145G7, Node 24.21.0. Trung vị 40 cặp chạy luân phiên sau 10 lượt làm nóng mỗi bên. Hai bên đọc cùng dữ liệu và kiểm tra đầu ra bằng `deepStrictEqual` ở cặp đầu tiên.

| Dữ liệu tổng hợp              | office-engine | bm-office | Giảm thời gian |
| ----------------------------- | ------------: | --------: | -------------: |
| DOCX 1.000 đoạn               |      30,98 ms |  28,39 ms |          8,38% |
| XLSX 2.000 × 8 ô              |      98,45 ms |  54,85 ms |         44,28% |
| PPTX 40 slide × 8 hộp văn bản |      66,45 ms |  55,43 ms |         16,58% |

Đây là một lần đo trong RAM, chưa bao gồm trình duyệt, dàn trang, ghi tệp hoặc thời gian tải gói. Chênh lệch thay đổi theo tải máy và dữ liệu. Xem [cách chạy lại](bench/README.md).

## Nguồn và thay đổi

Fork từ `p10node/office-engine` tại `c88a5cfd7bb915560e5494833f5b29b91fa20ece`. Giữ [giấy phép MIT](LICENSE) của p10node.

- Tận dụng phần cuối ZIP đã đọc, gộp đếm byte và kiểm CRC, kiểm tra kích thước ZIP64.
- Áp dụng giới hạn độ sâu XML khi gặp thẻ đóng dư và giới hạn kích thước thẻ khi đọc nhiều khối.
- Giảm cấp phát khi hợp nhất kiểu Word, đọc địa chỉ ô và định dạng số nguyên Excel. Chặn chỉ số cột vô hạn.
- Kiểm thử mở sai định dạng, lưu và đọc lại, công thức, bố cục và kết xuất SVG của các tệp mẫu.
