# So sánh thời gian mở và đọc Office

## Kích thước JavaScript sau tree shaking

`pnpm bench:bundle` build gói rồi dùng Vite 8.4.6 và Rolldown 1.6.0 để bundle từng export riêng qua đường dẫn npm. Script chạy thử từng bundle, đo byte sau minify và gzip, kiểm tra giới hạn dung lượng của ba hàm tiện ích. Số liệu dưới đây là byte trước gzip. Mốc cũ là bm-office khi mỗi định dạng được gộp thành một tệp JS.

| Import                   |   Trước |     Sau |
| ------------------------ | ------: | ------: |
| Excel `colName`          | 253.648 |     177 |
| Excel `formatGeneral`    | 253.497 |   3.366 |
| Word `textToParas`       |  69.148 |   1.306 |
| Word `open` mặc định     | 443.254 | 394.823 |
| Word `open` có bình luận | 443.254 | 411.542 |
| Excel `open`             | 528.008 | 474.681 |
| PowerPoint `open`        | 333.638 | 329.085 |

### Extension chỉ đọc

Mỗi lần đo gồm `createOffice` và đúng các extension ghi trong bảng. Script đọc tệp mẫu bằng JavaScript đã bundle, kiểm tra các module bị loại và giới hạn dung lượng. Các extension chỉ cung cấp một phần chức năng của API đầy đủ.

| Extension               | Minify (byte) | Gzip (byte) | Gzip của `open` đầy đủ (byte) |
| ----------------------- | ------------: | ----------: | ----------------------------: |
| WordText                |        56.941 |      19.729 |                       137.282 |
| WordComments            |        75.680 |      27.296 |                       143.303 |
| WordText + WordComments |        76.907 |      27.702 |                       143.303 |
| ExcelRows               |        58.437 |      20.280 |                       167.709 |
| SlideText               |        57.242 |      19.849 |                       110.304 |

## Độ phức tạp theo số phần tử

`pnpm bench:scale` đo riêng các thao tác trên mô hình trong RAM. Mỗi hàng dùng 10 lượt làm nóng và trung vị 40 cặp đo. Đơn vị là mili giây, theo thứ tự office-engine → bm-office.

| Thao tác                                      |         500 |        1.000 |        2.000 |
| --------------------------------------------- | ----------: | -----------: | -----------: |
| Word mở rồi đóng N vùng bình luận chồng nhau  | 1,09 → 0,08 |  4,96 → 0,19 | 15,93 → 0,23 |
| Excel `loadNames` với N sheet và N tên cục bộ | 3,47 → 1,02 | 11,38 → 1,99 | 38,92 → 4,34 |

Word dùng Set để thêm và xóa vùng, Excel dùng Map để tra tên sheet. Hai bước này chuyển từ O(N²) sang O(N) trung bình với O(N) bộ nhớ. Bài Word dùng sự kiện XML đã tách sẵn. Bài Excel tạo danh sách sheet và XML tên trên mô hình, không đọc dữ liệu ô. PowerPoint cập nhật số điểm biểu đồ còn lại trong O(1) trung bình mỗi slide và tra cứu nhiều vị trí khung bằng một lượt lập chỉ mục. Chi phí đọc nội dung biểu đồ vẫn phụ thuộc số điểm.

## Thời gian đọc toàn bộ tệp

Chạy `pnpm bench` tại thư mục gốc sau khi cài phụ thuộc. Dùng Node.js 24 và bản gốc ở `../p10node/office-engine` (mốc tham chiếu `c88a5cfd7bb915560e5494833f5b29b91fa20ece`). Có thể đặt biến môi trường `OFFICE_ENGINE` trỏ tới bản sao khác. Kiểm tra mã nguồn ở đường dẫn này trước khi chạy vì benchmark sẽ thực thi mã từ đó.

| Tệp  | Dữ liệu tạo bằng bộ ghi gốc                                   | Đầu ra được so sánh                                     |
| ---- | ------------------------------------------------------------- | ------------------------------------------------------- |
| DOCX | 1.000 đoạn, mỗi đoạn ba phần văn bản, có tiêu đề và định dạng | Toàn bộ khối từ `stream`                                |
| XLSX | Một trang tính, 2.000 dòng × 8 cột, gồm số và chữ             | Tất cả các dòng đã định dạng qua `loadSheet` và `block` |
| PPTX | 40 slide, mỗi slide 8 hộp văn bản, dùng chung mẫu             | Mô hình của từng slide qua `slide`                      |

Rolldown biên dịch cùng tệp `read.mjs` hai lần với cùng cấu hình. Mỗi lượt mở mới ZIP và OPC từ cùng mảng byte trong RAM rồi đọc toàn bộ nội dung trong bảng. Việc biên dịch, tạo tệp và kiểm tra đầu ra nằm ngoài khoảng đo. Cặp khởi động đầu tiên phải trả về kết quả giống nhau theo `deepStrictEqual`. Mỗi lượt kiểm tra số khối, dòng hoặc slide.

Sau 10 lượt khởi động cho mỗi bên, chương trình đo 40 cặp cho mỗi định dạng, luân phiên thứ tự chạy AB và BA trong cùng tiến trình. Bảng kết quả dùng trung vị thời gian thực của mỗi bên. Hệ số tăng tốc bằng thời gian gốc chia thời gian mới. Tỷ lệ thời gian tiết kiệm bằng `(1 − mới / gốc) × 100%`, số âm nghĩa là chậm hơn.

Đặt `BENCH_ROUNDS` thành số chẵn dương để thay đổi số cặp, hoặc `BENCH_RAW=1` để in từng phép đo theo mili giây (mảng gốc trước, bản fork sau). Nên đo khi máy ít tải và so sánh nhiều lần nếu mức chênh lệch nhỏ. Kết quả chỉ phản ánh ba bộ dữ liệu tổng hợp trên Node.js. Cần đo riêng cho khởi động nguội, I/O đĩa, kết xuất giao diện và lưu tệp.
