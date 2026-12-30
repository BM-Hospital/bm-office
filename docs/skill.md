---
title: SKILL.md
outline: false
---

<script setup>
import Skill from './.vitepress/theme/Skill.vue'
</script>

# Cài BM Office bằng AI

Sao chép hướng dẫn dưới đây vào trợ lý AI có quyền làm việc trong dự án. Gửi kèm một yêu cầu mẫu bên dưới hoặc mô tả tính năng bạn cần.

<Skill />

## Yêu cầu mẫu

**Nhúng trình soạn thảo**

```text
Thêm trang Office vào ứng dụng. Cho tôi chọn tệp DOCX, RTF, XLSX hoặc PPTX từ máy, chỉnh sửa và tải bản sao. Chạy thử với tệp mẫu và cho tôi biết cách mở trang.
```

**Đọc dữ liệu Excel**

```text
Dùng ExcelRows đọc trang tính đầu tiên của tệp XLSX và hiển thị 10 dòng xem trước. Chỉ tải phần đọc dữ liệu.
```

## Dùng lại nhiều lần

Nếu trợ lý hỗ trợ skill, lưu tệp thành `bm-office/SKILL.md` trong thư mục skills của trợ lý. Với Codex, dùng `~/.codex/skills/bm-office/SKILL.md`. Mở phiên mới và gọi `$bm-office` kèm yêu cầu.

[Xem hướng dẫn tích hợp →](./guide)
