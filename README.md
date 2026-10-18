# Xưởng Chữ · PDF sang Word

Chuyển PDF sang `.docx` ngay trong trình duyệt. File không rời khỏi máy người dùng.

**Dùng thử:** https://phphucdev-tech.github.io/pdf2word/

## Hai chế độ

- **Sửa được chữ** — dựng lại đoạn văn từ vị trí chữ trong PDF: giữ đậm/nghiêng, cỡ chữ, tiêu đề, căn lề, khổ giấy và hình ảnh nhúng. Trang scan (không có lớp chữ) tự giữ thành ảnh.
- **Giữ nguyên bố cục** — mỗi trang thành một ảnh JPEG trong file Word, giống bản gốc nhưng không sửa được chữ.

Hỗ trợ PDF có mật khẩu, nhiều file cùng lúc, tối đa 150 MB mỗi file.

## Cấu trúc

```
index.html        giao diện
css/style.css     style (light/dark)
js/app.js         hàng chờ, kéo thả, trạng thái
js/convert.js     engine PDF → DOCX
vendor/           pdf.js 4.10.38, docx 9.0.2 (bản build, không sửa)
```

Không có bước build. Chạy local: `python -m http.server` rồi mở `http://localhost:8000`.
