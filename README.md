# Xưởng Chữ · PDF sang Word

[![CI](https://github.com/phphucdev-tech/pdf2word/actions/workflows/ci.yml/badge.svg)](https://github.com/phphucdev-tech/pdf2word/actions/workflows/ci.yml)

Chuyển PDF sang `.docx` ngay trong trình duyệt. Không có máy chủ, không tài khoản, file không rời khỏi máy người dùng.

**Dùng thử:** https://phphucdev-tech.github.io/pdf2word/

![Giao diện desktop, hàng chờ đã chuyển xong 2 file](docs/screenshots/desktop.webp)

<img src="docs/screenshots/mobile-dark.webp" alt="Giao diện điện thoại, chế độ tối" width="260" align="right">

## Tính năng

- **Hai chế độ xuất**
  - *Sửa được chữ*: dựng lại đoạn văn từ toạ độ chữ trong PDF. Giữ đậm/nghiêng, cỡ chữ, tiêu đề, căn lề, khổ giấy, hướng trang và hình nhúng.
  - *Giữ nguyên bố cục*: mỗi trang thành một ảnh JPEG, giống bản gốc nhưng không sửa được chữ.
- Trang scan (không có lớp chữ) tự chuyển sang dạng ảnh, không ra trang trắng.
- PDF có mật khẩu: nhập ngay trên dòng của file, sai mật khẩu thì báo lại tại chỗ.
- Nhiều file một lúc, tối đa 150 MB mỗi file, huỷ được từng file đang chạy.
- Giao diện sáng/tối theo hệ thống, dùng tốt trên điện thoại.

## Engine chuyển đổi (`js/convert.js`)

PDF không có khái niệm "đoạn văn", chỉ có từng mảnh chữ đặt ở toạ độ tuyệt đối. Chế độ *Sửa được chữ* dựng lại cấu trúc theo các bước:

1. **Gom dòng.** Các mảnh chữ cùng baseline ghép thành một dòng; khoảng trống lớn hơn ~18% cỡ chữ được coi là dấu cách.
2. **Gom đoạn.** Dòng mới bắt đầu đoạn mới khi khoảng cách dòng vượt 1,3 lần bước dòng trung bình, khi cỡ chữ đổi, khi thụt đầu dòng, khi gặp ký hiệu danh sách (`•`, `1.`, `a)`, `IV.`…), hoặc khi dòng trước kết thúc sớm so với lề phải. Từ bị ngắt bằng gạch nối cuối dòng được nối lại.
3. **Tiêu đề và căn lề.** Đoạn ngắn có cỡ chữ lớn hơn hẳn thân bài được gán style `Heading 1/2`. Căn trái/giữa/phải/đều được suy ra từ vị trí hai mép của các dòng.
4. **Font.** Tên font nhúng (`ABCDEF+Calibri-Bold`) được tách phần subset, ánh xạ sang font có sẵn trong Word và giữ thuộc tính đậm/nghiêng.
5. **Hình.** Đọc operator list để lấy vị trí và kích thước thật của từng ảnh theo ma trận biến đổi, giải mã cả ảnh 1-bit, thu nhỏ ảnh quá lớn. Ảnh nền phủ trên 80% trang bị bỏ qua để không đè lên chữ.
6. **Trang giấy.** Khổ giấy, hướng trang và lề lấy từ vùng nội dung thật, giới hạn trong khoảng hợp lý.

Chế độ *Giữ nguyên bố cục* render trang ở tỉ lệ 2x rồi chèn ảnh ở 99,5% khổ trang: để đúng 100% thì Word đẩy dấu đoạn xuống một trang trắng thừa.

## Kiểm thử

```bash
npm test
```

Test chạy engine thật trong Node, không mock pdf.js hay docx: sinh PDF mẫu có lớp chữ, chuyển sang DOCX, giải nén `word/document.xml` và kiểm tra

- giữ đủ nội dung chữ và số trang;
- dòng bị ngắt được nối lại thành một đoạn, khoảng trống tách thành đoạn mới;
- dòng lớn và đậm ở đầu trang thành `Heading1`;
- khổ giấy và hướng ngang/dọc khớp bản gốc;
- đầu vào không phải PDF bị từ chối, huỷ job thì dừng với `AbortError`.

CI chạy kiểm tra cú pháp và bộ test trên mỗi push/PR. Khi `main` xanh thì tự deploy lên GitHub Pages; chỉ các file của trang web được đưa lên, không kèm test hay cấu hình CI.

## Cấu trúc

```
index.html             giao diện
css/style.css          style, light/dark
js/app.js              hàng chờ, kéo thả, mật khẩu, huỷ, trạng thái
js/convert.js          engine PDF → DOCX
test/                  test Node (node:test) + PDF mẫu tự sinh
vendor/                pdf.js 4.10.38, docx 9.0.2 (bản build gốc, không sửa)
```

## Chạy local

Không có bước build, chỉ cần một static server (ES module không chạy qua `file://`):

```bash
python -m http.server 8000
# mở http://localhost:8000
```

## Giới hạn đã biết

- Bảng nhiều cột và layout tự do (poster, slide) không dựng lại thành bảng Word; nên dùng chế độ *Giữ nguyên bố cục*.
- Font không có trên máy được thay bằng font gần nhất, nên dòng có thể xuống hàng khác bản gốc một chút.
- Việc chuyển đổi chạy trên luồng chính của tab, nên với PDF rất dài trên máy yếu thì chuyển từng file một.

## Giấy phép

Mã nguồn công khai để xem và đánh giá, xem [LICENSE](LICENSE). pdf.js (Apache-2.0) và docx (MIT) giữ giấy phép riêng trong `vendor/`.
