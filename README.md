# Phiếu tính giá căn hộ Green Skyline

Web tính giá theo đúng công thức trong file PTG Excel của Green Skyline, đọc giỏ hàng Google Sheet mỗi 60 giây.

## Cập nhật file PTG (làm được trên điện thoại)
1. Mở thư mục `ptg` của repo này trên GitHub.
2. Bấm **Add file → Upload files**, chọn file PTG mới (.xlsx hoặc .xlsm), bấm **Commit changes**.
3. Đợi khoảng 1 phút rồi tải lại trang web.

Nếu thư mục có nhiều file, web dùng file được tải lên gần nhất.

Web tự tìm các ô theo nhãn, nên khi CĐT đổi chiết khấu, lịch thanh toán, chính sách hỗ trợ lãi suất hay giỏ VAT trong file PTG thì web tự theo. Cần giữ nguyên các nhãn sau:
- Sheet phiếu (sheet đang hiện): "Mã sản phẩm", "Đơn giá/m2 GFA", "Thanh toán đủ 10% trong vòng 72h", "Chiết khấu mua sỉ", "Đặt cọc xác nhận giữ chỗ", "CHIẾT KHẤU LỊCH THANH TOÁN" (ô "THANH TOÁN …" bên dưới), "Giá bán căn hộ", "Giá bán căn hộ bao gồm VAT", "Kinh phí bảo trì", "Tổng giá căn hộ", "Tổng Chiết khấu CTBH". Ô ngày ký HĐMB là ô có công thức `=TODAY()`.
- Sheet ẩn: bảng "Các loại lịch thanh toán" (tên các phương thức) và sheet giỏ hàng nội bộ có cột "TÊN SẢN PHẨM".
- Ảnh phiếu lấy đúng vùng in (Print Area) của sheet phiếu.

## Giỏ hàng
Hiện chỉ dùng giỏ **Pitaland** (đã bỏ giỏ hàng chung). Khai báo ở `SOURCES` đầu phần script trong `index.html` (id file + gid của tab); nếu sau này thêm giỏ khác thì giỏ đứng trước được ưu tiên, căn chỉ có ở giỏ sau vẫn được thêm. Link giỏ hàng hiện ở mục **Tài liệu** cuối trang: sửa trong `index.html` (khối `docsCard`). Link giỏ hàng chung chỉ để xem, web không đồng bộ.
- File Google Sheet phải để quyền **Bất kỳ ai có đường liên kết – Người xem**.
- Bỏ các dòng đang **ẩn**, các căn tô **đỏ** (đã cọc) và các căn có cột "Tình trạng" là SOLD / đã bán / đã cọc / lock. Căn trùng trong 1 giỏ: lấy dòng đầu tiên.
- Căn bị ẩn / tô đỏ / đã bán ở giỏ ưu tiên thì không lấy lại từ giỏ sau. Căn ở giỏ ưu tiên mà thiếu đơn giá thì lấy đơn giá từ giỏ sau.
- Đồng bộ mỗi 30 giây và mỗi khi mở lại trang: căn mới tự thêm, căn bán / xoá tự mất. Giỏ lỗi tạm thời thì dùng dữ liệu lần đọc gần nhất (tối đa 10 phút).
- Nếu file tắt quyền tải xuống của người xem, web đọc bản xem (CSV) của tab: bản này không thấy màu ô và dòng ẩn, chỉ lọc theo cột "Tình trạng". Muốn đọc đủ, bật "Người xem có thể tải xuống, in và sao chép" trong Chia sẻ → ⚙.
- Phương thức có chữ "VAY" dùng **đơn giá có vay**, các phương thức khác dùng **đơn giá không vay**.

## Các file
- `index.html` – giao diện, đồng bộ giỏ hàng, lọc căn, tải ảnh / PDF / Excel, mục Tài liệu (file PTG + link giỏ hàng). Phiếu xem trước hiện ngay bằng HTML rồi tự đổi dần thành ảnh (nhấn giữ để lưu).
- `ptg.js` – đọc file PTG và tính bằng HyperFormula (GPLv3) với chính công thức Excel trong file.
- `gio.js` – đọc giỏ hàng Google Sheet (gồm màu ô và dòng ẩn).
- `ptg/` – file PTG đang dùng.

## Cập nhật web
Mỗi lần sửa web, đổi chuỗi `VERSION` trong `index.html` (và `?v=` sau `ptg.js`, `gio.js`). Trang đang mở trên điện thoại sẽ tự tải lại bản mới trong vòng 30 giây hoặc khi mở lại trang, không bị kẹt bản cũ trong bộ nhớ đệm.

## Giỏ thêm (căn nhập tay)
Trong `SOURCES` của `index.html` có mục `Giỏ thêm`: mỗi dòng `[mã căn, loại, thông thủy, tim tường, đơn giá không vay, đơn giá có vay]`. Thêm / xoá dòng để thêm / bớt căn (nhớ đổi `VERSION`). Giỏ Pitaland ưu tiên hơn nếu trùng mã; căn Pitaland tô đỏ / ẩn thì không lấy từ giỏ thêm.

## Lọc căn giá tốt (tools/)
`tools/loc-can.js` tính giá mọi căn còn bán y như web và in 5 căn rẻ nhất mỗi loại (giá từ thanh toán nhanh đến vay).
Chạy: `cd tools && npm install && node loc-can.js <file giỏ Pitaland .xlsx> [số căn mỗi loại]` (không có file thì tự tải từ Google Sheets).
