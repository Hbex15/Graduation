# Quy tắc làm việc với Trung tâm mẫu DNA

## Phạm vi

- Ứng dụng Google Apps Script bound với Google Sheets hiện có, không dùng Web App.
- Toàn bộ mã sản xuất vẫn nằm trong `Code.gs`. Không chia mã Apps Script thành nhiều file. Các file kiểm tra/tài liệu chỉ phục vụ phát triển.
- Giao diện và hướng dẫn dùng tiếng Việt. Sửa theo yêu cầu, không thêm các luồng xác nhận hoặc kiểm tra lặp gây chờ.
- Đọc HANDOFF.md trước khi sửa. Chưa có xác nhận chạy thực tế Google cho bản R36.

## Bảo toàn dữ liệu và cấu hình

- Giữ LID, STT đã nhập, URL báo cáo, quyền chia sẻ, ánh xạ trang, slide thủ công và ảnh gốc. Không xóa Properties/trigger hàng loạt hoặc chạy setup để reset lỗi.
- Giữ cùng báo cáo Slides và Format; không tạo bản sao báo cáo hay thư mục ảnh từng mẫu. Ảnh mới dùng album cũ Album_30_LT / CLIPBOARD_FOLDER.
- Chỉ 40 vị trí mẫu chính, dòng vật lý 2–41. Không áp giới hạn 40 này cho lịch sử phân tích.
- Analyst sau Mã mẻ, Region sau Analyst. Giữ bộ lọc Analyst và bộ lọc Sheets, 4 caption, các bố cục cột đang hỗ trợ; không giả định cột vật lý luôn trùng cột logic.
- Giữ templateUrl thực tế của người dùng khi triển khai; bản phân phối trống không có nghĩa được xóa cấu hình đang dùng.

## Format và trình bày

- Giữ hình học, font và căn chỉnh người dùng đã sửa trong Format, gồm Analysis/ngày tháng; không thêm lệnh ghi đè hàng loạt.
- Ô đầy: giảm đúng 0.5 pt một lần rồi cho wrap tự nhiên. Không tăng cỡ chữ, không tự chèn xuống dòng theo ước lượng, không báo quá tải chỉ dựa trên ước lượng. Giữ kiểm tra kích thước render thực tế và rollback an toàn.
- Hetero trong cả hai bảng biến thể phải đậm đỏ. Lịch sử phân tích hiển thị N/A cho trường trống, không thay đổi dữ liệu gốc trống.
- Caption nhận diện textbox Caption 1…4, dấu ẩn DNA_CAPTION_1…4 và tương thích bố cục HV cũ. Thiếu đích phải báo lỗi có cách xử lý, không im lặng hay tự tạo textbox tùy ý.

## Hàng đợi và hiệu năng

- Lưu mẫu theo LID dưới nền khi người dùng mở mẫu khác. Callback/draft phải tách theo mẫu, không ghi đè mẫu đang xem.
- Tải ảnh lên Drive ngoài DocumentLock, chốt dữ liệu trong lock; giữ token/lease/fingerprint và retry không gửi lại bytes đã tải xong.
- Giữ worker chủ sở hữu, trigger một phút, batch giới hạn và ngân sách thời gian; không kéo khóa toàn cục xuyên suốt batch. Mẫu Format và mẫu đồng bộ được xử lý xen kẽ; không mô tả là ghi song song thực sự.
- Đồng bộ mẫu thay đổi phải ưu tiên đọc/cập nhật đúng mẫu; không thêm quét toàn bộ Sheets/Slides vào mỗi thao tác UI nếu có thể dùng chỉ mục/ánh xạ hiện có.
- Giữ journal Format incremental, phục hồi commit gián đoạn và bảo toàn token mới hơn. Không xóa slide cũ trước khi xác nhận trang thay thế/ánh xạ.
- Không đưa cache dẫn xuất/log hiệu năng không giới hạn trở lại Properties. Không dùng deleteAllProperties. Lỗi audit không được làm hỏng một thao tác lưu đã thành công.

## Kiểm chứng và báo cáo

- Chạy npm test trước và sau thay đổi; chỉ thêm kiểm tra có ý nghĩa với lỗi đã sửa.
- Các Google API/DOM/RPC trong kiểm tra là giả lập. Không tuyên bố đã kiểm tra thật, đo tốc độ thật hoặc sửa trực tiếp dự án Google khi chưa có quyền truy cập và bằng chứng.
- Nếu thiếu log, nêu chẩn đoán dưới dạng giả thuyết; yêu cầu DNA_FORMAT_DIAG/stack trace cần thiết. Không tự reset dữ liệu để thử.
- Không tự push/publish/deploy hoặc thay đổi quyền chia sẻ. Làm thay đổi cục bộ review được trước; báo thay đổi, kiểm chứng và giới hạn còn lại.
