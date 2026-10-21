# Trung tâm mẫu DNA — làm việc với Codex

Bản xuất phát: 6.6.1b-Analysis-R36. Mã ứng dụng nằm trong **Code.gs**; giữ nguyên một file khi sửa.
Đây là Apps Script gắn với Google Sheets hiện có. Không dùng Web App.

## Mở dự án

**Codex trên máy tính:** giải nén ZIP rồi mở/thêm thư mục `DNA_Codex_Project` làm project. Codex đọc `AGENTS.md` để biết các quy tắc.

**Codex trên web/cloud:** đưa các file đã giải nén vào một repository GitHub riêng tư, kết nối repository đó với môi trường Codex Cloud và mở tác vụ. Không chỉ đưa file ZIP lên repository: Codex cần các file nguồn bên trong.

Tài liệu chính thức:
- https://learn.chatgpt.com/docs/projects
- https://learn.chatgpt.com/docs/environments/cloud-environments

## Bắt đầu

Đọc `AGENTS.md` và `HANDOFF.md`. Có thể dùng yêu cầu sau cho tác vụ đầu tiên:

> Đọc AGENTS.md và HANDOFF.md, chạy npm test để xác nhận trạng thái ban đầu. Kiểm tra luồng Apply new Format trong Code.gs: vì sao báo đang chạy nền nhưng không có tiến độ? Xác định điểm nghẽn dựa trên code và kết quả chẩn đoán, sửa lỗi có bằng chứng, bổ sung kiểm tra hồi quy phù hợp. Giữ ứng dụng bound Sheets, một file Code.gs và bố cục Format do tôi chỉnh. Không đổi thành Web App. Nêu rõ phần nào đã kiểm tra bằng mock, phần nào cần log Google thực tế.

## Kiểm tra cục bộ

Cài Node.js 20 trở lên, rồi chạy trong thư mục dự án:

```sh
npm test
```

Không cần `npm install`: kiểm tra chỉ dùng thư viện tích hợp của Node.js.
Gói có kiểm tra cú pháp, script giao diện nhúng và kiểm tra hồi quy khởi động Format R36 với Google/DOM/RPC giả lập.
Đây chỉ là tập con kiểm tra của quá trình phát triển trước, không phải toàn bộ bộ kiểm tra lịch sử. Không đo tốc độ Google và không chứng minh trigger/quyền/API thực tế hoạt động.

## Đưa mã đã sửa trở lại Sheets

1. Sao lưu mã Apps Script đang dùng, giữ lại giá trị `templateUrl` và các thiết lập hiện có.
2. Mở Sheets → Tiện ích mở rộng → Apps Script. Thay nội dung file mã chính bằng toàn bộ `Code.gs` đã sửa, giữ giá trị `templateUrl` thực tế của bạn rồi lưu.
3. Giữ manifest, dịch vụ Google Slides API và cấu hình/quyền/trigger hiện có. Đọc hướng dẫn nâng cấp của thay đổi cụ thể trước khi chạy thêm hàm. Không chạy lại `setup` chỉ để sửa lỗi hàng đợi.
4. Mở lại Trung tâm DNA; kiểm tra một mẫu trước khi chạy hàng loạt. Dùng chẩn đoán Format trong HANDOFF khi cần.

Gói này chưa liên kết hoặc triển khai tự động lên Google. Không chứa `.clasp.json`, token, mật khẩu hay bản sao dữ liệu Sheets/ảnh. File nguồn có các tên, nhãn và giá trị cấu hình của ứng dụng; xem lại trước khi chia sẻ repository.

**Lưu ý:** `CFG.templateUrl` trong bản phân phối đang trống. Giữ link Format đã cấu hình trong dự án Google của bạn. Không tự tạo manifest thay thế: gói không có bản manifest hiện tại trên Google.
