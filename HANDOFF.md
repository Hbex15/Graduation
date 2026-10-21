# Bàn giao R36

## Vấn đề đang theo dõi

Người dùng bấm Apply new Format nhưng thấy báo chạy nền/chờ, không thấy tác vụ hoặc tiến độ thực tế. R36 đã sửa luồng khởi động ở mức code và kiểm tra giả lập. **Chưa nhận log DNA_FORMAT_DIAG hay kết quả chạy Google sau R36, nên chưa xác nhận đã hết lỗi thực tế.**

## Điểm vào mã

- `applyNewFormat`: tạo job rồi gọi `runFormatStep_` ngay trong cùng RPC, trả kết quả worker thật.
- `continueFormatUpdate`: bảo đảm worker rồi thử thêm một bước.
- `runFormatStep_`: gọi `processSyncQueue(null, {maxOperations: 1, formatOnly: true})`, log DNA_FORMAT_STEP; trả lý do đang chờ khóa/lưu/retry hoặc lỗi.
- `processSyncQueue`: worker dùng UserLock và DocumentLock trong các bước cần bảo vệ; Format-only bỏ qua job restore/sync khác để không bị chiếm lượt khởi động.
- `ensureFormatWorker_`: bảo đảm trigger owner cho processSyncQueue khi khởi động/tiếp tục Format.
- `diagnoseFormatExecution`: chẩn đoán chỉ đọc, log DNA_FORMAT_DIAG.
- Giao diện trong `clipboardHtml_` / `clipboardHtmlBase_`: formatStartPending ngăn bấm đôi, không khóa toàn bộ thao tác điều hướng/lưu mẫu khác.
- `formatSampleStamp_`, `processIncrementalFormat_`, `commitFormatItem_`, `finishIncrementalFormat_`: nhận diện dữ liệu đổi, dựng/commit từng mẫu và kết thúc batch.

## Cơ chế cần giữ

R34: mỗi mẫu được dựng và thay trang trong cùng báo cáo; journal phase/oldIds cho phép retry commit gián đoạn. Chỉ xóa trang cũ sau khi ánh xạ mới và metadata đã chốt. Không xóa trang đang thuộc mẫu khác. Mẫu lỗi retry giới hạn, mẫu khác tiếp tục.

R35: fingerprint Format bỏ qua contentUrl/thumbnailUrl/revisionId nhất thời và sắp xếp key; phiên bản fingerprint mới dùng sourceStampVersion:2. Job cũ vẫn theo cơ chế tương thích. Kế hoạch không có mẫu đủ điều kiện kết thúc ngay.

R36: bước Format đầu tiên chạy cùng RPC applyNewFormat, không phụ thuộc lượt trigger sau hoặc RPC kick thứ hai. Thông báo phản ánh trạng thái worker thật. Giao diện giữ nguyên busy/draft/LID của thao tác khác khi callback Format về.

R33: không lưu PERF_* và TABLE_LAYOUT cache dài hạn vào Properties. Dọn cache dẫn xuất/flag hết hạn theo key chính xác. Owner ghi audit vào Nhat_ky; hàng đợi audit cộng tác viên bị giới hạn. Lỗi quota/audit không được throw làm hỏng đồng bộ đã thành công. Không xóa ánh xạ/cấu hình/journal đang cần phục hồi.

Worker bình thường xử lý xen kẽ sync và Format, tối đa 5 thao tác/lượt và ngân sách 210 giây giữa các job. Đây không phải hai luồng ghi đồng thời vào Slides.

## Lấy bằng chứng thực tế khi Format không chạy

Dùng tài khoản phụ trách đã setup. Trong menu quản trị của Báo cáo DNA chọn Chẩn đoán tác vụ Format, hoặc chạy diagnoseFormatExecution trong Apps Script. Lấy dòng DNA_FORMAT_DIAG trong nhật ký; kèm stack trace của lượt applyNewFormat/processSyncQueue nếu có.

Các trường hữu ích: state/done/total/message, readySamples, workerTriggers, workerLockFree, documentLockFree, pendingSaves, waitingRetries, missingItems. Chỉ dấu khóa rảnh/bận là ảnh chụp tại thời điểm chẩn đoán, không phải bằng chứng toàn thời gian.

Không kết luận khóa bị kẹt chỉ vì màn hình Executions chưa hiện lượt chạy. Không xóa mọi trigger/Properties. Xem lý do chờ, trigger owner và cấu hình/bố cục thực tế trước khi sửa.

## Phạm vi kiểm tra của gói

`npm test` phân tích cú pháp server và script giao diện nhúng rồi chạy hồi quy R36: bước đầu chạy ngay, lý do chờ/lỗi được trả đúng, job khác không chiếm lượt Format-only, chẩn đoán không ghi Properties, callback UI không đổi mẫu/draft/busy khác và không gọi kick dư.

Mock chỉ bao phủ những hợp đồng nêu trên; chưa kiểm tra render Slides, upload Drive, Google permissions, quota/trigger thật hoặc độ trễ mạng. Bộ kiểm tra lịch sử rộng hơn không được đưa toàn bộ vào gói này. Khi sửa các phần khác, bổ sung kiểm tra tương ứng hoặc dùng bản sao dữ liệu thử do người dùng cho phép.
