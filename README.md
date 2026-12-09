# Thẻ Từ Tiếng Trung

App thẻ lật + trắc nghiệm ôn từ tiếng Trung, đọc dữ liệu từ Google Sheet (CSV).

## Bài học hằng ngày (tab “Hôm nay”)
Mỗi ngày app tự tạo 1 bài gồm: Ôn tập (lịch ôn ngắt quãng, tự chấm Quên/Khó/Nhớ/Dễ) → Học từ mới (thẻ + thứ tự nét + kiểm tra) → Luyện nghe → Điền từ vào câu → Luyện viết. Có chuỗi ngày học liên tiếp. Số từ mới/ngày và cấp độ chỉnh trong Cài đặt.

## Thêm từ từ web
1. Dán `apps-script/TuDienPinyin.gs` vào Apps Script của Sheet, lưu.
2. Triển khai → Tùy chọn triển khai mới → Ứng dụng web (Thực thi: Tôi · Truy cập: Bất kỳ ai) → copy URL `/exec`.
3. Trong Sheet: menu Pinyin → Lấy mã kết nối cho app.
4. Dán URL + mã vào app → Cài đặt → “Thêm từ từ web”.
