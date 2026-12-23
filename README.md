# SDT Đại Lý

Tìm số điện thoại cửa hàng, đại lý trên Google Maps theo ngành và khu vực, xuất ra Excel. Chạy trên Windows, miễn phí.

**Tải về:** vào [Releases](https://github.com/phongktcfc-tech/sdt-dai-ly/releases/latest), tải `SDT_Dai_Ly.zip`, giải nén, bấm đúp `SDT_Dai_Ly.exe`. App tự cập nhật mỗi lần mở.

## Làm được gì
- Tìm theo từ khoá bất kỳ, hoặc 12 ngành có sẵn
- Quét theo tỉnh, theo huyện, hoặc bán kính quanh một vị trí
- Lọc số di động, nơi chưa có website, điểm đánh giá, bỏ các số đã có
- Excel có cột trạng thái gọi, ghi chú, link Zalo và sheet thống kê
- Quét tiếp đúng chỗ đang dở, quét lại để tìm cửa hàng mới
- Soạn tin Zalo mẫu, bấm vào cửa hàng là copy sẵn tin (không tự động gửi)
- Chia số cho nhân viên sale, gộp nhiều file và bỏ số trùng
- Chọn theo 63 tỉnh cũ hoặc 34 tỉnh mới, che 3 số cuối khi quay màn hình

## Lưu ý
Số lấy từ thông tin công khai trên Google Maps. Việc lấy tự động có thể trái điều khoản của Google và có thể bị chặn tạm. Khi gọi hoặc nhắn quảng cáo, hãy tuân thủ quy định chống tin nhắn, cuộc gọi rác và bảo vệ dữ liệu cá nhân.

## Mã nguồn
- `sdt_gui.py`: giao diện
- `lay_sdt_free.py`: quét Google Maps và ghi Excel
- `lay_sdt.py`: danh sách tỉnh, từ khoá, chuẩn hoá SĐT

App tải 3 file này từ nhánh `main` mỗi lần mở, nên đẩy lên `main` là phát hành cho mọi người dùng.
