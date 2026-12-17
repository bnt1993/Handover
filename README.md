# Handover

Ứng dụng nhập vật tư theo ca cho Optimain Transfer và WH. Phiên bản 1.5 chạy cục bộ bằng Python 3.9 trở lên, dùng SQLite và giao diện trên trình duyệt. Không cần cài thêm gói Python.

## Chạy ứng dụng

Trên Windows, mở Chay-Handover.cmd hoặc chạy lệnh sau trong thư mục mã nguồn.

```sh
python Handover.py
```

Giữ cửa sổ lệnh mở. Nếu trình duyệt không tự mở, dùng đường dẫn in trong cửa sổ lệnh. Nhấn Ctrl+C để dừng.

Ứng dụng tạo handover.db trống trong thư mục mã nguồn nếu chưa có. Nếu nâng cấp, thoát bản cũ và sao lưu handover.db trước. Đặt mã nguồn mới cùng thư mục với cơ sở dữ liệu hiện có. Bản HTML cũ có thể chuyển qua Sao lưu và Khôi phục JSON. Khôi phục sẽ thay thế dữ liệu.

## Thiết lập tại máy

- Vào Cài đặt để tải file Excel mẫu và nhập từng danh mục. Dùng dữ liệu thật trước khi thay thế danh mục vật tư hoặc tiếng Việt.
- Khai báo tên tài khoản Windows, người giao và màu dòng trong Cài đặt. Nếu có operators.json riêng, app đọc giá trị mặc định từ file này. Thiết lập đã lưu trong SQLite được ưu tiên.
- Ca làm việc hiển thị góc trên bên phải theo giờ Việt Nam. Mặc định ca 1 từ 06h00 đến trước 14h30, ca 2 từ 14h30 đến trước 23h00. Ngoài giờ có thể chọn ca thủ công.
- Giữ file dữ liệu, bản sao lưu, nhật ký và cấu hình tài khoản tại máy. Không đưa vào Git. Nhận diện tài khoản hỗ trợ nhập liệu, không phải xác thực người dùng.

## Sửa và sao chép giao dịch

Ở cả hai tab, cột Thao tác nằm bên trái lịch sử. Dùng nút bút chì để sửa, hai ô chồng nhau để sao chép và thùng rác để xóa. App yêu cầu xác nhận trước khi xóa. Dữ liệu đã xóa không thể hoàn tác trong app.

- **Sửa** giữ tuần, ngày, ca và người giao gốc. Với Optimain, thay Qty sẽ tính lại Amount nếu có giá. Đổi SAP sẽ bỏ BM, Net Price và Amount cũ.
- **Sao chép** giữ người nhận, vị trí và COST CENTER. Mã SAP được chọn sẵn. Nhập mã mới rồi nhấn Enter để chuyển tới Qty. Dòng mới dùng ngày, ca và người giao hiện tại. BM, giá và Amount không sao chép từ giao dịch cũ.
- **Lưu và nhập tiếp** ghi dòng mới và giữ thông tin người nhận cho lần nhập kế tiếp. Bấm **Lưu dòng mới** khi hoàn tất. Bấm **Hủy** hoặc Esc để bỏ phần đang nhập.
- **F2** chọn ô SAP. **Ctrl + K** tìm trong lịch sử. Mỗi trang có 50 dòng. Báo cáo Excel vẫn bao gồm toàn bộ tuần đã chọn.
- Biểu tượng sóng trên thanh trên cùng cho phép giảm chuyển động. Giao diện cũng tôn trọng cài đặt giảm chuyển động của hệ điều hành.

## Đối chiếu History

Chọn Optimain Transfer → Điền BM No. & giá → năm, tuần và file → Xem trước.

- File sửa chữa chỉ dùng để ghép EQUIPMENT vào BM No. theo thứ tự MATERIAL. Nếu chỉ chọn file này, không tạo đối chiếu.
- History dùng các dòng Movement Type 201. Net Price bằng Amt.in loc.cur. chia Qty in unit of entry. Amount bằng Net Price nhân Qty. Dòng có số chia bằng 0 không dùng để tính giá.
- Chọn History đúng kỳ. App đọc toàn bộ dòng 201 trong file và cộng trị tuyệt đối của Qty theo từng SAP, so với tổng Qty của Optimain trong tuần đã chọn. Chênh lệch bằng tổng History trừ tổng Optimain. Xem chi tiết theo đơn vị nếu có nhiều đơn vị khác nhau.
- Báo cáo đối chiếu gồm hai sheet Tổng hợp và History 201. Báo cáo bàn giao Optimain giữ ba sheet KS, VK, Toolroom and Lab. WH xuất riêng.

## Kiểm thử

Chạy python -m unittest -v. Các kiểm thử JavaScript dùng Node.js nếu có. Thư viện đọc XML sax-js được nhúng cùng giấy phép trong mã nguồn.
