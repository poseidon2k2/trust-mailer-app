# Trust Mailer — gửi mail hàng loạt từ Google Sheet

Ứng dụng desktop (Python + tkinter) gửi mail từ `info@trustnetwork.vn` tới danh sách trong Google Sheet.
Mỗi mail được thay tên công ty riêng, và có màn hình theo dõi tiến trình từng người nhận.

## Chạy

Cần Python 3.8 trở lên có sẵn tkinter (bản cài từ python.org đã kèm). Không bắt buộc cài thêm thư viện nào.
Trên Windows/Linux, nếu chạy từ mã nguồn thì nên cài thêm Pillow (`pip install pillow`) để ô soạn hiện được
ảnh JPG và tự thu nhỏ ảnh lớn; trên macOS và trong bản .exe thì đã có sẵn.

```bash
python3 trust_mailer.py
```

Trên Windows: `python trust_mailer.py`.

## Bản Windows (.exe) để gửi cho người khác

Mỗi khi đẩy mã lên nhánh `main` (hoặc bấm **Run workflow** trong tab Actions), GitHub tự build
`TrustMailer.exe`, chạy thử, rồi phát hành thành bản mới với số phiên bản `1.0.<số lượt build>`.

Bản mới nhất luôn tải được ở trang **Releases** của repo. Người nhận chỉ cần file `TrustMailer.exe`,
không phải cài Python.

### Cập nhật

Trong ứng dụng có nút **Cập nhật** ở góc trên bên phải: bấm vào, chương trình hỏi GitHub bản mới nhất,
tải về, tự thay file rồi khởi động lại. Cài đặt, mật khẩu và lịch sử gửi được giữ nguyên.
Khi mở chương trình, nếu đã có bản mới thì nút chuyển sang màu vàng và ghi số phiên bản mới.

Vì vậy chỉ phải gửi file .exe cho mỗi người **một lần**; các lần sau họ tự bấm Cập nhật.

### Lưu ý cho người nhận

- Lần đầu mở, Windows có thể hiện "Windows protected your PC" vì file chưa được ký số:
  bấm **More info** → **Run anyway**.
- Nên đặt file trong một thư mục riêng (ví dụ `Documents\TrustMailer`): chương trình tạo file `.env`
  và thư mục `data` ngay cạnh nó để lưu cài đặt và lịch sử gửi.
- File .exe không chứa mật khẩu. Mỗi máy tự nhập mật khẩu hộp thư trong **Cài đặt**.
- Lịch sử đã gửi nằm riêng trên từng máy, nên hai máy cùng gửi một danh sách sẽ gửi trùng.

## Lần đầu

1. Bấm **Cài đặt** ở góc trên bên phải, nhập mật khẩu hộp thư và dán link Google Sheet chứa danh sách, rồi **Lưu**.
2. Bấm **Kiểm tra kết nối** để chắc chắn đăng nhập được máy chủ mail.

## Cách dùng

1. Điền danh sách vào Google Sheet với các cột `Email`, `Company`, `Mail CC`, `Status`, rồi bấm **Tải lại từ Sheet**.
   - `Mail CC` không bắt buộc. Mỗi dòng ghi các địa chỉ cần CC, ngăn nhau bằng dấu phẩy
     (ví dụ `a@x.com, b@y.com`). Mail gửi cho người ở cột `Email` sẽ CC thêm cho các địa chỉ này;
     người nhận và người được CC nhìn thấy địa chỉ của nhau.
   - Địa chỉ CC sai định dạng thì cả dòng bị đánh dấu «Bỏ qua» để bạn sửa, không gửi thiếu.
   - Mail gửi thử (ô «Gửi thử 1 mail») không CC cho ai.
2. Soạn tiêu đề và nội dung trong trình soạn thảo:
   - `{{Company}}` được thay bằng tên công ty của từng dòng (có nút **Chèn {{Company}}**).
   - Bôi đen chữ rồi bấm **B** / **I** / **U** (hoặc Ctrl+B / I / U) để in đậm, nghiêng, gạch chân.
   - **Màu chữ:** bôi đen chữ rồi bấm **A** để tô bằng màu đang chọn (vạch màu dưới chữ A); bấm **▾** để chọn
     màu khác trong bảng màu, **Màu khác…** để tự pha màu, hoặc **Bỏ màu** để về màu đen.
   - Đặt con trỏ vào chỗ muốn có ảnh rồi bấm **Chèn ảnh…** (JPG, PNG, GIF).
   - **Đổi kích thước ảnh:** bấm vào ảnh để hiện khung chọn, rồi kéo các nút vuông ở góc/cạnh (ảnh luôn giữ
     đúng tỉ lệ; lúc kéo có hiện bề rộng tính bằng px). Mail gửi đi dùng đúng kích thước này.
   - Bấm chuột phải vào ảnh để **về cỡ gốc**, **rộng hết khung mail** hoặc **xoá ảnh**. Khi ảnh đang được chọn,
     phím Delete/Backspace cũng xoá ảnh.
   - Ô soạn tượng trưng cho khung mail rộng 650px: ảnh rộng hết ô soạn tức là rộng hết khung mail (tối đa 650px).
     Khi gửi, cả chữ lẫn ảnh nằm trong một cột rộng 650px (kể cả trong Outlook), nên ảnh kéo hết ô soạn sẽ rộng
     bằng đúng phần chữ của mail.
     Ảnh rộng hơn 1300px được tự thu nhỏ khi chèn.
3. Bấm **Xem trước mail** (mở trong trình duyệt), sau đó **Gửi thử** tới email của bạn để kiểm tra.
4. Bấm **Bắt đầu gửi** và theo dõi tiến trình. Có thể bấm **Dừng** bất cứ lúc nào; lần sau tool gửi tiếp những địa chỉ chưa gửi.

## Cần biết

- Sheet phải bật chia sẻ "Bất kỳ ai có đường liên kết đều xem được" thì tool mới đọc được.
- Tool nhớ địa chỉ đã gửi trong `data/sent-log.json` để không gửi trùng. Khi làm đợt mail mới, bấm **Xoá lịch sử đã gửi**.
- Dòng có cột `Status` ghi `Sent` / `Đã gửi` sẽ được bỏ qua. Tool không tự ghi ngược vào sheet.
- **Lưu vào thư mục Đã gửi:** sau mỗi mail gửi thành công, tool đăng nhập hộp thư (IMAP, cùng tài khoản và
  mật khẩu) rồi chép mail đó vào thư mục «Đã gửi», nên mở Outlook hay webmail vẫn thấy đủ mail đã gửi.
  Bật/tắt trong **Cài đặt**. Bấm **Kiểm tra kết nối** để xem tool sẽ lưu vào thư mục nào.
  Nếu không lưu được (hộp thư đầy, không tìm thấy thư mục…), mail vẫn được gửi bình thường và nhật ký ghi rõ lý do.
  Khi tool không tự nhận ra thư mục, ghi tên vào dòng `SENT_FOLDER=` trong file `.env`.
- Dòng thiếu email, email sai định dạng, thiếu tên công ty hoặc trùng email sẽ bị bỏ qua và ghi rõ lý do.
- Nếu 5 mail liên tiếp bị lỗi hoặc máy chủ từ chối đăng nhập, tool tự dừng.
- Mật khẩu nằm trong file `.env` cạnh chương trình — đừng gửi file này cho người khác.
- Ảnh chèn vào nội dung được chép vào `data/images`, nên xoá hay di chuyển file gốc cũng không sao.
- Mỗi ảnh đều đi kèm trong từng mail; dòng dưới ô soạn cho biết tổng dung lượng ảnh của mỗi mail.
  Ảnh được kéo nhỏ lại thì bản đi kèm mail cũng được thu nhỏ theo, nên mail nhẹ hơn.
- Mail gửi qua SMTP không tự xuất hiện trong thư mục "Đã gửi" của webmail.
