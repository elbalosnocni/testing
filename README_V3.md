# Lịch làm việc V3 — đẩy lịch bằng Excel, quy mã ca chung, thông báo khi đổi lịch

## Có gì mới
| Việc | Cách làm trong V3 |
|---|---|
| Bộ phận đẩy lịch hàng tháng / mỗi lần đổi | `admin.html` → đăng nhập bộ phận → chọn tháng → chọn file Excel → **Kiểm tra & so sánh** → **Công bố** |
| Cách 1: Excel của bộ phận | Tự nhận dạng bảng, cột Họ tên/Mã, các ngày 1–31 và chọn đúng sheet của tháng. Đã thử trên cả 12 bộ phận trong `10_2026.rar` |
| Cách 2: Excel chung | Nút **Tải mẫu Excel chung** (đã điền sẵn nhân viên của bộ phận). Điền mã ca chung. Có sẵn file `Mau_Excel_chung.xlsx` (có danh sách chọn mã ca) |
| Mỗi bộ phận một ký hiệu | Bảng **Quy đổi ký hiệu → mã ca chung** theo từng bộ phận. Lần đầu bộ phận kiểm tra, lưu lại; các tháng sau tự áp dụng, chỉ hỏi ký hiệu mới |
| Gợi ý quy đổi | Đọc cả phần chú thích dưới bảng (vd. `X1: làm từ 7:00 đến 16:00`) để gợi ý. Chưa có ca đó → nút tạo ca chung theo giờ, mã dạng `7h-16h`, `7h30-16h30` |
| Cập nhật khi lịch đổi | Trước khi công bố hiện bảng **so sánh** (ai, ngày nào, ca cũ → ca mới). Có 2 chế độ: *chỉ cập nhật nhân viên có trong file* (mặc định, an toàn) hoặc *thay toàn bộ* |
| Nhật ký thay đổi | Tab `LICH_THAY_DOI` |
| Công nhân nhận thông báo | `index.html` → **Theo dõi lịch của tôi** (mã NV + 4 số cuối CCCD) → bật thông báo. Cài vào màn hình chính như một ứng dụng (PWA) |

Đã sửa lỗi cũ: lịch chờ duyệt lưu trong 1 ô nên bộ phận lớn (như Sản xuất ~330 người) vượt giới hạn 50.000 ký tự của Google Sheets. Nay lưu chia nhiều đoạn ở tab `DU_LIEU_TAM`.

## Cài đặt
1. **Sao lưu** Google Sheet và Apps Script hiện tại.
2. Apps Script: thay toàn bộ `Code.gs` bằng bản mới (giữ nguyên `SPREADSHEET_ID`, `ATTENDANCE_LOG_*`).
3. Chạy lần lượt trong trình soạn thảo: `addDefaultShifts` (thêm C1, C2, C3, HC, OFF, AL, LE, TS, WFH nếu thiếu), rồi `authorizeNow` (cấp quyền gọi dịch vụ ngoài cho thông báo). Các tab mới tự tạo khi dùng.
4. **Deploy → Manage deployments → Edit → New version → Deploy** (giữ URL cũ).
5. GitHub Pages: tải lên **tất cả** file trong gói (`index.html`, `admin.html`, `llv-parser.js`, `llv-ui.js`, `llv-me.js`, `config.js`, `sw.js`, `manifest.webmanifest`, `icon-*.png`). Nếu URL Apps Script đổi, sửa `API` ở đầu `index.html` và `admin.html`.
6. Admin → **Danh sách nhân viên & thông báo** → nhập file xuất từ phần mềm chấm công/SQL (cột `Hoten, MaNV, Machacong, SoCancuoc, Phongban, Bophan, Chucvu, Totruong`). Danh sách này dùng để ghép mã và xác minh công nhân khi đăng ký thông báo.
7. Admin → thêm bộ phận + mật khẩu (như cũ). Có thể đặt tên đúng như cột "Bộ phận" trong danh sách nhân viên.

## Bật thông báo đẩy (Firebase Cloud Messaging — miễn phí)
1. console.firebase.google.com → tạo project → thêm **Web app** → chép `firebaseConfig` vào `config.js`.
2. Project settings → Cloud Messaging → *Web Push certificates* → tạo Key pair → chép vào `VAPID_KEY` trong `config.js`.
3. Project settings → Service accounts → *Generate new private key* (file JSON). Trong Apps Script → Project Settings → **Script properties** thêm:
   - `FCM_PROJECT_ID` = ID project Firebase
   - `FCM_SERVICE_ACCOUNT` = dán nguyên nội dung file JSON
4. Đẩy lại `config.js` lên GitHub. Công nhân mở web → Theo dõi lịch của tôi → Bật thông báo. Admin có nút **Gửi thử** để kiểm tra.
- iPhone/iPad: cần iOS 16.4+, bấm Chia sẻ → *Thêm vào Màn hình chính*, mở từ biểu tượng đó rồi mới bật được thông báo.
- Chưa cấu hình FCM thì mọi thứ khác vẫn chạy; công nhân vẫn thấy danh sách "Thay đổi gần đây" mỗi lần mở trang.
- Chỉ báo những thay đổi của **hôm nay trở đi** cho người đã bật thông báo.

## Cách bộ phận dùng hàng tháng
1. Chọn tháng, chọn file Excel (cách 1) hoặc tải mẫu chung rồi điền (cách 2).
2. Kiểm tra sheet và cột được nhận dạng (sửa bằng danh sách chọn nếu sai).
3. Ở bảng quy đổi: dòng xanh = gợi ý, vàng = đoán (cần kiểm tra), đỏ = chưa rõ (phải chọn). Chọn *Bỏ qua* nếu ô đó không phải ca.
4. **Kiểm tra & so sánh** → xem thay đổi → **Công bố**.

## Kết quả thử trên file mẫu `10_2026.rar` (tháng 10/2026)
Nhận dạng đúng sheet và bảng của cả 12 bộ phận (kể cả file nhiều phiên bản `-2…-5`, dùng để thử so sánh thay đổi). Đã chạy thử toàn bộ luồng gửi → quy đổi → so sánh → công bố → nhật ký → đăng ký → thông báo bằng mô phỏng Apps Script với dữ liệu thật (Sản xuất 331 người, 9.900 dòng lịch).

**Việc cần bộ phận/nhân sự xử lý trong chính các file Excel:**
- **Kho NVL** gõ tên bằng font VNI cũ (`NGUYEÃN THÒ…`), không có cột mã → không ghép được nhân viên, không gắn được thông báo. Cần Unicode và thêm mã nhân viên.
- **Bếp, EHS+WW** không có cột mã; chỉ ghép theo tên (cần tên đúng như trong danh sách nhân viên).
- **Gia vị, QC4, PRO4** có dòng lặp (cùng người ghi 2 lần, dòng tên `NEW`, `Ms Truyền`). Dòng lặp cùng nội dung được bỏ qua; khác nội dung sẽ báo lỗi.
- **Chưa suy ra được ý nghĩa**, bộ phận phải tự chọn: Tài xế `6S`, `5S`, `7S`, `N`, `9:00`; QC `DS`, `NS`, `HC'`, `1-`, `2-`; Gia vị `29`, `4` (có thể là số gõ nhầm); PRO4 `5`.
- Cùng ký hiệu khác nghĩa giữa các bộ phận (vd. `A/B` PRO4 = 6h–18h/18h–6h, còn Gia vị `A` = 7h–16h) nên bảng quy đổi lưu **riêng theo bộ phận**.

## Chưa kiểm chứng được (cần bạn thử trên môi trường thật)
- Thông báo đẩy qua Firebase và PWA trên điện thoại: mình chỉ kiểm thử phần máy chủ bằng mô phỏng, chưa có Firebase/thiết bị thật.
- Giao diện `admin.html`/`index.html` mới: đã kiểm tra cú pháp và các id phần tử, bộ đọc Excel chạy trên dữ liệu thật, nhưng chưa mở trên trình duyệt thật.
- Xác minh người đăng ký bằng 4 số cuối CCCD là mức bảo vệ vừa phải (giới hạn 8 lần sai/giờ cho mỗi mã). Nếu cần chặt hơn nên thêm mã PIN do nhân sự cấp.
- `LICH_THANG` vẫn ghi lại toàn bộ tab mỗi lần công bố; nếu sau vài năm dữ liệu rất lớn nên lưu trữ các tháng cũ sang tab khác.

---
# Bổ sung V3.1 — bảng lịch nhiều tháng, gán hàng loạt, tài khoản phân quyền

## Bảng lịch (admin.html → đăng nhập → "Lên lịch làm việc")
- Bảng nhân viên × ngày của tháng đang chọn, kèm **7 ngày cuối tháng trước và 7 ngày đầu tháng sau** (xám, chỉ xem, lấy từ lịch đã công bố). Nút ◀ ▶ chuyển tháng.
- File Excel nhập vào bảng ở mục "📥 Nhập từ file Excel" (chưa công bố ngay). Đổi tháng bằng ◀ ▶ thì file đang mở được đọc lại theo tháng mới nếu có sheet phù hợp.
- Bấm vào ô để đổi ca. Ô viền cam = khác lịch đã công bố.
- **Gán ca hàng loạt**: theo cá nhân (chọn nhiều tên), tổ trưởng, bộ phận, phòng ban hoặc "các dòng đang lọc"; chọn ca, và ngày (cả tháng / theo thứ / khoảng ngày / ngày cụ thể như `5,6,12-14`), tùy chọn chỉ gán vào ô trống.
- **Kiểm tra xuyên các tháng** (tự chạy sau mỗi chỉnh sửa): nghỉ giữa hai ca ít hơn N giờ (mặc định 11, bắt được cả ca 3 ngày 30/11 rồi ca 1 ngày 1/12), làm liên tục quá N ngày (mặc định 6, tính cả sang tháng liền kề), ngày chưa xếp ca. Chỉ là cảnh báo, không chặn công bố.
- Công bố: **Kiểm tra & so sánh** → **Công bố**. Mặc định chỉ gửi những người đã chỉnh sửa.

## Tài khoản và phân quyền (Admin)
Admin → "Tài khoản lên lịch & phân quyền": tạo tài khoản, chọn phạm vi được lên lịch: **phòng ban**, **bộ phận**, **tổ trưởng**, **cá nhân** (nhập mã), có thể cấp nhiều phạm vi cùng lúc.
- Phạm vi lấy từ danh sách nhân viên (tab NHAN VIEN: Phongban, Bophan, Totruong). **Cần nhập danh sách này trước** thì tài khoản mới có người để lên lịch.
- Tài khoản chỉ thấy và chỉ ghi được lịch của nhân viên trong phạm vi; máy chủ kiểm tra lại khi gửi và khi công bố, nên người ngoài phạm vi bị loại dù file Excel có chứa họ (có cảnh báo màu đỏ).
- Cấp độ gán hàng loạt hiện ra theo quyền: phạm vi tổ trưởng → cá nhân + tổ trưởng; bộ phận → thêm bộ phận; phòng ban → đủ 4 cấp.
- "Thay toàn bộ" chỉ thay lịch trong phạm vi của tài khoản, không đụng người khác.
- Các tài khoản cùng "nhóm quy đổi" dùng chung bảng quy đổi ký hiệu Excel.
- Đăng nhập bằng mật khẩu bộ phận (cách cũ) vẫn dùng được, phạm vi = cả bộ phận đó.
- Sai mật khẩu quá 10 lần/giờ thì tài khoản bị khóa tạm.

## Triển khai thêm
Thay `Code.gs` (không cần chạy lại `setupSystem`; tab `TAI_KHOAN` tự tạo), tải thêm `llv-sched.js`, `llv-admin.js`, cập nhật `admin.html`, `llv-ui.js`, rồi Deploy phiên bản mới.

## Đã thử / chưa thử (V3.1)
Đã thử bằng mô phỏng: phân quyền 4 cấp, loại người ngoài phạm vi, replace chỉ trong phạm vi, tài khoản cũ, khóa khi sai mật khẩu, gán hàng loạt, cảnh báo xuyên tháng và luồng giao diện (đăng nhập → bảng → gán → so sánh → công bố → chuyển tháng) trên DOM giả. **Chưa mở trên trình duyệt thật**: kiểu dáng bảng (cột tên cố định, cuộn), hộp chọn ca khi bấm ô, và phần đọc Excel trong luồng mới nên bạn thử giúp trước khi giao cho bộ phận.

---
# Bổ sung V3.2 — màn hình công nhân dạng lịch tháng

`index.html` được thiết kế lại cho điện thoại, chỉ tập trung vào một việc: xem lịch làm việc của mình theo tháng.
- **Lịch tháng dạng calendar** (tuần bắt đầu thứ Hai): mỗi ô có số ngày, mã ca tô màu, giờ làm (vd. 6h–14h); ngày nghỉ hiện "Nghỉ"; ngày lễ/nghỉ công ty có nhãn đỏ; hôm nay có vòng tròn xanh.
- **Vuốt trái/phải** để sang tháng sau/tháng trước (cuộn dọc không bị tính là vuốt). Có nút ‹ › và phím ← → trên máy tính.
- **Chọn năm/tháng/ngày**: bấm vào tiêu đề tháng → bảng chọn năm, 12 tháng và ô chọn ngày cụ thể.
- **Nút "Hôm nay"** (sáng lên khi đang xem tháng khác) quay về tháng hiện tại và chọn đúng ngày hôm nay.
- Chạm một ngày để xem chi tiết: tên ca, giờ, số giờ, ghi chú lễ, và ca đã đổi gần đây.
- Chấm cam trên ngày vừa đổi và thanh "Lịch của bạn có N thay đổi mới"; bấm vào thông báo đẩy mở thẳng đúng tháng.
- Lần đầu: nhập mã nhân viên + 4 số cuối CCCD (như V3). Nút ⚙: bật thông báo, xem lịch người khác (tìm theo tên/mã), đăng xuất.
- Bảng lịch cả bộ phận kiểu cũ chuyển sang `bang.html` (có đường dẫn trong ⚙).
- Máy chủ thêm `my_schedule`: chỉ trả lịch của chính người đăng ký, nhiều tháng một lần để vuốt mượt, nhẹ hơn tải cả bộ phận.
- Sửa lỗi so sánh thời gian làm "thay đổi mới" không biến mất sau khi bấm đã xem.

**Triển khai thêm:** thay `Code.gs` + Deploy phiên bản mới; tải lên `index.html`, `llv-cal.js`, `bang.html`, `llv-me.js`.
**Đã thử bằng mô phỏng (22 bước):** đăng ký, lưới tháng, vuốt, Hôm nay, bảng chọn, đổi lịch → banner/chấm cam, xem người khác. **Chưa thử trên điện thoại thật** — nên kiểm tra cử chỉ vuốt, kích thước ô trên màn hình nhỏ và cuộn trang.
