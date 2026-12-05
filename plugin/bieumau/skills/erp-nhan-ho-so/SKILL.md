---
name: erp-nhan-ho-so
description: Nhận hồ sơ và phân công trên ERP QUATEST 3 (Odoo) — Xác nhận đánh giá, Phân công N2 - Môi trường, tạo Yêu cầu thử nghiệm (YCTN) khi có mẫu gửi phòng thí nghiệm. Dùng khi người dùng nói "nhận hồ sơ trên ERP", "phân công hồ sơ", "tạo YCTN".
---

# ERP: nhận hồ sơ, phân công, tạo YCTN

ERP: https://erp.quatest3.com.vn → Khối Nghiệp vụ > Hồ sơ yêu cầu. Dùng trình duyệt tích hợp; người dùng tự đăng nhập (không nhập mật khẩu thay). Đặt khung nhìn rộng ~1400px để Odoo hiện dạng danh sách (hẹp quá sẽ ra kanban, thiếu cột).

**Tìm hồ sơ:** trường "Số." là mã N2NV…, mã Q326D… nằm ở cột "Hồ sơ tổng". Tìm theo Số với Q326D… không ra → lọc theo **Khách hàng** (tên công ty).

## 1. Nhận và phân công (mọi hồ sơ: lấy mẫu lẫn đo)

**Nguyên tắc tự nhận phân công (người dùng chốt 30/11/2026):** mọi hồ sơ làm xong biểu mẫu (skill `tao-ho-so`) hoặc người dùng giao xử lý đều **tự động** nhận và phân công trên Odoo theo 2 bước dưới đây — không cần hỏi lại từng hồ sơ. Trước khi bấm, kiểm tra đúng hồ sơ (mã Q326D… ở cột "Hồ sơ tổng" + tên khách hàng). Hồ sơ đã ở trạng thái Chờ phân công / Đang thực hiện thì bỏ qua bước đã làm, không phân công lại. Không thấy hồ sơ hoặc thông tin không khớp → dừng và báo người dùng. Sau khi xong, báo lại số N2NV… và trạng thái mới.

**Cách làm ưu tiên — script `tools/erp_tool.py` (Selenium + Edge, profile lưu phiên `%LOCALAPPDATA%\bieumau-erp-profile`; lần đầu / hết phiên thì người dùng tự đăng nhập trong cửa sổ Edge script mở ra):**
```
python tools/erp_tool.py kiem-tra Q326D143231            # trạng thái + nhóm + người được phân công
python tools/erp_tool.py phan-cong Q326D143231 --dry-run  # xem trước
python tools/erp_tool.py phan-cong Q326D143231            # Xác nhận đánh giá + Phân công (bỏ qua bước đã làm)
python tools/erp_tool.py phan-cong Q326D143231 --nguoi "N Tiến Phát - N2;N Xuân Nam - N2;N Hoàng Việt - N2"
```
Thêm `--headless` để chạy ẩn khi phiên còn hạn. Lỗi thì script lưu ảnh màn hình `%TEMP%\erp_tool_loi.png`. Model là `sale.order` (action 1107, domain phòng N2); mã Q326D… ở trường `profile_id` (Hồ sơ tổng), trạng thái ở `state_department` (Trạng thái ROD), phân công ở `group_employee_ids` / `worker_ids`. Người được phân công khác mặc định (vd thêm **N Hoàng Việt - N2**) → truyền `--nguoi` theo lời người dùng. Script không đụng tới YCTN.

Thao tác tay (khi script lỗi):
1. Mở hồ sơ → **Xác nhận đánh giá** (trạng thái → Chờ phân công).
2. **Phân công công việc** → Assign Groups: **N2 - Môi trường**; Phân công cho: người được người dùng chỉ định (mặc định của nhóm: **N Tiến Phát - N2** và **N Xuân Nam - N2**; máy mới hỏi lại người dùng) → Xác nhận (→ Đang thực hiện).

## 2. Tạo YCTN (chỉ khi có mẫu gửi phòng thí nghiệm)

**Tự học chỉ tiêu (người dùng chốt 05/12/2026):** trước khi tạo YCTN, tra [yctn_chi_tieu_da_hoc.json](yctn_chi_tieu_da_hoc.json) theo tên chỉ tiêu (`tu_khoa`). Chỉ tiêu đã có thì dùng luôn nền mẫu, mã tham chiếu, tên mẫu, không hỏi lại; chỉ hỏi người dùng phần chưa có (chỉ tiêu mới, nhiều phương pháp...). Tạo xong (đã kiểm tra bằng RPC) thì **thêm / cập nhật mục chỉ tiêu** trong file đó — kể cả điều người dùng sửa giữa chừng — và ghi hồ sơ vào `da_dung`. Quy ước chung của file (`quy_uoc_chung`) được ưu tiên hơn các ghi chú cũ bên dưới.

- **Tách phiếu:** mỗi chỉ tiêu (nhóm mẫu) một phiếu YCTN riêng (vd Formaldehyde 1 phiếu, BTX 1 phiếu).
- **Số mẫu:** dùng ô **Số mẫu** = số lượng mẫu của chỉ tiêu (vd 13) — Odoo tự tách ra từng mẫu. Tên mẫu ghi tên chung của nhóm (vd `Hơi Formaldehyde`, `Hơi Benzen, Toluen, Xylen`), **không đánh số vị trí**. Không thêm từng mẫu một.
- **Số mẫu theo báo giá:** lấy theo nội dung công việc trong báo giá (số vị trí × chỉ tiêu), không theo số ghi tắt trên Phiếu yêu cầu.
- **Luôn thêm 1 mẫu blank** (người dùng chốt 05/12/2026): cùng phiếu, sau nhóm chính, thêm nhóm `<Tên mẫu> – Mẫu blank` Số mẫu 1, cùng chỉ tiêu. Mở lại "Dữ liệu thử nghiệm" lần 2 trên cùng phiếu, kiểu tác vụ Mới.
- **Thêm mẫu vào phiếu đã xác nhận** (người dùng chọn 05/12/2026): bấm **Chỉnh sửa** trên phiếu → phiếu về Nháp, mã các mẫu cũ giữ nguyên, nút "Dữ liệu thử nghiệm" hiện lại → thêm nhóm (mẫu mới nhận số tiếp theo, vd .14). Người dùng tự bấm "Xác nhận & gửi cho PTN" lại.
- **Ngày hẹn trả:** phiếu mới tự lấy ngày hẹn trả của hồ sơ gốc; hồ sơ gốc chưa có thì hỏi người dùng.
- **Kí hiệu mẫu vào ghi chép:** ngay sau khi tạo phiếu (không chờ xác nhận) tự động chạy `python tools/ghi_ky_hieu_mau.py Q326D…` (thêm `--port 9333` nếu Edge debug đang mở, `--xem` để xem trước) → điền vào cột `Kí hiệu mẫu` bảng lấy mẫu BM3030.01, dòng 1 → mẫu .01 theo đúng chỉ tiêu, dạng ngắn `.01` (chỉ số mẫu, không ghi số phiếu); xuất lại PDF và tự thay file trên Z (không hỏi; Z đã sửa tay thì không ghi đè). Odoo đánh mã `Q326DMT150277.N2.<phiếu>.01…` (trường `sample.description.code_sample`) theo thứ tự mẫu, nên phiếu nháp được điền mã dự kiến; sau khi người dùng xác nhận phiếu, chạy lại để đối chiếu — ô mã dự kiến khác mã thật tự được thay.
- Selenium + Edge profile `%LOCALAPPDATA%\bieumau-erp-profile`, Edge mở với `--remote-debugging-port=9333`; cửa sổ phải hiện (không bị ẩn) thì Odoo mới vẽ form — `Page.bringToFront` qua CDP nếu trang trắng. Ghi log phiếu vào `erp_log/yctn_ai_log.csv`.

- Tab **Yêu cầu nội bộ** → **Tạo YCTN** (tạo phiếu Nháp N2NV….1) → **Chi tiết**.
- **Ngày hẹn trả KQ** điền trước: mặc định = ngày lấy mẫu + 7 ngày; mẫu tỉnh xa về HCM trễ thì tính từ ngày mẫu về HCM; người dùng có thể chỉ định khác. Ô ngày mở lịch riêng (gõ phím không nhận) → chọn ngày trên lịch → bấm **Lưu** (biểu tượng đám mây).
- Thêm chỉ tiêu: **Dữ liệu thử nghiệm (tìm theo nền mẫu)** → chọn **Mẫu TT3** (nền mẫu) trước, rồi "Thêm một dòng". Tên mẫu theo khách hàng = Tên trên PKQ; số mẫu theo hợp đồng. Kiểu tác vụ **Mới** = thêm nhóm mẫu mới, nhóm cũ giữ nguyên. Trong hộp chọn chỉ tiêu dùng ô **Tìm kiếm** trên cùng, không bấm vào ô lọc cột.
- Một chỉ tiêu có nhiều phương pháp (vd TSS, COD) → **hỏi người dùng chọn**, không tự chọn.
- **Tách YCTN theo nền mẫu**: không khí MTLĐ một phiếu, nước thải một phiếu.
- Nước thải: tick **Combo chỉ tiêu** → Mẫu TT3 "MT | Nước thải" → Gói chỉ số (vd QCVN 40:2011/BTNMT Full) → xóa các chỉ tiêu đo hiện trường (nhiệt độ, pH, clo dư) → Xác nhận. BBLM phải có ô ghi kết quả đo hiện trường các chỉ tiêu này.
- MTLĐ: hỏi người dùng chỉ tiêu nào đo tại hiện trường, chỉ tiêu nào lấy mẫu gửi PTN, trước khi tạo YCTN. Chỉ tiêu đo hiện trường không đưa vào YCTN.
- Lưu ý lỗi ERP: form "Dữ liệu thử nghiệm" nhớ chỉ tiêu + tên mẫu lần trước → xóa dòng cũ, sửa tên trước khi Xác nhận. Nút xóa / kiểu tác vụ "Xóa" chỉ xóa chỉ tiêu, để lại nhóm mẫu rỗng. YCTN nháp bị lẫn mẫu sai → **Hủy** (hỏi người dùng) rồi tạo YCTN mới (.2, .3…).
- **Không bấm "Xác nhận & gửi cho PTN"** khi người dùng chưa duyệt. Mọi nút xác nhận / gửi / hủy đều hỏi người dùng trước.
