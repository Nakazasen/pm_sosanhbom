# Production BOM Smart Routing & Error Log Improvements

## Goal
Xử lý triệt để toàn bộ lỗi P0–P2 từ `error_logs`, dọn dữ liệu rác trên Server UNC, và bổ sung bộ định tuyến tự động chuẩn Production (`BOMWorkspaceRouter`) để phân phối/cập nhật file `PLM_*` & `R3_*` vào đúng folder `<Mã hàng>` mà không cần copy/paste thủ công.

## Tasks
- [x] **Task 1 (P0 - Bảo toàn cột `KTCT_Trong` & Cache)**: Sửa `ensure_ktct_trong_arrangement` (thử lại tối đa 2 lần, fail-closed nếu thiếu `KTCT_Trong`) + kiểm tra tính hợp lệ cột `Parts Text`/`Item Name` trong `standardizer.py` và khi đọc lại `backup_before_*_filter` → Verify: Unit test từ chối file thiếu cột `Parts Text` và không ghi đè vào cache backup.
- [x] **Task 2 (P1 - Tái sử dụng phiên TC24 & Auto-Retry)**: Giữ 1 phiên Edge cho cả lô tải TC24 (tự khởi tạo lại khi đứt phiên `InvalidSessionIdException`), fail-fast nếu `login()` lỗi, và thêm 1 lượt tự động tải lại cuối lô cho các mã rớt → Verify: Unit test mô phỏng lỗi tạm thời/đứt phiên tự khôi phục thành công ở lượt retry.
- [x] **Task 3 (P1 - Chuẩn hóa `BolocBom` & Chặn rác `model_combo`)**: Tách thông báo khi `rules_count == 0`, chặn khớp tiền tố ngắn trong `normalize_model_name`, đổi `model_combo` sang xác nhận khi chọn/Enter (`activated`/`editingFinished`) và lọc khóa rác khỏi `settings.json` → Verify: Gõ từng ký tự không sinh khóa rác trong `project_configs`, `"V"`/`"L"` không khớp nhầm `"Virgo"`/`"Libra2"`.
- [x] **Task 4 (Production - `BOMWorkspaceRouter` & 1-Click Sync)**: Tạo `src/services/bom_workspace_router.py` và tích hợp vào `plm_download_dialog.py`, `leader_view.py`, `bom_update_dialog.py`, `member_view.py`:
  - Tự động rải `PLM_*` & `R3_*` (kể cả từ cache & SAP R3) vào đúng folder `<Mã hàng>` đã tạo sẵn trong cây `<Model>/<Phase>/<YYYY.MM>/<Mã hàng>`, dọn bản thừa ở ngoài (A1), giữ nguyên ở gốc nếu chưa tạo folder máy (A2).
  - Cất bản cũ vào `<Mã hàng>/capnhat/old/` trước khi đặt bản mới, luôn ưu tiên file `mtime` mới nhất, cảnh báo + nút mở nhanh `BOMUpdateDialog` nếu folder đã có `BOM_<Mã>.xlsx` (A3).
  - Quét đệ quy Delta các folder mới thêm giữa chừng + thêm nút `"📂 Phân phối PLM/R3 vào Folder Máy"` cho file rời rạc → Verify: Test đủ 4 kịch bản (tạo mới, thêm mã giữa chừng, cập nhật lưu `capnhat/old`, đồng bộ file rời).
- [x] **Task 5 (P2 - Phân loại lỗi, Telemetry Guard, Clean Config & Lọc `QFont`)**: Sửa `sanitize_error_for_user` (`ERR_BROWSER_SESSION`), chặn đẩy log lên UNC thật khi chạy `pytest`, làm sạch `config/settings.json` + cờ `onlyifdoesntexist` trong `SSBOM_Manager.iss`, lọc nhiễu `QFont::setPointSize <= 0` trong `crash_handler.py` → Verify: Chạy `pytest` không sinh file trên UNC, audit i18n đủ 3 ngôn ngữ (`vi`/`ja`/`zh`).
- [x] **Task 6 (Vệ sinh Server UNC & Kiểm thử tổng thể)**: Sao lưu `ssbom_master.db`, xóa 4 model rác trong `bolocbom_rules`, dọn 9 file log test của `KDTVN-PC0575` trong `error_logs`, chạy full test suite → Verify: `pytest` xanh 100% & xác nhận lại trạng thái UNC.

## Done When
- [x] Toàn bộ bài kiểm thử cũ và mới chạy xanh (`pytest`), i18n đầy đủ `vi`/`ja`/`zh`, Server UNC sạch dữ liệu rác test, và luồng tải/cập nhật/đồng bộ PLM & R3 hoàn toàn tự động theo chuẩn Production.
