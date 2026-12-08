# Thiết Kế Nâng Cấp Bước 4: Kanban Trạng Thái, Tìm Kiếm, Tạo BOM Tổng Hàng Loạt & Hỗ Trợ Mẫu `form_ssbom.xlsm`

**Ngày:** 2026-11-12  
**Phạm vi:** Dự án cấp vừa (Project) — nâng cấp UI/UX Bước 4 (`Step4ComparisonReportingWidget`) và bổ sung Engine tạo BOM tổng theo mẫu chuẩn `form_ssbom.xlsm` song song với mẫu Python hiện tại.

---

## 1. Bối Cảnh & Mục Đích (Intent & Why)

Ở Bước 4 (*"So sánh BOM Tổng & Báo cáo"*), các dự án thực tế (như `LEO\DMT_BOM` với 19 mã máy, hoặc các đợt MP có hàng chục mã hàng) đang gặp 4 điểm nghẽn thao tác lớn cho Leader PE:
1. **Mù trạng thái tổng thể:** Chỉ có 1 `QComboBox` chọn từng mã máy một; muốn biết dự án có bao nhiêu mã đã tạo `BOM_<mã>.xlsm` và bao nhiêu mã chưa có thì phải bấm xổ xem lần lượt từng mã.
2. **Tạo thủ công từng mã:** Phải chọn từng mã rồi bấm *"Tạo File BOM Tổng"* lặp đi lặp lại rất tốn thời gian.
3. **Khó tìm mã hàng khi danh sách dài:** Không có ô tìm kiếm lọc nhanh để mở ngay file `BOM_<mã>.xlsm` hoặc thư mục `<mã_hàng>` tương ứng.
4. **Thiếu tùy chọn dùng đúng biểu mẫu chuẩn PE (`form_ssbom.xlsm`):** Hiện tại chương trình chỉ tạo workbook mới bằng `openpyxl` (`ExcelReportGenerator` — giá trị tính tĩnh, giao diện bảng kiểu mới), trong khi quy trình chuẩn của PE cần xuất từ mẫu gốc `form_ssbom.xlsm` (giống thực tế `BOM_110C1B3LV0.xlsm` — có đầy đủ công thức `VLOOKUP` động, bảng `Tongket`, `List JIG`, `MSI_7980_7990`, PivotTables trên `PLM!T:U` / `R3!W:X` / `CTTT_Total`, cùng toàn bộ VBA Macro & UserForm).

---

## 2. Mục Tiêu, Phi Mục Tiêu & Ràng Buộc

### Mục tiêu (Goals)
- **G1 — Bảng Kanban tổng hợp trạng thái ngay đầu Bước 4:** Hiển thị song song 2 cột **Chưa có BOM Tổng** và **Đã có BOM Tổng** với số lượng tổng hợp và danh sách thẻ mã máy cụ thể (kèm trạng thái đủ/thiếu nguồn `PLM`, `R3`, số file `Phụ trách`, dung lượng & thời gian tạo file BOM tổng).
- **G2 — Chọn nhiều mã & Tạo BOM tổng hàng loạt:** Cho phép tích chọn `✓` nhiều mã (trực tiếp trên thẻ Kanban và đồng bộ với multi-select / nút chọn nhanh: *Tất cả*, *Bỏ chọn*, *Chọn mã chưa có BOM*) để chạy tạo BOM tổng hàng loạt trên luồng nền (`QThread`) có thanh tiến độ, không khóa cứng giao diện.
- **G3 — Tìm kiếm nhanh mã BOM & Thao tác 1-click:** Ô tìm kiếm lọc tức thì cả bảng Kanban lẫn danh sách chọn mã (`combo_active_machine` có `QCompleter` gõ tìm nhanh); mỗi thẻ mã trên Kanban có nút mở nhanh **Mở BOM** (`📊`) và **Mở Thư Mục** (`📂`).
- **G4 — Hỗ trợ song song 2 loại Form khi tạo BOM tổng:**
  1. **Form chuẩn `form_ssbom.xlsm` (Mặc định):** Ưu tiên lấy mẫu tại `\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\form_ssbom.xlsm` (cho phép bấm nút đổi file mẫu khác và lưu vào `config/settings.json`), tự động fallback về `form_ssbom.xlsm` đóng gói sẵn trong ứng dụng nếu ổ mạng không truy cập được. Xuất ra `BOM_<mã>.xlsm` chuẩn 100% cấu trúc như `BOM_110C1B3LV0.xlsm`.
  2. **Form kiểu mới (Python hiện tại):** Giữ nguyên luồng `ExcelReportGenerator.generate_report()` hiện có.

### Phi mục tiêu & Anti-goals
- **Không** thay đổi logic Bước 1, Bước 2, Bước 3 hoặc cấu trúc gửi Email 2 tầng ở mục 4.3, JIG/4M ở mục 4.2.
- **Không** để bảng Kanban chiếm hết chiều cao màn hình làm khuất mục 4.2 (JIG/4M) và 4.3 (Email).
- **Không** mở/đóng tiến trình `Excel.Application` lặp lại cho từng mã trong lô (gây chậm và treo COM), cũng **không** đụng vào cửa sổ Excel mà người dùng đang mở làm việc bên ngoài (bắt buộc dùng `DispatchEx` cô lập).
- **Không** dừng đột ngột toàn bộ lô khi 1 mã bị thiếu file `PLM`/`R3` hoặc lỗi đọc file.

### Ràng buộc kỹ thuật (Constraints)
- Tương thích đầy đủ đa ngôn ngữ `vi`, `ja`, `zh` trong `locales/*.json` và theme Sáng/Tối (`ThemeManager`).
- Bảo toàn tương thích ngược với các thuộc tính/hàm hiện có của `Step4ComparisonReportingWidget` (`combo_active_machine`, `btn_gen_report`, `btn_generate_master`, `generate_master_bom_file()`, `sync_machine_combo()`) để không làm gãy bất kỳ unit/E2E test hiện hữu nào.
- Khi chạy kiểm thử tự động (`SSBOM_DISABLE_EXCEL_COM=1` hoặc máy không có Excel), nhánh `form_ssbom.xlsm` phải có chế độ dự phòng `openpyxl(..., keep_vba=True)` không chạm UNC thật.

---

## 3. Các Phương Án Đã Cân Nhắc (Approaches)

### Phương án A *(Đã được người dùng chọn)*: Bảng Kanban 2 cột tích hợp trực tiếp tại mục 4.1 + Worker lô tái sử dụng 1 phiên Excel COM ẩn
- **Mô tả:** Đặt thanh tìm kiếm + bộ chọn nhanh + chọn loại Form + bảng Kanban 2 cột (chiều cao cố định hợp lý ~210px, cuộn mượt, có nút thu gọn/mở rộng) ngay đầu nhóm 4.1 của Bước 4. Chạy tạo BOM hàng loạt qua `BatchMasterBomWorker(QThread)` giữ 1 phiên `Excel.Application` ẩn duy nhất suốt cả lô.
- **Đánh đổi:** Cần thiết kế layout mục 4.1 gọn gàng để hài hòa với mục 4.2 & 4.3; đổi lại người dùng vào Bước 4 thấy ngay toàn cảnh dự án, tìm/mở/tích chọn/tạo hàng loạt tại một nơi duy nhất.

### Phương án B *(Loại bỏ)*: Đưa Kanban và Tạo hàng loạt vào hộp thoại Popup riêng
- **Đánh đổi:** Ít sửa layout Bước 4 nhưng bắt người dùng phải bấm mở cửa sổ phụ mới biết bao nhiêu mã đã có/chưa có BOM tổng, trái với yêu cầu nhìn tổng quan ngay tại Bước 4.

---

## 4. Thiết Kế Chi Tiết (Detailed Design)

### 4.1 Giao diện & Tương tác tại Bước 4 (`src/gui/leader_view.py`)

Trong `Step4ComparisonReportingWidget` (Mục `4.1`):

1. **Thanh Công Cụ Tìm Kiếm & Chọn Hàng Loạt (Hàng trên cùng):**
   - `edit_bom_search` (`QLineEdit`, có nút Clear `×`): Placeholder *"Tìm nhanh mã BOM (VD: T10C2B3, US1...)"*. Khi gõ, lọc tức thì các thẻ hiển thị trên cả 2 cột Kanban (không làm mất trạng thái tích `✓` của các thẻ đang tạm ẩn do bộ lọc).
   - Các nút chọn nhanh:
     - `btn_select_all`: Chọn tất cả các mã đang hiển thị theo bộ lọc hiện tại.
     - `btn_select_none`: Bỏ chọn tất cả.
     - `btn_select_pending`: Chỉ tích chọn các mã **Chưa có BOM Tổng** *(mặc định tự động tích sẵn các mã chưa có BOM tổng khi mới vào Bước 4; nếu 100% mã đã có BOM tổng thì tích sẵn mã đang active)*.
   - Nhãn đếm `lbl_selected_summary`: Hiển thị `"Đã chọn: X / Y mã"`.
   - Nút `btn_refresh_kanban`: Quét làm mới lại trạng thái thư mục & file BOM tổng trên đĩa.
   - Nút `btn_toggle_kanban`: Thu gọn / Mở rộng khung Kanban khi muốn nhường diện tích cho phần dưới.

2. **Hàng Tuỳ Chọn Biểu Mẫu & Phát Lệnh Tạo BOM Tổng:**
   - Cụm Radio chọn loại Form (`QButtonGroup`):
     - `radio_form_legacy` (**Mặc định được chọn**): *"Form chuẩn PE (`form_ssbom.xlsm`)"*.
     - `btn_browse_form_template`: Nút chọn file mẫu `.xlsm` khác + tooltip hiển thị đường dẫn mẫu đang dùng (mặc định lưu/đọc khóa `step4_form_ssbom_path` trong `config/settings.json`, khởi tạo mặc định là đường dẫn UNC `\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\form_ssbom.xlsm`; nếu đường dẫn cấu hình không truy cập được tại thời điểm chạy thì tự động fallback sang `form_ssbom.xlsm` nội bộ và ghi nhận rõ trong log/trạng thái).
     - `radio_form_modern`: *"Form kiểu mới (Python tự động)"*.
   - Nút hành động chính `btn_gen_report` (nút lớn màu xanh `#10B981`): Cập nhật nhãn động theo số lượng mã tích chọn, ví dụ *"Tạo File BOM Tổng (8 mã đã chọn)"* (nếu không tích mã nào thì tạo cho mã đang chọn ở `combo_active_machine`).
   - Thanh tiến độ lô `batch_progress_bar` + `lbl_batch_progress` (chỉ hiện khi đang chạy tạo BOM hàng loạt, kèm nút `Hủy sau mã hiện tại`).

3. **Bảng Kanban Trạng Thái 2 Cột (`QFrame` chia 2 cột ngang bằng nhau, cao `215px`, bên trong mỗi cột là `QScrollArea`):**
   - **Cột Trái — `⏳ Chưa có BOM Tổng (K mã)`:** Header nền vàng/cam nhạt; chứa danh sách thẻ `BomKanbanCardWidget` của các mã chưa có file `BOM_<mã>.xlsm`.
   - **Cột Phải — `✅ Đã có BOM Tổng (M mã)`:** Header nền xanh ngọc nhạt; chứa danh sách thẻ `BomKanbanCardWidget` của các mã đã có file `BOM_<mã>.xlsm`.
   - **Mỗi thẻ `BomKanbanCardWidget` (1 dòng gọn ~34px):**
     - `QCheckBox` tích chọn tạo hàng loạt + **Mã máy in đậm** (kèm Model phụ nếu khác nhau, ví dụ `LeoMFP` / `LeoPRT`).
     - Huy hiệu trạng thái gọn:
       - Nếu *Chưa có BOM*: báo nhanh nguồn dữ liệu (`PLM✓ R3✓ PT:10` hoặc cảnh báo đỏ `Thiếu R3` / `Thiếu PLM`).
       - Nếu *Đã có BOM*: hiển thị dung lượng & giờ cập nhật (`300 KB • 12/11 11:37`).
     - Nút thao tác nhanh trên thẻ:
       - `[📊 Mở BOM]` (chỉ bật khi đã có file `BOM_<mã>.xlsm`).
       - `[📂 Thư mục]` (mở ngay Explorer tại thư mục mã máy đó).
     - Click vào vùng trống/tên mã trên thẻ → đặt mã đó làm `combo_active_machine` đang active (viền thẻ sáng nổi bật) để dùng ngay với các nút đơn lẻ bên dưới (*Cập nhật PLM*, *Cập nhật R3*, *Lọc sai khác*, *Xem trước Email*).

4. **Cụm Mã Đang Thao Tác Đơn Lẻ (Giữ tương thích & nâng cấp tìm kiếm):**
   - `combo_active_machine` được bật `setEditable(True)` + `NoInsert` + `QCompleter(FilterMode=MatchContains, CaseInsensitive)` để người dùng cũng có thể gõ lọc trực tiếp ngay trong combobox nếu thu gọn Kanban.
   - Đồng bộ hai chiều: chọn mã trong `combo_active_machine` làm nổi bật thẻ tương ứng trên Kanban; click thẻ trên Kanban cập nhật `combo_active_machine`.

---

### 4.2 Hành Vi Xử Lý Lô & Edge Cases (Đã chốt với người dùng)

Khi bấm **Tạo File BOM Tổng** cho danh sách mã mục tiêu `target_codes`:
1. **Kiểm tra trùng file `BOM_<mã>.xlsm` đầu ca (1 lần duy nhất):**
   - Nếu trong `target_codes` có `>= 1` mã đã tồn tại `BOM_<mã>.xlsm`:
     - Hiện hộp thoại hỏi 1 lần đầu ca với 3 lựa chọn rõ ràng:
       1. **Ghi đè tất cả** (tạo lại cho cả các mã đã có BOM cũ — trước khi ghi đè sẽ tự động backup bản `BOM_<mã>.xlsm` cũ vào `capnhat/old/BOM_<mã>_backup_<timestamp>.xlsm` để an toàn dữ liệu).
       2. **Chỉ tạo các mã chưa có BOM** (bỏ qua các mã đã có BOM cũ).
       3. **Hủy thao tác**.
2. **Xử lý thiếu dữ liệu hoặc lỗi cục bộ từng mã:**
   - Nếu một mã thiếu `PLM` hoặc thiếu `R3` (cả ở thư mục gốc mã máy lẫn `capnhat/` và `capnhat/old/`), hoặc file đang bị người khác mở khóa quyền ghi (`PermissionError`):
     - **Không dừng cả lô**; đánh dấu mã đó vào danh sách `skipped_or_failed` kèm lý do cụ thể (`Thiếu file PLM`, `Thiếu file R3`, `File BOM đang mở trong Excel`...) và chuyển sang mã tiếp theo.
3. **Báo cáo tổng kết cuối đợt & Cập nhật Kanban tức thì:**
   - Ngay khi mỗi mã hoàn tất, cập nhật trực tiếp thẻ đó trên bảng Kanban từ cột *Chưa có* sang cột *Đã có*.
   - Cuối đợt hiển thị hộp thoại tổng kết gọn: `Thành công: A mã | Bỏ qua: B mã | Lỗi: C mã` (nếu chạy 1 mã duy nhất thì giữ thông báo hoàn thành ngắn gọn quen thuộc).

---

### 4.3 Engine Tạo BOM Tổng Theo Mẫu `form_ssbom.xlsm` (`src/reporting/form_ssbom_builder.py`)

Tách module độc lập `FormSsbomTemplateBuilder` để code sạch (SRP), dễ kiểm thử, hỗ trợ `Batch Context` (mở 1 `Excel.Application` ẩn duy nhất qua `win32com.client.DispatchEx("Excel.Application")` khi chạy lô và đóng dọn sạch trong `finally`):

Quy trình chính xác cho từng mã máy `<m_code>` (bám sát 100% `md_TaoFileSSB.bas` + `tonghopdl.bas` + đối chiếu thực tế `BOM_110C1B3LV0.xlsm`):

1. **Chuẩn bị file đích:**
   - Giải quyết đường dẫn mẫu `template_path`: kiểm tra đường dẫn cấu hình/UNC trước (`is_unc_path_accessible` + `safe_exists`), nếu không khả dụng thì fallback sang `form_ssbom.xlsm` nội bộ.
   - Nếu `BOM_<m_code>.xlsm` đã tồn tại (trường hợp chọn Ghi đè), sao lưu vào `<m_dir>/capnhat/old/BOM_<m_code>_backup_<YYYYMMDD_HHMMSS>.xlsm` trước khi copy mẫu mới đè lên `BOM_<m_code>.xlsm`.

2. **Thu thập dữ liệu thành viên (`CTTT`, `MSI`, `Label_7980_7990`):**
   - Quét gộp cả `<m_dir>/phutrach/*.xls*` và `<m_dir>/*.xls*` (loại trừ `*tonghop*`, `BOM*`, `R3*`, `PLM*`, `~$*`); nếu cùng tên file kỹ sư xuất hiện ở cả hai nơi thì ưu tiên bản nằm ở gốc `<m_dir>/` (hỗ trợ trường hợp 1 kỹ sư nộp bù file sửa lỗi vào `<m_dir>/` khi các file khác đã nằm trong `phutrach/`). Nếu cả hai nơi đều không có file thành viên thì fallback sang `CTTT/<SUB_UNIT>/` hoặc `state.consolidated_cttt` (Mode B).
   - Trong chạy lô ở Bước 4, nếu mã máy hoàn toàn không có dữ liệu CTTT (`PT = 0`) hoặc thiếu file `PLM` / `R3` hợp lệ thì ghi nhận vào `skipped_or_failed` và chuyển sang mã kế tiếp.
   - Với mỗi file thành viên (sắp xếp theo tên file để thứ tự nhất quán):
     - **`CTTT`:** Đọc từ dòng 3 trở đi (nếu có mã linh kiện ở cột C): lấy `A..E`, đặt cột `F` = tên kỹ sư (`f_path.stem` như `Chinh_mecha1.1`), và lấy cột `O` (giải trình ở file thành viên) đưa vào mảng giải trình cho `CTTT!Q`.
     - **`MSI` (Dòng cố định `2..36`):** Duyệt `u = 2..36`; nếu dòng `u` có dữ liệu (`A` hoặc `B` hoặc `D` khác rỗng), ghi đè các cột không rỗng trong tập `(A, B, D, E, F, G, H, I, J, L)` vào đúng dòng `u` của bảng đích `MSI_7980_7990` (bảo toàn tuyệt đối cột `C` tên UNIT và giữ nguyên vùng `K, M, N, O` cho macro `sosanhmsi` của biểu mẫu chuẩn).
     - **`Label_7980_7990` (Từ dòng `2` trở đi):** Tách độc lập bảng trái `7980` (`A..F`, khi `A` hoặc `C` khác rỗng) điền nối tiếp vào `MSI_7980_7990!A49:F...`, và bảng phải `7990` (`G..L` — lấy đủ cả cột `K` *Số lượng*, khi `G` hoặc `I` khác rỗng) điền nối tiếp vào `MSI_7980_7990!G49:L...` (không giới hạn cứng ở dòng 73 nếu vượt quá 25 tem).

3. **Đổ dữ liệu & Khởi tạo PivotTables qua Excel COM (`DispatchEx`):**
   - Mở `BOM_<m_code>.xlsm` (`UpdateLinks=0`, `ReadOnly=False`).
   - **Sheet `CTTT`:**
     - Ghi mảng 2 chiều `A3:F<lr_cttt>` và `Q3:Q<lr_cttt>` bằng 1 lệnh gán mảng Range COM (nhanh gấp hàng trăm lần copy từng dòng).
     - Chuyển kiểu số cho cột `CTTT!C3:C<lr_cttt>` (`TextToColumns` `FieldInfo:=Array(1, 1)` như VBA) để các mã linh kiện dạng thuần số khớp với `PLM` và `R3`.
     - Nếu `lr_cttt > 9000`: tự động kéo công thức dòng `9000` (`G..P, R, X, Y`) xuống `lr_cttt`.
     - Nếu `lr_cttt > 2891`: mở rộng nguồn `PivotCache` của PivotTable trên `CTTT_Total` (`CTTT!R2C24:R<lr_cttt>C25`).
   - **Sheet `R3`:**
     - Mở tạm file `R3_*` bằng `excel.Workbooks.Open` (xử lý tự nhiên cả `.xlsx` lẫn file xuất SAP CS12 `.xls` UTF-16LE TSV).
     - Chuẩn hóa vị trí cột `RevLev` giống hệt `md_TaoFileSSB.bas` (tìm `"RevLev"` ở cột `F`: nếu không thấy thì xóa cột `H:H`; nếu thấy ở cột `F` thì chèn thêm cột `F:F` rồi xóa `H:H` để cố định `E=Component no.`, `G=RevLev`, `H=Object description`, `J=Quantity`).
     - Copy vùng `A1:Q<lr_r3>` sang `ws_R3.Range("A1")` rồi đóng file `R3_*` (`SaveChanges=False`).
     - Chuẩn hóa kiểu số cho `R3!E12:E<lr_r3>`, `R3!G12:G<lr_r3>`, `R3!J12:J<lr_r3>`. Nếu `lr_r3 > 2520`, kéo công thức cột phụ `T:U` (`PART CODE`, `Q.TY`) xuống `lr_r3`.
     - Khởi tạo (hoặc cập nhật nếu đã có) `PivotTable3` tại `R3!W1` từ nguồn `R3!R11C20:R<max(2520, lr_r3)>C21` với `PART CODE` làm `xlRowField` và `Sum of Q.TY` (`xlSum`) làm DataField → xuất ra `W:X` đúng công thức `=VLOOKUP(C3,'R3'!W:X,2,0)`.
   - **Sheet `PLM`:**
     - Đọc file `PLM_*`: tự động nhận diện nếu cột `A = "Home"` (chuẩn xuất TC14/TC24, lấy từ `B2:N<lr_plm>`) hoặc cột `A = "Level"` (lấy từ `A2:M<lr_plm>`), dán vào `PLM!A2:M<lr_plm>`.
     - Chuẩn hóa kiểu số bằng `TextToColumns` trên `PLM!C2:C<lr_plm>`, `PLM!E2:E<lr_plm>`, `PLM!L2:L<lr_plm>` (chuyển `'1.000'` → `1`, `'02'` → `2` để `PivotTable` tính tổng đúng và `Rev PLM` so sánh khớp `Rev R3`).
     - Nếu `lr_plm > 5619`, kéo công thức cột `N, R, S` xuống `lr_plm`.
     - Cấu hình `pivot_table_plm` trên `PLM!T3` (`PART CODE` là `xlRowField`, `Sum of Q.TY` (`xlSum`) là DataField, độ rộng cột `T:U = 24`) và gọi `PivotCache.Refresh()`.
   - **Sheet `MSI_7980_7990`:**
     - Ghi các ô không rỗng đã thu thập vào dòng `2..36` (bảo toàn cột `C` và giữ nguyên vùng `K, M, N, O` cho macro `sosanhmsi`) và điền các dòng tem `7980` (`A..F`) / `7990` (`G..L`) từ dòng `49` trở đi.
   - **Refresh & Lưu:**
     - Gọi `wb_Bom.RefreshAll()`, `excel.CalculateUntilAsyncQueriesDone()`, `excel.CalculateFull()`, sau đó `wb_Bom.Save()` và `wb_Bom.Close(False)`.

4. **Lưu trữ file nguồn sau khi tạo thành công:**
   - Di chuyển `PLM_*` và `R3_*` đang nằm ở gốc `<m_dir>/` vào `<m_dir>/capnhat/old/` (giữ nguyên giống quy trình hiện tại và VBA `md_TaoFileSSB.bas`).
   - Di chuyển các file thành viên đang nằm ở gốc `<m_dir>/` vào `<m_dir>/phutrach/` (ghi đè bản cũ cùng tên nếu có).
   - Lưu trạng thái `.ssbom_project.json` (`step4_completed: True`, `bom_output_file`, `bom_form_mode: "form_ssbom" | "modern"`).

5. **Chế độ dự phòng Headless (`openpyxl`, `keep_vba=True`):**
   - Khi `SSBOM_DISABLE_EXCEL_COM=1` hoặc máy không cài Microsoft Excel: nạp `form_ssbom.xlsm` bằng `openpyxl.load_workbook(..., keep_vba=True)`, điền dữ liệu vào `CTTT`, `PLM`, `R3`, `MSI_7980_7990`, tính sẵn bảng tổng hợp `PLM!T:U`, `R3!W:X`, `CTTT_Total!A:B` bằng Python rồi lưu lại chuẩn `.xlsm` (`ensure_valid_xlsm_file`).

6. **Đồng bộ tương thích cho nút *"Cập nhật PLM"* / *"Cập nhật R3"* (`InheritanceEngine`) & API cũ (Đề xuất kỹ thuật của Builder):**
   - Trong `src/core/inheritance_engine.py`: tự động nhận diện workbook thuộc layout `form_ssbom.xlsm` (khi `R3!T11 == "PART CODE"` hoặc `CTTT!G3` chứa `PLM!T:U`) để:
     - Khi **Cập nhật PLM**: bảo toàn công thức `So sánh ngược` (`PLM!N3:N<lr> = =VLOOKUP(C3,CTTT!C:E,3,0)`) bên cạnh kế thừa giải trình cột `O, P, Q` và công thức phụ `R, S`.
     - Khi **Cập nhật R3**: cập nhật đúng chuẩn bảng SAP CS12 17 cột từ dòng 1..`<lr>` (căn cột `RevLev` vào `G`, giữ `T11:U<lr>` và làm mới `PivotTable3` ở `W1:X` thay vì ghi đè bằng bảng 8 cột kiểu mới).
   - Tách slot giao diện `_on_generate_bom_clicked()` (chạy `BatchMasterBomWorker` kiểm tra đầy đủ nguồn `PLM`/`R3`/`PT`) khỏi hàm lập trình đồng bộ `generate_master_bom_file()` (giữ hành vi trả về `Path` đồng bộ cho luồng tạo khung tự động và các bài unit test cũ).

---

## 5. Phần Dành Cho Người Thực Thi Quyết Định (Left to the Builder)
- Chi tiết màu sắc QSS của thẻ Kanban trong chế độ Dark Mode / Light Mode theo bảng màu `tokens.py` sẵn có của ứng dụng.
- Cấu trúc chia nhỏ helper method nội bộ trong `form_ssbom_builder.py` và `Step4ComparisonReportingWidget` tuân thủ quy tắc Clean Code.
- Kịch bản unit tests cho: (1) quét & lọc Kanban + chọn hàng loạt, (2) xử lý lô có mã trùng / mã thiếu PLM-R3, (3) `FormSsbomTemplateBuilder` (cả nhánh mock/COM và nhánh headless `openpyxl`), và kiểm tra đồng bộ khóa đa ngôn ngữ `vi`/`ja`/`zh`.
