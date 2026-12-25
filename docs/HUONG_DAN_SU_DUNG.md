# Hướng dẫn sử dụng SSBOM Manager (v1.3.0)

Tài liệu này mô tả toàn bộ chức năng của phần mềm **SSBOM Manager v1.3.0** qua một quy trình chạy thử đầy đủ trong môi trường cô lập (sandbox) bằng dữ liệu BOM sản xuất thực tế dòng máy **Leo** giai đoạn **DMT** (`T10C213NL1` – *LeoPRT* và `T10C2D3NL1` – *LeoMFP*), tuyệt đối không làm thay đổi dữ liệu gốc trên máy chủ LAN.

Tài liệu hỗ trợ 3 ngôn ngữ (**Tiếng Việt / 日本語 / 中文**). Trong phiên bản HTML, bạn có thể dùng nút chuyển ngôn ngữ ở đầu trang và **menu mục lục bên trái** để nhảy nhanh tới từng mục. Menu **Trợ giúp → Hướng dẫn sử dụng (F1)** trên phần mềm cũng tự động mở đúng phiên bản ngôn ngữ bạn đang sử dụng.

## Điểm mới trong phiên bản v1.3.0 (và v1.2.9 / v1.2.8 / v1.2.7 / v1.2.6)

### Bảng tra cứu nhanh: "Khi nào dùng tính năng nào?"

| Khi bạn cần... | Mở ở đâu / Phím tắt | Xem chi tiết |
|---|---|---|
| **Tổng hợp BOM chỉ định (1 máy, vài máy, hoặc dán danh sách từ Excel) hay Tổng hợp 1 lần Toàn Bộ (22–50+ BOM không treo UI)** | Bước 3 (**`🎯 Tổng hợp máy chỉ định / đã OK`**) & Bước 4 (**`📋 Chọn chỉ định...`**, **`🎯 Tổng hợp BOM chỉ định`**, **`⚡ Tổng hợp Toàn Bộ`**, **`⏹ Dừng sau máy hiện tại`**) | [Mục 4.13](#413-theo-dõi-và-tổng-hợp-tab-3) · [Mục 4.14](#414-bước-4-bảng-kanban-trạng-thái-tìm-kiếm-nhanh-tạo-file-bom-tổng-đơn-lẻ-hàng-loạt-tab-4) |
| **Xem nhanh sai khác SL `CTTT / R3 / PLM`, biết ai nhập thừa/thiếu và nhập & lưu giải thích Cột K ngay** | Thanh công cụ (`🔍 Xem Nhanh Sai Khác CTTT_Total`, **`Ctrl+Shift+V`**), Bước 4, thẻ Kanban, hoặc màn hình Thành viên | [Mục 4.14c](#414c-xem-nhanh-sai-khác-sl-cttt-r3-plm-truy-vết-thành-viên-sửalưu-cột-k-ctrlshiftv) |
| **Xem & sửa quy tắc lọc `BolocBom` trực tiếp trên Cây BOM mẫu dùng chung LAN** | Thanh công cụ (**`Ctrl+B`**) / Bước 2 → chọn model có huy hiệu `🌳` → **`🌳 Xem / Sửa Trên Cây BOM...`** | [Mục 4.9](#49-cấu-hình-bộ-lọc-bom-plm-bolocbom) · [Mục 4.10](#410-xem-và-sửa-bộ-lọc-trực-quan-trực-tiếp-trên-cây-bom) |
| **Nhập file Design Rev List (DMT/PMT), so sánh với `RevLev` của SAP R3 và nạp sheet `Rev_List`** | Thanh công cụ (`✅ Nhập & So Sánh Rev List`, **`Ctrl+Shift+R`**), Bước 4, hoặc màn hình Thành viên | [Mục 4.14d](#414d-nhập-so-sánh-design-rev-list-dmtpmt-với-r3-revlev-nạp-sheet-rev_list-ctrlshiftr) |
| **Mở lại dự án đang làm dở từ ngày hôm trước hoặc từ thư mục container LAN** | Bước 1.1 (**`📂 Mở Dự Án Đang Làm Dở...`** hoặc banner tự nhận diện) | [Mục 4.1](#41-bước-1-lập-dự-án-và-phân-công) |
| **Nhập liệu CTTT, MSI (35 Unit) và Nhãn LCP 7980 / 7990 phía thành viên** | Tab **`Thành Viên Công Đoạn`** | [Mục 4.12](#412-bước-3-phụ-trách-nhập-liệu-màn-hình-thành-viên-công-đoạn) |
| **Gộp BOM Tổng (11 cột `A..K`), hoặc Hoàn tác file nguồn về thư mục gốc** | Tab **`4. So Sánh BOM Tổng & Báo Cáo`** | [Mục 4.14](#414-bước-4-bảng-kanban-trạng-thái-tìm-kiếm-nhanh-tạo-file-bom-tổng-đơn-lẻ-hàng-loạt-tab-4) · [Mục 4.14b](#414b-hoàn-tác-file-nguồn-bom-undo-lôi-file-phụ-trách-plmr3-ra-ngoài-thư-mục-bom) |
| **Cập nhật file `PLM` / `SAP R3` mới vào file BOM đang có & Lọc bất đồng bộ (`NG/#N/A`)** | Thanh công cụ (**`Ctrl+U`**) hoặc Bước 4 mục **Cập nhật BOM mới** | [Mục 4.15](#415-cập-nhật-bom-mới-plm-r3-vào-file-bom) · [Mục 4.16](#416-lọc-dữ-liệu-bất-đồng-bộ-ng-na) |
| **Tải BOM TC24 có cụm Second Source `3V...` (dòng `Iris*`) hoặc tải từ SAP R3** | Thanh công cụ (`Tải BOM (PLM/SAP)`, **`Ctrl+D`**) hoặc Bước 2 | [Mục 4.7](#47-tải-bom-tự-động-từ-plm-teamcenter-và-sap-r3) |
| **Cấu hình tài khoản TC24, SAP R3 (Plant VN/CN), thư mục LAN, Giao diện & Email** | Menu **`Hệ thống → Cấu hình hệ thống`** (**`Ctrl+,`**) | [Mục 3.2](#32-cấu-hình-hệ-thống) |

- **Động Cơ Quét Nền Chống Treo UI Cho Dự Án Lớn (22–50+ BOM trên NAS) & Tổng Hợp BOM Linh Hoạt Chỉ Định / Toàn Bộ (v1.3.0 - Mới):**
  - **Loại bỏ hoàn toàn lỗi treo `(Not Responding)` trên NAS SMB:** Đọc nhanh ô `CTTT!Q2` và dòng tiêu đề `PLM` trực tiếp qua XML ZIP (không mở `openpyxl` trên luồng giao diện), quét thư mục song song 6 luồng an toàn đa luồng (`MachineDirIndex` khóa `RLock`), chuyển đổi giữa Bước 1 ↔ 2 ↔ 3 ↔ 4 tức thì (`< 150 ms` trên dự án thật 22 BOM NAS), toàn bộ hộp thoại *Mở Dự Án Đang Làm Dở*, Kanban Bước 4 và tổng hợp Bước 3 đều chạy nền kèm thanh tiến độ mượt mà.
  - **Giữ song song 2 chế độ tổng hợp BOM ở Bước 4:** Tách rõ 2 nút **`🎯 Tổng hợp BOM chỉ định`** (chạy đúng các mã đã tích chọn hoặc đúng 1 mã máy đang xem nếu chưa tích ô nào) và **`⚡ Tổng hợp Toàn Bộ (N máy)`** (1 chạm chạy trọn bộ dự án bằng phiên Excel COM dùng chung). Bổ sung hộp thoại **`📋 Chọn chỉ định...`** (tìm kiếm, lọc nhanh *Chưa có BOM* / *Đủ PLM+R3* và **dán danh sách mã máy từ Excel**), nút **`⚡ Tạo`** 1 chạm trên từng thẻ Kanban, cập nhật di chuyển thẻ Kanban + KPI trực tiếp theo từng máy và nút **`⏹ Dừng sau máy hiện tại`** an toàn.
  - **Chốt CTTT linh hoạt theo từng máy ở Bước 3:** Hiển thị tiến độ theo từng máy (`X/N máy đã đủ 100% OK`) và nút **`🎯 Tổng hợp máy chỉ định / đã OK`** cho phép đẩy ngay các máy đã sẵn sàng (hoặc máy có xác nhận từ trưởng nhóm kèm thống kê số dòng dữ liệu thực tế của phụ trách chưa ghi `Q2 = OK`) sang Bước 4 mà không bị khóa bởi các máy khác.
  - **Cập nhật từ điển mã máy & độ ổn định (`v1.2.7 – v1.3.0`):** Bổ sung đủ mã `0C47`, `0C4G`, `0C4J` cho `VIRGO2`; cải tiến nhận diện Unit/Kit 3 ký tự (`TV/3V/31/T1` cho *FK Spica* / *LeoMFP*), chống lọc nhầm model, cứng hóa SAP R3 reconnect và bảo vệ ghi đè an toàn khi tệp đang mở trong Excel.

- **Sửa 3 Lỗi Excel COM / Phân Tích BOM & Đồng Bộ HDSD Leo DMT (v1.2.6):**
  - **Sheet `Rev_List` qua Excel COM:** Khắc phục lỗi gọi `CalculateFullRebuild()`, sửa điều kiện `ConditionalFormatting` và bỏ định dạng chuỗi `@` trên 2 cột công thức `I/J` để Excel tự tính giá trị `OK / NG / Thiếu R3 / Trống Rev TK`.
  - **Lọc Bất Đồng Bộ sheet `PLM`:** Sửa tiêu chí `AutoFilter` cột 14 thành `=#N/A` giúp giữ đúng toàn bộ linh kiện thiếu CTTT khi lọc qua Excel COM.
  - **Xem Nhanh `CTTT_Total`:** Giữ nguyên giá trị thô cột `C` (`Item Id`) khi đọc sheet `PLM`, tránh bị cột công thức `PART CODE` chưa cache ghi đè, đồng thời làm mới trọn bộ Sổ tay HDSD 3 ngôn ngữ (`F1`) theo dữ liệu Leo DMT.

- **Sheet `Rev_List` 15 Cột Kèm Cột Động `Người Phụ Trách (CTTT)` & Tương Thích Form Kiểu Cũ (v1.2.5):**
  - Bổ sung cột **`L: Người Phụ Trách (CTTT)`** kéo trực tiếp tên kỹ sư từ sheet `CTTT` bằng công thức động `INDEX/MATCH` (tô nổi nhóm tiêu đề `J4:L4` khi mở Excel để lọc `NG` và giao việc ngay), đồng thời hỗ trợ đọc thêm cột tên **`品目テキスト`** / **`部品名`** trên các file Rev List form cũ (như *Virgo / Spica / Sirius*).

- **Xem Nhanh Sai Khác `CTTT_Total`, Truy Vết Thành Viên & Sửa/Lưu Cột K (`Ctrl+Shift+V` - v1.2.4):**
  - Đọc trực tiếp `BOM_*.xlsm` ở chế độ chỉ đọc (**không khóa file trên mạng LAN**), tự tính lại tổng SL `CTTT / R3 / PLM` (bỏ qua `PLM_old*`), hỗ trợ 6 thẻ KPI bấm lọc nhanh (gồm cả bộ lọc **`Quên nhập (SL CTTT = 0)`** suy luận người phụ trách theo cụm Unit Level 2/3).
  - **Sửa & ghi ngược trực tiếp Cột K (`Giải thích sai khác SL CTTT/R3/PLM`):** Nhấp đúp hoặc nhấn `F2` vào ô Cột K (ở cả Tab 1 Linh kiện lẫn Tab 2 Thành viên) để gõ giải trình → bấm **`💾 Lưu Cột K`** để ghi an toàn lại vào file BOM (ưu tiên Excel COM bảo toàn VBA/PivotTable, tự thêm tiêu đề `K1` nếu gặp form cũ 9 cột).

- **Xem & Sửa Quy Tắc Lọc Trực Tiếp Trên Cây BOM + Đồng Bộ LAN (v1.2.4):**
  - Tự động lưu **Cây BOM mẫu nén gzip** theo từng Model vào CSDL dùng chung LAN `ssbom_master.db` (`🌳`); khi mở lại từ **Quản lý Bộ lọc BOM PLM**, cây BOM tự dựng ngay mà không phải chọn lại file Excel.
  - Gắn chặt từng node với **`rule.id`** gốc để lưu vi phân (`diff-save`), giữ nguyên chế độ khớp `Part_name`/`Full_name` và không nhân đôi quy tắc, đồng thời thêm **Tab 2 (`📋 Quy Tắc Chưa Khớp`)** để xem và xóa nhanh các quy tắc không nằm trên cây hiện tại.

- **Nhập & So Sánh Design Rev List (DMT/PMT) vs SAP R3 `RevLev` + Nạp Sheet `Rev_List` (`Ctrl+Shift+R` - v1.2.4):**
  - Tự động đọc multi-sheet (`本体` + `梱包`, bỏ qua `統合済` / `改訂履歴` / `Sheet1`), cho phép chọn chuẩn đối chiếu giữa **`本生産 Rev`** (mặc định) và **`先行組立 Rev`**, tự khớp cột mã máy (`110... ↔ T10...`), kiểm tra tức thì trên phần mềm hoặc nạp thẳng sheet **`Rev_List`** kèm công thức động `INDEX/MATCH` + Conditional Formatting vào từng file hoặc hàng loạt BOM.

- **Chuẩn Hóa Biểu Mẫu `form_ssbom.xlsm` Cột K (`A..K`) & VBA `Locdl_focus` (v1.2.4):**
  - Bổ sung tiêu đề Cột K `"Giải thích sai khác SL CTTT/R3/PLM"` và mở rộng dải lọc AutoFilter VBA `Locdl_focus` thành `$C$1:$K$` đến hết cột giải thích.

- **Hotfix Bắt Đủ 7/7 Cụm Second Source `Iris*` Trên Teamcenter 2412 (v1.2.3):**
  - Sửa khớp UID hậu tố `,,AWBCB` và thao tác Expand Level 2 trực tiếp qua ô `expansionLevel` giúp bắt đủ 100% cụm Second Source `3V...` cấp 2 (DLP K/M/C/Y, LSU, DRUM H/Y) và ổn định xuất Excel cụm `MBC_xxx`.

## Điểm mới trong phiên bản v1.2.2

- **Tự Động Tải, Lọc `BolocBom` & Gộp BOM Second Source Dòng Máy `Iris*` (v1.2.2):**
  - Bổ sung hộp kiểm **`Tự động tải & gộp BOM cụm Second Source (3V...) cho dòng máy Iris*`** ngay trong tab **Siemens Teamcenter (TC24)** của hộp thoại Tải BOM.
  - Tự động quét trường `Substitutes` trên Teamcenter theo cơ chế **chỉ đọc (Read-Only SOA)** — **tuyệt đối không bấm `Import`** và **không sửa cấu hình cột hiển thị `KTCT_Trong` dùng chung**.
  - Chỉ tự động tải các cụm cấp 2 (`Level 2`) sản xuất tại Việt Nam bắt đầu bằng **`3V...`** (`DLP K/M/C/Y`, `LSU 4BEAM/2BEAM/MONO`, `DRUM H/Y`) khi mã cụm chính chưa bắt đầu bằng `3V...` (tránh đếm trùng các cụm VN có sẵn như `ISU L 3V2YP58420`).
  - Lưu cache cụm theo cặp `(MBC_ID, Rev)`, áp dụng đúng bộ quy tắc **`BolocBom`** riêng của từng cụm, nhân hệ số theo số lượng cụm cha (ví dụ `DRUM x3`), gắn cờ **`2nd BOM Flag = True`** khi gộp vào `PLM_<Mã_máy>.xlsx` và xuất kèm từng file cụm độc lập vào `<Thư_mục_máy>\SecondSource\PLM_<Mã_2nd>.xlsx`.
- **Tác Động `0 ms` Với Các Dòng Máy Khác (`Zero-Impact Gate` - v1.2.2):**
  - Toàn bộ luồng quét và gộp Second Source được cô lập hoàn toàn theo họ máy `Iris*` — các dòng máy khác (`Leo`, `Virgo`, `Libra2`, `Spica`, `Polaris`, `Sirius2`, `Mebius`...) không phát sinh thêm thao tác JS/DOM, I/O hay độ trễ (`0 ms`).
- **Tự Động Chuẩn Hóa Mã Hàng 10 Ký Tự Có Ghi Chú Ngày Tháng (v1.2.2):**
  - Tự động cắt bỏ phần ghi chú ngày tháng do người thao tác thêm sau dấu chấm hoặc khoảng trắng (như `110C2G2US1. 13.11`, `110C2G9JP2.9.11`, `110C2R9JP1 9.11` → chuẩn 10 ký tự), không nhận nhầm làm ngày hiệu lực SAP R3, ưu tiên đúng thư mục máy đang hoạt động và tự động bỏ qua thư mục `SecondSource/` khi quét/định tuyến dự án.
- **Cập Nhật Tự Động Vi Phân Siêu Nhẹ Qua LAN (`Delta CAS Auto-Update .mpdelta` - v1.2.2):**
  - Đóng gói PyInstaller dạng module rời (`noarchive=True`), ưu tiên tải gói cập nhật vi phân **`.mpdelta`** siêu nhẹ (tái sử dụng các tệp không đổi bằng liên kết cứng NTFS `os.link`), kiểm tra `SHA-256` 1 lần, tự động tải nền khi người dùng bấm **`Để sau`**, tự động dự phòng sang gói đầy đủ `.mpupdate` nếu thiếu bản nền, khởi động lại an toàn qua `--wait-for-pid` và dọn phiên bản cũ chạy nền.

## Điểm mới trong phiên bản v1.2.1

- **Hoàn Tác File Nguồn BOM Hàng Loạt Tại Bước 4 (`Undo Source Files` - v1.2.1):**
  - Bổ sung 2 nút trên thanh công cụ Bước 4: **`↩ Hoàn tác file nguồn`** (áp dụng cho các mã máy đang tích chọn trên bảng Kanban hoặc mã máy đang chọn) và **`📂 Chọn thư mục ngoài Undo...`** (cho phép chọn bất kỳ thư mục mã BOM đơn lẻ hoặc thư mục cha nhiều nhánh Model/Giai đoạn như `LEO\DMT_BOM` gồm `LeoMFP`, `LeoPRT`).
  - Tự động đưa toàn bộ file người phụ trách từ `phutrach/` và đúng bộ `PLM` / `R3` gốc của lần tạo BOM Tổng gần nhất từ `capnhat/old/` trở lại thư mục gốc `<Mã_máy>/`, đồng thời **giữ nguyên an toàn** các bản sao lưu lịch sử `BOM_*_backup_*.xlsm` trong `capnhat/old/`.
- **Tùy Chọn Xử Lý File Kết Quả `BOM_<Mã_máy>.xlsm` (Phương án A - v1.2.1):**
  - **Mặc định:** Cất `BOM_<Mã_máy>.xlsm` vào `capnhat/old/` (tự gắn hậu tố `_undo_<ngày_giờ>` nếu trùng tên) để thẻ máy trên bảng Kanban tự động quay về cột **`⏳ Chưa có BOM Tổng`**, sẵn sàng chạy lại BOM Tổng sau khi sửa file nguồn.
  - **Tùy chọn 2:** Giữ nguyên `BOM_<Mã_máy>.xlsm` ngoài thư mục gốc (chỉ lôi các file phụ trách và `PLM` / `R3` ra ngoài).
- **Cổng Khóa An Toàn Ngay Từ Bước Xem Trước (`Preview Conflict Gate` - v1.2.1):**
  - Ngay khi mở hộp thoại **Xem Trước & Xác Nhận Hoàn Tác File Nguồn BOM**, chương trình tự động kiểm tra khóa file Excel đang mở (`~$*`) và hiện tượng trùng tên file tại thư mục gốc.
  - Nếu có xung đột, dòng mã máy bị tô đỏ kèm thanh cảnh báo **`⛔ DỪNG CẢNH BÁO`** và nút **`↩ Thực hiện Hoàn tác`** tự động khóa lại cho đến khi người dùng đóng Excel / xử lý file trùng và bấm **`🔄 Quét lại`** (hoặc bấm **`☑ Chỉ chọn mã hợp lệ`**).
- **Đồng Bộ Đầy Đủ Giao Diện & Sổ Tay HDSD Đa Ngôn Ngữ (`Tiếng Việt` / `日本語` / `中文` - v1.2.1):**
  - Toàn bộ nút lệnh, hộp thoại xem trước, cảnh báo và Sổ tay hướng dẫn sử dụng (`F1`) được cập nhật đồng bộ 3 ngôn ngữ Việt – Nhật – Trung.

## Điểm mới trong phiên bản v1.2.0

- **Bảng Kanban Tổng Hợp Trạng Thái BOM Tổng tại Bước 4 (v1.2.0):**
  - Ngay khi mở **Bước 4 ("4. So Sánh BOM Tổng & Báo Cáo")**, mục 4.1 hiển thị **Bảng Kanban 2 cột trực quan**: **`⏳ Chưa có BOM Tổng (N)`** (bên trái) và **`✅ Đã có BOM Tổng (M)`** (bên phải), liệt kê cụ thể từng mã máy trong dự án mà không cần chọn combobox để kiểm tra lần lượt từng mã.
  - Mỗi thẻ mã máy hiển thị ngay trạng thái dữ liệu nguồn (`PLM:✓/✗ | R3:✓/✗ | PT:<số file phụ trách>`) đối với mã chưa tạo, hoặc dung lượng, thời gian cập nhật và số file phụ trách đối với mã đã có `BOM_<Mã_máy>.xlsm`. Hỗ trợ nút **`🔄 Làm mới`** và **`▲ Thu gọn Kanban`** để nhường không gian cho khung soạn email bên dưới khi cần.
- **Chọn Nhiều Mã Máy & Tạo BOM Tổng Hàng Loạt (`Batch Master BOM` - v1.2.0):**
  - Bổ sung hộp kiểm **`☑`** trên từng thẻ mã máy cùng cụm nút thao tác nhanh: **`☑ Chọn tất cả`**, **`☐ Bỏ chọn`**, **`⚡ Chọn chưa có BOM`**.
  - Khi chọn từ 2 mã máy trở lên, nút chính tự động chuyển thành **`⚡ Tạo BOM Tổng Hàng Loạt (N máy)`**, chạy tuần tự trên luồng nền (`QThread`) và tái sử dụng chung 1 phiên Excel COM ẩn độc lập giúp tăng tốc độ tạo hàng chục BOM liên tiếp mà không làm đơ giao diện hay ảnh hưởng cửa sổ Excel người dùng đang mở.
  - Nếu trong danh sách chọn có mã đã tồn tại `BOM_<Mã_máy>.xlsm`, phần mềm hỏi xác nhận **1 lần duy nhất** đầu ca chạy: **Yes** (Ghi đè tất cả — tự động sao lưu bản cũ vào `capnhat/old/`), **No** (Chỉ tạo các mã chưa có BOM Tổng), hoặc **Cancel** (Hủy). Các mã thiếu dữ liệu nguồn (`PLM`, `R3`, `CTTT`) được tự động bỏ qua an toàn và liệt kê rõ trong bảng tổng kết cuối ca.
- **Tìm Kiếm Nhanh Mã BOM & Mở Nhanh File / Thư Mục 1 Chạm (v1.2.0):**
  - Ô **`🔍 Tìm nhanh mã BOM / Model...`** lọc tức thì các thẻ trên bảng Kanban theo mã máy hoặc tên dòng máy — đặc biệt hữu ích với các dự án lớn có 15–30+ mã hàng.
  - Ô **`Mã máy đang xử lý`** được nâng cấp thành combobox cho phép gõ tìm kiếm gợi ý tự động bất kỳ ký tự nào nằm giữa mã máy (`MatchContains`).
  - Trên mỗi thẻ Kanban có sẵn nút **`📊 Mở BOM`** (mở ngay `BOM_<Mã_máy>.xlsm`), **`🔍 Xem Nhanh`** và **`📂 Thư mục`** (mở ngay thư mục mã máy trong Windows Explorer), hoặc nhấp chuột vào thẻ để chuyển nhanh mã máy đang xử lý.
- **Tùy Chọn Chế Độ Form Khi Tạo BOM Tổng (`form_ssbom.xlsm` Chuẩn PE vs Form Hiện Đại - v1.2.0):**
  - **`Form chuẩn PE (form_ssbom.xlsm)` (Mặc định):** Sử dụng trực tiếp biểu mẫu chuẩn của phòng PE trên mạng LAN (tự động chuyển sang bản đóng gói sẵn khi mất kết nối mạng, đồng thời có nút **`📁 Đổi mẫu...`** / **`↺ Mặc định`**). Bảo toàn 100% hệ thống công thức `VLOOKUP`, định dạng cột, VBA macro (`vbaProject.bin`), nút lệnh và tự động dựng `PivotTable3` (`R3!W1`), `pivot_table_plm` (`PLM!T1`), chuẩn hóa căn cột `RevLev`.
  - **`Form hiện đại (Python)`:** Lựa chọn thay thế dùng bộ xuất báo cáo Python hiện đại sẵn có trong chương trình.
  - Chức năng **Cập nhật PLM / R3 mới (Nút 7 & 8)** và **Lọc Bất Đồng Bộ (`NG/#N/A`)** tự động nhận diện cả 2 loại cấu trúc file để bảo toàn nguyên vẹn công thức và Pivot Table khi cập nhật BOM về sau.

## Điểm mới trong phiên bản v1.1.9 (và v1.1.8 / v1.1.7 / v1.1.6)

- **Đối chiếu kép R3 & PLM trên Sheet `CTTT_Total` (Chuẩn 10 cột `A..J` → 11 cột `A..K`) (v1.1.9):**
  - **Bổ sung so sánh số lượng PLM (`Cột G: So sánh SL PLM`, `Cột H: KQ SS PLM`):** Tự động cộng gộp tổng số lượng theo mã linh kiện trực tiếp từ sheet **`PLM`** mới nhất (`SUMIF`, tự động bỏ qua các sheet lưu trữ `PLM_old*`), đặt song song với đối chiếu R3 (`Cột E`, `Cột F`).
  - **Trạng thái tổng `Check` (`Cột D`):** Cột `D` chỉ đạt `OK` khi cả R3 và PLM cùng khớp; mọi sai lệch số lượng hoặc thiếu mã (`#N/A`) trên R3 hoặc PLM đều hiển thị ngay khi lọc bất đồng bộ.
  - **Đồng bộ kế thừa & Lọc tốc độ cao:** Tự động cập nhật lại `CTTT_Total` theo bản `PLM` / `R3` hiện hành sau khi chạy kế thừa giải trình; ưu tiên lọc qua Excel COM bảo toàn nguyên vẹn PivotTable, nút bấm macro trên file `.xlsm`.
- **Quản lý Dự án Đa phân loại cùng dòng máy (`Multi-Variant Leo PRT & Leo MFP` - v1.1.8 / v1.1.7):**
  - **Gộp chung vào một dự án thống nhất (`Leo`):** Khi Bảng 1.2 gồm nhiều mã máy thuộc các phân loại máy khác nhau cùng dòng (`LeoPRT` và `LeoMFP`), chương trình tự động gộp chung vào 1 dự án duy nhất (`<Thư mục gốc>\Leo\<Mã máy>`) thay vì tách thành các dự án rời rạc.
  - **Tự động phân phối file và gửi mail chính xác theo phân loại máy:** Khi bấm *Khởi Tạo Thư Mục & Phân Công* hoặc *Gửi Mail Phụ Trách*, hệ thống đối chiếu phân loại máy phụ trách của từng kỹ sư trong danh sách nhân sự để chỉ tạo gói file `.xlsm` và gửi thông báo đúng cho người phụ trách phân loại máy đó (`LeoPRT`, `LeoMFP`, `Leo` hoặc `(Tất cả)`).
- **Khôi phục Dự án Đa mã máy từ thư mục Container / Mạng LAN (`Multi-Machine Resume` - v1.1.8 / v1.1.7):**
  - Khi bấm **Mở Dự Án Đang Làm Dở... → Chọn Thư Mục Mã Máy Từ Ổ Đĩa...**, Trưởng nhóm có thể chọn trực tiếp thư mục mẹ (ví dụ thư mục `DMT_BOM` hoặc thư mục Model trên mạng LAN) để phần mềm quét tự động toàn bộ mã máy con và nạp đầy đủ vào Bảng 1.2.
- **Quản lý Danh sách Thành viên: Lọc Loại máy & Sửa Hàng loạt Auto-Staged (v1.1.8 / v1.1.7):**
  - Thêm bộ lọc **`Loại máy:`**, sửa trực tiếp trên bảng kết hợp Form chi tiết tự động lưu tạm (`_dirty_records`), chuyển qua lại giữa nhiều người không mất dữ liệu đang nhập, giữ `Ctrl`/`Shift` sửa hàng loạt (`Batch Edit`) và bấm **`💾 Cập nhật tất cả (N)`** lưu 1 lần vào CSDL `ssbom_master.db`.
- **Hệ thống Email 2 Tầng & Chuẩn hóa TC24 (v1.1.8 / v1.1.6):**
  - Bổ sung nút **Mở rộng / Thu gọn** và **Xem toàn màn hình** cho khung soạn Email Outlook 2 tầng ở Bước 4, chuẩn hóa theo mẫu `Mail` của Chế Tạo (`tonghop_new12052026_ma1.xlsm`), đồng thời khắc phục đọc thẻ XML `<dimension ref="A1"/>` trên TC24 cho cụm BOM nhỏ.

## Điểm mới trong phiên bản v1.1.4 (và v1.1.3 / v1.1.2 / v1.1.0)

- **Lưu Trạng Thái & Tiếp Tục Dự Án BOM Đang Làm Dở (`Project Resume & Disk-Truth Recovery` - v1.1.4):**
  - **Tự động lưu trạng thái dự án trên ổ đĩa (`.ssbom_project.json`):** Ghi nhận tiến độ từng mã máy, trạng thái `PLM` / `SAP R3`, số file phụ trách đạt `Q2 = OK` và bước đang dừng (`Bước 1..4`).
  - **Thanh thông báo thông minh (`Auto-Resume Banner`) & `📂 Mở Dự Án Đang Làm Dở...`:** Mở lại phần mềm vào ngày hôm sau có thể nhảy thẳng tới Bước 3 hoặc Bước 4 mà không tạo lại hay ghi đè nhầm file `.xlsm` đã nhập của thành viên.
- **Nâng cấp UX/UI, Bảng Tương Tác Thông Minh & Tự Động Đồng Bộ Phân Công (v1.1.3):**
  - Tất cả bảng dữ liệu hỗ trợ kéo giãn cột (`Interactive`), đúp chuột vạch chia cột hoặc chuột phải để căn vừa khít (`Auto-Fit`); nhập Mã máy tại Bảng 1.2 tự nhận diện Model và lọc lại Bảng 1.3; bố cục tối ưu cho màn hình 1366×768 và DPI 125%–150%.
- **Kết nối SAP R3 Liên Xưởng (VN / CN / JP) & Gửi Nhật ký Lỗi Tập trung (v1.1.2):**
  - Hỗ trợ Preset chọn nhanh **KDTVN (Plant 2200)** và **KDTCN (Plant 2100)**, kết nối Message Server `P1J` và nút gửi nhật ký chẩn đoán lỗi (`error_logs`) lên mạng LAN chỉ với 1 chạm.
- **Phủ Đa Ngôn Ngữ Toàn Diện & Chuyển Đổi Tức Thì (`1.863` khóa dịch - v1.1.0):**
  - Giao diện hiện tại đồng bộ **`1.863`** khóa dịch 1-1 giữa `locales/vi.json`, `locales/ja.json` và `locales/zh.json`, chuyển đổi tức thì tại Runtime giữa Tiếng Việt, Tiếng Nhật và Tiếng Trung, hiển thị ngày/số theo chuẩn từng ngôn ngữ mà không làm sai lệch dữ liệu SAP/TC24/Excel.

## 1. Cài đặt và cập nhật phần mềm

### 1.1 Cài đặt lần đầu

Chạy file cài đặt tại:

```
\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\SSBOM_Manager_Setup_1.3.0.exe
```

Cài xong, mở phần mềm. Số phiên bản hiển thị ở góc dưới bên phải (**`v1.3.0`**).

### 1.2 Cập nhật phiên bản mới qua mạng LAN

Khi trên thư mục LAN `release_update` có phiên bản mới hơn, phần mềm tự động kiểm tra và hiển thị hộp thoại **"Có Phiên Bản Mới Sẵn Sàng!"** kèm phiên bản hiện tại, phiên bản mới, dung lượng gói (hiển thị chi tiết gói vi phân `.mpdelta`, chính sách `HASH_ONLY_LAN` và số tệp thay đổi — ví dụ bản phát hành thực tế `v1.2.4 → v1.2.5` có dung lượng **`4,58 MB`** (`4.798.777 byte`) với **`5 tệp`** thay đổi) cùng ghi chú phát hành.

- Bấm **"⬇ Tải & Cập Nhật Ngay"** để phần mềm áp dụng bản vi phân `.mpdelta` + liên kết cứng NTFS (`os.link`) siêu nhanh (tự động dự phòng sang gói đầy đủ `.mpupdate` nếu thiếu bản nền) và tự khởi động lại an toàn qua `--wait-for-pid`.
- Hoặc bấm **"Để sau"** để phần mềm âm thầm tải trước vào bộ nhớ đệm ở chế độ nền và áp dụng khi khởi động lại. Bạn cũng có thể kiểm tra thủ công bất cứ lúc nào từ menu **Trợ giúp → Kiểm tra cập nhật...**.

![Hộp thoại cập nhật phần mềm từ v1.2.4 lên v1.2.5](images/g27_software_update.png)

*(Ảnh chụp minh họa hộp thoại cập nhật từ v1.2.4 lên gói phát hành thực tế v1.2.5 qua đường dẫn mạng nội bộ; tiến trình tự tải và cài đè chưa chạy lại trên bản đang mở.)*

## 2. Dữ liệu dùng trong ví dụ

Toàn bộ ví dụ và ảnh chụp tính năng trong tài liệu này được thực hiện trong **hộp cát cô lập (`sandbox`)** từ bộ dữ liệu sản xuất thực tế dòng máy **Leo** giai đoạn **DMT** (`LEO\DMT_BOM`, sao chép chỉ đọc về máy cục bộ — dữ liệu gốc trên máy chủ LAN được giữ nguyên 100%):

| Thành phần / Tệp mẫu | Nội dung thực tế sử dụng |
|---|---|
| Model & Giai đoạn | **`Leo`** — Giai đoạn **`DMT`** (thư mục làm việc **`maT`**) gồm 2 biến thể: **`T10C213NL1`** (*LeoPRT*) và **`T10C2D3NL1`** (*LeoMFP*) |
| Mốc nền (`13/11/2026`) | File xuất PLM (`2.217` dòng thô cho `T10C213NL1`; `3.121` dòng thô cho `T10C2D3NL1`) & `R3_T10C213NL1_13_11_2026.xls` (`725` linh kiện) / `R3_T10C2D3NL1_13_11_2026.xls` |
| Dữ liệu CTTT phụ trách | **`9` kỹ sư PE** cho `T10C213NL1` (`Chinh_mecha1.1`, `Hung_mecha1.1`, `Khai_mecha1.1`, `KhiemA_mecha1.1`, `Nghia_mecha1.1`, `Nguyet_mecha1.1`, `Phan_mecha1.1`, `Thuan_mecha1.1`, `VietA_mecha1.1`) và **`10` kỹ sư PE** cho `T10C2D3NL1` (bổ sung **`Minh_mecha2.1`**) |
| Mốc cập nhật (`19/11/2026`) | File `PLM` mới & `R3_T10C213NL1_19_11_2026.xls` (`725` linh kiện R3) dùng cho quy trình Cập nhật BOM mới & Lọc bất đồng bộ |
| Design Rev List | File thực tế **`Leo_DMT_Rev_List_Rev02.xlsx`** (`Ver 02`, ngày phát hành `2026-11-18`, người lập `大西`), gồm sheet `本体` & `梱包` |

Lưu ý bảo mật và phạm vi ví dụ:

- Toàn bộ tài khoản đăng nhập TC24, SAP R3 và địa chỉ email cá nhân trong hộp thoại cấu hình/email đều đã được che bằng ký hiệu giữ chỗ (`<tài khoản TC24>`, `<tài khoản SAP>`, `pe_leader@company.local`).
- **"Chế độ Thử nghiệm" (Test Mode)** luôn bật trong khi chạy thử và chụp ảnh — không gửi email thật ra ngoài và không đăng nhập trực tiếp vào Teamcenter/SAP.

## 3. Giao diện chung

Cửa sổ chính gồm thanh menu phía trên, thanh công cụ nhanh và 2 không gian làm việc chính: **"Trưởng Nhóm"** và **"Thành Viên Công Đoạn"**, cùng thanh trạng thái ở đáy hiển thị nút **`📋 Nhật ký (Ctrl+L)`** bật/tắt cửa sổ Nhật ký hoạt động trực tiếp (`Log Dock`), trạng thái kết nối **TC24**, **SAP R3** và phiên bản **`v1.3.0`**.

- **Menu Trợ giúp (`Trợ giúp`):** Gồm **`Hướng dẫn sử dụng (F1)`** (mở file HTML tương tác đúng ngôn ngữ hiện hành), **`Kiểm tra cập nhật...`**, **`Mở thư mục nhật ký lỗi (Crash Logs)...`** (mở nhanh thư mục chứa log sự cố), **`Gửi nhật ký chẩn đoán lỗi về Server (00_KDTVN Common)`** (gửi log lên mạng LAN chỉ với 1 lần bấm), và **`Về chương trình...`**.
- **Các nút trên thanh công cụ:** `Tải BOM (PLM/SAP)`, `Quản lý Bộ lọc BOM PLM`, `Áp dụng bộ lọc cho file có sẵn`, `Cập nhật BOM mới (PLM & R3)`, `🔍 Xem Nhanh Sai Khác CTTT_Total`, `✅ Nhập & So Sánh Rev List (DMT/PMT vs R3)`, `Quản lý Trưởng nhóm`, `Nhập liệu Thành viên`, `Giao diện [Ctrl+T]` và ô chuyển ngôn ngữ nhanh (`Tiếng Việt` / `日本語` / `中文`).

| Phím tắt | Chức năng mở nhanh |
|---|---|
| `Ctrl+D` | Tải BOM tự động (PLM Teamcenter / SAP R3) |
| `Ctrl+B` | Mở **Quản lý Bộ lọc BOM PLM (`BolocBom`)** |
| `Ctrl+Shift+B` | Mở **Áp dụng bộ lọc cho file PLM có sẵn trên ổ đĩa** |
| `Ctrl+U` | Mở **Cập nhật BOM mới (`PLM` & `SAP R3`)** |
| `Ctrl+Shift+V` | Mở **Xem Nhanh Sai Khác SL `CTTT / R3 / PLM` & Sửa Cột K** |
| `Ctrl+Shift+R` | Mở **Nhập & So Sánh Design Rev List (DMT/PMT) vs R3 `RevLev`** |
| `Ctrl+T` | Chuyển đổi nhanh **Giao diện Sáng / Tối** |
| `Ctrl+L` | Ẩn / Hiện khung **Nhật ký hoạt động (`Log Dock`)** ở đáy cửa sổ |
| `Ctrl+,` | Mở **Cấu hình hệ thống** (5 tab) |
| `F1` | Mở **Sổ tay Hướng dẫn sử dụng** (HTML tương tác 3 ngôn ngữ) |
| `Alt+F4` | Đóng ứng dụng |

### 3.1 Giao diện Sáng/Tối và Chuyển đổi Ngôn ngữ (Tiếng Việt / 日本語 / 中文)

- **Đổi Giao diện Sáng / Tối / Theo hệ thống:** Bấm nút "Giao diện" trên thanh công cụ hoặc phím **`Ctrl+T`** để chuyển nhanh giữa Giao diện Sáng (*Slate Industrial*) và Giao diện Tối (*Dark Mode*). Trong **Cấu hình hệ thống → Giao diện (UI Theme)** còn hỗ trợ tùy chọn thứ 3 là **`Theo cài đặt hệ thống Windows`** (*System*).
- **Đổi Ngôn ngữ hiển thị (`Tiếng Việt` / `日本語` / `中文`):** Chọn ngôn ngữ tại ô chọn góc trên bên phải thanh công cụ, menu **Ngôn ngữ**, hoặc trong **Cấu hình hệ thống → Giao diện (UI Theme)**. Toàn bộ **`1.863`** khóa dịch trên mọi tab, bảng biểu và hộp thoại đang mở sẽ cập nhật tức thì mà không cần khởi động lại.

![Giao diện Tiếng Nhật với dự án Leo DMT](images/g28_i18n_ja.png)

![Cấu hình Giao diện & Ngôn ngữ bằng Tiếng Nhật](images/g30_settings_ja.png)

![Giao diện Tiếng Trung Giản thể với dự án Leo DMT](images/g29_i18n_zh.png)

![Cấu hình Giao diện & Ngôn ngữ bằng Tiếng Trung](images/g31_settings_zh.png)

![Giao diện Tối tại Bước 1 Lập Dự Án Leo DMT](images/g25_dark_step1.png)

![Giao diện Tối tại Bước 4 So Sánh BOM Tổng Leo DMT](images/g26_dark_step4.png)

### 3.2 Cấu hình hệ thống

Mở bằng menu **Hệ thống → Cấu hình hệ thống** (phím tắt **`Ctrl+,`**). Hộp thoại gồm **5 tab**:

**1. Teamcenter TC24:** URL cổng Portal, tài khoản, mật khẩu, trình duyệt, chế độ chạy ẩn danh (*Headless*), thời gian chờ và nút **"Kiểm tra kết nối TC24"**.

![Cấu hình Teamcenter TC24](images/g20_settings_tc24.png)

**2. SAP R3:** Bổ sung **Cấu hình nhà máy (Preset)** ở dòng đầu giúp chuyển nhanh chỉ với 1 lần chọn giữa **VN `KDTVN - Xưởng Việt Nam (Plant 2200)`** và **CN `Plant 2100`**, kèm các ô System ID (`P1J(ERP60-AWS)-VN`), SAP Client (`100`), tài khoản, mật khẩu, ngôn ngữ (`EN`), Plant (`2200`), BOM Usage (`pp01`), Alternative (`01`), đường dẫn `saplogon.exe` và nút **"Kiểm tra kết nối SAP GUI"**.

![Cấu hình SAP R3 với Preset nhà máy VN/CN](images/g21_settings_sap.png)

**3. Đường dẫn & Email (Đường dẫn Dữ liệu):** Thư mục gốc dự án, file *Master Fix Serial Tool*, thư mục xuất báo cáo, CSDL nhân sự chung (`ssbom_master.db` SQLite) và thư mục cập nhật mạng LAN.

![Cấu hình đường dẫn dữ liệu](images/g22_settings_paths.png)

**4. Giao diện (UI Theme):** Cho phép cấu hình đồng thời cả **Chế độ giao diện (Theme)** (Sáng / Tối / Theo cài đặt hệ thống Windows) lẫn **Ngôn ngữ hiển thị (Language)** (`Tiếng Việt` / `日本語` / `中文`) và áp dụng nóng (*hot-reload*) ngay lập tức.

![Cấu hình Giao diện và Ngôn ngữ](images/g23_settings_theme.png)

**5. Email & Mẫu Form:** Bật/tắt **"Chế độ Thử nghiệm (Test Mode - Chuyển hướng toàn bộ thư tới người kiểm thử)"**, email người nhận chính (To), email bản sao (CC) và đường dẫn các biểu mẫu chuẩn trên LAN (`file_loaimay_nhommail.xlsx`, `formnguoidung.xlsm`, `form_ssbom.xlsm`).

![Cấu hình Email và Mẫu Form chuẩn](images/g24_settings_email.png)

Lưu ý: Khi **"Chế độ Thử nghiệm"** đang bật, mọi email gửi ra đều chuyển tới người kiểm thử thay vì người nhận thật (xem mục 4.5, 4.17 và mục 6).

## 4. Quy trình của Trưởng nhóm

Màn hình **"Trưởng Nhóm"** gồm **4 bước** dạng tab tuần tự: **`1. Lập Dự Án & Phân Công`**, **`2. Tải & Xử Lý Nguồn BOM`**, **`3. Theo dõi tổng hợp file của phụ trách`** và **`4. So Sánh BOM Tổng & Báo Cáo`**. Phía trên luôn hiển thị 4 thẻ KPI tổng quan (**Tổng số Model**, **Model đủ BOM**, **Tiến độ file CTTT**, **Trạng thái so sánh BOM**) và 3 nút tác vụ nhanh (**Tải BOM TC2412**, **Kiểm tra tiến độ CTTT**, **Xuất Excel**).

### 4.1 Bước 1. Lập dự án và phân công

Trong ví dụ dự án **Leo DMT** (hỗ trợ gộp đa biến thể *Multi-Variant* vào 1 dự án thống nhất):

1. Ở mục **1.1**, chọn **Model máy**: `Leo`, Giai đoạn sản xuất: **`DMT`** (mã thư mục giai đoạn `maT`) và chọn Thư mục gốc.
2. Ở bảng **1.2 Danh sách Mã Máy**, thêm cả 2 mã máy cần so sánh: **`T10C213NL1`** (*LeoPRT*) và **`T10C2D3NL1`** (*LeoMFP*). Hệ thống tự nhận diện dòng máy `Leo` và lọc danh sách nhân sự theo dòng máy.
3. Ở bảng **1.3 Phân Công Nhân Sự Phụ Trách**, chọn **10 kỹ sư PE** phụ trách dòng Leo (`Chinh_mecha1.1`, `Hung_mecha1.1`, `Khai_mecha1.1`, `KhiemA_mecha1.1`, `Minh_mecha2.1`, `Nghia_mecha1.1`, `Nguyet_mecha1.1`, `Phan_mecha1.1`, `Thuan_mecha1.1`, `VietA_mecha1.1`). Trong đó `Minh_mecha2.1` chỉ phụ trách biến thể `LeoMFP`.
4. Bấm **"Khởi Tạo Thư Mục && Phân Công"**.

![Bước 1: Thiết lập dự án Leo DMT đa biến thể](images/e01_step1_setup.png)

Phần mềm tự động tạo cấu trúc thư mục tách riêng theo từng mã máy và tự động phân bổ đúng người phụ trách theo phân loại máy (*LeoPRT* 9 file `.xlsm`, *LeoMFP* 10 file `.xlsm`):

> Đã tạo xong danh sách BOM và các gói file CTTT của phụ trách được phân lập theo từng dòng máy: Model 'Leo': 2 mã máy
> Cấu trúc: `<Thư mục gốc>\Leo\<Mã máy>\<Tên phụ trách>.xlsm`

![Bước 1: Kết quả sau khi khởi tạo gói file phân công](images/e02_step1_created.png)

**Tiếp tục dự án đang làm dở vào ngày hôm sau (`ResumeProjectDialog`):**

Khi quay lại phần mềm vào ngày tiếp theo, bạn không cần làm lại Bước 1 và Bước 2:

- Nếu phát hiện file trạng thái `.ssbom_project.json`, thanh thông báo màu xanh ở mục 1.1 hiển thị nút **Tiếp tục nhanh** nhảy thẳng tới bước đang dừng (Bước 3 hoặc Bước 4).
- Hoặc bấm **`📂 Mở Dự Án Đang Làm Dở...`** để mở hộp thoại quản lý dự án trên đĩa: hỗ trợ ô **tìm kiếm nhanh**, checkbox **Ẩn thư mục nháp / backup**, nút **Mở Thư Mục**, **Xóa Dự Án**, **Dọn Rác / Backup**, **Quét lại**, nút **Chọn Thư Mục Mã Máy Từ Ổ Đĩa...** (tự quét cả thư mục cha chứa nhiều mã máy trên LAN) và hộp chọn **Chuyển tới bước** trước khi bấm **`▶ Tiếp Tục Dự Án Đã Chọn`**.

![Hộp thoại Mở Dự Án Đang Làm Dở hiển thị cả 2 mã Leo DMT](images/g36_resume_project.png)

### 4.2 Quản lý Model và Mã máy

Bấm **"Quản lý Model & Mã máy..."** ở mục 1.1. Hộp thoại gồm 3 phần: chọn Model & Giai đoạn sản xuất; danh sách mã máy 4 ký tự đã đăng ký trong từ điển; và nhóm email nhận thông báo của từng bộ phận (`To`, `CC1`, `CC2`...). Các nút thao tác: `Tạo Model Mới`, `Tải lại Excel`, `+ Bổ sung mã vào Model`, `Lưu Nhóm Mail Vào Từ Điển`, `Đưa Danh Sách Mã Này Vào Bảng 1.2` và `Chọn Model Này`.

![Hộp thoại Quản lý Model và Mã máy](images/g16_model_manager.png)

### 4.3 Quản lý nhân sự

Bấm **"Quản lý nhân sự..."** ở mục 1.3. Cửa sổ **"Danh mục Nhân sự Kỹ thuật Sản xuất"** đọc đồng bộ trực tiếp từ CSDL SQLite dùng chung mạng LAN (`ssbom_master.db`):

- **Tìm kiếm và Lọc đa chiều:** Tìm theo tên hoặc tài khoản, lọc theo **Phòng ban** (`Cơ 1.1`, `Cơ 1.2`, `Cơ 2`, `Cơ 3`, `Điện`, `PTHTCT`), lọc theo **`Loại máy:`** (`Leo`, `Virgo`, `Iris`...), và hộp kiểm **Chỉ đang hoạt động**.
- **Chỉnh sửa thông minh không mất dữ liệu (`Auto-Staged`):** Nhấp đúp sửa trực tiếp ô trên bảng hoặc sửa ở bảng chi tiết bên phải; mỗi dòng sửa được đánh dấu màu vàng hổ phách vào bộ đệm `_dirty_records` và giữ nguyên khi chuyển sang xem/sửa người khác.
- **Sửa hàng loạt (`Batch Edit`):** Giữ `Ctrl` hoặc `Shift` chọn nhiều kỹ sư để gán nhanh Phòng ban / Công đoạn / Dòng máy (nối thêm hoặc thay thế), sau đó bấm **`💾 Cập nhật tất cả (N)`** 1 lần duy nhất để ghi vào SQLite, hoặc dùng các nút `+ Thêm thành viên mới`, `Xóa thành viên`, `Ghi sang Danhsachthanhvien.xlsm`.

![Quản lý danh sách nhân sự kỹ thuật](images/g15_roster.png)

### 4.4 Quét kế hoạch PCD

Bấm **"Quét Kế Hoạch PCD"** ở mục 1.1 để quét các mã máy mới phát sinh từ file kế hoạch sản xuất hàng tháng (hỗ trợ tải từ SharePoint hoặc chọn file Excel cục bộ), kiểm tra danh sách mã mới tìm thấy và bấm **"Khởi Tạo Thư Mục & Sinh Gói File Làm Việc Cho Mã Đã Chọn"** để lập thư mục hàng loạt.

![Hộp thoại Quét Kế Hoạch PCD](images/g17_pcd_scan.png)

*(Chưa chạy quét với file kế hoạch sản xuất thật khi lập tài liệu này; ảnh chụp giao diện thực tế hộp thoại ở trạng thái chờ file.)*

### 4.5 Gửi mail phân công cho phụ trách

Bấm **"Gửi Mail Phụ Trách"** ở mục 1.1. Phần mềm tự ghép danh sách người nhận theo phân loại máy (`LeoPRT` / `LeoMFP`), mở khung xem trước nội dung chuẩn hóa có thanh công cụ chỉnh sửa trực tiếp (**Rich Text Editor**: Font, cỡ chữ, **B/I/U**, màu chữ, **tô vàng**, căn lề, danh sách, chèn bảng, `Khôi phục mẫu`) cùng 2 nút **`Mở trong Microsoft Outlook`** và **`Gửi trực tiếp qua Outlook`**.

![Hộp thoại xem trước và gửi thư phân công phụ trách](images/g18_mail_assign.png)

*(Khi "Chế độ Thử nghiệm" bật, đầu thư hiển thị banner chuyển hướng về địa chỉ kiểm thử cùng danh sách người nhận thực tế khi chạy chính thức; không gửi thư thật khi lập tài liệu.)*

### 4.6 Bước 2. Tải và xử lý nguồn BOM

Ban đầu bảng **"2.2 Bảng Trạng Thái Nguồn Dữ Liệu"** hiển thị **`Thiếu file`** cho cả cột `PLM TC24` và `SAP R3 CS12`. Phía dưới có đầy đủ bộ nút: `Tải BOM Tự Động (PLM TC24 / SAP R3)`, `Nạp Tệp Sẵn Có Từ Ổ Đĩa`, `Lọc BOM TC24 Level 1..6 & Sao Lưu`, `Cấu Hình Bộ Lọc BOM`, `Tạo Lọc Trực Quan`, `Lọc Lại File Có Sẵn...`, `Làm mới trạng thái`.

![Bước 2: Bảng trạng thái nguồn BOM trước khi nạp](images/e03_step2_before.png)

### 4.7 Tải BOM tự động từ PLM (Teamcenter) và SAP R3

Bấm **"Tải BOM Tự Động (PLM TC24 / SAP R3)"** hoặc **`Ctrl+D`** để mở hộp thoại tải BOM tự động 3 bước:

1. Dán danh sách mã máy/BOM (tự chuẩn hóa mã 10 ký tự khi có kèm ghi chú ngày tháng như `110C2G2US1. 13.11`), hoặc bấm:
   - **`Quét & Nạp mã...`**: quét thư mục hoặc dự án hiện tại để lọc nhanh mã còn thiếu PLM/R3 (`Tất cả`, `Chỉ thiếu R3`, `Chỉ thiếu PLM`, `Đã đủ cả 2`).
   - **`📁 Đồng bộ vào folder máy...`**: phân phối nhanh các file `PLM_*` / `R3_*` rời từ một thư mục bất kỳ vào đúng các folder mã máy đã khởi tạo (tự lưu bản cũ vào `capnhat/old/`).
   - Hoặc bấm trực tiếp nút trên **Banner thông minh màu xanh** khi mở từ dự án đang chạy (ví dụ `Phát hiện 2/2 thư mục máy mới trong Leo` → **`🆕 Nạp 2 mã mới`**, **`⚡ Nạp tất cả (2)`**, **`📂 Chi tiết...`**).
2. Chọn các tùy chọn thông minh:
   - **`Tự động áp dụng Bộ lọc BOM (BolocBom) theo từng loại máy ngay sau khi tải`**.
   - **`Tự động tải & gộp BOM Second Source (Substitutes 3V...) cho dòng máy Iris*`** (trong tab **Siemens Teamcenter (TC24)**, cùng **`Tự động chuẩn hóa 14 cột tiêu chuẩn`**).
   - Trong tab **SAP R3**: cấu hình `Plant`, `BOM Usage`, `Alternative`, ngày hiệu lực mặc định, checkbox **`Nhập ngày hiệu lực riêng cho từng mã`** (khi mỗi mã cần một ngày hiệu lực khác nhau) và checkbox **`Tự động thoát tài khoản & đóng SAP GUI sau khi tải xong`**.
3. Bấm **`Tải đồng thời cả PLM & SAP R3`**, **`Chỉ tải BOM PLM (TC24)`** hoặc **`Chỉ tải BOM SAP R3`**. Sau khi tải xong, có thể bấm **`📤 Gửi nhật ký lỗi`** nếu gặp sự cố, hoặc nút gợi ý **`🔄 Mở Cập nhật BOM kế thừa ngay`** nếu máy đó đã có BOM Tổng.

![Hộp thoại Tải BOM tự động - Tab Teamcenter TC24](images/g01_plm_download_tc24.png)

![Hộp thoại Tải BOM tự động - Tab SAP R3](images/g02_plm_download_sap.png)

![Hộp thoại Quét và Nạp mã máy từ thư mục/dự án](images/g03_bom_scan.png)

*(Khi lập tài liệu không đăng nhập trực tiếp vào Teamcenter và SAP R3; ảnh chụp ghi nhận giao diện và dữ liệu ngữ cảnh thực tế của dự án Leo DMT ở trạng thái sẵn sàng tải.)*

### 4.8 Nạp file BOM có sẵn từ ổ đĩa

Trong ví dụ Leo DMT offline sandbox:

1. Bấm **"Nạp Tệp Sẵn Có Từ Ổ Đĩa"** và chọn bộ file nguồn mốc **`13/11/2026`** cho `T10C213NL1` (PLM thô `2.217` dòng, `543.172 byte` + `R3_T10C213NL1_13_11_2026.xls`, `212.714 byte`) và `T10C2D3NL1` (PLM thô `3.121` dòng + `R3_T10C2D3NL1_13_11_2026.xls`). Phần mềm chuẩn hóa định tuyến tự động vào từng thư mục máy và chuyển trạng thái cả 2 máy sang **`Sẵn sàng`**.

![Bước 2: Sau khi nạp file PLM và R3 cho cả 2 máy Leo](images/e04_step2_imported.png)

2. Bấm **"Lọc BOM TC24 Level 1..6 & Sao Lưu"**. Phần mềm sao lưu bản thô vào `backupTC14full/` và áp dụng **`49 quy tắc BolocBom`** của Model **`Leo`**:
   - **`T10C213NL1`**: `2.217 dòng → 939 dòng` (**cắt `1.278` dòng linh kiện con**, còn `61.528 byte`).
   - **`T10C2D3NL1`**: `3.121 dòng → 1.207 dòng` (**cắt `1.914` dòng**).

![Bước 2: Sau khi chạy lọc BOM Level 1..6](images/e05_step2_filtered.png)

### 4.9 Cấu hình bộ lọc BOM PLM (BolocBom)

Bấm **"Quản lý Bộ lọc BOM PLM"** (`Ctrl+B`) hoặc **"Cấu Hình Bộ Lọc BOM"** ở Bước 2:

- **Danh sách Model bên trái:** Hiển thị toàn bộ các dòng máy kèm số lượng quy tắc (ví dụ `Leo (49 quy tắc)`). Các dòng máy đã lưu cây BOM mẫu trên CSDL LAN `ssbom_master.db` hiển thị kèm **huy hiệu `🌳`** và tooltip nguồn file + ngày cập nhật.
- **Bảng quy tắc bên phải:** Hiển thị Tên Linh Kiện / Cụm, Chế độ khớp (`Chính xác (Full)` hoặc `Chứa từ (Part)`), Mã Part, Ghi chú, thao tác Sửa/Xóa và form thêm quy tắc mới, đồng bộ qua LAN Server (UNC).
- **Cụm nút đáy:** `Áp Dụng Cho File Có Sẵn...`, **`🌳 Xem / Sửa Trên Cây BOM...`**, `Nhập từ Excel (Sheet BolocBom)`, `Xuất ra Excel`, `Khôi Phục Mặc Định`, `Đóng`.

![Hộp thoại Cấu hình Bộ lọc BOM PLM với dòng Leo (49 quy tắc)](images/g04_filter_config.png)

### 4.10 Xem và sửa bộ lọc trực quan trực tiếp trên cây BOM

Bấm **`🌳 Xem / Sửa Trên Cây BOM...`** trong Cấu hình Bộ lọc BOM (hoặc "Tạo Lọc Trực Quan" ở Bước 2):

1. **Dựng cây tức thì từ Snapshot LAN:** Đối với các model đã từng nạp file mẫu (như **`Leo`**), cây BOM phân cấp đầy đủ được giải nén tức thì từ `ssbom_master.db` mà không cần chọn lại file Excel (`📁 Nạp Tệp BOM PLM Full` chỉ cần dùng 1 lần đầu hoặc khi muốn cập nhật cây BOM mới).
2. **Xem & Sửa quy tắc theo `rule.id` gốc:** Hỗ trợ thu/mở nhanh (`Cấp 1-2`, `Mở rộng tất cả`, `Thu gọn tất cả`), lọc **`Chỉ xem cụm bị áp quy tắc`**, đổi chế độ (`— Bình thường (Giữ)` ↔ `Cắt con` ↔ `Bỏ cả cụm`) giữ nguyên `Part_name`/`Full_name` và không tạo quy tắc trùng.
3. **Tab 2 (`📋 Quy Tắc Chưa Khớp`):** Hiển thị toàn bộ quy tắc trong DB của Model đó nhưng không có trên biến thể cây đang mở (ví dụ quy tắc dành cho máy khác trong họ Leo) để rà soát hoặc xóa bớt.
4. **Lưu vi phân (`diff-save`):** Bấm **`💾 Lưu Vào Bộ Lọc Của Model`** chỉ lưu phần thay đổi và tự động làm mới bảng quy tắc cha.

![Cây BOM trực quan Model Leo kèm Tab Quy Tắc Chưa Khớp](images/g34_visual_builder_edit_tree.png)

### 4.11 Áp dụng bộ lọc cho file có sẵn

Bấm **"Áp dụng bộ lọc cho file có sẵn"** (`Ctrl+Shift+B`) hoặc **"Lọc Lại File Có Sẵn..."** để lọc lại các file `PLM_*.xlsx` có sẵn trên đĩa mà không cần tải lại từ Teamcenter.

1. Chọn file/thư mục nguồn, chọn Model (ví dụ **`Leo`** — đang có **`49 quy tắc`**), chọn cơ chế ghi đè (tự động tạo bản sao lưu trước khi cắt tỉa vào `backup_before_filter/`) hoặc xuất sang tệp `*_filtered.xlsx`.
2. Trên bản sao thô **`PLM_T10C213NL1.xlsx`**: trước lọc **`2.217 dòng` → sau lọc `939 dòng`** (**đã cắt `1.278` dòng linh kiện con**), đồng thời tạo bản sao lưu có dấu thời gian trong `backup_before_filter/`.

![Áp dụng bộ lọc cho file PLM Leo có sẵn: Trước khi lọc](images/g06_standalone_before.png)

![Áp dụng bộ lọc cho file PLM Leo có sẵn: Sau khi lọc 2217 -> 939 dòng](images/g07_standalone_after.png)

### 4.12 Bước 3. Phụ trách nhập liệu (màn hình "Thành Viên Công Đoạn")

Mỗi kỹ sư PE mở không gian **"Thành Viên Công Đoạn"** trên máy cá nhân (hệ thống bước 1–2–3 ở phía trên):

1. Bấm **`Mở file phân công...`** (hoặc **`Chọn thư mục máy...`**) để mở tệp `.xlsm` của mình — ví dụ **`Nguyet_mecha1.1.xlsm`** của máy **`T10C213NL1`** (*Leo*). Màn hình hiển thị trạng thái **`⌛ CHƯA HOÀN THÀNH (Q2 TRỐNG)`**; nếu file đang bị khóa chỉ đọc, bấm **`Mở khóa chỉnh sửa file`** (`Unlock`).
2. Ngoài thao tác trên file CTTT, thanh thông tin phân công cung cấp sẵn **5 nút tác vụ nhanh**: **`Nạp PLM & R3 đối chiếu...`**, **`Cập nhật BOM (PLM/R3)...`**, **`🔍 Xem Nhanh Sai Khác CTTT`**, **`✅ So Sánh Rev List`**, giúp thành viên tự kiểm tra số lượng & Revision ngay trên không gian làm việc của mình.
3. Không gian nhập liệu gồm **3 tab**:
   - **Tab `1. Linh kiện CTTT (A:N)`:** Nhập danh sách linh kiện bằng **`Thêm dòng`**, **`Nhập từ Excel/CSV...`**, hoặc **`Dán Clipboard`** trực tiếp từ Excel (`Nguyet_mecha1.1` nhập **`182` dòng** trên `T10C213NL1` và `193` dòng trên `T10C2D3NL1`).

![Màn hình Thành Viên Công Đoạn: Nguyet_mecha1.1 nhập 182 dòng CTTT](images/e07_member_entered.png)

   - **Tab `2. Quản lý MSI (35 Unit)`:** Quản lý Barcode & 3 ký tự cố định MSI cho 35 cụm Unit / Hontai với khung **Chỉnh sửa nhanh dòng MSI được chọn** và nút `Cập nhật vào bảng MSI` / `Đặt lại 35 Unit`.
   - **Tab `3. Nhãn LCP 7980 / 7990`:** Quản lý thông tin tem nhãn LCP 7980 & nhãn cao áp 7990 cùng thông số quy cách dán nhãn (`Thêm dòng nhãn`, `Xóa dòng nhãn`, `Xóa hết nhãn`).

![Tab 2 Quản lý MSI 35 Unit và Tab 3 Nhãn LCP 7980/7990 trên màn hình Thành viên](images/g38_member_msi_label.png)

4. Bấm **`Kiểm tra Sơ bộ (Self-Check PLM & R3)`** để đối chiếu nhanh số lượng và Revision các dòng mình phụ trách với file PLM và SAP R3 tổng của máy. *(Lưu ý về cách đánh giá các cụm dùng chung khi Self-Check: xem Mục 6).*

![Màn hình Thành viên sau khi bấm Self-Check PLM & R3](images/e08_member_selfcheck.png)

5. Bấm **`Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)`**. Phần mềm đóng dấu **`Q2 = OK`** vào sheet `CTTT` và lưu tệp an toàn.

![Màn hình Thành viên sau khi xác nhận hoàn thành Q2 = OK](images/e09_member_submitted.png)

*(Trong ví dụ sandbox Leo DMT, cả `9` file của `T10C213NL1` = `724` dòng CTTT và `10` file của `T10C2D3NL1` = `938` dòng CTTT được nạp đủ dữ liệu thực tế từ `LEO\DMT_BOM`.)*

### 4.13 Theo dõi và tổng hợp (tab 3)

Quay lại màn hình Trưởng Nhóm, tab **`3. Theo dõi tổng hợp file của phụ trách`**:

- Hỗ trợ lọc theo mã máy (`Lọc mã máy`), **`Quét trạng thái ngay`** (chạy nền 6 luồng không treo giao diện khi có 22–50+ BOM), **`Đồng bộ DS Phụ trách`** (bổ sung gói mới hoặc dọn file kỹ sư bỏ phân công sang `phutrach/old_removed/`) và checkbox **`Tự động quét mỗi 15 giây`**.
- **Tổng hợp toàn bộ hoặc chỉ định theo từng máy (v1.3.0):** Khi toàn bộ file phân công (ví dụ 19/19 file của dự án Leo DMT) đạt `Q2 = OK`, nút **`TỔNG HỢP DỮ LIỆU THÀNH VIÊN`** sáng lên để tổng hợp 1 lần toàn bộ. Trường hợp dự án nhiều máy mới chỉ có một phần số máy đạt 100% OK, thanh tóm tắt báo rõ **`X/N máy đã đủ 100% OK`** và bạn có thể bấm **`🎯 Tổng hợp máy chỉ định / đã OK`** để chọn đúng các máy sẵn sàng (hoặc xác nhận chốt máy dù có phụ trách quên gõ `OK` ở `Q2` — hệ thống hiện rõ số dòng dữ liệu thực tế của từng phụ trách) và chuyển thẳng sang Bước 4 với các máy đó được tích chọn sẵn.
- Bấm tổng hợp: phần mềm gom tổng cộng **`1.662` dòng linh kiện thực tế** (`724` dòng cho `T10C213NL1` gồm *Chinh 88, Hung 62, Khai 0, KhiemA 11, Nghia 45, Nguyet 182, Phan 15, Thuan 129, VietA 192*; và `938` dòng cho `T10C2D3NL1` bổ sung thêm *Minh_mecha2.1 118 dòng*).

![Bước 3: Hoàn tất 19/19 file OK sẵn sàng tổng hợp](images/e11_step3_all_ok.png)

### 4.14 Bước 4. Bảng Kanban trạng thái, tìm kiếm nhanh & Tạo file BOM tổng đơn lẻ / hàng loạt (tab 4)

Tại mục **`4.1 Khởi Tạo File So Sánh BOM Tổng (form_ssbom.xlsm) & Pivot Tables`**:

- **Bảng Kanban 2 cột (quét nền không treo UI):** Tự động liệt kê toàn bộ mã máy của dự án thành 2 cột: **`⏳ Chưa có BOM Tổng`** (bên trái) và **`✅ Đã có BOM Tổng`** (bên phải). Mỗi thẻ hiển thị sẵn dung lượng, thời gian cập nhật, số phụ trách và các nút 1 chạm: **`⚡ Tạo`** (trên thẻ chưa có BOM), **`📊 Mở BOM`**, **`🔍 Xem Nhanh`**, **`📂 Thư mục`**.
- **Chọn nhanh đa mã máy (`📋 Chọn chỉ định...` - v1.3.0):** Mở hộp thoại bảng chọn nhanh hỗ trợ tìm kiếm tức thời, lọc trạng thái (`Chọn tất cả` / `Bỏ chọn` / `Chọn chưa có BOM` / `Chỉ chọn đủ PLM+R3`) và **dán trực tiếp danh sách mã máy từ Excel / Clipboard** để tích chọn đúng nhóm máy cần làm gấp.
- **Tìm kiếm & Chế độ Form:** Ô **`🔍 Tìm nhanh mã BOM / Model...`**, combobox `Mã máy đang xử lý` hỗ trợ gõ tìm kiếm thông minh, lựa chọn **`Form chuẩn PE (form_ssbom.xlsm)`** (mặc định — 11 cột `A..K`, bảo toàn 100% VBA macro và PivotTable; có nút **`📁 Đổi mẫu...`**) hoặc **`Form hiện đại (Python)`**.
- **Hai chế độ Tổng hợp song song (Chỉ định / Toàn bộ) & Dừng an toàn (v1.3.0):**
  - **`🎯 Tổng hợp BOM chỉ định (K máy)`** *(hoặc **`(<Mã máy đang chọn>)`** khi chưa tích checkbox nào)*: Chỉ tổng hợp đúng các mã máy đã chỉ định, không ảnh hưởng tới các máy khác.
  - **`⚡ Tổng hợp Toàn Bộ (N máy)`**: 1 chạm tổng hợp toàn bộ mã máy đang hoạt động trong dự án bằng phiên Excel COM dùng chung (tự hỏi *Ghi đè toàn bộ* hoặc *Chỉ tạo máy còn thiếu* nếu đã có sẵn BOM). Khi đang chạy hàng loạt, từng thẻ máy hoàn tất sẽ tự chuyển trực tiếp sang cột **`✅ Đã có BOM Tổng`**, cập nhật KPI tức thời và có nút **`⏹ Dừng sau máy hiện tại`** để dừng an toàn giữa chừng.
  - Ví dụ thực tế Leo DMT sinh **`BOM_T10C213NL1.xlsm`** (**`1.442.242 byte`** / `1.408 KB`, **`7` sheet**, **`3` PivotTable**, giữ nguyên `vbaProject.bin`) và **`BOM_T10C2D3NL1.xlsm`** (**`1.490.375 byte`**). Các file thô tự động được sắp xếp gọn vào `capnhat\old\` và `phutrach\`.

![Bước 4: Bảng Kanban khi 1 máy đã tạo và 1 máy chờ tạo BOM Tổng](images/e13_step4_before.png)

![Bước 4: Cả 2 máy Leo DMT đã tạo xong BOM Tổng trên cột Đã có BOM Tổng](images/e14_step4_generated.png)

### 4.14b Hoàn tác file nguồn BOM (Undo — lôi file phụ trách & PLM/R3 ra ngoài thư mục BOM)

Khi cần chỉnh sửa lại file thành viên hoặc nguồn `PLM` / `R3` sau khi đã gộp BOM Tổng:

1. Tích chọn các mã máy trên Kanban và bấm **`↩ Hoàn tác file nguồn`** (hoặc bấm **`📂 Chọn thư mục ngoài Undo...`** để quét một thư mục độc lập hoặc nhiều nhánh như `LEO\DMT_BOM`).
2. Hộp thoại **Xem Trước & Xác Nhận** hiển thị số file phụ trách (`T10C213NL1`: 9 file, `T10C2D3NL1`: 10 file), nguồn `PLM/R3`, file `BOM_*.xlsm` và trạng thái kiểm tra xung đột (`✓ Sẵn sàng hoàn tác`; tự khóa nút **`↩ Thực hiện Hoàn tác`** nếu phát hiện file Excel đang mở `~$*` hoặc trùng tên ngoài gốc).
3. Chọn **cất `BOM_<Mã_máy>.xlsm` vào `capnhat/old/`** (mặc định — thẻ Kanban tự trở về cột chờ tạo) hoặc giữ nguyên `BOM_<Mã_máy>.xlsm` ở ngoài (chỉ đưa file phụ trách và `PLM`/`R3` ra ngoài). Mọi bản sao lưu `BOM_*_backup_*.xlsm` trong `capnhat/old/` luôn được giữ nguyên an toàn.

![Hộp thoại Xem trước Hoàn tác file nguồn BOM cho 2 mã Leo DMT](images/g37_bom_undo_preview.png)

### 4.14c Xem nhanh sai khác SL CTTT / R3 / PLM, truy vết thành viên & sửa/lưu Cột K (Ctrl+Shift+V)

Bấm **`🔍 Xem Nhanh Sai Khác CTTT_Total`** trên thanh công cụ (**`Ctrl+Shift+V`**), tại Bước 4, nút **`🔍 Xem Nhanh`** trên thẻ Kanban hoặc từ màn hình Thành viên:

- Đọc trực tiếp **`BOM_T10C213NL1.xlsm`** ở chế độ chỉ đọc (không khóa file mạng LAN) và tự tính lại số lượng thực tế từ `CTTT`, `R3`, `PLM` (loại trừ `PLM_old*`).
- **6 thẻ KPI lọc nhanh:** Trên dữ liệu `T10C213NL1`, phần mềm tổng hợp **`725` mã trên BOM** gồm **`631` mã có trong `CTTT`** (`598 OK`, `33 NG` → `6` mã nhập thừa, `4` mã nhập thiếu, `22` mã NG chưa giải trình) và **`94` mã quên nhập (`SL CTTT = 0`)**. Hỗ trợ đổi chuẩn **`Theo R3 & PLM`** / **`So với PLM`** / **`So với R3`**.

![Xem nhanh sai khác CTTT_Total Tab 1 theo linh kiện trên Leo T10C213NL1](images/g32_cttt_quick_view_parts.png)

1. **Tab 1 — Sai Khác Theo Linh Kiện:** Chọn dòng sai khác bất kỳ (ví dụ `7BB700308H` — `SL CTTT 78` vs `R3/PLM 94`, lệch `-16`) để soi ngay bảng truy vết phía dưới: bên trái là từng dòng nhập trong `CTTT`, bên phải là vị trí cụm Unit Level 2/3 trong `R3 / PLM` kèm tên người phụ trách suy luận.
2. **Tab 2 — Thống Kê Thành Viên Thừa / Thiếu:** Tổng hợp số mã đã nhập, thừa/thiếu, quên nhập `=0`, nghi ngờ/lệch theo 3 mức độ tin cậy (**Chính xác (1 người)**, **Suy luận theo Unit**, **Nghi ngờ (Cụm dùng chung / R3≠PLM)**). Bấm chọn thành viên (ví dụ `Nguyet_mecha1.1`) để lọc danh sách sang Tab 1 hoặc bấm **`📋 Chép Tin Nhắn Nhắc`** gửi qua Teams/Zalo/Email.

![Xem nhanh sai khác CTTT_Total Tab 2 thống kê theo thành viên](images/g33_cttt_quick_view_members.png)

3. **Sửa & Lưu Cột K trực tiếp:** Nhấp đúp hoặc nhấn `F2` vào ô **`Giải thích (K ✎)`** ở cả Tab 1 hoặc Tab 2 → bấm **`💾 Lưu Cột K (N)`** để ghi an toàn ngược vào `CTTT_Total` của `BOM_*.xlsm` (bảo toàn VBA/PivotTable qua Excel COM, bảo vệ văn bản `@` cho ký tự `+`/`-`/`=`), hoặc bấm **`📥 Xuất Excel Tóm Tắt`** xuất báo cáo 2 sheet riêng.

### 4.14d Nhập & So sánh Design Rev List (DMT/PMT) với R3 RevLev + Nạp sheet Rev_List (Ctrl+Shift+R)

Dùng ở giai đoạn **DMT / PMT** để đối chiếu **Design Rev List** của Thiết kế với **`RevLev`** trên **SAP R3**, đồng thời nhúng sheet **`Rev_List`** kèm công thức động ngay vào file BOM:

- Bấm **`✅ Nhập & So Sánh Rev List`** (`Ctrl+Shift+R`), tại Bước 4 hoặc trên màn hình Thành viên.
- Mở file **`Leo_DMT_Rev_List_Rev02.xlsx`** (`Ver 02`, `2026-11-18`): phần mềm tự nạp cả 2 sheet `本体` và `梱包`, bỏ qua `改訂履歴` / `統合済` / `Sheet1` (hỗ trợ cả form Rev List cũ kiểu *Virgo / Spica / Sirius* dùng cột `品目テキスト` / `部品名` và 1 cột `REV`).
- Bật **`Lọc theo cột mã máy (SL > 0)`**: phần mềm tự khớp cột **`T10C213NL1`** (theo quy tắc `110... ↔ T10...` / `120... ↔ T20...`) và trích ra **`677` linh kiện sử dụng** trên biến thể này (trên tổng `725` dòng).
- Chuyển đổi **`Chuẩn Rev:`** giữa **`本生産 Rev (Chính thức)`** (mặc định) và **`先行組立 Rev (Tiên hành)`** — bảng 12 cột tự đánh dấu **`★`** và tô nổi cột chuẩn đang so sánh với `Rev R3` (`Xác nhận TK` & `Phụ trách CTTT` hiển thị rõ). Kết quả thực tế trên `T10C213NL1`: **`622 OK | 28 Lệch / Thiếu Rev (NG) | 24 Chưa có trên R3 | 7 Khác Tiên Hành ↔ Chính | 48 Chỉ có trong R3`**.

![Hộp thoại Nhập & So sánh Design Rev List Leo DMT với R3 RevLev](images/g35_rev_list_compare.png)

- Bấm **`💾 Nạp Sheet 'Rev_List' vào BOM Này`** (hoặc **`📚 Nạp Hàng Loạt (2 BOM)`**): chèn/thay thế sheet **`Rev_List`** gồm **15 cột (`A..O`)** ngay sau sheet `R3`, có bảng KPI tổng hợp ở Hàng 2 (tách riêng công thức Excel: **`Tổng mã: 677 | OK: 622 | NG Rev: 28 | Thiếu R3: 17 | Trống Rev TK: 10`**), công thức động `INDEX/MATCH` kéo `Rev R3` (cột J), đánh giá `OK/NG` (cột K) và **`L: Người Phụ Trách (CTTT)`** kéo trực tiếp tên kỹ sư từ sheet `CTTT` (`J4:L4` tô xanh nổi bật), khóa dòng/bật `AutoFilter` + `Conditional Formatting`, giữ nguyên VBA macro và PivotTable. Có thể bấm **`📥 Xuất Excel Tóm Tắt`** để lưu file tóm tắt 2 sheet.

![Sheet Rev_List 15 cột với Cột L động Người Phụ Trách (CTTT) trong Excel](images/g39_excel_rev_list.png)

### 4.15 Cập nhật BOM mới (PLM & R3) vào file BOM

Dùng khi có file `PLM` hoặc `SAP R3` mới hơn và cần cập nhật vào `BOM_*.xlsm` mà vẫn kế thừa nguyên vẹn 3 cột giải trình (`Cột O: Giải thích`, `Cột P: Người phụ trách`, `Cột Q: Quản lý check`) và tự động đồng bộ lại cả `PivotTable PLM` lẫn `PivotTable3` (R3):

- Có thể bấm **`🔄 Cập nhật BOM mới (PLM & R3)...`** trên thanh công cụ (`Ctrl+U`) để mở hộp thoại chuyên dụng, hoặc bấm trực tiếp 3 nút (`Cập nhật PLM vào BOM`, `Cập nhật R3 vào BOM`, `Cập nhật cả PLM & R3`) ở Bước 4 / màn hình Thành viên.
- Trong ví dụ nâng cấp dữ liệu **`T10C213NL1`** từ mốc **`13/11 → 19/11/2026`** (cập nhật cả `PLM` mới và `R3_T10C213NL1_19_11_2026.xls`):

1. Chọn thư mục máy chứa file BOM tổng và bộ `PLM` / `R3` mới, giữ tích chọn **`Tự động chuyển file PLM/R3 cũ vào thư mục 'capnhat\old\'`**.

![Hộp thoại Cập nhật BOM mới sau khi quét thư mục T10C213NL1](images/g08_update_dialog_scanned.png)

2. Bấm **`Cập nhật cả PLM & R3`**. Phần mềm chạy qua Excel COM mất khoảng **`47,6 giây`**, cập nhật thành công **`725 linh kiện R3`**, đồng bộ PivotTable và di chuyển file nguồn thô vào `capnhat\old\`.

![Hộp thoại Cập nhật BOM mới sau khi hoàn tất (47,6s)](images/g09_update_dialog_done.png)

![Thông báo kết quả Cập nhật BOM thành công cho T10C213NL1](images/g10_msg_update_done.png)

Bảng đối chiếu file **`BOM_T10C213NL1.xlsm`** trước và sau khi cập nhật `13/11 → 19/11/2026`:

| Hạng mục kiểm tra | Trước cập nhật (`13/11`) | Sau cập nhật (`19/11`) |
|---|---|---|
| Kích thước file BOM | `1.442.242 byte` | `2.024.012 byte` |
| Số sheet | `7` sheet (`Tongket`, `List JIG`, `MSI_7980_7990`, `CTTT`, `PLM`, `R3`, `CTTT_Total`) | `9` sheet (tự sao lưu thêm **`PLM_old`** và **`R3_old`**) |
| Số PivotTable | `3` | `5` (làm mới & tái tạo cache đồng bộ) |
| VBA macro (`vbaProject.bin`) | Còn nguyên vẹn | Còn nguyên vẹn |

### 4.16 Lọc dữ liệu bất đồng bộ (NG / #N/A)

Sau khi cập nhật BOM và/hoặc nạp `Rev_List`, bấm **`🔍 Lọc Bất Đồng Bộ (NG/#N/A)`** tại Bước 4 để ẩn toàn bộ dòng `OK` và chỉ giữ lại các dòng sai khác `NG` hoặc `#N/A` trên 3 sheet trọng tâm:

- Kết quả trên **`BOM_T10C213NL1.xlsm`** (dung lượng sau lọc & đã nhúng `Rev_List`: **`2.104.822 byte`**, `10` sheet):
  - **Sheet `CTTT`:** **`70` linh kiện `NG/#N/A`**
  - **Sheet `PLM`:** **`54` linh kiện thiếu CTTT (`#N/A`)**
  - **Sheet `CTTT_Total`:** **`33` linh kiện lệch tổng SL (`R3 / PLM`)**

![Thông báo kết quả Lọc Bất Đồng Bộ trên BOM_T10C213NL1.xlsm](images/g11_msg_filter_done.png)

Các ảnh chụp trực tiếp từ file `BOM_T10C213NL1.xlsm` mở bằng Microsoft Excel thật (chế độ chỉ đọc) sau khi lọc:

![Sheet CTTT đã lọc chỉ giữ các dòng NG/#N/A](images/g12_excel_cttt.png)

![Sheet PLM đã lọc giữ lại 22 dòng thiếu CTTT (#N/A) tiêu biểu](images/g13_excel_plm.png)

![Sheet CTTT_Total đã lọc hiển thị 33 linh kiện lệch số lượng CTTT/R3/PLM](images/g14_excel_cttt_total.png)

### 4.17 Gửi mail nhờ quản lý kiểm tra BOM & Hệ thống Email 2 Tầng

Bấm **`Gửi Mail Nhờ Quản Lý Check BOM...`** hoặc mở mục **`4.3 Hệ Thống Gửi Email Outlook 2 Tầng`** ngay trong Bước 4:

- **Hai luồng thư chuyên biệt:** **`Luồng 1 - Gửi Thành Viên (18 Điểm Check)`** nhắc cập nhật CTTT + 18 hạng mục xác nhận trước sản xuất, và **`Luồng 2 - Gửi Quản Lý Báo Cáo Xác Nhận`** tổng hợp kết quả đối soát BOM tổng kèm tự động đính kèm file `BOM_*.xlsm`.
- **Trình soạn thảo Rich Text trực quan ngay trên phần mềm:** Thanh công cụ đầy đủ tính năng như Word/Outlook (**Font**, **Cỡ chữ**, **Đậm / Nghiêng / Gạch chân (`B/I/U`)**, **Màu chữ**, **Tô vàng**, **Xóa nền**, **Căn Trái / Giữa / Phải**, **Danh sách chấm / Đánh số**, **Chèn Bảng**, **`Khôi phục mẫu`**, **`Thu gọn / Mở rộng`**, **`Cửa sổ lớn`** toàn màn hình), sau đó chọn **`Mở trong Microsoft Outlook`** hoặc **`Gửi trực tiếp qua Outlook`**.

![Khung Hệ Thống Email 2 Tầng với Rich Text Toolbar ngay trong Bước 4](images/g40_step4_email_2tier.png)

![Hộp thoại gửi thư báo cáo kiểm tra BOM gửi Quản lý (Test Mode ON)](images/g19_mail_manager.png)

*(Chế độ Thử nghiệm đang bật trên cả 2 ảnh trên — chưa gửi email thật ra hệ thống Outlook sản xuất.)*

### 4.18 Mục 4.2 JIG và đánh giá 4M

Mục **"4.2 Quản lý Danh Mục Master List JIG & Đánh Giá 4M (KTSX)"** ở Bước 4 cho phép chọn dòng máy JIG, bấm **"Nạp JIG từ Master"**, đánh dấu **"Có phát sinh thay đổi 4M (Man, Machine, Material, Method)"**, chọn kết quả đánh giá 4M (`Đạt OK` / `Không đạt NG` / `Chờ xác nhận`), nhập kỹ sư KTSX xác nhận và ngày đánh giá. Chức năng này chưa chạy kiểm thử với dữ liệu JIG thật khi lập tài liệu.

## 5. Tóm tắt những gì đã và chưa chạy khi làm tài liệu

| Tính năng | Tình trạng kiểm thử khi lập tài liệu (Leo DMT Sandbox) |
|---|---|
| Lập dự án đa biến thể `T10C213NL1` + `T10C2D3NL1`, phân công 9/10 kỹ sư (Bước 1) | Đã chạy thật trong sandbox từ dữ liệu `LEO\DMT_BOM` |
| Nạp file từ ổ đĩa, lọc BOM Level 1..6 theo 49 quy tắc `Leo` (Bước 2) | Đã chạy thật (`T10C213NL1`: `2.217 → 939`, `T10C2D3NL1`: `3.121 → 1.207`) |
| Nhập liệu Thành viên (`Nguyet_mecha1.1` `182` dòng), Tab MSI/Label, Self-Check & Q2 = OK (Bước 3) | Đã chạy thật; tổng hợp `19/19` file (`1.662` dòng = `724` PRT + `938` MFP) |
| Tạo file BOM Tổng (`form_ssbom.xlsm` + PivotTables) cho 2 mã máy (Bước 4) | Đã chạy thật (`BOM_T10C213NL1.xlsm` `1,44 MB`, `BOM_T10C2D3NL1.xlsm` `1,49 MB`) |
| Nạp & So sánh `Leo_DMT_Rev_List_Rev02.xlsx` + Nạp sheet `Rev_List` 15 cột qua Excel COM | Đã chạy thật qua Excel COM (`677` mã: `622 OK / 28 NG / 17 Thiếu R3 / 10 Trống Rev TK`, có Cột L động) |
| Cập nhật BOM `13/11 → 19/11/2026` & Lọc bất đồng bộ qua Excel COM | Đã chạy thật & mở bằng Excel thật (`CTTT: 70`, `PLM: 54`, `CTTT_Total: 33`) |
| Xem nhanh `CTTT_Total` (`Ctrl+Shift+V`), Hoàn tác (`Ctrl+U` / Undo), Cây BOM trực quan LAN, Cấu hình, Sáng/Tối & Đa ngôn ngữ VI/JA/ZH | Đã chạy thật, chụp giao diện `v1.2.5` & kiểm thử tự động `pytest` |
| Tải BOM trực tiếp từ Teamcenter TC24 / SAP R3 thật | Chưa chạy (không kết nối phiên đăng nhập TC24/SAP trực tiếp khi lập tài liệu) |
| Quét kế hoạch PCD với file kế hoạch tháng thật & Mục 4.2 JIG/4M | Chưa chạy |
| Gửi email thật qua Outlook | Chưa chạy (đã khóa bằng **"Chế độ Thử nghiệm"** và che thông tin nhạy cảm) |
| Tự động tải & cài đè bản cập nhật LAN (`.mpdelta`) | Chưa chạy cài đè thật; hộp thoại dựng từ thông số `v1.2.4 → v1.2.5` (`4,58 MB`) |

## 6. Ghi chú

- **Về cảnh báo `NG` khi bấm `Self-Check` trên màn hình Thành Viên:** Hàm kiểm tra sơ bộ (`run_preliminary_self_check`) đối chiếu phần linh kiện trong file CTTT **của riêng một thành viên** so với **tổng số lượng toàn máy** trên sheet `PLM` và `R3`. Vì vậy, đối với các linh kiện **dùng chung giữa nhiều cụm Sub-Unit thuộc nhiều kỹ sư khác nhau** (như ốc vít `7BB...`, linh kiện tiêu chuẩn) hoặc khi **`Rev PLM ≠ Rev R3`**, bảng Self-Check cá nhân vẫn có thể báo **`NG` thiếu số lượng / lệch Rev** dù tổng `CTTT_Total` của cả nhóm khi gộp lại đạt **`OK`**. Hãy dùng **Xem Nhanh Sai Khác `CTTT_Total` (`Ctrl+Shift+V`)** sau khi gộp BOM Tổng để đối chiếu tổng hợp toàn máy chính xác nhất.
- **Bảo toàn dữ liệu gốc & An toàn gửi thư:** Trước khi sử dụng chính thức, hãy kiểm tra kỹ trạng thái **"Chế độ Thử nghiệm"** trong `Cấu hình hệ thống → Email & Mẫu Form` (`Ctrl+,`). Toàn bộ ví dụ trong tài liệu đều chạy trên bản sao độc lập và không chạm tới dữ liệu sản xuất gốc `LEO\DMT_BOM` trên NAS.
