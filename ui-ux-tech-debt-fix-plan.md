# Kế Hoạch Xử Lý Toàn Diện Lỗi Giao Diện (UI/UX), Tự Động Co Giãn & Nợ Kỹ Thuật

## Mục tiêu (Goal)
Khắc phục triệt để 100% lỗi đè nút, khuất nút, khuất chữ, lỗi tự động co giãn đa màn hình/DPI, lỗi trùng lặp icon (SVG + Emoji), lỗi tương thích Dark Mode và rò rỉ bộ nhớ `i18n` trên toàn bộ cửa sổ chính và 11 hộp thoại của hệ thống SSBOM mà vẫn bảo toàn 100% hợp đồng kiểm thử (`pytest`).

---

## Danh Sách Nhiệm Vụ (Tasks)

- [x] **Task 1: Sửa lỗi đè nút "Chọn tệp" và bố cục co giãn trong `BOMUpdateDialog`**
  - **File:** `src/gui/bom_update_dialog.py`
  - **Hành động:**
    - Đổi thứ tự khởi tạo trong `__init__`: gọi `self._init_ui()` trước `apply_smart_dialog_geometry(...)`.
    - Chuyển 3 hàng chọn tệp (`h_bom`, `h_plm`, `h_r3`) trong `self.status_box` sang `QGridLayout` (hoặc đặt `setMinimumHeight(30)` cho mỗi hàng) và đặt `min-height: 0px; min-width: 72px; padding: 3px 10px;` cho 3 nút `btn_pick_bom`, `btn_pick_plm`, `btn_pick_r3`.
    - Bọc phần nội dung phía trên (`grp_source` + `grp_log`) trong `QSplitter` / `QScrollArea` co giãn linh hoạt và giữ cụm nút thực thi cố định ở đáy (Pinned Footer).
  - **Kiểm chứng (Verify):** Mở `BOMUpdateDialog` ở cả kích thước nhỏ nhất (`620x480`) và chuẩn, 3 nút `"Chọn tệp"` tách biệt rõ ràng, không đè nhau, không mất chữ.

- [x] **Task 2: Chuẩn hóa cơ chế Tự động co giãn (`screen_utils.py`) & Thứ tự khởi tạo cho toàn bộ 11 Dialog và MainWindow**
  - **File:** `src/gui/styles/screen_utils.py`, `src/gui/app.py`, `src/gui/settings_dialog.py`, `src/gui/standalone_bom_filter_dialog.py`, `src/gui/member_roster_dialog.py`, `src/gui/pcd_plan_dialog.py`, `src/gui/plm_download_dialog.py`, `src/gui/bom_filter_dialog.py`, `src/gui/bom_visual_builder_dialog.py`, `src/gui/update_dialog.py`, `src/gui/leader_view.py` (`EmailPreviewDialog`).
  - **Hành động:**
    - Đảm bảo 100% Dialog gọi `self._init_ui()` **trước** `apply_smart_dialog_geometry(...)` để `layout().activate()` và `minimumSizeHint()` tính toán chính xác.
    - Bổ sung `apply_smart_dialog_geometry` và `showEvent` -> `ensure_window_fits_screen(self)` cho 3 Dialog còn thiếu: `BOMFilterConfigDialog`, `BOMVisualRuleBuilderDialog`, `UpdateDialog`.
    - Cập nhật `ensure_window_fits_screen` trong `screen_utils.py`: nếu `minimumHeight()` của Dialog lớn hơn chiều cao màn hình khả dụng (`avail.height() * 0.94`), tự động hạ `minimumHeight` xuống vừa khít màn hình để cửa sổ không bao giờ tràn khỏi Taskbar.
  - **Kiểm chứng (Verify):** Chạy test kiểm tra geometry của tất cả 11 Dialog trên màn hình giả lập `1366x768` và `1920x1080` (125%/150% DPI), không hộp thoại nào vượt quá khung màn hình hoặc bị ép méo layout.

- [x] **Task 3: Sửa QSS toàn cục (`light_theme.qss`, `dark_theme.qss`) & Khắc phục cắt chữ ở `QStatusBar` và ô bảng `QTableWidget` / `QTreeWidget`**
  - **File:** `src/gui/styles/light_theme.qss`, `src/gui/styles/dark_theme.qss`, `src/gui/app.py`, `src/gui/bom_filter_dialog.py`, `src/gui/pcd_plan_dialog.py`, `src/gui/bom_visual_builder_dialog.py`.
  - **Hành động:**
    - Thêm quy tắc QSS chuyên biệt cho widget con nằm trong bảng và thanh trạng thái:
      `QTableView QPushButton, QTableWidget QPushButton, QTreeWidget QPushButton, QStatusBar QPushButton { min-height: 0px; padding: 2px 8px; }`
      `QTableView QComboBox, QTableWidget QComboBox, QTreeWidget QComboBox, QTableWidget QDateEdit { min-height: 0px; padding: 1px 18px 1px 6px; }`
    - Trong `SSBOMMainWindow._create_status_bar` (`src/gui/app.py`), tăng nhẹ chiều cao tối thiểu của `QStatusBar` (`min-height: 26px`) và đặt `min-height: 0px; padding: 2px 8px;` cho `btn_toggle_log`.
    - Trong `BOMFilterConfigDialog._populate_rules_table`, đặt chiều cao dòng `verticalHeader().setDefaultSectionSize(34)` và thay 2 nút emoji `"✏️"` / `"🗑️"` bằng icon SVG chuẩn (`edit` / `trash-2`) với kích thước gọn gàng.
  - **Kiểm chứng (Verify):** Kiểm tra nút `"Nhật ký (Ctrl+L)"` và chữ `"Tác giả: Bùi Đức Vinh..."` dưới đáy cửa sổ chính hiển thị trọn vẹn; các nút và ComboBox trong bảng 1.3, 2.2, `BOMFilterConfigDialog`, `PCDPlanScanDialog` không bị cắt viền.

- [x] **Task 4: Tái bố cục các thanh công cụ nhiều nút ở `LeaderWorkspaceView` (Bước 1, Bước 2, Bước 4) chống khuất nút/chữ**
  - **File:** `src/gui/leader_view.py`
  - **Hành động:**
    - **Bước 1 - Mục 1.1 (`Step1ProjectSetupWidget`):** Tách `row1_layout` (đang nhét 9 widget trên 1 dòng) thành 2 hàng rõ ràng:
      - Hàng 1: Chọn `Model máy` + `Quản lý Model & Mã máy...` + `Tải lại từ điển` + Chọn `Giai đoạn`.
      - Hàng 2: Chọn `Thư mục gốc` + `Duyệt...` + `Mở thư mục` + cụm nút hành động (`Quét Kế Hoạch PCD`, `Gửi Mail Phụ Trách`, `Khởi Tạo Thư Mục & Phân Công`).
    - **Bước 1 - Mục 1.3 (`staff_group`):** Tách `filter_layout` (đang nhét 8 widget trong khung hẹp bên phải `QSplitter`) thành 2 hàng:
      - Hàng 1: `Lọc phòng ban` + `combo_dept_filter` + `chk_only_assigned_model`.
      - Hàng 2: `Chọn tất cả` + `Bỏ chọn` + `Tải lại phụ trách` + `Nạp DS từ Excel` + `Quản lý nhân sự...`.
    - **Bước 2 (`Step2DataSourcingWidget`):** Chia thanh 7 nút hành động dưới đáy thành 2 hàng nhóm chức năng (Hàng 1: Tải BOM, Nạp tệp, Làm mới trạng thái; Hàng 2: Lọc BOM Lv1..6, Cấu hình Bộ lọc, Tạo lọc trực quan, Lọc lại file có sẵn) để không tràn chiều ngang.
    - **Bước 4 (`Step4ComparisonReportingWidget`):** Tách hàng điều khiển 4.1 (`h_sel`) thành 2 hàng gọn gàng để không bị ép chữ khi thu nhỏ cửa sổ.
  - **Kiểm chứng (Verify):** Thu hẹp cửa sổ chính xuống `1024px` chiều ngang; toàn bộ nút ở Bước 1, Bước 2, Bước 4 hiển thị đầy đủ 100% nhãn chữ, không nút nào bị cắt `...` hoặc tràn ra ngoài.

- [x] **Task 5: Tối ưu bố cục chống khuất chữ trong `MemberWorkspaceView` và `PLMDownloadDialog`**
  - **File:** `src/gui/member_view.py`, `src/gui/plm_download_dialog.py`
  - **Hành động:**
    - Trong `MemberWorkspaceView`: Bọc nội dung chính trong `QScrollArea` (hoặc cho phép thu phóng linh hoạt các khung Header/Quick-Edit MSI & Label) và giảm `min-width` cứng trên các cột để không bị tràn ngang trên màn hình nhỏ.
    - Trong `PLMDownloadDialog`: Chuyển `banner_frame` (Smart Suggestion Banner có 4 nút hành động) sang bố cục 2 hàng (Hàng 1: Thông điệp gợi ý + nút Đóng; Hàng 2: Các nút nạp nhanh Missing R3 / Missing PLM / Tất cả / Chi tiết) để không ép cụt chữ thông báo khi hiện banner.
  - **Kiểm chứng (Verify):** Mở tab `Thành Viên Công Đoạn` và hộp thoại `Tải BOM Tự Động`, bật banner gợi ý thông minh, kiểm tra toàn bộ chữ và nút hiển thị đầy đủ.

- [x] **Task 6: Xóa bỏ Icon trùng lặp (SVG `QIcon` + Emoji) trên toàn bộ ngôn ngữ (`vi.json`, `ja.json`, `zh.json`)**
  - **File:** `locales/vi.json`, `locales/ja.json`, `locales/zh.json`, `src/gui/bom_filter_dialog.py`, `src/gui/bom_visual_builder_dialog.py`, `src/gui/standalone_bom_filter_dialog.py`, `src/gui/member_roster_dialog.py`, `src/gui/pcd_plan_dialog.py`.
  - **Hành động:**
    - Loại bỏ các ký tự Emoji đầu chuỗi (`🔄`, `📂`, `⚡`, `🔍`, `📥`, `📤`, `⚙️`, `🌳`, `💾`, `➕`, `🗑️`, `❌`, `📋`) trong `locales/vi.json`, `locales/ja.json`, `locales/zh.json` đối với các khóa `btn_*` / `app.status.btn_log` đã gắn hoặc sẽ gắn `get_styled_icon(...)`.
    - Gắn đầy đủ vector icon SVG từ `ThemeManager.get_styled_icon(...)` cho các nút chức năng để đồng nhất 100% chuẩn Iconography của `PROJECT.md`.
  - **Kiểm chứng (Verify):** Kiểm tra tất cả nút bấm trên toàn chương trình ở cả 3 ngôn ngữ (Việt / Nhật / Trung) chỉ hiển thị duy nhất 1 icon SVG sắc nét, không còn tình trạng `🔄 🔃` hay `📁 📂`.

- [x] **Task 7: Đồng bộ màu sắc Light / Dark Mode cho toàn bộ Dialog & View**
  - **File:** `src/gui/leader_view.py`, `src/gui/member_view.py`, `src/gui/plm_download_dialog.py`, `src/gui/bom_filter_dialog.py`, `src/gui/standalone_bom_filter_dialog.py`, `src/gui/bom_visual_builder_dialog.py`, `src/gui/member_roster_dialog.py`, `src/gui/pcd_plan_dialog.py`, `src/gui/settings_dialog.py`, `src/gui/update_dialog.py`.
  - **Hành động:**
    - Loại bỏ các đoạn `setStyleSheet` ép cứng nền sáng (`#FFFFFF`, `#F8FAFC`, `#F5F5F5`, `#F1F5F9`) và chữ tối (`#0F172A`, `#1E293B`) trên các `QDialog`, `QGroupBox`, `QTableWidget`, `QTextBrowser`, `QPlainTextEdit`, hoặc chuyển sang cập nhật động theo `get_theme_manager().is_dark()`.
    - Kết nối `get_theme_manager().theme_changed` tới `MemberWorkspaceView` và `LeaderWorkspaceView` (cùng các Step widgets) để đổi giao diện Sáng/Tối (`Ctrl+T`) có hiệu lực tức thì trên mọi thành phần đang mở.
  - **Kiểm chứng (Verify):** Nhấn `Ctrl+T` chuyển qua lại giữa chế độ Sáng và Tối; tất cả bảng, ô nhập, khung xem trước email, và các hộp thoại đều đổi màu đồng bộ, độ tương phản chữ rõ ràng.

- [x] **Task 8: Khắc phục triệt để Rò rỉ bộ nhớ (Memory Leak) & Crash C++ QObject trong `I18nManager` và `ThemeManager`**
  - **File:** `src/ui/i18n.py`, `src/gui/styles/__init__.py`
  - **Hành động:**
    - Trong `I18nManager.subscribe()` (`src/ui/i18n.py`), hỗ trợ lưu trữ bằng `weakref.WeakMethod` (đối với bound method của widget/dialog) và tự động kết nối tín hiệu `destroyed` của `QObject` (nếu `callback.__self__` là `QObject`) để tự động gỡ listener ngay khi Dialog/Widget bị hủy.
    - Dọn dẹp hoặc đánh dấu rõ ràng file legacy không còn sử dụng `src/ui/main_window.py` (kiểm tra các tham chiếu test trước khi xử lý để không làm gãy bất kỳ unit test nào).
  - **Kiểm chứng (Verify):** Mở và đóng liên tiếp các Dialog 20 lần rồi đổi ngôn ngữ `vi -> ja -> zh`, số lượng listener sống trong `get_i18n()._listeners` không tăng thêm và không phát sinh `RuntimeError`.

- [x] **Task 9: Chạy kiểm thử toàn diện (`pytest`) & Kiểm tra chất lượng mã nguồn**
  - **File:** Toàn bộ thư mục `tests/`
  - **Hành động:**
    - Chạy toàn bộ bộ test hiện có (`pytest`) và viết thêm bài test kiểm tra hồi quy cho:
      1. Thứ tự khởi tạo geometry của tất cả Dialog.
      2. Không còn chuỗi nút bấm bị trùng lặp emoji.
      3. Cơ chế tự giải phóng listener của `I18nManager` khi đóng Dialog.
  - **Kiểm chứng (Verify):** 100% test suite chạy PASS xanh, không có cảnh báo lỗi cú pháp hay regression.

---

## Tiêu chí Hoàn thành (Done When)
- [x] Hộp thoại `BOMUpdateDialog` và toàn bộ 10 hộp thoại khác hiển thị cân đối, không đè nút, không khuất chữ ở mọi độ phân giải và mức phóng đại DPI (100%, 125%, 150%).
- [x] Các thanh công cụ ở `LeaderWorkspaceView` (Bước 1, 2, 3, 4), `MemberWorkspaceView` và `QStatusBar` hiển thị đầy đủ 100% nút và nhãn.
- [x] Không còn bất kỳ nút nào bị hiển thị 2 icon trùng nhau (SVG + Emoji).
- [x] Chế độ Sáng / Tối (`Ctrl+T`) hiển thị đồng nhất trên mọi màn hình và hộp thoại.
- [x] Không còn rò rỉ bộ nhớ trong `I18nManager` khi đóng/mở hộp thoại nhiều lần.
- [x] Toàn bộ bài kiểm thử tự động (`pytest`) đạt PASS 100%.
