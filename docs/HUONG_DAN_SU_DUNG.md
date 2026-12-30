# Hướng dẫn sử dụng SSBOM Manager (v1.3.1)

SSBOM Manager giúp bộ phận Kỹ thuật chế tạo (PE) phân công nhập linh kiện CTTT, tải và lọc BOM từ Teamcenter (PLM) cùng SAP R3, gộp thành file Excel so sánh BOM Tổng và gửi báo cáo qua Outlook.

Hướng dẫn cũng nằm ngay trong phần mềm: bấm nút xanh **Hướng dẫn** ở góc trên bên trái để mở **Nhân viên So sánh BOM**. Chọn một việc rồi bấm **Chỉ cho tôi**, phần mềm sẽ khoanh đỏ đúng nút cần bấm.

![Nhân viên So sánh BOM chỉ từng bước trong phần mềm](images/g43_guide_panel.png)

Bạn cần làm việc gì thì tìm đúng việc đó ở phần **Làm theo từng việc**, rồi bấm theo số thứ tự. Tên nút trong tài liệu giống hệt tên nút trên màn hình. Trên bản HTML, gõ vào ô tìm kiếm ở đầu trang (không cần dấu, ví dụ `cap nhat bom`). Nhấn `F1` trong phần mềm để mở lại tài liệu.

## Bắt đầu nhanh theo vai trò

Trước khi đọc chi tiết, hãy chọn đúng vai trò công việc của bạn:

1. **Bạn là Thành viên công đoạn** (kỹ sư nhập linh kiện CTTT, MSI, nhãn 7980/7990): bạn chỉ cần xem [Mục 1](#1-cài-đặt-và-cập-nhật) để cài phần mềm, sau đó làm theo đúng 3 bước ở [Mục 3](#3-hướng-dẫn-cho-thành-viên-công-đoạn). Bạn không cần tài khoản Teamcenter hay SAP R3.
2. **Bạn là Trưởng nhóm** (tạo dự án, tải PLM/R3, gom CTTT, gộp BOM Tổng và gửi báo cáo): xem [Mục 1](#1-cài-đặt-và-cập-nhật) và [Mục 2.3](#23-cấu-hình-hệ-thống-cho-trưởng-nhóm) lần đầu để điền tài khoản cá nhân, sau đó làm lần lượt từ Bước 1 đến Bước 4 tại [Mục 4](#4-trưởng-nhóm-lập-dự-án-và-nguồn-bom) và [Mục 5](#5-trưởng-nhóm-tổng-hợp-đối-chiếu-và-báo-cáo).

## Làm theo từng việc

<!-- GUIDE_TOPICS:START -->

**Thành viên công đoạn**

### Nhập linh kiện CTTT được giao

1. Mở thẻ **Thành Viên Công Đoạn**.
2. Bấm **Mở file phân công**, chọn file Excel mang tên bạn trong thư mục mã máy.
3. Copy danh sách trong Excel của bạn rồi bấm **Dán Clipboard**. Nhập tay cũng được.
4. Số lượng chỉ ghi phần công đoạn của bạn. Mã linh kiện không để dấu cách hay dấu `*` thừa.

![Nhập linh kiện CTTT được giao](images/e07_member_entered.png)

### Nhập MSI và nhãn 7980 / 7990

1. Có MSI thì mở thẻ **2. Quản lý MSI (35 Unit)** và bấm vào dòng Unit cần sửa.
2. Điền mã Barcode và 3 ký tự MSI ở khung bên dưới, rồi bấm **Cập nhật vào bảng MSI**.
3. Có nhãn thì mở thẻ **3. Nhãn LCP 7980 / 7990**.
4. Bấm **Thêm dòng nhãn**, điền mã nhãn, vị trí dán và số lượng.
5. Công đoạn không có MSI hay nhãn thì bỏ qua việc này.

![Nhập MSI và nhãn 7980 / 7990](images/g38_member_msi_label.png)

### Tự kiểm tra rồi báo đã làm xong

1. Bấm **Kiểm tra Sơ bộ (Self-Check PLM & R3)** và xem các dòng `NG`.
2. Ốc vít, dây rút dùng chung nhiều công đoạn có thể báo `NG` tạm thời. Đúng phần của bạn thì cứ giữ nguyên.
3. Bấm **Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)**. Trưởng nhóm sẽ thấy tên bạn chuyển xanh.

![Tự kiểm tra rồi báo đã làm xong](images/e08_member_selfcheck.png)

### Sửa lại file đã xác nhận xong

1. Bấm **Mở file phân công** và mở lại file của bạn.
2. Bấm **Mở khóa chỉnh sửa file** rồi sửa bảng.
3. Sửa xong nhớ bấm lại **Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)**.

![Sửa lại file đã xác nhận xong](images/e09_member_submitted.png)

**Trưởng nhóm**

### Làm một dự án từ đầu đến cuối

1. **1. Lập Dự Án & Phân Công**: nhập mã máy, chọn người, tạo thư mục và gửi mail giao việc.
2. **2. Tải & Xử Lý Nguồn BOM**: tải PLM và R3, lọc BOM. Làm song song lúc mọi người đang nhập CTTT.
3. **3. Theo dõi tổng hợp file của phụ trách**: chờ mọi người `OK` rồi gom dữ liệu.
4. **4. So Sánh BOM Tổng & Báo Cáo**: tạo BOM Tổng, xem dòng lệch, nhắc người sửa rồi gửi quản lý.
5. Dừng giữa chừng cũng được: lần sau mở lại dự án là làm tiếp đúng bước đang dở.

### Điền tài khoản Teamcenter và SAP lần đầu

1. Mở **Cấu hình hệ thống** (`Ctrl+,`).
2. Ở thẻ **Teamcenter TC24**, điền tài khoản của bạn.
3. Ở thẻ **SAP R3**, chọn nhà máy rồi điền tài khoản SAP.
4. Bấm **Lưu cấu hình**.

![Điền tài khoản Teamcenter và SAP lần đầu](images/g20_settings_tc24.png)

### Tạo dự án mới và giao việc

1. Mở bước **1. Lập Dự Án & Phân Công**, chọn Model, giai đoạn và thư mục gốc.
2. Bấm **Nhập danh sách** để dán danh sách mã máy từ Excel.
3. Tích những người tham gia ở bảng phân công bên phải.
4. Bấm **Khởi Tạo Thư Mục & Phân Công**. Mỗi mã máy có một thư mục riêng, bên trong có file cho từng người.
5. Bấm **Gửi Mail Phụ Trách** để báo mọi người vào nhập.

![Tạo dự án mới và giao việc](images/e01_step1_setup.png)

### Lấy danh sách mã máy từ kế hoạch PCD

1. Ở Bước 1, bấm **Quét Kế Hoạch PCD**.
2. Bấm **Chọn tệp** và chọn file kế hoạch.
3. Bấm **Quét Dữ Liệu (Sheet 詳細日程)**, rồi tích các mã máy cần làm.
4. Bấm **Khởi Tạo Thư Mục & Sinh Gói File Làm Việc Cho Mã Đã Chọn**.

![Lấy danh sách mã máy từ kế hoạch PCD](images/g17_pcd_scan.png)

### Thêm hoặc sửa người trong danh sách nhân sự

1. Ở Bước 1, bấm **Quản lý nhân sự**. Danh sách này dùng chung cả phòng.
2. Người mới: điền thông tin rồi bấm **Thêm thành viên mới**.
3. Sửa người cũ: sửa ngay trên bảng (dòng đã sửa đổi màu vàng) rồi bấm **Cập nhật tất cả**.
4. Quay lại Bước 1, bấm **Tải lại phụ trách** để thấy thay đổi.

![Thêm hoặc sửa người trong danh sách nhân sự](images/g15_roster.png)

### Mã máy không tự nhận ra dòng máy

1. Ở Bước 1, bấm **Quản lý Model & Mã máy**.
2. Chọn đúng dòng máy rồi thêm 4 ký tự nhận diện của mã máy. Ví dụ `110C103NL0` có 4 ký tự `0C10`.
3. Người khác đã thêm rồi thì chỉ cần bấm **Tải lại từ điển**.
4. Nhìn lại cột Loại Máy trước khi tạo thư mục. Sai dòng máy là lọc sai BOM.

![Mã máy không tự nhận ra dòng máy](images/g16_model_manager.png)

### Mở lại dự án đang làm dở

1. Ở Bước 1, bấm **Mở Dự Án Đang Làm Dở**.
2. Không thấy dự án trong danh sách thì bấm **Chọn Thư Mục Mã Máy Từ Ổ Đĩa**.
3. Chọn dự án rồi bấm **Tiếp Tục Dự Án Đã Chọn**.

![Mở lại dự án đang làm dở](images/g36_resume_project.png)

### Tải PLM, R3 và lọc luôn trong một lần

1. Ở Bước 2, bấm **Tải BOM Tự Động (PLM TC24 / SAP R3)** (`Ctrl+D`).
2. Xem ô danh sách mã máy. Còn trống thì copy mã từ Excel rồi bấm **Dán từ Clipboard**.
3. Giữ dấu tích ở ô **Tự động áp dụng Bộ lọc BOM (BolocBom) theo từng loại máy ngay sau khi tải**.
4. Bấm **Tải đồng thời cả PLM & SAP R3**.
5. Nếu hiện cửa sổ hỏi bộ luật, xem việc “Chọn bộ luật lọc cho dòng máy mới”.
6. Mỗi mã máy mất khoảng 2 phút. Đừng thao tác trên trình duyệt và SAP mà chương trình tự mở.
7. Chạy xong, đọc phần tóm tắt: mã nào **chưa được lọc** và file nằm ở đường dẫn nào đều ghi rõ ở đó.

![Tải PLM, R3 và lọc luôn trong một lần](images/g01_plm_download_tc24.png)

### Dùng file PLM, R3 đã có sẵn trên máy

1. Ở Bước 2, bấm **Nạp Tệp Sẵn Có Từ Ổ Đĩa** và chọn file. Chương trình tự xếp vào đúng thư mục mã máy.
2. Bấm **Lọc BOM TC24 Level 1..6 & Sao Lưu**. Bản PLM đầy đủ được cất trước khi lọc.
3. Bấm **Làm mới trạng thái** và xem mỗi mã máy đã đủ PLM, R3 chưa.

![Dùng file PLM, R3 đã có sẵn trên máy](images/e04_step2_imported.png)

### Chọn bộ luật lọc cho dòng máy mới

1. Cửa sổ **Xác nhận bộ luật lọc BOM** chỉ hiện khi dòng máy chưa có bộ luật cùng tên.
2. Chọn đúng bộ luật cho từng dòng máy. Không chắc thì bấm Hủy và hỏi người quản lý bộ lọc, đừng chọn đại.
3. Dòng máy cần giữ nguyên BOM đầy đủ thì chọn **Không lọc dòng máy này (giữ BOM đầy đủ)**.
4. Bấm **Lưu và tiếp tục**. Lựa chọn này dùng chung cho cả phòng và không hỏi lại.

![Chọn bộ luật lọc cho dòng máy mới](images/g41_rule_set_confirm.png)

### Sửa bộ luật đã chọn nhầm

1. Mở **Quản lý Bộ lọc BOM PLM** (`Ctrl+B`).
2. Bấm **Bộ luật theo dòng máy**.
3. Chọn lại rồi bấm **Lưu và tiếp tục**. Thay đổi áp dụng cho cả phòng.
4. File đã lọc sai trước đó không tự đổi: khôi phục bản gốc trong thư mục sao lưu rồi lọc lại.

![Sửa bộ luật đã chọn nhầm](images/g04_filter_config.png)

### Thêm hoặc sửa luật lọc BOM

1. Mở **Quản lý Bộ lọc BOM PLM** (`Ctrl+B`) và chọn dòng máy ở cột trái.
2. Dễ nhất: bấm **Xem / Sửa Trên Cây BOM** rồi bấm vào từng cụm để chọn giữ, cắt linh kiện con hoặc bỏ cả cụm.
3. Đã biết tên cụm thì bấm **Thêm Quy Tắc** và điền tên.
4. Luật dùng chung cả phòng, nên báo mọi người khi sửa. File đã lọc trước đó không tự đổi.

![Thêm hoặc sửa luật lọc BOM](images/g34_visual_builder_edit_tree.png)

### Lọc file PLM đã có sẵn

1. Mở **Áp dụng bộ lọc cho file có sẵn** (`Ctrl+Shift+B`).
2. Bấm **Duyệt Tìm** và chọn thư mục chứa file `PLM_...`.
3. Xem cột dòng máy: sai dòng nào thì chọn lại ngay trên dòng đó.
4. Bấm **Bắt Đầu Lọc BOM**. Kết quả giống hệt lọc liền mạch khi tải.

![Lọc file PLM đã có sẵn](images/g07_standalone_after.png)

### Xem ai chưa xong và gom dữ liệu

1. Ở Bước 3, bấm **Quét trạng thái ngay**.
2. Mọi người đều `OK` thì bấm **TỔNG HỢP DỮ LIỆU THÀNH VIÊN**.
3. Mới xong một phần thì bấm **Tổng hợp máy chỉ định / đã OK** và chọn các máy đã đủ.

![Xem ai chưa xong và gom dữ liệu](images/e11_step3_all_ok.png)

### Tạo file BOM Tổng

1. Mở bước **4. So Sánh BOM Tổng & Báo Cáo**.
2. Làm một máy: bấm **Tạo** trên thẻ của máy đó.
3. Làm vài máy: bấm **Chọn chỉ định** và chọn máy.
4. Làm hết dự án: bấm **Tổng hợp Toàn Bộ**.

![Tạo file BOM Tổng](images/e14_step4_generated.png)

### Cập nhật PLM, R3 mới cho 20–30 BOM một lần

1. Đặt file `PLM_...` và `R3_...` mới cạnh file `BOM_...` trong từng thư mục mã máy. Tải bằng chương trình thì file đã nằm đúng chỗ.
2. Mở **Cập nhật BOM mới (PLM & R3)** (`Ctrl+U`).
3. Bấm **Cập nhật nhiều BOM** và chọn thư mục cha chứa các mã máy.
4. BOM có file mới đã được tích sẵn. Muốn tích lại thì bấm **Chỉ chọn BOM có file mới**.
5. Đóng các file BOM đang mở trong Excel rồi bấm **Cập nhật N BOM đã chọn**.
6. Mỗi BOM mất khoảng 1 phút, bạn làm việc khác trong lúc chờ. Cột Trạng thái báo từng BOM. BOM lỗi không làm dừng BOM khác và vẫn được tích để bạn chạy lại.

![Cập nhật PLM, R3 mới cho 20–30 BOM một lần](images/g42_bom_batch_update.png)

### Đưa file nguồn ra ngoài để sửa lại

1. Ở Bước 4, tích vào các máy cần sửa.
2. Bấm **Hoàn tác file nguồn** và đọc danh sách file trước khi đồng ý.
3. Sửa xong, bấm **Tạo** để tạo lại BOM.

![Đưa file nguồn ra ngoài để sửa lại](images/g37_bom_undo_preview.png)

### Đánh giá JIG và thay đổi 4M

1. Ở Bước 4, phần 4.2, chọn dòng máy rồi bấm **Nạp JIG từ Master**.
2. Có thay đổi 4M thì tích ô phát sinh 4M, rồi chọn kết quả `OK`, `NG` hoặc chờ xác nhận.
3. Điền tên người xác nhận và ngày trước khi gửi quản lý.

![Đánh giá JIG và thay đổi 4M](images/g40_step4_email_2tier.png)

### Gửi báo cáo cho quản lý

1. Ở Bước 4, bấm **Gửi Mail Nhờ Quản Lý Check BOM**.
2. Bấm **Mở trong Microsoft Outlook**, đọc lại rồi mới gửi.
3. Người nhận không thấy thư: mở **Cấu hình hệ thống**, thẻ Email, bỏ tích Chế độ Thử nghiệm.

![Gửi báo cáo cho quản lý](images/g40_step4_email_2tier.png)

**Ai cũng cần**

### Tìm linh kiện lệch và người cần sửa

1. Mở **Xem Nhanh Sai Khác CTTT_Total** (`Ctrl+Shift+V`). Không cần mở Excel.
2. Ở thẻ **Sai Khác Theo Linh Kiện**, bấm vào một mã: bên dưới hiện ai đã nhập và mã đó nằm ở cụm nào.
3. Thẻ **Thống Kê Thành Viên Thừa / Thiếu** gom lỗi theo từng người.
4. Bấm **Chép Tin Nhắn Nhắc** rồi dán vào Teams hoặc email cho người đó.

![Tìm linh kiện lệch và người cần sửa](images/g32_cttt_quick_view_parts.png)

### Hiểu OK, NG và #N/A

1. `OK`: số lượng CTTT bằng số lượng trên R3 hoặc PLM.
2. `NG`: có mã đó nhưng số lượng khác. Lớn hơn là nhập thừa, nhỏ hơn là nhập thiếu.
3. `#N/A`: không tìm thấy mã đó trên R3 hoặc PLM. Kiểm tra gõ sai mã trước, rồi mới nghĩ tới BOM thiếu.
4. Màn hình xem nhanh và Excel khác nhau: thường do bảng Pivot trong Excel chưa làm mới. Trong Excel, chọn Data > Refresh All.
5. Mã có dấu `*` ở cuối: Excel có thể báo `OK` nhầm vì hiểu `*` là “bất kỳ ký tự nào”. Hãy xóa dấu `*`.

![Hiểu OK, NG và #N/A](images/g14_excel_cttt_total.png)

### Ghi lý do chênh lệch vào Cột K

1. Mở **Xem Nhanh Sai Khác CTTT_Total**.
2. Tích **Chưa giải thích (K trống)** để chỉ còn các dòng cần ghi.
3. Nhấp đúp ô Giải thích (K) và gõ lý do.
4. Bấm **Lưu Cột K vào BOM**.

![Ghi lý do chênh lệch vào Cột K](images/g33_cttt_quick_view_members.png)

### So sánh Rev List của thiết kế với R3

1. Mở **Nhập & So Sánh Rev List (DMT/PMT vs R3)** (`Ctrl+Shift+R`).
2. Bấm **Chọn File BOM**.
3. Bấm **Chọn File Rev List**. Cột đang dùng để so có dấu `★`.
4. Bấm **Nạp Sheet 'Rev_List' vào BOM Này** để lưu kết quả vào file BOM.

![So sánh Rev List của thiết kế với R3](images/g35_rev_list_compare.png)

### File tạo ra nằm ở đâu?

1. Mỗi mã máy có một thư mục. File đang dùng nằm ngay trong đó: `BOM_...`, `PLM_...`, `R3_...`.
2. `phutrach`: file của từng người sau khi đã tạo BOM Tổng.
3. `capnhat\old`: PLM, R3 và BOM cũ sau mỗi lần cập nhật.
4. `backupTC14full` và `backup_before_..._filter`: bản PLM đầy đủ trước khi lọc.
5. Ở Bước 4, bấm **Thư mục** trên thẻ máy để mở đúng thư mục.

### Báo file đang bị khóa hoặc không lưu được

1. Đóng file đó trong Excel trên máy bạn rồi thử lại.
2. Vẫn báo khóa: có người khác trong phòng đang mở. Nhờ họ đóng lại.
3. Chỉ cần xem kết quả thì dùng **Xem Nhanh Sai Khác CTTT_Total** (`Ctrl+Shift+V`), không làm khóa file.

### Đổi ngôn ngữ, nền sáng hoặc tối

1. Mở menu **Ngôn ngữ** và chọn ngôn ngữ. Màn hình đổi ngay.
2. Bấm nút **Giao diện: Sáng [Ctrl+T]** trên thanh công cụ để đổi nền. Tên nút cho biết nền đang dùng.

### Cập nhật chương trình

1. Mở menu Trợ giúp, bấm **Kiểm tra cập nhật**.
2. Có bản mới thì đồng ý cập nhật. Chương trình tự mở lại, dữ liệu dự án giữ nguyên.

![Cập nhật chương trình](images/g27_software_update.png)

### Báo lỗi khi chương trình bị treo hoặc sai

1. Mở **Nhật ký hoạt động** (`Ctrl+L`) xem chương trình đang làm gì. File trên NAS lớn có thể mất vài chục giây.
2. Vẫn lỗi thì mở menu Trợ giúp, bấm **Gửi nhật ký chẩn đoán lỗi về Server (00_KDTVN Common)**.
3. Nhắn người phụ trách: mã máy, bước đang làm và giờ xảy ra lỗi.

<!-- GUIDE_TOPICS:END -->

Phần còn lại là tài liệu tra cứu chi tiết từng màn hình.

## 1. Cài đặt và cập nhật

Máy tính của bạn chỉ cần cài sẵn Microsoft Excel, kết nối mạng nội bộ công ty và có Outlook (nếu cần gửi email báo cáo). Riêng Trưởng nhóm khi dùng tính năng tải tự động cần thêm tài khoản Teamcenter (TC24) và phần mềm SAP GUI đã đăng nhập được trên máy.

### 1.1 Cài đặt lần đầu

Mở thư mục mạng chung của phòng và chạy file cài đặt theo đường dẫn sau:

```
\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\SSBOM_Manager_Setup_1.3.1.exe
```

Làm theo các bước bấm **Next** cho tới khi hoàn tất (không cần quyền quản trị máy tính). Sau khi cài xong, mở phần mềm từ biểu tượng ngoài màn hình chính. Bạn sẽ thấy số phiên bản `v1.3.1` ở góc dưới bên phải cửa sổ.

### 1.2 Cập nhật phiên bản mới

Mỗi khi có bản mới trên thư mục mạng chung của phòng, phần mềm sẽ tự báo một cửa sổ thông báo khi bạn mở ứng dụng.

1. Bấm **Tải & Cập Nhật Ngay** để phần mềm tự tải phần cập nhật và tự mở lại sau khi cài xong.
2. Nếu đang bận xử lý dở việc, bạn bấm **Để sau**. Phần mềm sẽ tự tải sẵn ở chế độ chạy ngầm để áp dụng vào lần mở sau.
3. Bạn cũng có thể tự kiểm tra bản mới bất kỳ lúc nào qua menu **Trợ giúp > Kiểm tra cập nhật...**.

![Cửa sổ thông báo có phiên bản phần mềm mới trên mạng nội bộ](images/g27_software_update.png)

## 2. Làm quen màn hình và cấu hình

### 2.1 Màn hình chính và phím tắt

Cửa sổ chính chia thành 3 khu vực rõ ràng:

- Hàng trên cùng là thanh menu (**Hệ thống**, **Không gian làm việc**, **Ngôn ngữ**, **Trợ giúp**) và thanh nút mở nhanh các công cụ thường dùng.
- Giữa màn hình là 2 thẻ làm việc chính: **Trưởng Nhóm** (gồm 4 bước từ Bước 1 đến Bước 4) và **Thành Viên Công Đoạn**.
- Thanh đáy dưới cùng hiển thị nút **Nhật ký** (`Ctrl+L`) để xem lại tiến trình phần mềm vừa chạy, trạng thái kết nối TC24 / SAP R3 và số phiên bản `v1.3.1`.

Khi phần mềm gặp lỗi bất thường, bạn vào menu **Trợ giúp > Gửi nhật ký chẩn đoán lỗi về Server (00_KDTVN Common)** để gửi ngay thông tin lỗi cho người phụ trách kỹ thuật kiểm tra.

| Phím tắt | Chức năng mở nhanh |
|---|---|
| `F1` | Mở sổ tay hướng dẫn sử dụng này |
| `Ctrl+D` | Tải BOM tự động từ PLM Teamcenter hoặc SAP R3 |
| `Ctrl+B` | Mở bảng Quản lý Bộ lọc BOM PLM (`BolocBom`) |
| `Ctrl+Shift+B` | Lọc lại file Excel PLM có sẵn trên máy tính |
| `Ctrl+U` | Cập nhật file PLM / SAP R3 mới vào file BOM đang có |
| `Ctrl+Shift+V` | Xem nhanh sai khác số lượng `CTTT_Total` và ghi giải thích Cột K |
| `Ctrl+Shift+R` | Nhập và so sánh Design Rev List (DMT/PMT) với SAP R3 |
| `Ctrl+T` | Đổi nhanh giữa giao diện Sáng và giao diện Tối |
| `Ctrl+L` | Ẩn hoặc hiện khung Nhật ký hoạt động ở cạnh dưới |
| `Ctrl+,` | Mở cửa sổ Cấu hình hệ thống |

### 2.2 Đổi ngôn ngữ và giao diện Sáng / Tối

Phần mềm hỗ trợ 3 ngôn ngữ **Tiếng Việt**, **日本語** và **中文**. Bạn chỉ cần chọn ngôn ngữ ở ô góc phải thanh công cụ hoặc menu **Ngôn ngữ**, toàn bộ chữ trên màn hình sẽ đổi ngay lập tức mà không cần tắt phần mềm mở lại. Nhấn `Ctrl+T` để đổi giữa giao diện Sáng và giao diện Tối theo thói quen làm việc.

![Giao diện chính khi chuyển sang Tiếng Nhật](images/g28_i18n_ja.png)

![Cửa sổ Cấu hình hệ thống bằng Tiếng Nhật](images/g30_settings_ja.png)

![Giao diện chính khi chuyển sang Tiếng Trung](images/g29_i18n_zh.png)

![Cửa sổ Cấu hình hệ thống bằng Tiếng Trung](images/g31_settings_zh.png)

![Bước 1 ở chế độ Giao diện Tối](images/g25_dark_step1.png)

![Bước 4 ở chế độ Giao diện Tối](images/g26_dark_step4.png)

### 2.3 Cấu hình hệ thống cho Trưởng nhóm

Vào menu **Hệ thống > Cấu hình hệ thống** (`Ctrl+,`). Nếu bạn chỉ là Thành viên công đoạn thì không cần chỉnh các mục này. Nếu bạn là Trưởng nhóm, hãy chú ý 5 thẻ sau:

1. **Thẻ PLM Teamcenter (TC24):** Điền tên đăng nhập và mật khẩu Teamcenter cá nhân của bạn (mật khẩu được mã hóa riêng trên máy tính của bạn). Địa chỉ trang web Teamcenter đã đặt sẵn mặc định. Bạn nên giữ nguyên tùy chọn **Chạy ẩn cửa sổ trình duyệt** nếu không muốn trình duyệt bật lên che màn hình khi đang tải BOM.

![Cấu hình tài khoản PLM Teamcenter (TC24)](images/g20_settings_tc24.png)

2. **Thẻ SAP R3:** Chọn sẵn cấu hình nhà máy (**Việt Nam Plant 2200** hoặc **Trung Quốc Plant 2100**) rồi điền tài khoản SAP của bạn. Bạn có thể bấm **Kiểm tra kết nối SAP GUI** để thử ngay trước khi tải hàng loạt.

![Cấu hình kết nối và tài khoản SAP R3](images/g21_settings_sap.png)

3. **Thẻ Đường dẫn & Dữ liệu chung:** Đường dẫn dữ liệu dùng chung của phòng (danh sách nhân sự, quy tắc lọc BOM) và thư mục cập nhật phần mềm đã cài sẵn mặc định, không cần thay đổi. Bạn chỉ cần kiểm tra mục thư mục làm việc mặc định nếu muốn đổi nơi lưu dự án.

![Cấu hình đường dẫn làm việc và dữ liệu dùng chung trên ổ mạng](images/g22_settings_paths.png)

4. **Thẻ Giao diện & Ngôn ngữ:** Chọn ngôn ngữ mặc định và giao diện Sáng / Tối / Theo Windows. Thay đổi áp dụng ngay sau khi bấm Lưu.

![Cấu hình giao diện Sáng / Tối và ngôn ngữ hiển thị](images/g23_settings_theme.png)

5. **Thẻ Email Outlook:** Điền chữ ký email của bạn nếu muốn.

> **Lưu ý quan trọng:** Ô **Chế độ Thử nghiệm** dùng để thử gửi email về duy nhất một địa chỉ nhận thử nghiệm. Khi làm việc thật cần gửi thư cho đồng nghiệp và Quản lý, bạn nhớ **bỏ tích** ô này trước khi gửi.

![Cấu hình gửi email Outlook và Chế độ Thử nghiệm](images/g24_settings_email.png)

## 3. Hướng dẫn cho Thành viên công đoạn

Nếu bạn là kỹ sư phụ trách công đoạn cần nhập danh sách linh kiện CTTT, bạn mở phần mềm và chuyển sang thẻ **Thành Viên Công Đoạn**. Quy trình chỉ gồm 3 bước gọn gàng.

### 3.1 Mở file phân công và nhập CTTT

1. Bấm **Mở file phân công...** (hoặc **Chọn thư mục máy...**) rồi chọn file Excel có tên của bạn trong thư mục mã máy mà Trưởng nhóm đã tạo (ví dụ `Nguyet_mecha1.1.xlsm`).
2. Nếu trạng thái trên màn hình đang báo **CHƯA HOÀN THÀNH (Q2 TRỐNG)** thì bạn có thể nhập ngay. Nếu file đã từng xác nhận trước đó và đang bị khóa không cho sửa, bạn bấm **Mở khóa chỉnh sửa file** để mở lại.
3. Ngay trên thanh thông tin phân công có sẵn các nút hỗ trợ để bạn tự kiểm tra khi cần: **Nạp PLM & R3 đối chiếu...**, **Cập nhật BOM (PLM/R3)...**, **Xem Nhanh Sai Khác CTTT** và **So Sánh Rev List**.
4. Tại thẻ **1. Linh kiện CTTT (A:N)**, bạn chọn 1 trong 3 cách nhập tiện nhất cho mình:
   - Bấm **Thêm dòng** để gõ từng dòng trực tiếp.
   - Bấm **Nhập từ Excel/CSV...** để nạp từ file bảng tính có sẵn.
   - Bôi đen và copy danh sách từ file Excel của bạn, sau đó bấm **Dán Clipboard** để dán thẳng vào bảng.

![Màn hình Thành Viên Công Đoạn sau khi nhập danh sách linh kiện CTTT](images/e07_member_entered.png)

### 3.2 Nhập MSI 35 Unit và nhãn LCP 7980 / 7990

Nếu công đoạn của bạn có quản lý MSI hoặc tem nhãn, chuyển sang 2 thẻ kế bên:

- Thẻ **2. Quản lý MSI (35 Unit):** Chọn dòng Unit cần sửa trên bảng, điền mã Barcode và 3 ký tự cố định MSI ở khung phía dưới rồi bấm **Cập nhật vào bảng MSI**.
- Thẻ **3. Nhãn LCP 7980 / 7990:** Bấm **Thêm dòng nhãn** để khai báo mã nhãn LCP 7980, nhãn cao áp 7990, vị trí dán trên trang CTTT và quy cách kiểm tra.

![Thẻ Quản lý MSI 35 Unit và Thẻ Nhãn LCP 7980/7990 trên màn hình Thành viên](images/g38_member_msi_label.png)

### 3.3 Tự kiểm tra sơ bộ và xác nhận hoàn thành

1. Bấm **Kiểm tra Sơ bộ (Self-Check PLM & R3)** để phần mềm đối chiếu nhanh các linh kiện bạn vừa nhập với file PLM và R3 của mã máy đó. Nếu một linh kiện dùng chung cho nhiều công đoạn (ví dụ ốc vít có tổng 10 con trên cả máy nhưng công đoạn của bạn chỉ dùng 2 con), bảng sẽ báo tạm là `NG` để bạn để ý; phần mềm sẽ cộng dồn đầy đủ lại khi Trưởng nhóm gộp tất cả các kỹ sư ở Bước 4.

![Kết quả sau khi bấm Kiểm tra Sơ bộ trên màn hình Thành viên](images/e08_member_selfcheck.png)

2. Sau khi rà soát xong, bấm **Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)**. Phần mềm tự ghi chữ `OK` vào ô `Q2` trên sheet `CTTT` và lưu file lại. Từ lúc này, màn hình của Trưởng nhóm sẽ thấy tên bạn chuyển sang màu xanh đã hoàn thành.

![Trạng thái Đã Hoàn Thành sau khi xác nhận đóng dấu Q2 = OK](images/e09_member_submitted.png)

> **Lưu ý:** Sau khi bấm xác nhận, nếu phát hiện nhập sót và cần sửa lại (khi Trưởng nhóm chưa gộp BOM Tổng), bạn chỉ cần bấm **Mở khóa chỉnh sửa file**, sửa lại bảng rồi bấm xác nhận lại là được.

## 4. Trưởng nhóm: Lập dự án và Nguồn BOM

Ở thẻ **Trưởng Nhóm**, công việc đi theo 4 bước được đánh số rõ trên thanh điều hướng đầu màn hình. Bạn có thể bấm chuyển tự do giữa Bước 1, 2, 3, 4; màn hình sẽ phản hồi ngay và tự quét dữ liệu chạy ngầm nên không bị đơ kể cả khi làm dự án lớn 22 đến 50 mã máy trên thư mục mạng chung.

### 4.1 Bước 1: Lập dự án và mở lại việc làm dở

**Khi tạo dự án mới:**

1. Chọn **Model máy** (ví dụ `Leo`), chọn **Giai đoạn** (`MP`, `PP`, `DMT` hoặc `PMT`) và chọn **Thư mục gốc** nơi chứa các mã máy.
2. Tại bảng **1.2 Danh sách Mã Máy / Hướng Xuất**, bấm **+ Thêm mã** hoặc **Nhập danh sách** để dán một loạt mã máy từ Excel. Một dự án có thể chứa nhiều loại máy cùng dòng (ví dụ `T10C213NL1` thuộc *LeoPRT* và `T10C2D3NL1` thuộc *LeoMFP*); nếu mã nào tạm chưa làm, tích vào ô **Bỏ qua (X)** của dòng đó.
3. Tại bảng **1.3 Phân công Phụ Trách Công Đoạn**, tích chọn các kỹ sư tham gia. Phần mềm tự lọc những người phụ trách đúng dòng máy đã chọn và cho phép đổi công đoạn (Sub-Unit) trực tiếp trên từng dòng.
4. Bấm **Khởi Tạo Thư Mục & Phân Công**. Phần mềm tự tạo thư mục cho từng mã máy và sinh sẵn các file `.xlsm` mang tên từng kỹ sư để mọi người vào nhập liệu.

![Bước 1: Thiết lập Model, giai đoạn, danh sách mã máy và chọn kỹ sư phụ trách](images/e01_step1_setup.png)

![Bước 1: Thư mục mã máy và file phân công kỹ sư đã được khởi tạo xong](images/e02_step1_created.png)

**Khi mở lại dự án đang làm dở từ hôm trước:**

- Nếu thư mục gốc đã có sẵn các mã máy làm dở, một thanh thông báo màu xanh sẽ tự hiện ngay đầu Bước 1 kèm nút **Tiếp tục ngay** để bạn nhảy thẳng tới đúng bước đang làm dở mà không tạo đè file của kỹ sư.
- Bạn cũng có thể bấm **Mở Dự Án Đang Làm Dở...** để xem danh sách các dự án đang có, chọn một thư mục mã máy đơn lẻ hoặc chọn cả thư mục cha chứa 20 đến 50 mã máy trên ổ mạng chung. Cửa sổ hỗ trợ tìm kiếm nhanh, ẩn thư mục sao lưu cũ và nút dọn thư mục nháp dư thừa.

![Cửa sổ Mở Dự Án Đang Làm Dở để tiếp tục ngay đúng bước đang dừng](images/g36_resume_project.png)

### 4.2 Quản lý Model, Nhân sự, PCD và Mail giao việc

Ngay trên Bước 1 có 4 nút hỗ trợ dùng chung cho cả phòng PE:

- **Quản lý Model & Mã máy...:** Thêm dòng máy mới, bổ sung mã nhận diện 4 ký tự cho từng model và quản lý danh sách địa chỉ email theo từng phòng ban. Bấm **Tải lại từ điển** khi có đồng nghiệp vừa cập nhật file danh mục chung trên mạng.

![Cửa sổ Quản lý Model, mã nhận diện máy và nhóm email](images/g16_model_manager.png)

- **Quản lý nhân sự...:** Thêm, sửa hoặc lọc danh sách nhân sự PE dùng chung cho cả phòng. Bạn có thể sửa nhanh nhiều dòng liên tiếp (các dòng đã sửa đổi màu vàng) rồi bấm **Lưu tất cả thay đổi** một lần duy nhất. Bạn cũng có thể dùng nút **Nạp DS từ Excel** nếu cần nhập danh sách từ file bảng tính có sẵn.

![Cửa sổ Quản lý nhân sự dùng chung hỗ trợ sửa nhiều dòng cùng lúc](images/g15_roster.png)

- **Quét Kế Hoạch PCD:** Chọn file lịch xuất hàng PCD để phần mềm đọc ra danh sách mã máy sắp chạy và đưa nhanh vào Bước 1.

![Cửa sổ Quét Kế Hoạch PCD lấy danh sách mã máy](images/g17_pcd_scan.png)

- **Gửi Mail Phụ Trách:** Mở khung soạn thư Outlook đã điền sẵn người nhận, tiêu đề và đường dẫn thư mục chứa file phân công. Khung soạn thư có thanh chỉnh chữ đậm, nghiêng, gạch chân, màu chữ và bảng giống Word/Outlook. Bấm **Mở trong Outlook** để xem lại lần cuối trước khi gửi.

![Cửa sổ xem trước và chỉnh sửa email gửi phân công cho phụ trách](images/g18_mail_assign.png)

### 4.3 Bước 2: Tải hoặc nạp file PLM và SAP R3

Chuyển sang thẻ **2. Tải & Xử Lý Nguồn BOM**. Bảng trạng thái sẽ tự kiểm tra xem mã máy nào đã có đủ file PLM, file SAP R3 và đã lọc BOM hay chưa.

![Bước 2: Bảng trạng thái trước khi tải hoặc nạp file PLM và SAP R3](images/e03_step2_before.png)

**Cách 1: Tải tự động từ Teamcenter (PLM) và SAP R3**

Bấm **Tải BOM Tự Động (PLM TC24 / SAP R3)** (hoặc phím `Ctrl+D`).

- Tại thẻ **Tải BOM từ PLM Teamcenter**, nhập hoặc giữ nguyên danh sách mã máy và ngày hiệu lực, chọn cách lọc theo dòng máy rồi bấm tải. Với các dòng máy Iris có cụm Second Source (`3V...`), phần mềm tự lấy đủ các cụm phụ và ghép sẵn vào file BOM, không làm chậm các dòng máy khác.
- Tại thẻ **Tải BOM từ SAP R3**, chọn nhà máy và bấm tải. File tải về tự động đi vào đúng thư mục của từng mã máy.
- Nếu trước đó bạn tải rời nhiều file về một thư mục chung, mở thẻ **Quét & Đồng Bộ File BOM** để phần mềm tự nhận diện và xếp vào đúng thư mục từng máy.

- Dòng máy chưa có bộ luật cùng tên (ví dụ `Iris2024print`, `VIRGO2`): phần mềm hỏi bạn chọn bộ luật **một lần duy nhất** rồi nhớ cho cả phòng. Phần mềm không tự đoán. Xem hoặc sửa lựa chọn ở nút **Bộ luật theo dòng máy…** trong màn hình Quản lý Bộ lọc BOM PLM.
- Tải rồi lọc luôn hay tải xong mới lọc riêng đều cho cùng một kết quả. Phần tóm tắt cuối lượt tải ghi rõ mã nào chưa được lọc, lý do và đường dẫn đã lưu file.

![Cửa sổ tải BOM tự động từ PLM Teamcenter (TC24)](images/g01_plm_download_tc24.png)

![Cửa sổ tải BOM tự động từ SAP R3](images/g02_plm_download_sap.png)

![Thẻ Quét và Đồng Bộ File BOM để xếp file vào đúng thư mục từng máy](images/g03_bom_scan.png)

**Cách 2: Nạp file có sẵn trên máy tính rồi lọc BOM**

1. Nếu bạn đã có sẵn file `PLM_*.xlsx` và `R3_*.xls` trên máy, bấm **Nạp Tệp Sẵn Có Từ Ổ Đĩa** để chọn file. Phần mềm tự xếp vào đúng thư mục máy và đổi trạng thái sang sẵn sàng.

![Bước 2: Đã nạp đủ file PLM và R3 cho các mã máy](images/e04_step2_imported.png)

2. Bấm **Lọc BOM TC24 Level 1..6 & Sao Lưu**. Phần mềm tự cất một bản gốc vào thư mục `backupTC14full` trước khi cắt bớt các linh kiện con theo quy tắc của dòng máy đó (ví dụ dòng Leo cắt từ 2.217 dòng xuống còn 939 dòng đúng phạm vi kiểm tra).

![Bước 2: Trạng thái sau khi chạy lọc BOM Level 1..6 hoàn tất](images/e05_step2_filtered.png)

### 4.4 Cài đặt và sửa bộ lọc BOM PLM

Bấm **Quản lý Bộ lọc BOM PLM** (`Ctrl+B`) hoặc nút **Cấu Hình Bộ Lọc BOM** ở Bước 2:

- Cột bên trái liệt kê toàn bộ dòng máy kèm số lượng quy tắc lọc. Những dòng máy có biểu tượng cây xanh `🌳` nghĩa là đã lưu sẵn cây BOM mẫu trên ổ mạng chung.
- Cột bên phải hiển thị các quy tắc lọc hiện tại (cắt con hay giữ lại, khớp theo tên cụm hay khớp chính xác toàn bộ tên). Mọi thay đổi lưu lại sẽ tự đồng bộ cho cả phòng cùng dùng.

![Cửa sổ Quản lý Bộ lọc BOM PLM theo từng dòng máy](images/g04_filter_config.png)

**Xem và sửa quy tắc ngay trên cây BOM trực quan:**

Bấm **Xem / Sửa Trên Cây BOM...** (hoặc nút **Tạo Lọc Trực Quan** ở Bước 2):

1. Nếu dòng máy đã có biểu tượng `🌳`, cây phân cấp linh kiện mở lên ngay mà bạn không cần chọn lại file Excel. (Với dòng máy mới chưa có mẫu, chỉ cần nạp file BOM đầy đủ một lần đầu tiên.)
2. Bấm vào từng cụm để đổi giữa giữ nguyên, cắt linh kiện con hoặc bỏ cả cụm. Bạn có thể bật ô **Chỉ xem cụm bị áp quy tắc** để rà nhanh, hoặc mở thẻ **Quy Tắc Chưa Khớp** để dọn các quy tắc thừa không có trên máy hiện tại.
3. Bấm **Lưu Vào Bộ Lọc Của Model** để lưu lại đúng phần bạn vừa chỉnh.

![Cửa sổ xem và sửa quy tắc lọc trực tiếp trên cây BOM phân cấp](images/g34_visual_builder_edit_tree.png)

**Lọc lại file PLM có sẵn không cần tải lại:**

Khi cần chạy lọc lại một hoặc nhiều file `PLM_*.xlsx` đã lưu sẵn trên máy tính, bấm **Áp dụng bộ lọc cho file có sẵn...** (`Ctrl+Shift+B`), chọn file và chọn đúng Model. Phần mềm tự tạo bản sao lưu trong thư mục `backup_before_filter` trước khi ghi kết quả lọc mới.

![Cửa sổ lọc lại file PLM có sẵn: Trước khi chạy lọc](images/g06_standalone_before.png)

![Cửa sổ lọc lại file PLM có sẵn: Sau khi hoàn tất cắt gọn linh kiện con](images/g07_standalone_after.png)

## 5. Trưởng nhóm: Tổng hợp, Đối chiếu và Báo cáo

### 5.1 Bước 3: Theo dõi tiến độ và gom CTTT

Chuyển sang thẻ **3. Theo dõi tổng hợp file của phụ trách**:

- Bấm **Quét trạng thái ngay** để kiểm tra ai đã xác nhận `Q2 = OK` và ai còn thiếu. Thanh tiến độ mỏng sẽ chạy ngầm để màn hình không bị đứng khi quét dự án nhiều máy. Bạn có thể bật **Tự động quét mỗi 15 giây** để theo dõi liên tục, hoặc bấm **Đồng bộ DS Phụ trách** nếu vừa thêm hay bớt người ở Bước 1.
- Khi 100% file đã đạt `OK`, nút **TỔNG HỢP DỮ LIỆU THÀNH VIÊN** sẽ sáng lên màu xanh. Bấm vào để gom toàn bộ dữ liệu của dự án trong một lần.
- **Trường hợp mới có một phần số máy xong (dự án nhiều máy):** Thanh trạng thái sẽ báo rõ bao nhiêu máy đã đủ 100% OK (ví dụ `15/22 máy đã đủ 100% OK`). Bạn bấm **Tổng hợp máy chỉ định / đã OK** để chọn đúng các máy đã sẵn sàng và chuyển ngay sang Bước 4 mà không phải chờ cả 22 máy xong hết. Nếu có kỹ sư đã nhập đủ hàng trăm dòng dữ liệu nhưng quên bấm đóng dấu `OK` ở ô `Q2`, cửa sổ xác nhận sẽ liệt kê rõ tên người đó cùng số dòng dữ liệu hiện có để bạn chủ động cho phép tổng hợp luôn.

![Bước 3: Toàn bộ kỹ sư đã hoàn thành Q2 = OK, sẵn sàng tổng hợp dữ liệu](images/e11_step3_all_ok.png)

### 5.2 Bước 4: Tạo BOM Tổng chỉ định hoặc toàn bộ

Chuyển sang thẻ **4. So Sánh BOM Tổng & Báo Cáo**. Khu vực **4.1** hiển thị bảng trạng thái 2 cột: bên trái là danh sách **Chưa có BOM Tổng**, bên phải là **Đã có BOM Tổng**. Mỗi thẻ mã máy hiển thị rõ tình trạng đủ file PLM / R3 / số kỹ sư, dung lượng file và các nút bấm nhanh (mở BOM, xem nhanh sai khác, mở thư mục máy, hoặc nút **Tạo** riêng cho đúng máy đó).

Bạn có thể chọn mẫu đầu ra là **Form chuẩn PE (form_ssbom.xlsm)** (mặc định, giữ đủ 11 cột `A..K`, các nút macro và bảng tổng hợp PivotTable quen thuộc; có thể bấm **Đổi mẫu...** nếu dùng file biểu mẫu riêng) hoặc **Form hiện đại (Python)** (file Excel gọn nhẹ không chứa macro).

Phần mềm giữ song song 2 chế độ tổng hợp để bạn chọn linh hoạt theo nhu cầu:

1. **Tổng hợp BOM chỉ định (1 máy hoặc vài máy cần làm gấp):**
   - Muốn chạy **1 máy duy nhất**: bấm thẳng nút **Tạo** trên thẻ máy đó, hoặc chọn tên máy ở ô **Mã máy đang xử lý** (không tích chọn ô nào trên bảng) rồi bấm **Tổng hợp BOM chỉ định (<Mã máy>)**.
   - Muốn chạy **một nhóm máy bất kỳ**: tích chọn từng thẻ trên bảng, hoặc bấm **Chọn chỉ định...** để mở bảng chọn nhanh (có ô tìm kiếm, nút lọc nhanh máy chưa có BOM, nút lọc máy đã đủ PLM+R3, và ô **dán trực tiếp danh sách mã máy từ Excel**). Sau đó bấm **Tổng hợp BOM chỉ định (K máy)**. Các máy không được chọn sẽ không bị đụng vào.
2. **Tổng hợp Toàn Bộ (chạy hết dự án trong 1 lần):**
   - Bấm nút **Tổng hợp Toàn Bộ (N máy)** nằm ngay bên cạnh. Nếu một số máy đã có file BOM Tổng trước đó, phần mềm sẽ hỏi bạn muốn **Ghi đè toàn bộ** hay **Chỉ tạo các máy chưa có BOM**.

Trong lúc chạy hàng loạt, mỗi máy hoàn tất sẽ tự chuyển thẻ từ cột Chưa có sang cột Đã có BOM Tổng ngay trên màn hình kèm thanh tiến độ. Nếu cần dừng giữa chừng, bấm **Dừng sau máy hiện tại** để phần mềm hoàn thành nốt máy đang chạy dở rồi dừng an toàn. Các file nguồn thô sau khi gộp sẽ tự xếp gọn vào thư mục `capnhat\old\` và `phutrach\` bên trong thư mục máy.

![Bước 4: Bảng trạng thái 2 cột khi có 1 máy đã tạo và 1 máy chờ tạo BOM Tổng](images/e13_step4_before.png)

![Bước 4: Cả 2 mã máy đã tạo xong file BOM Tổng ở cột bên phải](images/e14_step4_generated.png)

### 5.3 Đưa file nguồn ra ngoài để sửa (Hoàn tác)

Sau khi đã gộp BOM Tổng, nếu kỹ sư phát hiện nhập nhầm hoặc cần sửa lại file CTTT / PLM / R3, bạn không cần vào từng thư mục con copy thủ công:

1. Tích chọn một hoặc nhiều mã máy trên bảng trạng thái rồi bấm **Hoàn tác file nguồn** (hoặc bấm **Chọn thư mục ngoài Undo...** nếu muốn hoàn tác một thư mục dự án khác trên ổ mạng).
2. Cửa sổ xem trước liệt kê rõ bao nhiêu file phụ trách và file PLM/R3 sẽ được đưa ra ngoài thư mục gốc. Nếu có file Excel đang bị người khác mở chưa đóng, phần mềm sẽ cảnh báo và tạm khóa nút thực hiện để tránh mất dữ liệu.
3. Mặc định phần mềm sẽ cất file `BOM_<Mã_máy>.xlsm` cũ vào thư mục `capnhat\old\` để thẻ máy quay lại cột chờ tạo mới (bạn có thể bỏ chọn mục này nếu muốn giữ nguyên file BOM cũ ở ngoài). Các bản sao lưu cũ trong `capnhat\old\` luôn được giữ nguyên an toàn.

![Cửa sổ xem trước trước khi hoàn tác file nguồn BOM về thư mục gốc](images/g37_bom_undo_preview.png)

### 5.4 Xem nhanh sai khác số lượng và ghi Cột K

Khi cần kiểm tra nhanh chênh lệch số lượng giữa `CTTT`, `R3` và `PLM` mà không muốn mở file Excel nặng hoặc làm khóa file trên ổ mạng chung, bấm **Xem Nhanh Sai Khác CTTT_Total** (`Ctrl+Shift+V`) trên thanh công cụ, ở Bước 4, trên từng thẻ mã máy hoặc trên màn hình Thành viên.

- Hàng trên cùng có 6 ô thống kê bấm vào để lọc ngay: tổng linh kiện, số mã khớp `OK`, số mã lệch `NG`, nhập thừa, nhập thiếu và nhóm **Quên nhập (SL CTTT = 0)**.
- **Thẻ 1 (Theo linh kiện):** Bấm vào bất kỳ mã linh kiện bị lệch nào, nửa dưới màn hình sẽ hiện ngay những ai đã nhập mã đó ở `CTTT` (bên trái) và mã đó nằm ở cụm Unit nào trên `R3 / PLM` (bên phải) để đoán đúng người bị sót.

![Cửa sổ Xem Nhanh Sai Khác CTTT_Total: Thẻ danh sách linh kiện và chi tiết đối chiếu phía dưới](images/g32_cttt_quick_view_parts.png)

- **Thẻ 2 (Theo từng thành viên):** Tổng hợp số lỗi thừa, thiếu và quên nhập của từng kỹ sư. Bạn có thể bấm **Lọc sang Tab 1** để xem riêng lỗi của một người, hoặc bấm **Chép Tin Nhắn Nhắc** để copy sẵn danh sách lỗi gửi cho họ qua Teams/Email.
- **Ghi và lưu giải thích Cột K ngay trên phần mềm:** Nhấp đúp (hoặc nhấn `F2`) vào ô **Giải thích (K)** ở bất kỳ dòng nào của Thẻ 1 hoặc Thẻ 2, gõ lý do chênh lệch rồi bấm **Lưu Cột K**. Phần mềm tự mở ngầm Excel lưu thẳng vào file BOM mà không làm mất công thức hay định dạng (kể cả nội dung bắt đầu bằng dấu `+`, `-`, `=`). Bạn cũng có thể bấm **Xuất Excel Tóm Tắt** để lưu ra một file báo cáo riêng gửi quản lý.

![Cửa sổ Xem Nhanh Sai Khác CTTT_Total: Thẻ thống kê lỗi theo từng thành viên](images/g33_cttt_quick_view_members.png)

### 5.5 Nhập và so sánh Design Rev List với SAP R3

Trong giai đoạn thử nghiệm (`DMT`, `PMT`), khi thiết kế gửi bảng Design Rev List mới, bấm **Nhập & So Sánh Rev List** (`Ctrl+Shift+R`) để đối chiếu với Revision hiện tại trên SAP R3:

1. Chọn file Rev List của thiết kế (phần mềm tự đọc cả sheet `本体` và `梱包`, tương thích cả biểu mẫu mới lẫn biểu mẫu cũ của các dòng Virgo, Spica, Sirius).
2. Nếu bảng Rev List có nhiều cột mã máy, phần mềm tự khớp đúng cột mã máy đang xem (tự nhận diện tương ứng giữa mã sản xuất hàng loạt `110...` và mã thử nghiệm `T10...`). Bạn có thể chuyển đổi chuẩn so sánh giữa cột **本生産 Rev** (mặc định) và **先行組立 Rev**; cột đang dùng để so sánh sẽ được đánh dấu sao `★`.
3. Kiểm tra ngay số lượng mã `OK`, lệch/thiếu Rev (`NG`), chưa có trên R3 ngay trên màn hình.

![Cửa sổ nhập và so sánh Design Rev List với RevLev của SAP R3](images/g35_rev_list_compare.png)

4. Bấm **Nạp Sheet 'Rev_List' vào BOM Này** (hoặc **Nạp Hàng Loạt** cho nhiều file BOM cùng lúc). Phần mềm tự chèn thêm sheet `Rev_List` ngay sau sheet `R3` gồm đầy đủ 15 cột, có sẵn dòng thống kê tổng hợp trên đầu, tự tô màu `OK/NG` và tự kéo tên kỹ sư phụ trách ở Cột L (**Người Phụ Trách (CTTT)**) để lọc `NG` và giao việc kiểm tra ngay trong Excel.

![Sheet Rev_List trong Excel sau khi nạp kèm Cột L tự điền tên phụ trách CTTT](images/g39_excel_rev_list.png)

### 5.6 Cập nhật file PLM / R3 mới vào BOM Tổng

Khi thiết kế hoặc bộ phận quản lý sản xuất phát hành file PLM hay SAP R3 mới cho một máy đã tạo sẵn BOM Tổng, bấm **Cập nhật BOM mới (PLM & R3)** (`Ctrl+U`) hoặc 3 nút cập nhật nhanh ở Bước 4 (**Cập nhật PLM vào BOM**, **Cập nhật R3 vào BOM**, **Cập nhật cả PLM & R3**).

1. Phần mềm tự quét thư mục máy tìm file PLM/R3 mới nhất. Giữ nguyên tích chọn tự cất file cũ vào thư mục `capnhat\old\` rồi bấm chạy.
2. Toàn bộ cột giải thích (Cột O), người phụ trách (Cột P) và quản lý kiểm tra (Cột Q) mà nhóm đã mất công nhập trước đó sẽ được tự động chép giữ lại sang dữ liệu mới.
3. File BOM sau khi cập nhật sẽ tự lưu lại phiên bản cũ thành sheet `PLM_old` và `R3_old` để tiện đối chiếu khi cần, đồng thời tự làm mới lại các bảng tổng hợp PivotTable.

**Cập nhật 20–30 BOM một lần (từ v1.3.1):** bấm **Cập nhật nhiều BOM…** trong cửa sổ này, chọn thư mục cha rồi bấm chạy một lần. Phần mềm làm lần lượt từng BOM; BOM lỗi được ghi lại và không làm dừng các BOM khác. Hãy đóng các file BOM đang mở trong Excel trước khi chạy.

![Cửa sổ cập nhật BOM mới sau khi quét thư mục mã máy](images/g08_update_dialog_scanned.png)

![Tiến trình cập nhật đồng thời dữ liệu PLM và SAP R3 mới hoàn tất](images/g09_update_dialog_done.png)

![Thông báo hoàn tất cập nhật PLM và R3 vào file BOM Tổng](images/g10_msg_update_done.png)

### 5.7 Lọc nhanh dòng sai khác trong Excel

Sau khi tạo hoặc cập nhật file BOM Tổng, bấm nút **Lọc Bất Đồng Bộ (NG/#N/A)** ở Bước 4. Phần mềm tự ẩn toàn bộ các dòng đã khớp `OK` trên cả 3 sheet `CTTT`, `PLM` và `CTTT_Total`, chỉ để lộ các dòng sai khác hoặc thiếu linh kiện để bạn và quản lý mở Excel lên là kiểm tra được ngay.

![Thông báo kết quả số lượng dòng bất đồng bộ sau khi chạy lọc](images/g11_msg_filter_done.png)

![Sheet CTTT sau khi ẩn các dòng OK, chỉ giữ lại dòng NG và #N/A](images/g12_excel_cttt.png)

![Sheet PLM sau khi lọc giữ lại các linh kiện còn thiếu trong CTTT](images/g13_excel_plm.png)

![Sheet CTTT_Total sau khi lọc giữ lại các mã lệch số lượng giữa CTTT, R3 và PLM](images/g14_excel_cttt_total.png)

### 5.8 Đánh giá JIG, 4M và gửi email Outlook

Ở nửa dưới Bước 4 gồm 2 khu vực xếp theo đúng thứ tự thực hiện:

1. **Khu vực 4.2 (Đánh giá JIG và Thay đổi 4M):** Chọn đúng Model để bấm **Nạp JIG từ Master** nếu cần rà đồ gá liên quan. Tích chọn **Có phát sinh thay đổi 4M** (nếu có), chọn kết quả đánh giá (`OK`, `NG` hoặc `Chờ xác nhận`), điền tên người kiểm tra KTSX và ngày đánh giá.
2. **Khu vực 4.3 (Gửi Email 2 Tầng qua Outlook):**
   - **Thẻ Tầng 1 (Nhắc thành viên kiểm tra):** Tự soạn sẵn nội dung kèm 18 hạng mục kiểm tra chuẩn và đường dẫn thư mục chứa file BOM để nhắc kỹ sư rà lại các dòng `NG`.
   - **Thẻ Tầng 2 (Báo cáo Quản lý):** Tự điền sẵn thông tin dự án, trạng thái đánh giá và đường dẫn file BOM Tổng (bạn cũng có thể mở nhanh bằng nút **Gửi Mail Nhờ Quản Lý Check BOM...** ở phía trên).
   - Cả 2 khung soạn thư đều có nút phóng to toàn màn hình để dễ chỉnh sửa và nút **Mở trong Outlook** để xem lại lần cuối trước khi bấm gửi.

![Khu vực 4.2 JIG/4M và 4.3 Khung soạn Email 2 Tầng ở Bước 4](images/g40_step4_email_2tier.png)

![Cửa sổ xem trước email báo cáo Quản lý kiểm tra BOM](images/g19_mail_manager.png)

## 6. Xử lý nhanh các lỗi thường gặp

| Tình huống gặp phải | Nguyên nhân thường gặp | Cách xử lý nhanh |
|---|---|---|
| **Thành viên bấm Self-Check thấy báo `NG` dù mình nhập đúng** | Linh kiện đó (ví dụ ốc vít, dây rút) dùng chung cho nhiều công đoạn. File cá nhân chỉ có số lượng của riêng bạn nên nhỏ hơn tổng toàn máy trên PLM/R3. | Không cần sửa sai số lượng thật của mình. Khi Trưởng nhóm gộp tất cả kỹ sư ở Bước 4, phần mềm sẽ cộng tổng lại và tự chuyển về `OK`. |
| **Báo file đang bị khóa, không gom hoặc không Hoàn tác được** | Có người trong phòng (hoặc chính máy bạn) đang mở file Excel đó chưa đóng lại. | Nhờ người đang mở đóng file Excel đó rồi bấm thử lại. Mẹo: khi chỉ cần xem chênh lệch số lượng, hãy dùng **Xem Nhanh Sai Khác (`Ctrl+Shift+V`)** để không làm khóa file chung. |
| **Mở file phân công nhưng không gõ sửa được** | File đã được bấm xác nhận hoàn thành (`Q2 = OK`) từ trước. | Trên màn hình Thành viên, bấm nút **Mở khóa chỉnh sửa file**, sửa lại rồi bấm xác nhận hoàn thành lại. |
| **Một kỹ sư đã nhập xong CTTT nhưng Trưởng nhóm vẫn thấy báo Chưa hoàn thành** | Kỹ sư nhập xong nhưng quên bấm nút **Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)**, hoặc file mở trực tiếp bằng Excel mà chưa gõ chữ `OK` vào ô `Q2` sheet `CTTT`. | Nhờ kỹ sư mở lại bấm xác nhận. Nếu cần gộp gấp, Trưởng nhóm bấm **Tổng hợp máy chỉ định / đã OK** ở Bước 3, kiểm tra số dòng dữ liệu hiện có rồi xác nhận cho phép gộp luôn. |
| **Bấm gửi email nhưng đồng nghiệp hoặc Quản lý không nhận được** | Phần mềm đang bật **Chế độ Thử nghiệm** nên mọi email bị chuyển về địa chỉ thử nghiệm. | Vào **Hệ thống > Cấu hình hệ thống (`Ctrl+,`) > thẻ Email Outlook**, bỏ tích **Chế độ Thử nghiệm**, bấm Lưu rồi gửi lại. |
| **Mã máy mới không tự nhận đúng Model khi thêm ở Bước 1** | Mã 4 ký tự mới chưa được thêm vào danh mục chung của phòng. | Trưởng nhóm mở **Quản lý Model & Mã máy...** ở Bước 1 để bổ sung mã 4 ký tự vào đúng Model (hoặc bấm **Tải lại từ điển** nếu đã có người thêm trước đó). |
| **Phần mềm báo lỗi lạ hoặc treo khi tải TC24 / SAP R3** | Mất kết nối mạng nội bộ hoặc SAP GUI bị treo phiên đăng nhập. | Tắt SAP GUI mở lại rồi thử lại. Nếu vẫn lỗi, vào **Trợ giúp > Gửi nhật ký chẩn đoán lỗi về Server** để gửi thông tin lỗi cho bộ phận hỗ trợ. |

**Giải thích nhanh các từ viết tắt trên phần mềm:**

- **BolocBom:** Danh sách quy tắc lọc bỏ linh kiện con không cần đối chiếu khi tải BOM từ Teamcenter.
- **Q2 = OK:** Dấu xác nhận ở ô `Q2` trên sheet `CTTT` báo hiệu kỹ sư đã nhập xong phần việc của mình.
- **Cột K:** Cột giải thích lý do chênh lệch số lượng giữa `CTTT`, `R3` và `PLM` trên sheet `CTTT_Total`.
- **Second Source:** Các cụm linh kiện thay thế (thường có mã đầu `3V...` trên dòng máy Iris) cần tải ghép cùng BOM chính.
- **Chế độ Thử nghiệm:** Chế độ chạy thử không gửi email thật ra ngoài, dùng khi tập thao tác hoặc kiểm tra mẫu thư.
- **Hoàn tác (Undo):** Đưa lại file phụ trách và file PLM/R3 từ thư mục lưu trữ ra ngoài thư mục gốc của mã máy để chỉnh sửa lại.

## 7. Phụ lục: Ảnh minh họa và điểm mới

### 7.1 Ghi chú về dữ liệu trong ảnh chụp

Các ảnh chụp trong tài liệu này được lấy từ dữ liệu mẫu dòng máy **Leo** giai đoạn **DMT** (`T10C213NL1` thuộc *LeoPRT* và `T10C2D3NL1` thuộc *LeoMFP*), được sao chép riêng để minh họa nên hoàn toàn không ảnh hưởng tới dữ liệu làm việc thật trên thư mục mạng chung. Mọi tên tài khoản đăng nhập và địa chỉ email cá nhân trong ảnh đều đã được ẩn để bảo mật.

### 7.2 Các điểm mới đáng chú ý

- **Phiên bản v1.3.1:** Kết quả tải rồi lọc luôn giống hệt lọc riêng; hỏi bộ luật một lần cho dòng máy chưa có bộ luật cùng tên; cập nhật PLM/R3 cho nhiều BOM trong một lần bấm; có Nhân viên So sánh BOM chỉ từng nút ngay trên màn hình; ghi rõ đường dẫn file sau khi tải; chờ Excel khi Excel đang bận thay vì bỏ qua bước làm mới bảng Pivot.
- **Phiên bản v1.3.0:** Chạy quét ngầm toàn bộ khi mở dự án lớn (22 đến 50+ mã máy trên thư mục mạng chung), hết hẳn tình trạng đơ màn hình khi mở dự án làm dở hay chuyển qua lại giữa 4 bước; tách riêng 2 nút **Tổng hợp BOM chỉ định** (hỗ trợ chọn nhanh và dán danh sách từ Excel) và **Tổng hợp Toàn Bộ** ở Bước 4 kèm nút **Dừng sau máy hiện tại**; cho phép chốt CTTT theo từng máy ở Bước 3; bổ sung mã nhận diện mới cho dòng `VIRGO2`.
- **Phiên bản v1.2.7 đến v1.2.9:** Cải tiến tự nhận diện đúng Model đối với các mã cụm Unit/Kit (`FK Spica`, `LeoMFP`), chống lọc nhầm sang dòng máy khác, tự kết nối lại ổn định hơn với SAP R3 và bảo vệ an toàn khi file Excel đang có người mở.
- **Phiên bản v1.2.0 đến v1.2.6:** Bổ sung bảng trạng thái 2 cột ở Bước 4, tính năng **Hoàn tác file nguồn**, cửa sổ **Xem Nhanh Sai Khác `CTTT_Total`** có lưu thẳng Cột K, so sánh **Design Rev List** kèm Cột L tự điền tên phụ trách CTTT, xem và sửa bộ lọc ngay trên cây BOM mẫu dùng chung, tự tải cụm Second Source cho dòng máy Iris và cập nhật nhanh qua mạng công ty.
