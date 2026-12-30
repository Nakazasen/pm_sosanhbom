"""Step-by-step guide: one topic per job, one button per step, in Vietnamese, Japanese and Chinese.

Single source for the "do it step by step" part of docs/HUONG_DAN_SU_DUNG*.md and for docs/guide_topics.json, which
another program (such as an assistant answering "how do I...") can read. The layout follows AIOS_WorkLens
`guide_topics.py`, so topics can be moved there unchanged.

A step is (control, vi, ja, zh). `control` is the i18n key of the button on screen and `{}` is replaced by that
button's current label, so a renamed button never makes the guide wrong. `tests/unit/test_guide_topics.py` fails
when a step names a button that no longer exists.
"""

from __future__ import annotations

from functools import lru_cache
import json
from pathlib import Path
import re
import unicodedata
from typing import Any

LANGS = ("vi", "ja", "zh")
Step = tuple[str, str, str, str]


def _topic(tid: str, role: str, vi: str, ja: str, zh: str, keys: str, *steps: Step, image: str = "") -> dict[str, Any]:
    return {
        "id": tid,
        "role": role,
        "title": {"vi": vi, "ja": ja, "zh": zh},
        "keys": tuple(k.strip() for k in keys.split("|") if k.strip()),
        "steps": steps,
        "image": image,
    }


GUIDE_TOPICS: list[dict[str, Any]] = [
    # ---- Section members ------------------------------------------------------------------------------------
    _topic(
        "enter_cttt", "member", "Nhập linh kiện CTTT được giao", "担当のCTTT部品を入力する", "录入分配给我的CTTT零件",
        "nhap cttt|nhap linh kien|mo file phan cong|dan tu excel|bat dau tu dau|入力|部品|录入|零件",
        ("app.tab.member", "Mở thẻ **{}**.", "**{}**タブを開きます。", "打开**{}**标签页。"),
        ("member.btn_open_assignment", "Bấm **{}**, chọn file Excel mang tên bạn trong thư mục mã máy.",
         "**{}**を押し、機種コードのフォルダーから自分の名前のExcelを選びます。", "点击**{}**，在机型代码文件夹中选择带您名字的Excel。"),
        ("member.btn_paste_clipboard", "Copy danh sách trong Excel của bạn rồi bấm **{}**. Nhập tay cũng được.",
         "自分のExcelで一覧をコピーし、**{}**を押します。手入力もできます。", "在您的Excel中复制清单，然后点击**{}**。也可以手工录入。"),
        ("", "Số lượng chỉ ghi phần công đoạn của bạn. Mã linh kiện không để dấu cách hay dấu `*` thừa.",
         "数量は自分の工程の分だけ入れます。部品コードに余分な空白や `*` を入れないでください。", "数量只填写本工序的部分。零件代码不要带多余空格或 `*`。"),
        image="e07_member_entered.png",
    ),
    _topic(
        "msi_labels", "member", "Nhập MSI và nhãn 7980 / 7990", "MSIとラベル7980 / 7990を入力する", "录入MSI和7980 / 7990标签",
        "msi|nhan|label|barcode|7980|7990|ラベル|标签|条码",
        ("member.tab_msi", "Có MSI thì mở thẻ **{}** và bấm vào dòng Unit cần sửa.", "MSIがある場合は**{}**タブを開き、直すUnitの行を選びます。", "有MSI时打开**{}**标签页，点击要修改的Unit行。"),
        ("member.btn_apply_msi_edit", "Điền mã Barcode và 3 ký tự MSI ở khung bên dưới, rồi bấm **{}**.", "下の欄にバーコードとMSI 3文字を入れ、**{}**を押します。", "在下方填写条码和MSI 3字符，然后点击**{}**。"),
        ("member.tab_label", "Có nhãn thì mở thẻ **{}**.", "ラベルがある場合は**{}**タブを開きます。", "有标签时打开**{}**标签页。"),
        ("member.btn_add_label_row", "Bấm **{}**, điền mã nhãn, vị trí dán và số lượng.", "**{}**を押し、ラベル番号・貼付位置・数量を入れます。", "点击**{}**，填写标签代码、粘贴位置和数量。"),
        ("", "Công đoạn không có MSI hay nhãn thì bỏ qua việc này.", "MSIもラベルもない工程は不要です。", "没有MSI和标签的工位可跳过。"),
        image="g38_member_msi_label.png",
    ),
    _topic(
        "check_submit", "member", "Tự kiểm tra rồi báo đã làm xong", "自己チェックして完了を報告する", "自检并确认完成",
        "kiem tra|xac nhan hoan thanh|q2 ok|dong dau|nop bai|bao xong|完了|確認|自检|完成",
        ("member.btn_self_check", "Bấm **{}** và xem các dòng `NG`.", "**{}**を押し、`NG`の行を見ます。", "点击**{}**，查看`NG`行。"),
        ("", "Ốc vít, dây rút dùng chung nhiều công đoạn có thể báo `NG` tạm thời. Đúng phần của bạn thì cứ giữ nguyên.",
         "ねじなど複数工程で使う部品は一時的に`NG`になることがあります。自分の分が正しければそのままで構いません。",
         "螺丝等多工序共用零件可能暂时显示`NG`。只要您的部分正确，保持不变即可。"),
        ("member.btn_submit", "Bấm **{}**. Trưởng nhóm sẽ thấy tên bạn chuyển xanh.", "**{}**を押します。リーダー画面で自分の名前が緑になります。", "点击**{}**，组长画面中您的名字会变绿。"),
        image="e08_member_selfcheck.png",
    ),
    _topic(
        "unlock", "member", "Sửa lại file đã xác nhận xong", "完了後のファイルを修正する", "修改已确认完成的文件",
        "mo khoa|sua lai|khong go duoc|bi khoa|nhap sot|修正|ロック|解锁|修改",
        ("member.btn_open_assignment", "Bấm **{}** và mở lại file của bạn.", "**{}**を押し、自分のファイルを開きます。", "点击**{}**重新打开您的文件。"),
        ("member.btn_unlock", "Bấm **{}** rồi sửa bảng.", "**{}**を押して表を直します。", "点击**{}**后修改表格。"),
        ("member.btn_submit", "Sửa xong nhớ bấm lại **{}**.", "直したら**{}**をもう一度押します。", "修改后请再次点击**{}**。"),
        image="e09_member_submitted.png",
    ),
    # ---- Leaders --------------------------------------------------------------------------------------------
    _topic(
        "leader_flow", "leader", "Làm một dự án từ đầu đến cuối", "プロジェクトを最初から最後まで進める", "从头到尾完成一个项目",
        "bat dau tu dau|quy trinh|lam gi truoc|thu tu|tong quan|cach dung|moi dung|流れ|手順|最初|流程|顺序|从哪里开始",
        ("leader.wizard.step1", "**{}**: nhập mã máy, chọn người, tạo thư mục và gửi mail giao việc.", "**{}**：機種コードと担当者を登録し、フォルダーを作ってメールで割り当てます。", "**{}**：录入机型代码、选择人员、创建文件夹并发送分配邮件。"),
        ("leader.wizard.step2", "**{}**: tải PLM và R3, lọc BOM. Làm song song lúc mọi người đang nhập CTTT.", "**{}**：PLMとR3を取得しフィルターします。担当者の入力中に並行してできます。", "**{}**：下载PLM和R3并过滤。可与人员录入CTTT同时进行。"),
        ("leader.wizard.step3", "**{}**: chờ mọi người `OK` rồi gom dữ liệu.", "**{}**：全員が `OK` になったらデータを集めます。", "**{}**：等所有人 `OK` 后汇总数据。"),
        ("leader.wizard.step4", "**{}**: tạo BOM Tổng, xem dòng lệch, nhắc người sửa rồi gửi quản lý.", "**{}**：総合BOMを作成し、差異を確認して修正を依頼し、管理者へ送ります。", "**{}**：生成总BOM，查看差异，提醒修改后发给管理者。"),
        ("", "Dừng giữa chừng cũng được: lần sau mở lại dự án là làm tiếp đúng bước đang dở.", "途中で止めても、次回プロジェクトを開けば続きから進められます。", "中途停下也可以：下次打开项目即可从原步骤继续。"),
    ),
    _topic(
        "first_setup", "leader", "Điền tài khoản Teamcenter và SAP lần đầu", "初回にTeamcenterとSAPのアカウントを設定する", "首次设置Teamcenter和SAP账号",
        "tai khoan|mat khau|cau hinh|lan dau|dang nhap|teamcenter|sap|アカウント|設定|账号|设置",
        ("app.action.settings", "Mở **{}** (`Ctrl+,`).", "**{}**（`Ctrl+,`）を開きます。", "打开**{}**（`Ctrl+,`）。"),
        ("settings.tab.tc14", "Ở thẻ **{}**, điền tài khoản của bạn.", "**{}**タブで自分のアカウントを入れます。", "在**{}**标签页填写您的账号。"),
        ("settings.tab.sap", "Ở thẻ **{}**, chọn nhà máy rồi điền tài khoản SAP.", "**{}**タブで工場を選び、SAPアカウントを入れます。", "在**{}**标签页选择工厂并填写SAP账号。"),
        ("settings.btn_save", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        image="g20_settings_tc24.png",
    ),
    _topic(
        "new_project", "leader", "Tạo dự án mới và giao việc", "新規プロジェクトを作り担当を割り当てる", "新建项目并分配任务",
        "tao du an|lap du an|phan cong|them ma may|giao viec|buoc 1|プロジェクト作成|割り当て|新建项目|分配",
        ("leader.wizard.step1", "Mở bước **{}**, chọn Model, giai đoạn và thư mục gốc.", "**{}**を開き、機種・段階・ルートフォルダーを選びます。", "打开**{}**，选择机型、阶段和根文件夹。"),
        ("leader.step1.btn_paste_mach", "Bấm **{}** để dán danh sách mã máy từ Excel.", "**{}**でExcelの機種コード一覧を貼り付けます。", "点击**{}**，粘贴Excel中的机型代码清单。"),
        ("", "Tích những người tham gia ở bảng phân công bên phải.", "右の割り当て表で担当者にチェックを入れます。", "在右侧分配表中勾选参与人员。"),
        ("leader.step1.btn_create_folders", "Bấm **{}**. Mỗi mã máy có một thư mục riêng, bên trong có file cho từng người.",
         "**{}**を押します。機種コードごとにフォルダーができ、担当者別のファイルが入ります。", "点击**{}**。每个机型代码生成一个文件夹，内含每位人员的文件。"),
        ("leader.step1.btn_send_assign_email", "Bấm **{}** để báo mọi người vào nhập.", "**{}**で担当者に知らせます。", "点击**{}**通知大家录入。"),
        image="e01_step1_setup.png",
    ),
    _topic(
        "pcd_plan", "leader", "Lấy danh sách mã máy từ kế hoạch PCD", "PCD計画から機種コードを取り込む", "从PCD计划获取机型代码",
        "pcd|ke hoach|lich xuat hang|sap chay|計画|计划",
        ("leader.step1.btn_scan_pcd", "Ở Bước 1, bấm **{}**.", "ステップ1で**{}**を押します。", "在步骤1点击**{}**。"),
        ("pcd_plan.btn_browse_plan", "Bấm **{}** và chọn file kế hoạch.", "**{}**を押して計画ファイルを選びます。", "点击**{}**选择计划文件。"),
        ("pcd_plan.btn_scan", "Bấm **{}**, rồi tích các mã máy cần làm.", "**{}**を押し、対象の機種コードにチェックします。", "点击**{}**，然后勾选需要的机型代码。"),
        ("pcd_plan.btn_execute", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        image="g17_pcd_scan.png",
    ),
    _topic(
        "roster", "leader", "Thêm hoặc sửa người trong danh sách nhân sự", "メンバー名簿を追加・修正する", "添加或修改人员名单",
        "nhan su|them nguoi|them thanh vien|khong thay ten|doi email|danh sach nguoi|名簿|メンバー|人员|成员",
        ("leader.step1.btn_manage_roster", "Ở Bước 1, bấm **{}**. Danh sách này dùng chung cả phòng.", "ステップ1で**{}**を押します。名簿は部署共通です。", "在步骤1点击**{}**。该名单全部门共用。"),
        ("member_roster.btn_add", "Người mới: điền thông tin rồi bấm **{}**.", "新しい人：情報を入れて**{}**を押します。", "新人员：填写信息后点击**{}**。"),
        ("member_roster.btn_save_all", "Sửa người cũ: sửa ngay trên bảng (dòng đã sửa đổi màu vàng) rồi bấm **{}**.", "既存の人：表の上で直し（黄色になります）、**{}**を押します。", "已有人员：直接在表中修改（变黄色），然后点击**{}**。"),
        ("leader.step1.btn_reload_staff", "Quay lại Bước 1, bấm **{}** để thấy thay đổi.", "ステップ1に戻り**{}**を押すと反映されます。", "回到步骤1，点击**{}**查看更改。"),
        image="g15_roster.png",
    ),
    _topic(
        "new_model", "leader", "Mã máy không tự nhận ra dòng máy", "機種コードからモデルが判別されない", "机型代码无法自动识别机型",
        "ma may moi|khong nhan model|sai dong may|sai model|them model|モデル|機種|识别|机型",
        ("leader.step1.btn_manage_models", "Ở Bước 1, bấm **{}**.", "ステップ1で**{}**を押します。", "在步骤1点击**{}**。"),
        ("", "Chọn đúng dòng máy rồi thêm 4 ký tự nhận diện của mã máy. Ví dụ `110C103NL0` có 4 ký tự `0C10`.", "正しいモデルを選び、識別用の4文字を追加します。例：`110C103NL0` は `0C10`。", "选择正确机型并添加4位识别码。例如 `110C103NL0` 为 `0C10`。"),
        ("leader.step1.btn_reload_dict", "Người khác đã thêm rồi thì chỉ cần bấm **{}**.", "他の人が追加済みなら**{}**だけで反映されます。", "若他人已添加，只需点击**{}**。"),
        ("", "Nhìn lại cột Loại Máy trước khi tạo thư mục. Sai dòng máy là lọc sai BOM.", "フォルダー作成前に機種列を確認します。モデルが違うとBOMのフィルターも誤ります。", "创建文件夹前检查机型列。机型错误会导致BOM过滤错误。"),
        image="g16_model_manager.png",
    ),
    _topic(
        "resume", "leader", "Mở lại dự án đang làm dở", "作業途中のプロジェクトを再開する", "继续未完成的项目",
        "lam do|mo lai du an|tiep tuc|hom truoc|再開|続き|继续|打开项目",
        ("leader.step1.btn_resume_project", "Ở Bước 1, bấm **{}**.", "ステップ1で**{}**を押します。", "在步骤1点击**{}**。"),
        ("leader.resume_dlg.btn_browse_folder", "Không thấy dự án trong danh sách thì bấm **{}**.", "一覧にない場合は**{}**を押します。", "列表中没有时，点击**{}**。"),
        ("leader.resume_dlg.btn_open_selected", "Chọn dự án rồi bấm **{}**.", "プロジェクトを選び、**{}**を押します。", "选择项目后点击**{}**。"),
        image="g36_resume_project.png",
    ),
    _topic(
        "download_filter", "leader", "Tải PLM, R3 và lọc luôn trong một lần", "PLM・R3をダウンロードし、そのままフィルターする", "一次完成PLM、R3下载与过滤",
        "tai bom|download plm|tai plm|tai r3|tai sap|loc tu dong|buoc 2|ダウンロード|下载",
        ("leader.step2.btn_download_plm", "Ở Bước 2, bấm **{}** (`Ctrl+D`).", "ステップ2で**{}**（`Ctrl+D`）を押します。", "在步骤2点击**{}**（`Ctrl+D`）。"),
        ("plm_download.btn_paste", "Xem ô danh sách mã máy. Còn trống thì copy mã từ Excel rồi bấm **{}**.", "機種コード欄を確認します。空ならExcelからコピーして**{}**を押します。", "查看机型代码栏。若为空，从Excel复制后点击**{}**。"),
        ("plm_download.chk_apply_bolocbom", "Giữ dấu tích ở ô **{}**.", "**{}**のチェックを入れたままにします。", "保持勾选**{}**。"),
        ("plm_download.btn_both", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        ("", "Nếu hiện cửa sổ hỏi bộ luật, xem việc “Chọn bộ luật lọc cho dòng máy mới”.", "ルールの確認画面が出たら、「新しい機種のフィルタールールを選ぶ」を見てください。", "若弹出规则确认窗口，请参阅“为新机型选择过滤规则”。"),
        ("", "Mỗi mã máy mất khoảng 2 phút. Đừng thao tác trên trình duyệt và SAP mà chương trình tự mở.", "1機種あたり約2分です。ソフトが開いたブラウザーとSAPは操作しないでください。", "每个机型约需2分钟。请勿操作程序自动打开的浏览器和SAP。"),
        ("", "Chạy xong, đọc phần tóm tắt: mã nào **chưa được lọc** và file nằm ở đường dẫn nào đều ghi rõ ở đó.",
         "終わったら要約を読みます。**フィルターされなかった**コードと保存先のパスが書かれています。", "完成后阅读摘要：其中写明哪些代码**未过滤**以及文件保存路径。"),
        image="g01_plm_download_tc24.png",
    ),
    _topic(
        "import_files", "leader", "Dùng file PLM, R3 đã có sẵn trên máy", "手元のPLM・R3ファイルを使う", "使用已有的PLM、R3文件",
        "nap file|co san|khong tai|file tren may|chep file|取込|手元|导入|已有文件",
        ("leader.step2.btn_import_files", "Ở Bước 2, bấm **{}** và chọn file. Chương trình tự xếp vào đúng thư mục mã máy.", "ステップ2で**{}**を押してファイルを選びます。機種コードのフォルダーへ自動で入ります。", "在步骤2点击**{}**选择文件，程序自动放入对应文件夹。"),
        ("leader.step2.btn_filter_bom", "Bấm **{}**. Bản PLM đầy đủ được cất trước khi lọc.", "**{}**を押します。フィルター前の完全なPLMは保管されます。", "点击**{}**。过滤前会保存完整PLM。"),
        ("leader.step2.btn_refresh_sourcing", "Bấm **{}** và xem mỗi mã máy đã đủ PLM, R3 chưa.", "**{}**を押し、各機種のPLMとR3が揃ったか確認します。", "点击**{}**，确认每个机型的PLM和R3是否齐全。"),
        image="e04_step2_imported.png",
    ),
    _topic(
        "confirm_rule_set", "leader", "Chọn bộ luật lọc cho dòng máy mới", "新しい機種のフィルタールールを選ぶ", "为新机型选择过滤规则",
        "bo luat|hoi bo luat|xac nhan bo luat|chon bo luat|iris2024print|virgo2|ルール|規則|规则|确认规则",
        ("rule_set.title", "Cửa sổ **{}** chỉ hiện khi dòng máy chưa có bộ luật cùng tên.", "**{}**は、同名のルールがない機種のときだけ出ます。", "仅当机型没有同名规则时才会出现**{}**窗口。"),
        ("", "Chọn đúng bộ luật cho từng dòng máy. Không chắc thì bấm Hủy và hỏi người quản lý bộ lọc, đừng chọn đại.",
         "機種ごとに正しいルールを選びます。分からないときはキャンセルし、フィルター管理者に確認してください。", "为每个机型选择正确规则。不确定时请取消并询问过滤规则负责人，不要随意选择。"),
        ("rule_set.no_filter", "Dòng máy cần giữ nguyên BOM đầy đủ thì chọn **{}**.", "全BOMを残す機種は**{}**を選びます。", "需要保留完整BOM的机型请选择**{}**。"),
        ("rule_set.save", "Bấm **{}**. Lựa chọn này dùng chung cho cả phòng và không hỏi lại.", "**{}**を押します。選択は全員に適用され、再度は聞かれません。", "点击**{}**。该选择全部门通用，不再询问。"),
        image="g41_rule_set_confirm.png",
    ),
    _topic(
        "change_rule_set", "leader", "Sửa bộ luật đã chọn nhầm", "間違えて選んだルールを直す", "更正选错的规则",
        "chon nham|doi bo luat|sua bo luat|loc sai|ルール変更|选错|修改规则",
        ("app.action.bom_filter", "Mở **{}** (`Ctrl+B`).", "**{}**（`Ctrl+B`）を開きます。", "打开**{}**（`Ctrl+B`）。"),
        ("rule_set.manage", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        ("rule_set.save", "Chọn lại rồi bấm **{}**. Thay đổi áp dụng cho cả phòng.", "選び直して**{}**を押します。変更は全員に適用されます。", "重新选择后点击**{}**，对全部门生效。"),
        ("", "File đã lọc sai trước đó không tự đổi: khôi phục bản gốc trong thư mục sao lưu rồi lọc lại.",
         "すでに誤ってフィルターしたファイルは変わりません。バックアップの元ファイルを戻してから、もう一度フィルターします。", "之前过滤错误的文件不会自动更改：请从备份文件夹恢复原文件后重新过滤。"),
        image="g04_filter_config.png",
    ),
    _topic(
        "edit_rules", "leader", "Thêm hoặc sửa luật lọc BOM", "BOMフィルタールールを追加・修正する", "添加或修改BOM过滤规则",
        "them luat|sua luat|bo loc|bolocbom|cay bom|loc thieu|loc thua|ルール|フィルター|规则|过滤",
        ("app.action.bom_filter", "Mở **{}** (`Ctrl+B`) và chọn dòng máy ở cột trái.", "**{}**（`Ctrl+B`）を開き、左でモデルを選びます。", "打开**{}**（`Ctrl+B`），在左侧选择机型。"),
        ("bom_filter.btn_visual_builder", "Dễ nhất: bấm **{}** rồi bấm vào từng cụm để chọn giữ, cắt linh kiện con hoặc bỏ cả cụm.", "簡単な方法：**{}**を押し、各ユニットで残す・子部品を外す・全部外すを選びます。", "最简单：点击**{}**，然后逐个组件选择保留、去除子件或整体去除。"),
        ("bom_filter.btn_add_rule", "Đã biết tên cụm thì bấm **{}** và điền tên.", "ユニット名が分かる場合は**{}**を押して入力します。", "已知组件名称时，点击**{}**并填写。"),
        ("", "Luật dùng chung cả phòng, nên báo mọi người khi sửa. File đã lọc trước đó không tự đổi.", "ルールは部署共通なので、変更したら周知します。既にフィルター済みのファイルは変わりません。", "规则全部门共用，修改后请通知大家。已过滤的文件不会自动改变。"),
        image="g34_visual_builder_edit_tree.png",
    ),
    _topic(
        "filter_existing", "leader", "Lọc file PLM đã có sẵn", "手元のPLMファイルをフィルターする", "过滤已有的PLM文件",
        "loc bom|loc lai|file co san|loc rieng|フィルター|过滤",
        ("app.action.standalone_filter", "Mở **{}** (`Ctrl+Shift+B`).", "**{}**（`Ctrl+Shift+B`）を開きます。", "打开**{}**（`Ctrl+Shift+B`）。"),
        ("standalone_filter.btn_browse", "Bấm **{}** và chọn thư mục chứa file `PLM_...`.", "**{}**で `PLM_...` のフォルダーを選びます。", "点击**{}**，选择存放 `PLM_...` 的文件夹。"),
        ("", "Xem cột dòng máy: sai dòng nào thì chọn lại ngay trên dòng đó.", "機種の列を確認し、違う行はその場で選び直します。", "检查机型列，错误的行可直接重选。"),
        ("standalone_filter.btn_start", "Bấm **{}**. Kết quả giống hệt lọc liền mạch khi tải.", "**{}**を押します。ダウンロード時のフィルターと同じ結果になります。", "点击**{}**。结果与下载时自动过滤完全一致。"),
        image="g07_standalone_after.png",
    ),
    _topic(
        "collect", "leader", "Xem ai chưa xong và gom dữ liệu", "未完了者を確認してデータを集める", "查看未完成人员并汇总数据",
        "tien do|ai chua xong|gom cttt|tong hop thanh vien|buoc 3|進捗|集約|进度|汇总",
        ("leader.step3.btn_scan_now", "Ở Bước 3, bấm **{}**.", "ステップ3で**{}**を押します。", "在步骤3点击**{}**。"),
        ("leader.step3.btn_consolidate", "Mọi người đều `OK` thì bấm **{}**.", "全員`OK`なら**{}**を押します。", "全部`OK`后点击**{}**。"),
        ("leader.step3.btn_consolidate_selected", "Mới xong một phần thì bấm **{}** và chọn các máy đã đủ.", "一部だけ完了なら**{}**を押し、揃った機種を選びます。", "只完成部分时，点击**{}**并选择已齐全的机型。"),
        image="e11_step3_all_ok.png",
    ),
    _topic(
        "build_bom", "leader", "Tạo file BOM Tổng", "総合BOMファイルを作る", "生成总BOM文件",
        "tao bom|tong hop bom|bom tong|so sanh bom|buoc 4|総合bom|作成|生成bom|总bom",
        ("leader.wizard.step4", "Mở bước **{}**.", "**{}**を開きます。", "打开**{}**。"),
        ("leader.step4.card_btn_generate_bom", "Làm một máy: bấm **{}** trên thẻ của máy đó.", "1機種だけなら、そのカードの**{}**を押します。", "只做一个机型：点击该卡片上的**{}**。"),
        ("leader.step4.btn_pick_machines", "Làm vài máy: bấm **{}** và chọn máy.", "数機種なら**{}**で選びます。", "做几个机型：点击**{}**选择。"),
        ("leader.step4.btn_gen_all", "Làm hết dự án: bấm **{}**.", "全機種なら**{}**を押します。", "做整个项目：点击**{}**。"),
        image="e14_step4_generated.png",
    ),
    _topic(
        "batch_update", "leader", "Cập nhật PLM, R3 mới cho 20–30 BOM một lần", "20～30件のBOMに新しいPLM・R3を一括反映する", "一次为20–30个BOM更新PLM、R3",
        "cap nhat bom|cap nhat plm|cap nhat r3|nhieu bom|hang loat|ctrl u|一括更新|更新|批量更新",
        ("", "Đặt file `PLM_...` và `R3_...` mới cạnh file `BOM_...` trong từng thư mục mã máy. Tải bằng chương trình thì file đã nằm đúng chỗ.",
         "新しい `PLM_...` と `R3_...` を各機種フォルダーの `BOM_...` の横に置きます。本ソフトでダウンロードした場合は配置済みです。", "把新的 `PLM_...` 和 `R3_...` 放在各机型文件夹的 `BOM_...` 旁边。用本程序下载时已自动放好。"),
        ("app.action.bom_update", "Mở **{}** (`Ctrl+U`).", "**{}**（`Ctrl+U`）を開きます。", "打开**{}**（`Ctrl+U`）。"),
        ("bom_batch.open", "Bấm **{}** và chọn thư mục cha chứa các mã máy.", "**{}**を押し、機種フォルダーの親フォルダーを選びます。", "点击**{}**，选择包含各机型的上级文件夹。"),
        ("bom_batch.select_new", "BOM có file mới đã được tích sẵn. Muốn tích lại thì bấm **{}**.", "新しいファイルのあるBOMは選択済みです。選び直すときは**{}**を押します。", "有新文件的BOM已自动勾选。需重新勾选时点击**{}**。"),
        ("bom_batch.run", "Đóng các file BOM đang mở trong Excel rồi bấm **{}**.", "Excelで開いているBOMを閉じてから**{}**を押します。", "关闭Excel中打开的BOM后点击**{}**。"),
        ("", "Mỗi BOM mất khoảng 1 phút, bạn làm việc khác trong lúc chờ. Cột Trạng thái báo từng BOM. BOM lỗi không làm dừng BOM khác và vẫn được tích để bạn chạy lại.",
         "1件あたり約1分かかります。待つ間は別の作業ができます。状態の列にBOMごとの結果が出ます。失敗しても他のBOMは続き、失敗分は選択されたままなので再実行できます。", "每个BOM约需1分钟，等待时可做其他工作。状态列显示每个BOM的结果。出错的BOM不影响其他BOM，并保持勾选以便重试。"),
        image="g42_bom_batch_update.png",
    ),
    _topic(
        "undo", "leader", "Đưa file nguồn ra ngoài để sửa lại", "元ファイルを戻して修正する", "取回源文件进行修改",
        "hoan tac|undo|lam lai|dua file ra ngoai|sua nguon|元に戻す|撤销|恢复",
        ("", "Ở Bước 4, tích vào các máy cần sửa.", "ステップ4で直す機種にチェックを入れます。", "在步骤4勾选需修改的机型。"),
        ("leader.step4.btn_undo_sources", "Bấm **{}** và đọc danh sách file trước khi đồng ý.", "**{}**を押し、ファイル一覧を確認してから実行します。", "点击**{}**，确认文件清单后再执行。"),
        ("leader.step4.card_btn_generate_bom", "Sửa xong, bấm **{}** để tạo lại BOM.", "直したら**{}**でBOMを作り直します。", "修改后点击**{}**重新生成BOM。"),
        image="g37_bom_undo_preview.png",
    ),
    _topic(
        "jig_4m", "leader", "Đánh giá JIG và thay đổi 4M", "JIGと4M変更を評価する", "评估JIG和4M变更",
        "jig|4m|do ga|danh gia|治具|评估|工装",
        ("leader.step4.btn_load_jig", "Ở Bước 4, phần 4.2, chọn dòng máy rồi bấm **{}**.", "ステップ4の4.2でモデルを選び、**{}**を押します。", "在步骤4的4.2部分选择机型，点击**{}**。"),
        ("", "Có thay đổi 4M thì tích ô phát sinh 4M, rồi chọn kết quả `OK`, `NG` hoặc chờ xác nhận.", "4M変更があればチェックし、`OK`・`NG`・確認待ちを選びます。", "有4M变更时勾选，并选择 `OK`、`NG` 或待确认。"),
        ("", "Điền tên người xác nhận và ngày trước khi gửi quản lý.", "管理者へ送る前に確認者名と日付を入れます。", "发给管理者前填写确认人和日期。"),
        image="g40_step4_email_2tier.png",
    ),
    _topic(
        "report_email", "leader", "Gửi báo cáo cho quản lý", "管理者へ報告メールを送る", "向管理者发送报告",
        "gui mail|bao cao|quan ly|email|outlook|メール|報告|邮件|报告",
        ("leader.step4.btn_send_manager_email", "Ở Bước 4, bấm **{}**.", "ステップ4で**{}**を押します。", "在步骤4点击**{}**。"),
        ("leader.email_dialog.btn_display", "Bấm **{}**, đọc lại rồi mới gửi.", "**{}**を押し、読み直してから送信します。", "点击**{}**，核对后再发送。"),
        ("app.action.settings", "Người nhận không thấy thư: mở **{}**, thẻ Email, bỏ tích Chế độ Thử nghiệm.",
         "届かない場合は**{}**のメールタブでテストモードを外します。", "对方收不到时：打开**{}**的邮件标签页，取消测试模式。"),
        image="g40_step4_email_2tier.png",
    ),
    # ---- Everyone -------------------------------------------------------------------------------------------
    _topic(
        "find_ng", "everyone", "Tìm linh kiện lệch và người cần sửa", "差異のある部品と担当者を探す", "查找差异零件及负责人",
        "ng|sai khac|lech|thua|thieu|quen nhap|xem nhanh|差異|不一致|差异|不一致",
        ("app.action.quick_view_cttt", "Mở **{}** (`Ctrl+Shift+V`). Không cần mở Excel.", "**{}**（`Ctrl+Shift+V`）を開きます。Excelは不要です。", "打开**{}**（`Ctrl+Shift+V`），无需打开Excel。"),
        ("cttt_quick_view.tab_parts", "Ở thẻ **{}**, bấm vào một mã: bên dưới hiện ai đã nhập và mã đó nằm ở cụm nào.",
         "**{}**タブでコードを押すと、入力者と所属ユニットが下に出ます。", "在**{}**标签页点击代码，下方显示录入人及所属单元。"),
        ("cttt_quick_view.tab_members", "Thẻ **{}** gom lỗi theo từng người.", "**{}**タブは人ごとに差異をまとめます。", "**{}**标签页按人员汇总差异。"),
        ("cttt_quick_view.btn_copy_reminder", "Bấm **{}** rồi dán vào Teams hoặc email cho người đó.", "**{}**を押し、Teamsやメールに貼り付けます。", "点击**{}**，粘贴到Teams或邮件发给对方。"),
        image="g32_cttt_quick_view_parts.png",
    ),
    _topic(
        "read_result", "everyone", "Hiểu OK, NG và #N/A", "OK・NG・#N/Aの意味", "理解OK、NG和#N/A",
        "ok la gi|ng la gi|n/a|nghia la gi|vi sao ng|ket qua|意味|含义|为什么",
        ("", "`OK`: số lượng CTTT bằng số lượng trên R3 hoặc PLM.", "`OK`：CTTTの数量がR3またはPLMと同じです。", "`OK`：CTTT数量与R3或PLM一致。"),
        ("", "`NG`: có mã đó nhưng số lượng khác. Lớn hơn là nhập thừa, nhỏ hơn là nhập thiếu.", "`NG`：コードはあるが数量が違います。多ければ過剰、少なければ不足です。", "`NG`：有该代码但数量不同。偏大为多录，偏小为少录。"),
        ("", "`#N/A`: không tìm thấy mã đó trên R3 hoặc PLM. Kiểm tra gõ sai mã trước, rồi mới nghĩ tới BOM thiếu.",
         "`#N/A`：R3またはPLMにそのコードがありません。まず入力ミスを確認し、次にBOMの不足を疑います。", "`#N/A`：R3或PLM中找不到该代码。先检查是否输错，再考虑BOM缺失。"),
        ("", "Màn hình xem nhanh và Excel khác nhau: thường do bảng Pivot trong Excel chưa làm mới. Trong Excel, chọn Data > Refresh All.",
         "クイック表示とExcelが違うときは、多くの場合ピボットが未更新です。Excelで［データ］>［すべて更新］を押します。", "快速查看与Excel不一致时，通常是透视表未刷新。请在Excel中选择“数据”>“全部刷新”。"),
        ("", "Mã có dấu `*` ở cuối: Excel có thể báo `OK` nhầm vì hiểu `*` là “bất kỳ ký tự nào”. Hãy xóa dấu `*`.",
         "コード末尾に `*` があると、Excelは「任意の文字」と解釈して誤って`OK`にすることがあります。`*` を消してください。", "代码末尾带 `*` 时，Excel会把它当作“任意字符”而误判`OK`，请删除 `*`。"),
        image="g14_excel_cttt_total.png",
    ),
    _topic(
        "explain_k", "everyone", "Ghi lý do chênh lệch vào Cột K", "差異の理由をK列に書く", "在K列填写差异原因",
        "cot k|giai thich|ly do|ghi chu|K列|理由|说明|原因",
        ("app.action.quick_view_cttt", "Mở **{}**.", "**{}**を開きます。", "打开**{}**。"),
        ("cttt_quick_view.chk_unexplained_only", "Tích **{}** để chỉ còn các dòng cần ghi.", "**{}**にチェックすると、未記入の行だけになります。", "勾选**{}**，仅显示待填写的行。"),
        ("", "Nhấp đúp ô Giải thích (K) và gõ lý do.", "説明（K）のセルをダブルクリックして理由を入力します。", "双击说明(K)单元格并输入原因。"),
        ("cttt_quick_view.btn_save_col_k", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        image="g33_cttt_quick_view_members.png",
    ),
    _topic(
        "rev_list", "everyone", "So sánh Rev List của thiết kế với R3", "設計Rev ListとR3を比較する", "比较设计Rev List与R3",
        "rev list|revision|dmt|pmt|so sanh rev|比較|リビジョン|版本|比较",
        ("app.action.rev_list_compare", "Mở **{}** (`Ctrl+Shift+R`).", "**{}**（`Ctrl+Shift+R`）を開きます。", "打开**{}**（`Ctrl+Shift+R`）。"),
        ("rev_compare.btn_browse_bom", "Bấm **{}**.", "**{}**を押します。", "点击**{}**。"),
        ("rev_compare.btn_browse_rev", "Bấm **{}**. Cột đang dùng để so có dấu `★`.", "**{}**を押します。比較中の列に `★` が付きます。", "点击**{}**。正在比较的列带 `★`。"),
        ("rev_compare.btn_inject_current", "Bấm **{}** để lưu kết quả vào file BOM.", "**{}**で結果をBOMファイルに保存します。", "点击**{}**把结果保存到BOM文件。"),
        image="g35_rev_list_compare.png",
    ),
    _topic(
        "where_files", "everyone", "File tạo ra nằm ở đâu?", "作成されたファイルはどこ？", "生成的文件在哪里？",
        "file o dau|luu o dau|thu muc|duong dan|khong thay file|tim file|保存先|どこ|在哪里|路径",
        ("", "Mỗi mã máy có một thư mục. File đang dùng nằm ngay trong đó: `BOM_...`, `PLM_...`, `R3_...`.",
         "機種コードごとに1つのフォルダーがあります。使用中の `BOM_...`、`PLM_...`、`R3_...` はその直下です。", "每个机型代码一个文件夹。当前使用的 `BOM_...`、`PLM_...`、`R3_...` 就在其中。"),
        ("", "`phutrach`: file của từng người sau khi đã tạo BOM Tổng.", "`phutrach`：総合BOM作成後の担当者別ファイル。", "`phutrach`：生成总BOM后的各人员文件。"),
        ("", "`capnhat\\old`: PLM, R3 và BOM cũ sau mỗi lần cập nhật.", "`capnhat\\old`：更新前の古いPLM・R3・BOM。", "`capnhat\\old`：每次更新后的旧PLM、R3和BOM。"),
        ("", "`backupTC14full` và `backup_before_..._filter`: bản PLM đầy đủ trước khi lọc.", "`backupTC14full` と `backup_before_..._filter`：フィルター前の完全なPLM。", "`backupTC14full` 与 `backup_before_..._filter`：过滤前的完整PLM。"),
        ("leader.step4.card_btn_open_folder", "Ở Bước 4, bấm **{}** trên thẻ máy để mở đúng thư mục.", "ステップ4でカードの**{}**を押すと、そのフォルダーが開きます。", "在步骤4点击卡片上的**{}**，直接打开对应文件夹。"),
    ),
    _topic(
        "file_locked", "everyone", "Báo file đang bị khóa hoặc không lưu được", "ファイルがロック中・保存できない", "文件被占用或无法保存",
        "bi khoa|dang mo|khong luu duoc|khong ghi duoc|locked|ロック|保存できない|占用|无法保存",
        ("", "Đóng file đó trong Excel trên máy bạn rồi thử lại.", "自分のExcelでそのファイルを閉じ、もう一度試します。", "关闭本机Excel中的该文件后重试。"),
        ("", "Vẫn báo khóa: có người khác trong phòng đang mở. Nhờ họ đóng lại.", "まだロック中なら他の人が開いています。閉じてもらいます。", "仍被占用说明其他人正在打开，请其关闭。"),
        ("app.action.quick_view_cttt", "Chỉ cần xem kết quả thì dùng **{}** (`Ctrl+Shift+V`), không làm khóa file.", "見るだけなら**{}**（`Ctrl+Shift+V`）を使うとロックしません。", "仅查看结果时用**{}**（`Ctrl+Shift+V`），不会占用文件。"),
    ),
    _topic(
        "language_theme", "everyone", "Đổi ngôn ngữ, nền sáng hoặc tối", "言語・ライト／ダークを切り替える", "切换语言、浅色或深色",
        "ngon ngu|tieng nhat|tieng trung|nen toi|giao dien|言語|テーマ|语言|主题",
        ("app.menu.language", "Mở menu **{}** và chọn ngôn ngữ. Màn hình đổi ngay.", "メニュー**{}**で選びます。すぐに切り替わります。", "打开菜单**{}**选择语言，立即生效。"),
        ("app.action.theme_light", "Bấm nút **{}** trên thanh công cụ để đổi nền. Tên nút cho biết nền đang dùng.", "ツールバーの**{}**を押すと背景が切り替わります。ボタン名は現在の背景です。", "点击工具栏的**{}**切换背景。按钮名称表示当前背景。"),
    ),
    _topic(
        "update_app", "everyone", "Cập nhật chương trình", "ソフトを更新する", "更新程序",
        "cap nhat phan mem|ban moi|phien ban|バージョン|アップデート|版本|升级",
        ("app.action.check_updates", "Mở menu Trợ giúp, bấm **{}**.", "ヘルプメニューの**{}**を押します。", "打开帮助菜单，点击**{}**。"),
        ("", "Có bản mới thì đồng ý cập nhật. Chương trình tự mở lại, dữ liệu dự án giữ nguyên.", "新しい版があれば更新します。自動で再起動し、データはそのままです。", "有新版本时同意更新。程序自动重启，项目数据不变。"),
        image="g27_software_update.png",
    ),
    _topic(
        "report_bug", "everyone", "Báo lỗi khi chương trình bị treo hoặc sai", "停止や不具合を報告する", "程序卡住或出错时反馈",
        "bi treo|bao loi|khong phan hoi|do|loi la|不具合|固まる|卡住|报错",
        ("app.action.toggle_log", "Mở **{}** (`Ctrl+L`) xem chương trình đang làm gì. File trên NAS lớn có thể mất vài chục giây.",
         "**{}**（`Ctrl+L`）で実行中の処理を確認します。NASの大きなファイルは数十秒かかることがあります。", "打开**{}**（`Ctrl+L`）查看正在执行的操作。NAS上的大文件可能需要几十秒。"),
        ("app.action.send_error_log", "Vẫn lỗi thì mở menu Trợ giúp, bấm **{}**.", "直らなければヘルプメニューの**{}**を押します。", "仍有问题时，打开帮助菜单，点击**{}**。"),
        ("", "Nhắn người phụ trách: mã máy, bước đang làm và giờ xảy ra lỗi.", "担当者に機種コード・ステップ・発生時刻を伝えます。", "告知负责人：机型代码、所在步骤和发生时间。"),
    ),
]

ROLE_TITLES = {
    "member": {"vi": "Thành viên công đoạn", "ja": "工程担当者", "zh": "工序成员"},
    "leader": {"vi": "Trưởng nhóm", "ja": "リーダー", "zh": "组长"},
    "everyone": {"vi": "Ai cũng cần", "ja": "全員共通", "zh": "所有人"},
}


@lru_cache(maxsize=2048)
def _plain(text: str) -> str:
    """Drop icons, doubled `&` and trailing dots."""
    text = "".join(ch for ch in text.replace("&&", "&") if unicodedata.category(ch) not in ("So", "Sk", "Cn", "Co", "Mn", "Cf"))
    return re.sub(r"\s+", " ", text).strip(" .…")


def button_label(text: str) -> str:
    """Turn an i18n label into what the user reads on the button: no icon, no `&&`, no `{count}` part."""
    text = re.sub(r"\s*[（(][^()（）]*\{\w+\}[^()（）]*[)）]", "", text.replace("&&", "&"))
    return _plain(re.sub(r"\{\w+\}", "N", text))


def is_label(shown: str, text: str) -> bool:
    """Whether the words on a button come from i18n `text`, whatever number stands in place of `{count}`."""
    parts = re.split(r"\{\w+\}", _plain(text))
    return bool(_plain(text)) and re.fullmatch(".+?".join(map(re.escape, parts)), _plain(shown)) is not None


def render_topics(locales: dict[str, dict[str, str]]) -> list[dict[str, Any]]:
    """Return the topics with every button name filled in. `locales` is {lang: {i18n key: text}}."""
    rendered = []
    for topic in GUIDE_TOPICS:
        steps = []
        for control, *texts in topic["steps"]:
            steps.append(
                {
                    "control": control,
                    **{
                        lang: text.replace("{}", button_label(locales[lang][control]) if control else "")
                        for lang, text in zip(LANGS, texts)
                    },
                }
            )
        rendered.append({**topic, "keys": list(topic["keys"]), "steps": steps})
    return rendered


def load_locales(locale_dir: Path) -> dict[str, dict[str, str]]:
    """Read the three locale files."""
    return {lang: json.loads((locale_dir / f"{lang}.json").read_text(encoding="utf-8")) for lang in LANGS}
