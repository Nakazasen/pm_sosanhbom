# SSBOM Manager 使用指南 (v1.3.0)

本文结合 **Leo** 系列 **DMT** 阶段实际量产准备数据（`T10C213NL1` [LeoPRT] 与 `T10C2D3NL1` [LeoMFP]，经只读复制到本地隔离沙盒中运行验证，绝不改动局域网共享原始文件），全面介绍 **SSBOM Manager v1.3.0** 的全部功能、界面及真实测试数据。

本手册支持三种语言（**Tiếng Việt / 日本語 / 中文**）。在 HTML 版中，可通过页面顶部的语言切换按钮与**左侧导航目录**快速跳转至对应章节；在软件菜单点击 **“帮助 → 使用指南 (F1)”** 时也会按当前界面语言自动打开对应页签。

## v1.3.0（及 v1.2.9 / v1.2.8 / v1.2.7 / v1.2.6）版本更新内容

### 功能速查表（什么场景用哪个按钮？）

| 当您需要... | 打开位置 / 快捷键 | 详细章节 |
|---|---|---|
| **指定机种汇总（单台、多选或从 Excel 粘贴列表）或一键全部汇总，且在 22–50+ BOM 下界面绝不卡顿** | 步骤 3（**`🎯 汇总指定 / 已OK机型`**）与步骤 4（**`📋 指定选择...`**、**`🎯 汇总指定BOM`**、**`⚡ 一键汇总全部`**、**`⏹ 当前机型后停止`**） | [4.13 节](#413-跟踪与汇总标签页-3) · [4.14 节](#414-步骤-4-状态看板总览快速检索与单台批量生成汇总-bom标签页-4) |
| **快速查看 `CTTT / R3 / PLM` 数量差异、追溯多录/漏录成员，并直接编辑保存 K列说明** | 工具栏（`🔍 快速查看 CTTT_Total 差异`，**`Ctrl+Shift+V`**）、步骤 4、看板卡片或成员界面 | [4.14c 节](#414c-快速查看-cttt-r3-plm-数量差异成员追溯与-k列保存-ctrlshiftv) |
| **使用 LAN 共用标准 BOM 树直接查看和修改 `BolocBom` 过滤规则** | 工具栏（**`Ctrl+B`**）/ 步骤 2 ➔ 选中有 `🌳` 徽标的机型 ➔ **`🌳 在 BOM 树上查看/编辑...`** | [4.9 节](#49-设置-plm-bom-过滤器-bolocbom) · [4.10 节](#410-在-bom-树上直接查看与编辑过滤规则) |
| **导入设计试产 Rev List (DMT/PMT)、比对 SAP R3 `RevLev` 并写入 `Rev_List` 工作表** | 工具栏（`✅ 导入与比对 Rev List`，**`Ctrl+Shift+R`**）、步骤 4 或成员界面 | [4.14d 节](#414d-导入与比对设计-rev-list-dmtpmt-vs-r3-revlev-及生成-rev_list-工作表-ctrlshiftr) |
| **次日恢复未完成的 BOM 项目，或从局域网母容器目录批量加载多机型** | 步骤 1.1（**`📂 打开进行中的项目...`** 或绿色自动恢复横幅） | [4.1 节](#41-步骤-1-建立项目与分工) |
| **在工序成员工作区录入 CTTT、MSI (35 Unit) 与 LCP 7980 / 7990 标签** | **`Thành Viên Công Đoạn`（工序成员）** 标签页 | [4.12 节](#412-步骤-3-负责人录入thành-viên-công-đoạn-界面) |
| **生成总 BOM（11 列 `A..K` 标准），或将源文件还原至 BOM 根目录** | 标签页 **`4. 主BOM对比 & 报告`** | [4.14 节](#414-步骤-4-状态看板总览快速检索与单台批量生成汇总-bom标签页-4) · [4.14b 节](#414b-还原-bom-源文件-undo-将负责人文件与-plmr3-移回-bom-根目录) |
| **将新版 `PLM` / `SAP R3` 更新至已有 BOM，并筛选异常项 (`NG/#N/A`)** | 工具栏（**`Ctrl+U`**）或步骤 4 “更新最新 BOM 数据” 区域 | [4.15 节](#415-把新的-plmr3-更新到-bom-文件) · [4.16 节](#416-筛选不一致数据ng-na) |
| **从 Teamcenter 2412 自动下载含 `Iris*` Second Source (`3V...`) 的 BOM 或导出 SAP R3** | 工具栏（`下载 BOM (PLM/SAP)`，**`Ctrl+D`**）或步骤 2 | [4.7 节](#47-从-plm-teamcenter-和-sap-r3-自动下载) |
| **配置 TC24、SAP R3（VN 工厂 2200 / CN 2100 预设）、LAN 路径、主题语言与测试邮箱** | 菜单 **`系统 → 系统设置`**（**`Ctrl+,`**） | [3.2 节](#32-系统设置) |

- **大项目（22–50+ BOM）异步防卡顿引擎与灵活的指定／全部 BOM 汇总模式 (v1.3.0 新功能):**
  - **彻底消除局域网 SMB 界面未响应 (`Not Responding`)：** 通过 OOXML ZIP 直读 `CTTT!Q2` 与 `PLM` 表头（UI 线程 0 次 `openpyxl` 加载）、`MachineDirIndex` 线程安全锁 (`RLock`) 与 6 线程并行扫描，在 22 台 NAS 实测数据下步骤 1 ↔ 2 ↔ 3 ↔ 4 切换耗时 **`< 150 ms`**；项目恢复弹窗、步骤 3 汇总与步骤 4 看板全部转为带进度条的后台异步运行。
  - **步骤 4 并存“指定汇总”与“全部汇总”双模式：** 清晰区分 **`🎯 汇总指定BOM`**（仅运行已勾选机型；未勾选时仅运行当前下拉框单台）与 **`⚡ 一键汇总全部 (N台)`**（共享单个 Excel COM 会话一次跑完整个项目）。新增 **`📋 指定选择...`** 快速弹窗（支持搜索、按未生成/PLM+R3齐全筛选及**从 Excel 粘贴机型代码列表**）、卡片一键 **`⚡ 生成`**、单台完成后实时移动看板卡片与刷新 KPI，以及 **`⏹ 当前机型后停止`** 安全中断按钮。
  - **步骤 3 按机种跟踪与指定汇总：** 显示按台统计的 100% OK 进度（`X/N 台`），支持点击 **`🎯 汇总指定 / 已OK机型`** 立即放行已就绪机型（或在核对未填 `Q2 = OK` 负责人的实际录入行数并确认后放行）直接进入步骤 4 并自动预选。
  - **机型字典与稳定性增强 (`v1.2.7 – v1.3.0`)：** 为 `VIRGO2` 补全 `0C47 / 0C4G / 0C4J`；增强 Unit/Kit 3 字符匹配（`TV/3V/31/T1` 如 *FK Spica* / *LeoMFP*）与 Fail-Closed 机型识别，强化 SAP R3 断线重连及 Excel 锁定文件安全防护。

- **修复 3 项 Excel COM / BOM 解析缺陷并全面同步 Leo DMT 三语使用指南 (v1.2.6):**
  - **Excel COM 写入 `Rev_List` 修复：** 修复 `CalculateFullRebuild()` 调用对象与条件格式参数，取消对公式列 `I/J` 预先设置文本格式 `@`，确保 Excel 正确计算并显示 `OK / NG / Thiếu R3 / Trống Rev TK`。
  - **`PLM` 工作表差异筛选修复：** 将第 14 列 `AutoFilter` 筛选条件修正为精确错误值 `=#N/A`，防止漏筛或误隐藏缺失 CTTT 的物料行。
  - **`CTTT_Total` 解析修复：** 读取 `PLM` 时保留 C 列原始 `Item Id`（不被末尾未缓存的公式列 `PART CODE` 覆盖），并按 Leo DMT 实测数据同步更新三语使用指南 (`F1`)。

- **`Rev_List` 15列结构新增动态 `Người Phụ Trách (CTTT)` 公式列与旧版清单兼容 (v1.2.5):**
  - 向 BOM 写入的 `Rev_List` 工作表新增 **`L列: Người Phụ Trách (CTTT)`**，通过动态 `INDEX/MATCH` 公式自动从 `CTTT` 拉取负责人（并突出显示 `J4:L4` 绿色表头），同时兼容 *Virgo / Spica / Sirius* 等旧版 Rev List 中的 **`品目テキスト`** / **`部品名`** 列及单 `REV` 列。

- **`CTTT_Total` 数量差异快速查看、成员录入追溯与 K列直接写回 (`Ctrl+Shift+V` - v1.2.4):**
  - 以**严格只读（不锁定 LAN 文件）**方式直接读取 `BOM_*.xlsm`，实时重算 `CTTT / R3 / PLM` 数量（自动排除 `PLM_old*`），配备 6 张可点击 KPI 过滤卡片（支持通过所属单元推断 **`漏录 (CTTT 数量 = 0)`** 责任人）。
  - **直接在线编辑并保存 K列（`Giải thích sai khác SL CTTT/R3/PLM`）：** 在部件明细（标签页 1）或成员明细（标签页 2）双击/`F2` 编辑 K列单元格 ➔ 点击 **`💾 保存K列`** 安全写回 BOM 文件（优先使用 Excel COM 保留 VBA 宏与数据透视表；旧版 9 列模板会自动补全 `K1` 表头）。

- **在 BOM 树上直接查看/修改过滤规则 + LAN 树快照同步 (v1.2.4):**
  - 按机型自动把 gzip 压缩的 BOM 树结构存入 LAN 共享库 `ssbom_master.db`（列表显示 **`🌳`** 徽标），再次编辑时无需重新选择 Excel 即可秒开 BOM 树。
  - 将树节点直接绑定数据库原始 **`rule.id`** 实现增量差分保存（`diff-save`），完整保留原有 `Part_name`/`Full_name` 规则且绝不重复创建；新增 **标签页 2（`📋 未匹配规则`）** 查看/检索/删除当前树未命中的规则。

- **设计 Rev List (DMT/PMT) 导入与 SAP R3 `RevLev` 比对 + 动态公式 `Rev_List` 生成 (`Ctrl+Shift+R` - v1.2.4):**
  - 自动解析多工作表（`本体` + `梱包`，跳过 `統合済`/`改訂履歴`/`Sheet1`），支持在 **`本生産 Rev`**（默认）与 **`先行組立 Rev`** 间切换基准、自动匹配机种列（`110... ↔ T10...`），并支持单台或批量写入含 `INDEX/MATCH` 动态公式与条件格式的 **`Rev_List`** 工作表。

- **标准化 `form_ssbom.xlsm` 第 11 列 K列及 VBA `Locdl_focus` 筛选范围 (v1.2.4):**
  - 在模板 `CTTT_Total` 新增 K列标题 `"Giải thích sai khác SL CTTT/R3/PLM"`，并将 VBA 筛选范围扩展至 `$C$1:$K$`。

- **Teamcenter 2412 `Iris*` 7/7 Second Source 完整提取热修复 (v1.2.3):**
  - 修复带 `,,AWBCB` 后缀的 UID 匹配问题以及通过 `expansionLevel` 直接展开第 2 层节点，确保 100% 稳定提取 `3V...` 替代组件 BOM。

## v1.2.2 版本更新内容

- **`Iris*` 机型 Second Source BOM 自动下载、`BolocBom` 过滤与合并 (v1.2.2):**
  - 在 BOM 下载窗口的 **Siemens Teamcenter (TC24)** 标签页中新增复选框 **`自动下载并合并 Iris* 机型的 Second Source (3V...) 组件 BOM`**。
  - 采用**严格只读模式（Read-Only SOA）**采集 `Substitutes` 替代件信息——**绝不点击 `Import`**，也**绝不修改公用列配置模板 `KTCT_Trong`**。
  - 仅针对主组件不以 `3V...` 开头的第 2 层（Level 2）子组件自动抓取越南 KDTVN 产 **`3V...`** 替代组件（`DLP K/M/C/Y`、`LSU 4BEAM/2BEAM/MONO`、`DRUM H/Y`），避免将原本即为 `3V...` 的组件（如 `ISU L 3V2YP58420`）重复统计。
  - 按 `(MBC_ID, Rev)` 自动缓存，应用各组件对应的 **`BolocBom`** 裁剪规则，按父项数量倍增（如 `DRUM x3`），并标注 **`2nd BOM Flag = True`** 合并写入 `PLM_<机种代码>.xlsx`，同时在 `<机种目录>\SecondSource\PLM_<2nd代码>.xlsx` 保存独立组件 BOM。
- **对其他机型保持 `0 ms` 零影响 (`Zero-Impact Gate` - v1.2.2):**
  - Second Source 全流程严格限定在 `Iris*` 系列机型中启用——`Leo`、`Virgo`、`Libra2`、`Spica`、`Polaris`、`Sirius2`、`Mebius` 等其他机型不增加任何 JS/DOM 交互、I/O 操作或耗时（`0 ms`）。
- **带日期备注的 10 位标准机种代码自动规范化 (v1.2.2):**
  - 自动剥离操作人员以点号或空格分隔附加的日期备注（例如 `110C2G2US1. 13.11`、`110C2G9JP2.9.11`、`110C2R9JP1 9.11` → 规范 10 位代码），避免误判为 SAP R3 生效日期；在存在重复文件夹时优先选用活跃或最新目录，并在项目扫描与路由时自动忽略 `SecondSource/` 子目录。
- **LAN 超轻量级差分增量自动更新 (`Delta CAS Auto-Update .mpdelta` - v1.2.2):**
  - 采用 PyInstaller 散列模块打包模式（`noarchive=True`），优先下载仅包含变更文件的轻量 **`.mpdelta`** 增量包（未变更文件通过 NTFS 硬链接 `os.link` 复用、单次 SHA-256 校验、点击“稍后”时后台预缓存、必要时自动回退至完整包 `.mpupdate`、通过 `--wait-for-pid` 可靠重启并在后台异步清理旧版本）。

## v1.2.1 版本更新内容

- **步骤 4 BOM 源文件批量还原功能 (`Undo Source Files` - v1.2.1):**
  - 在步骤 4 工具栏新增 **`↩ 还原源文件`**（作用于看板中已勾选的机种或当前处理机种）与 **`📂 选择外部目录还原...`**（支持选取单个 BOM 机种文件夹或 `LEO\DMT_BOM` 等包含 `LeoMFP`、`LeoPRT` 分支的多层父目录自动递归扫描）。
  - 自动将 `phutrach/` 中的负责人文件与最近一次生成总 BOM 时归档至 `capnhat/old/` 的原始 `PLM` / `R3` 文件精准移回 `<机种代码>/` 根目录，同时**完整保留** `capnhat/old/` 中的历史备份 `BOM_*_backup_*.xlsm`。
- **`BOM_<机种代码>.xlsm` 处理选项（方案 A - v1.2.1):**
  - **默认：** 将 `BOM_<机种代码>.xlsm` 移入 `capnhat/old/`（若重名自动附加 `_undo_<日期时间>`），使看板卡片自动回到 **`⏳ 未生成总BOM`** 列，方便修改源文件后重新生成。
  - **选项 2：** 在根目录保留 `BOM_<机种代码>.xlsm`，仅将负责人文件与 `PLM` / `R3` 移回外层目录。
- **预览阶段安全预警拦截 (`Preview Conflict Gate` - v1.2.1):**
  - 打开 **BOM 源文件还原预览与确认** 对话框时自动检查是否存在 Excel 占用锁文件 (`~$*`) 或根目录同名文件冲突；若存在冲突则标红并禁用 **`↩ 执行还原`** 按钮直到解除冲突。
- **越 / 日 / 中三语界面与 `F1` 交互式使用指南全面同步 (v1.2.1):**
  - 全面同步所有还原按钮、预览弹窗（支持弹窗打开状态下实时切换语言）、冲突提示语及 3 语版 `F1` 使用指南。

## v1.2.0 版本更新内容

- **步骤 4 总 BOM 状态汇总看板 (`Kanban Status Board` - v1.2.0):**
  - 进入步骤 4（“4. 主BOM对比 & 报告”）时，4.1 区域自动以双列看板展示 **`⏳ 未生成总BOM (N)`** 与 **`✅ 已生成总BOM (M)`**，每张卡片实时呈现 `PLM:✓/✗ | R3:✓/✗ | 负责:<数量>` 或已生成文件大小与更新时间，并集成 **`📊 打开BOM`** / **`🔍 快速查看`** / **`📂 文件夹`** 快捷按钮。
- **多选机种批量生成总 BOM (`Batch Master BOM` - v1.2.0):**
  - 通过 **`☑ 全选`**、**`☐ 取消选择`**、**`⚡ 选择未生成BOM`** 选中 2 台及以上机种时，主按钮变为 **`⚡ 批量生成总BOM (N 台)`**，后台复用单个隔离 Excel COM 实例高速批处理并输出完整统计摘要。
- **BOM 代码快速搜索与总 BOM 模板双选 (v1.2.0):**
  - 支持看板快速搜索与下拉框子串模糊匹配（`MatchContains`），可自由选择 **`PE标准模板 (form_ssbom.xlsm)`**（100% 保留 `VLOOKUP`、VBA 宏与数据透视表，支持更换模板）或 **`现代模板 (Python)`**。

## v1.1.9（及 v1.1.8 / v1.1.7 / v1.1.6）版本更新内容

- **`CTTT_Total` 工作表 R3 与 PLM 双重数量比对（标准 10 列 `A..J` ➔ 11 列 `A..K`）(v1.1.9):**
  - 直接从当前最新 **`PLM`** 工作表汇总对比数量（自动排除历史表 `PLM_old*`），与 R3 并排校验，并支持通过 Excel COM 高速筛选异常及同步更新继承结果。
- **同系列多分类机种统一项目管理 (`Multi-Variant Leo PRT & Leo MFP` - v1.1.8 / v1.1.7):**
  - 自动将 `LeoPRT` 与 `LeoMFP` 合并入统一项目目录，并按人员名册中的担当产品分类精准生成个人文件及发送邮件。
- **母容器目录多机种恢复 & 人员名册 Auto-Staged 批量编辑 (v1.1.8 / v1.1.7):**
  - 支持直接选定 `DMT_BOM` 等母目录恢复多个子机种；人员管理对话框支持按机种筛选、自动暂存修改队列 (`_dirty_records`)、`Ctrl`/`Shift` 多行批量修改及一键写入 `ssbom_master.db`。
- **二级 Outlook 邮件全屏预览 & TC24 `<dimension ref="A1"/>` 热修复 (v1.1.8 / v1.1.6):**
  - 邮件预览区域支持展开与全屏视图并统一对齐制造技术课标准格式；修复 TC24 小型 BOM 读取 XML 异常。

## v1.1.4（及 v1.1.3 / v1.1.2 / v1.1.0）版本更新内容

- **项目状态自动保存与断点继续 (`Project Resume & Disk-Truth Recovery` - v1.1.4):**
  - 自动把每台机种进度记录至 `.ssbom_project.json`，次日重启可通过绿色提示横幅或 **`📂 打开进行中的项目...`** 直达步骤 3 / 4，且自动防止覆盖成员已填文件。
- **UX/UI 全面升级、表格自由自适应 (`Auto-Fit`) 与 1366×768 / 高 DPI 适配 (v1.1.3):**
  - 全软件 14 张数据表/树均支持双击表头分隔线或右键自适应列宽，并在表格 1.2 输入代码后自动识别机种与联动筛选人员。
- **SAP R3 跨工厂连接（VN Plant 2200 / CN Plant 2100）与一键上传错误日志 (v1.1.2):**
  - 内置工厂预设切换与 `P1J` Message Server 直连，帮助菜单支持一键上传诊断日志（`error_logs`）到局域网共享服务器。
- **越 / 日 / 中三语实时无缝切换（`1,863` 组 1 对 1 同步译文 - v1.1.0):**
  - 同步 `locales/vi.json`、`locales/ja.json` 与 `locales/zh.json` 共 **`1,863`** 条译文键，运行中实时热切换语言及日期数字显示习惯，且保持 SAP/TC24/Excel 底层格式不变。

## 1. 安装与更新

### 1.1 首次安装

运行以下安装程序：

```
\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\SSBOM_Manager_Setup_1.3.0.exe
```

安装完成后打开软件，右下角状态栏显示当前版本号（**`v1.3.0`**）。

### 1.2 通过 LAN 更新

当 LAN 共享目录 `release_update` 中发布新版本时，软件会自动提示 **“发现新版本！”（Có Phiên Bản Mới Sẵn Sàng!）**，列出当前版本、目标版本、包体积（实际发布包 `v1.2.4 → v1.2.5` 对应 `.mpdelta` 差分包 **`4.58 MB`** / `4,798,777 字节`、变更 `5 个文件` 与 `HASH_ONLY_LAN` 策略）及更新说明。

- 点击 **“立即下载并更新”**，优先通过 `.mpdelta` + NTFS 硬链接（`os.link`，缺失基线时自动回退至 `.mpupdate` 全量包）极速升级并经 `--wait-for-pid` 平稳重启。
- 若点击 **“稍后”**，软件将在后台静默预缓存安装包并在下次启动时生效。也可随时在菜单 **“帮助 → 检查更新...”** 手动检查。

![软件更新对话框（展示 v1.2.4 至 v1.2.5 差分更新）](images/g27_software_update.png)

*(截图按 v1.2.5 发布包元数据模拟弹窗展示；实际在线覆盖更新未在本沙盒中重复触发。)*

## 2. 示例使用的数据

本文全部操作演示及最新截图均基于局域网 **Leo DMT** 实际生产数据（`LEO\DMT_BOM`），经**只读复制至本地隔离沙盒**后完整跑通流程（LAN 共享原始文件 `100%` 保持原样未做任何写入）：

| 项目 / 示例文件 | 实际使用的验证数据 |
|---|---|
| Model 与阶段 | **`Leo`** — **`DMT`** 阶段（文件夹标识 `maT`），包含 2 个衍生机种：**`T10C213NL1`**（*LeoPRT*）与 **`T10C2D3NL1`**（*LeoMFP*） |
| 基线数据源 (`13/11/2026`) | PLM 原始导出文件（`T10C213NL1` 2,217 行；`T10C2D3NL1` 3,121 行）与 `R3_T10C213NL1_13_11_2026.xls`（725 项物料）/ `R3_T10C2D3NL1_13_11_2026.xls` |
| 成员 CTTT 数据 | `T10C213NL1` 涉及 **9 名 PE 工程师**（`Chinh_mecha1.1`, `Hung_mecha1.1`, `Khai_mecha1.1`, `KhiemA_mecha1.1`, `Nghia_mecha1.1`, `Nguyet_mecha1.1`, `Phan_mecha1.1`, `Thuan_mecha1.1`, `VietA_mecha1.1`）；`T10C2D3NL1` 共 **10 名 PE 工程师**（含 **`Minh_mecha2.1`**） |
| 更新数据源 (`19/11/2026`) | 新版 `PLM` 与 `R3_T10C213NL1_19_11_2026.xls`（725 项 R3 物料），用于步骤 4 BOM 增量更新与不整合筛选 |
| Design Rev List | 真实设计发布清单 **`Leo_DMT_Rev_List_Rev02.xlsx`**（`Ver 02`，发布日期 `2026-11-18`，作者 `大西`，包含 `本体` 与 `梱包` 工作表） |

安全与测试范围说明：

- 设置及邮件窗口中的所有 TC24、SAP 账号密码与个人邮箱已全部掩码处理（如 `<tài khoản TC24>`、`pe_leader@company.local`）。
- 演练期间始终开启 **测试模式 (Test Mode)**，未向真实收件人发送邮件，也未实时登录 Teamcenter/SAP 服务器。

## 3. 界面概览

主窗口由顶部菜单栏、快捷工具栏以及 **“组长 (Trưởng Nhóm)”** 与 **“工序成员 (Thành Viên Công Đoạn)”** 两大工作区组成；底部状态栏集成 **`📋 日志 (Ctrl+L)`** 实时日志停靠面板开关、TC24 / SAP R3 状态灯及版本标识 **`v1.3.0`**。

- **帮助菜单 (`帮助`):** **`使用指南 (F1)`**、**`检查更新...`**、**`打开错误日志目录 (Crash Logs)...`**、**`向服务器发送诊断日志 (00_KDTVN Common)`**、**`关于软件...`**。
- **工具栏按键：** `下载 BOM (PLM/SAP)`、`管理 PLM BOM 过滤器`、`对现有文件应用过滤器`、`更新最新 BOM (PLM & R3)`、`🔍 CTTT_Total 差异快速查看`、`✅ 导入与比对 Rev 清单`、工作区切换、主题切换 `[Ctrl+T]` 与语言下拉框（`Tiếng Việt` / `日本語` / `中文`）。

| 快捷键 | 快速打开功能 |
|---|---|
| `Ctrl+D` | 自动下载 BOM (PLM Teamcenter / SAP R3) |
| `Ctrl+B` | 打开 **PLM BOM 过滤器管理 (`BolocBom`)** |
| `Ctrl+Shift+B` | 打开 **对磁盘现有 PLM 文件应用过滤器** |
| `Ctrl+U` | 打开 **更新最新 BOM (`PLM` & `SAP R3`)** |
| `Ctrl+Shift+V` | 打开 **CTTT / R3 / PLM 数量差异快速查看与 K列保存** |
| `Ctrl+Shift+R` | 打开 **导入与比对设计 Rev List (DMT/PMT) vs R3 `RevLev`** |
| `Ctrl+T` | 实时切换 **明亮 / 暗色主题** |
| `Ctrl+L` | 显示 / 隐藏窗口底部的 **运行日志面板 (`Log Dock`)** |
| `Ctrl+,` | 打开 **系统设置** 对话框（5 个标签页） |
| `F1` | 打开 **三语交互式使用指南 (HTML)** |
| `Alt+F4` | 退出软件 |

### 3.1 明亮/暗色主题与多语言实时切换（Tiếng Việt / 日本語 / 中文）

- **明亮 / 暗色 / 跟随 Windows 系统主题：** 点击工具栏主题按钮或按 **`Ctrl+T`** 可在明亮 (*Slate Industrial*) 与暗色模式间即时切换；在“系统设置 → 界面与语言”中还可选第三项 **跟随 Windows 系统设置**。
- **三语实时热切换（`Tiếng Việt` / `日本語` / `中文`）：** 通过工具栏右上角下拉框、顶部“语言 (Language)”菜单或系统设置切换语言后，全软件 **`1,863`** 条译文会在不重启的情况下立即更新主界面及全部已打开弹窗。

![日语界面主窗口（显示 Leo DMT 项目）](images/g28_i18n_ja.png)

![日语界面系统设置（主题与显示语言页签）](images/g30_settings_ja.png)

![简体中文界面主窗口（显示 Leo DMT 项目）](images/g29_i18n_zh.png)

![简体中文界面系统设置（主题与显示语言页签）](images/g31_settings_zh.png)

![暗色主题：步骤 1 建立 Leo DMT 项目](images/g25_dark_step1.png)

![暗色主题：步骤 4 Leo DMT 主 BOM 比较看板](images/g26_dark_step4.png)

### 3.2 系统设置

通过菜单 **系统 → 系统设置**（**`Ctrl+,`**）打开，包含 **5 个标签页**：

**1. Teamcenter TC24：** 门户地址、账号、密码、浏览器、无头模式 (Headless)、超时等待与“检查 TC24 连接”按钮。

![Teamcenter TC24 配置页签](images/g20_settings_tc24.png)

**2. SAP R3：** 顶部新增 **工厂配置预设 (Preset)**，可一键切换 **VN (`KDTVN - 越南工厂 Plant 2200`)** 与 **CN (`Plant 2100`)**；下方包含 System ID (`P1J(ERP60-AWS)-VN`)、Client (`100`)、SAP 用户与密码、语言 (`EN`)、Plant (`2200`)、BOM Usage (`pp01`)、Alternative (`01`)、`saplogon.exe` 路径与“检查 SAP GUI 连接”按钮。

![SAP R3 配置页签（带 VN/CN 工厂预设）](images/g21_settings_sap.png)

**3. 路径与邮件（数据路径）：** 项目根目录、Master Fix Serial Tool、报告输出目录、局域网共享人员数据库 (`ssbom_master.db`) 及 LAN 自动更新目录。

![数据路径配置页签](images/g22_settings_paths.png)

**4. 界面与语言 (UI Theme)：** 在同一页签内集中提供 **界面主题**（浅色 / 深色 / 跟随 Windows 系统）与 **显示语言**（`Tiếng Việt` / `日本語` / `中文`），无需重启即时热重载。

![界面主题与显示语言配置页签](images/g23_settings_theme.png)

**5. 邮件与模板 (Email Mẫu Form)：** 开关 **测试模式 (Test Mode)**、测试收件人 (To/CC) 与局域网标准表单模板路径（`file_loaimay_nhommail.xlsx`、`formnguoidung.xlsm`、`form_ssbom.xlsm`）。

![邮件及标准模板配置页签](images/g24_settings_email.png)

提示：测试模式开启期间所有发出邮件均会转向测试收件人（见 4.5、4.17 及第 6 节）；正式运行请关闭测试模式。

## 4. 组长的操作流程

“组长”工作区按 **`1. 项目设置 & 人员分配`**、**`2. 获取 & 处理BOM数据源`**、**`3. 跟踪与汇总负责人文件`**、**`4. 主BOM对比 & 报告`** 四个顺序标签页推进，顶部始终显示 4 张进度 KPI 卡和 3 个快捷操作按钮。

### 4.1 步骤 1. 建立项目与分工

**Leo DMT** 多衍生机型联合演练步骤：

1. 在 **1.1** 选择 Model：`Leo`，生产阶段：**`DMT`**（对应目录后缀 `maT`），并选定根目录。
2. 在 **1.2** 机种代码表中同时加入 **`T10C213NL1`**（*LeoPRT*）与 **`T10C2D3NL1`**（*LeoMFP*）。
3. 在 **1.3** 人员分配表勾选负责 Leo 的 **10 名工程师**（`Chinh_mecha1.1`, `Hung_mecha1.1`, `Khai_mecha1.1`, `KhiemA_mecha1.1`, `Minh_mecha2.1`, `Nghia_mecha1.1`, `Nguyet_mecha1.1`, `Phan_mecha1.1`, `Thuan_mecha1.1`, `VietA_mecha1.1`，其中 `Minh_mecha2.1` 仅对应 *LeoMFP*）。
4. 点击 **“Khởi Tạo Thư Mục && Phân Công”**（创建目录并分工）。

![步骤 1：配置 Leo DMT 多衍生机种项目与人员](images/e01_step1_setup.png)

软件按机种分类精准生成文件包（`T10C213NL1` 9 份，`T10C2D3NL1` 10 份），结构为 `<根目录>\Leo\<机种代码>\<负责人>.xlsm`：

> Đã tạo xong danh sách BOM và các gói file CTTT của phụ trách được phân lập theo từng dòng máy: Model 'Leo': 2 mã máy
> Cấu trúc: `<Thư mục gốc>\Leo\<Mã máy>\<Tên phụ trách>.xlsm`

![步骤 1：创建完成的 Leo DMT 机种目录](images/e02_step1_created.png)

**次日继续未完成项目 (`ResumeProjectDialog`)：**

- 再次启动时，可通过 1.1 绿色检测条一键续接进度，或点击 **`📂 打开进行中的项目...`** 使用快速搜索、隐藏草稿/备份复选框、打开目录、删除项目、一键清理垃圾、从磁盘选取父文件夹加载多机种，并选定目标跳转步骤后点击 **`▶ Tiếp Tục Dự Án Đã Chọn`**。

![打开进行中的项目对话框（已扫描出 2 台 Leo DMT）](images/g36_resume_project.png)

### 4.2 管理 Model 与机种代码

点击 1.1 中的 “Quản lý Model & Mã máy...” 可管理机型与阶段字典、4 位代码列表及各部门邮件发送组（To/CC1/CC2...）。

![Model 与机种代码管理对话框](images/g16_model_manager.png)

### 4.3 人员名单管理（Roster Management）

点击 1.3 中的 “Quản lý nhân sự...” 打开连接共享库 `ssbom_master.db` 的工程人员名册。支持按姓名/账号检索、按部门与 **`Loại máy`（机种）** 筛选、双击或表单编辑并自动暂存（`_dirty_records` 琥珀色高亮且切换成员不丢失）、按住 `Ctrl`/`Shift` 多行批量编辑及一键 **`💾 Cập nhật tất cả (N)`** 事务写入 SQLite / 导出 Excel。

![人员名单管理对话框](images/g15_roster.png)

### 4.4 扫描 PCD 计划

点击 1.1 中的 “Quét Kế Hoạch PCD” 可从月度生产计划 Excel（支持 SharePoint 自动拉取或本地选择）扫描新增机种并批量初始化文件夹与任务包。

![PCD 计划扫描对话框](images/g17_pcd_scan.png)

*(编写本文时未接入实际计划表，图像展示未载入数据时的真实界面。)*

### 4.5 向负责人发送分工邮件

点击 1.1 中的 “Gửi Mail Phụ Trách”，软件按产品线自动整理收件人与标准化通知正文，提供富文本编辑器及“在 Microsoft Outlook 中打开” / “直接通过 Outlook 发送”按钮。

![向负责人发送分工邮件预览（测试模式开启）](images/g18_mail_assign.png)

*(测试模式启用时正文顶端显示重定向提示及正式收件人列表；编写本手册时未发送真实邮件。)*

### 4.6 步骤 2. 获取并处理 BOM 来源

初始状态下“2.2 数据源状态表”两列均显示 `Thiếu file`（缺少文件），下方集成下载、本地导入、Level 1..6 过滤备份、规则配置、BOM 树编辑与重过滤功能。

![步骤 2：尚未加载文件前的状态](images/e03_step2_before.png)

### 4.7 从 PLM (Teamcenter) 和 SAP R3 自动下载

点击步骤 2 按钮或工具栏 **`Ctrl+D`** 打开三步下载向导：

1. 粘贴机种清单（带日期后缀的编码会自动规范化为 10 位编码），或点击 **`🔍 扫描并加载代码...`**、**`📁 同步至机种文件夹...`**（自动把散落的 `PLM_*`/`R3_*` 分配到已建目录并归档旧版至 `capnhat/old/`），亦可使用绿色检测横幅一键导入（如 `2/2 个新机种目录` ➔ **`🆕 加载 2 个新代码`** / **`⚡ 全部加载 (2)`** / **`📂 详情...`**）。
2. 在配置区可开启下载后自动 **`BolocBom`** 裁剪；在 **Siemens Teamcenter (TC24)** 页签可勾选 14 列标准化与 **`Iris*` Second Source (`3V...`) 自动抓取合并**；在 **SAP R3** 页签可设定 `Plant` / `Usage` / `Alt` / 生效日期、勾选 **`按代码单独指定生效日期`** 及 **`下载完成后自动退出账号并关闭 SAP GUI`**。
3. 底部栏支持并行下载 PLM & R3 或单独下载，并提供 **`📤 发送错误日志`** 及 **`🔄 立即打开继承BOM更新`** 快捷入口。

![自动下载 BOM 对话框：Teamcenter TC24 标签页](images/g01_plm_download_tc24.png)

![自动下载 BOM 对话框：SAP R3 标签页](images/g02_plm_download_sap.png)

![目录与项目机种代码扫描界面](images/g03_bom_scan.png)

*(编写本指南时未实时登录 TC24 与 SAP 服务器，截图用于记录 Leo DMT 项目上下文中的真实弹窗布局。)*

### 4.8 读取磁盘上已有的 BOM 文件

1. 点击 **“Nạp Tệp Sẵn Có Từ Ổ Đĩa”** 导入 **`13/11/2026`** 基线源文件：`T10C213NL1`（生 PLM `2,217` 行 `543,172 字节` + `R3_T10C213NL1_13_11_2026.xls` `212,714 字节`）与 `T10C2D3NL1`（生 PLM `3,121` 行 + R3），两台状态均切换为 **`Sẵn sàng`**（就绪）。

![步骤 2：从磁盘导入两台 Leo 基线源文件后](images/e04_step2_imported.png)

2. 点击 **“Lọc BOM TC24 Level 1..6 & Sao Lưu”**，原文件备份至 `backupTC14full/` 并按 **`Leo` 的 49 条 `BolocBom` 规则** 完成裁剪：
   - **`T10C213NL1`**：`2,217 行 → 939 行`（裁剪掉 **1,278 行子件**，体积降至 `61,528 字节`）。
   - **`T10C2D3NL1`**：`3,121 行 → 1,207 行`（裁剪掉 **1,914 行**）。

![步骤 2：应用 Leo 49 条规则过滤 Level 1..6 之后](images/e05_step2_filtered.png)

### 4.9 设置 PLM BOM 过滤器 (BolocBom)

通过工具栏（**`Ctrl+B`**）或步骤 2 打开，左侧列出各机型规则数量（例如 **`Leo (49 条规则)`**，已有快照带 **`🌳`** 徽标），右侧展示 `Full`/`Part` 规则明细及新增表单，底部包含 **`🌳 在 BOM 树上查看/编辑...`** 等按键。

![PLM BOM 过滤器管理对话框（Leo 49 条规则）](images/g04_filter_config.png)

### 4.10 在 BOM 树上直接查看与编辑过滤规则

点击 **`🌳 在 BOM 树上查看/编辑...`** 即可直接从 LAN 共享数据库（`ssbom_master.db`）的 gzip 快照秒开 **`Leo`** 的分级 BOM 树，绑定 `rule.id` 精准修改并增量保存（`diff-save`），并在标签页 2（**`📋 未匹配规则`**）查看或清理不适用于当前衍生树的其他规则。

![BOM 树上直接查看编辑 Leo 规则与未匹配规则页签](images/g34_visual_builder_edit_tree.png)

### 4.11 对已有文件应用过滤器

通过工具栏（**`Ctrl+Shift+B`**）或步骤 2 打开，直接对磁盘上的 `PLM_*.xlsx` 再次应用裁剪规则。以 `PLM_T10C213NL1.xlsx` 原文件副本（`Leo` 49 条规则）实测：**`2,217 行 → 939 行（共删除 1,278 行子组件）`**，并自动在 `backup_before_filter/` 生成带时间戳备份。

![对已有 PLM 文件应用过滤器：执行前](images/g06_standalone_before.png)

![对已有 PLM 文件应用过滤器：执行后（2,217行 → 939行）](images/g07_standalone_after.png)

### 4.12 步骤 3. 负责人录入（"Thành Viên Công Đoạn" 界面）

工程师在“工序成员”界面打开个人分配文件并录入物料明细：

1. 点击 **“Mở file phân công...”**（或 “Chọn thư mục máy...”）打开 `T10C213NL1` 的 **`Nguyet_mecha1.1.xlsm`**；若文件只读锁定可点击 **`Mở khóa chỉnh sửa file`**（Unlock）解锁。
2. 分配栏顶部自带 **5 枚快捷辅助按钮**（`Nạp PLM & R3 đối chiếu...`、`Cập nhật BOM (PLM/R3)...`、`🔍 Xem Nhanh Sai Khác CTTT`、`✅ So Sánh Rev List`），便于工程师自助对账。
3. 成员工作区包含 **3 个标签页**：
   - **标签页 1 `1. Linh kiện CTTT (A:N)`**：支持 `Thêm dòng`、`Nhập từ Excel/CSV...` 与从 Excel 直接 **`Dán Clipboard`** 粘贴（`Nguyet_mecha1.1` 在 `T10C213NL1` 录入 **182 行**，在 `T10C2D3NL1` 录入 **193 行**）。

![成员界面：Nguyet_mecha1.1 已录入 182 行 CTTT](images/e07_member_entered.png)

   - **标签页 2 `2. Quản lý MSI (35 Unit)`**：管理 35 单元及主机 Barcode 与 MSI 3 位固定字符（配快速编辑区与一键更新按钮）。
   - **标签页 3 `3. Nhãn LCP 7980 / 7990`**：管理 LCP 7980 标签、高压 7990 标签及贴附位置/检查规格说明。

![成员界面 标签页2（MSI 35 单元管理）与标签页3（LCP 7980/7990 标签）](images/g38_member_msi_label.png)

4. 点击 **“Kiểm tra Sơ bộ (Self-Check PLM & R3)”** 进行个人预对账（共用件出现 `NG` 的原理说明见第 6 节）。

![成员界面：执行 Self-Check 预核对后](images/e08_member_selfcheck.png)

5. 点击 **“Xác nhận Hoàn Thành (Đóng dấu Q2 = OK)”** 写入 `CTTT!Q2 = OK` 并保存文件。

![成员界面：确认完成并盖章 Q2 = OK](images/e09_member_submitted.png)

### 4.13 跟踪与汇总（标签页 3）

组长端标签页 3 提供按机种筛选、`Quét trạng thái ngay`（6 线程后台异步扫描，22–50+ BOM 不卡界面）、`Đồng bộ DS Phụ trách`（同步增删人员并移走被取消成员文件至 `phutrach/old_removed/`）及 **`Tự động quét mỗi 15 giây`**（每 15 秒自动刷新）。

- **全量汇总与指定机种汇总并行支持 (v1.3.0)：** 全部达标时可直接点击 **“TỔNG HỢP DỮ LIỆU THÀNH VIÊN”** 一次汇总；若大项目中仅部分机型已 100% OK，顶部会显示 **`X/N 台已 100% OK`**，点击 **`🎯 汇总指定 / 已OK机型`** 即可仅汇总所选机型（或在查看未填 `Q2 = OK` 负责人的实际数据行数并确认后放行），自动预选并跳转至步骤 4。

当 Leo DMT 全部 **19/19 份文件**（`T10C213NL1` 9 份 + `T10C2D3NL1` 10 份）均为 `Q2 = OK` 时，点击 **“TỔNG HỢP DỮ LIỆU THÀNH VIÊN”** 共汇总 **`1,662 行`** 实际组件（`T10C213NL1` **724 行**［Chinh 88, Hung 62, Khai 0, KhiemA 11, Nghia 45, Nguyet 182, Phan 15, Thuan 129, VietA 192］；`T10C2D3NL1` **938 行**［含 `Minh_mecha2.1` 118 行］）。

![步骤 3（组长）：19/19 份文件均已 OK，就绪可汇总](images/e11_step3_all_ok.png)

### 4.14 步骤 4. 状态看板总览、快速检索与单台/批量生成汇总 BOM（标签页 4）

4.1 区域呈现双列异步看板（**`⏳ Chưa có BOM Tổng`** / **`✅ Đã có BOM Tổng`**）、快速搜索栏、**`📋 指定选择...`** 多机种弹窗（支持搜索、按未生成/PLM+R3齐全筛选及**从 Excel 粘贴机型代码**）、模板切换（**`Form chuẩn PE (form_ssbom.xlsm)`**［11 列 `A..K` 标准，100% 保留 VBA 与数据透视表］或 **`Form hiện đại (Python)`**）以及**双模式汇总按钮**：

- **`🎯 汇总指定BOM`**（仅运行已勾选机种；未勾选时仅汇总当前下拉框单台）与待生成卡片上的一键 **`⚡ 生成`**。
- **`⚡ 一键汇总全部 (N台)`**（共享单个 Excel COM 会话一次跑完整个项目）。批量运行期间，每完成一台卡片即刻移入已生成列并刷新 KPI，同时支持点击 **`⏹ 当前机型后停止`** 平稳中止。
- Leo DMT 示例生成 **`BOM_T10C213NL1.xlsm`**（**`1,442,242 字节`** / `1,408 KB`，7 个工作表，3 个数据透视表，完整保留 `vbaProject.bin`）与 **`BOM_T10C2D3NL1.xlsm`**（**`1,490,375 字节`**），源文件自动归档至 `capnhat\old\` 与 `phutrach\`。

![步骤 4：双列看板（1 台已创建 + 1 台待创建）](images/e13_step4_before.png)

![步骤 4：Leo DMT 两台机种总 BOM 均已创建完成](images/e14_step4_generated.png)

### 4.14b 还原 BOM 源文件 (Undo — 将负责人文件与 PLM/R3 移回 BOM 根目录)

如需重新修改成员文件或 PLM/R3，可在看板选中机种后点击 **`↩ Hoàn tác file nguồn`**（或 **`📂 Chọn thư mục ngoài Undo...`** 选择外部多级目录）。在预览框中确认 `T10C213NL1`（9 份 PT、1/1 PLM/R3）与 `T10C2D3NL1`（10 份 PT、1/1 PLM/R3）无 Excel 锁定冲突后，默认将 `BOM_*.xlsm` 移入 `capnhat/old/` 并将源文件安全退回机种根目录（`BOM_*_backup_*.xlsm` 历史备份保留不动）。

![BOM 源文件还原 (Undo) 预览确认框（Leo DMT 2 台）](images/g37_bom_undo_preview.png)

### 4.14c 快速查看 CTTT / R3 / PLM 数量差异、成员追溯与 K列保存 (Ctrl+Shift+V)

通过工具栏 **`Ctrl+Shift+V`**、步骤 4、看板卡片 **`🔍 Xem Nhanh`** 或成员端打开。对 `BOM_T10C213NL1.xlsm` **只读**重算后显示：**总计 `725` 项 BOM 物料**，其中 CTTT 已填 **`631` 项**（**`598 OK`**、**`33 NG`**［多录 `6`、少录 `4`、未说明 NG `22`］）以及 **`94` 项漏录 (`SL CTTT = 0`)**：

![快速查看 CTTT_Total 标签页 1：按物料差异及明细定位](images/g32_cttt_quick_view_parts.png)

1. **标签页 1：** 点击任意异常物料（例如 `7BB700308H`）可在下方同步追溯 `CTTT` 逐条录入与 `R3 / PLM` Level 2 单元推断归属。
2. **标签页 2：** 按成员统计多录、少录、漏录 `=0` 及置信度档位（精确 / 按 Unit 推断 / 共用疑似），支持 **`🔎 Lọc sang Tab 1`** 与 **`📋 Chép Tin Nhắn Nhắc`**。
3. **在线编辑保存 K列：** 双击/`F2` 修改任意选项卡的 **`Giải thích (K ✎)`** 后点击 **`💾 Lưu Cột K (N)`** 经 Excel COM 写回工作簿（亦可点击 **`📥 Xuất Excel Tóm Tắt`** 导出独立双表报告）。

![快速查看 CTTT_Total 标签页 2：按负责人统计与 K 列编辑](images/g33_cttt_quick_view_members.png)

### 4.14d 导入与比对设计 Rev List (DMT/PMT) vs R3 RevLev 及生成 Rev_List 工作表 (Ctrl+Shift+R)

点击工具栏 **`Ctrl+Shift+R`**、步骤 4 或成员界面，导入 **`Leo_DMT_Rev_List_Rev02.xlsx`**（`Ver 02`，`2026-11-18`，自动读取 `本体` + `梱包` 并兼容旧版 *Virgo / Spica / Sirius* 格式的 `品目テキスト` / `部品名` 列）：

- 启用机种过滤后自动匹配 **`T10C213NL1`** 列，提取该机型使用物料 **`677` 项**（全量 `725` 项）；可在 **`本生産 Rev`**（默认 **`★`**）与 **`先行組立 Rev`** 之间实时切换基准。界面统计：**`622 OK | 28 差异/空 (NG) | 24 R3 未录入 | 7 先行↔本生产不一致 | 48 仅在 R3 存在`**。

![导入与比对设计 Rev List (Leo DMT Rev02) vs R3 RevLev](images/g35_rev_list_compare.png)

- 点击 **`💾 Nạp Sheet 'Rev_List' vào BOM Này`**（或 **`📚 Nạp Hàng Loạt (2 BOM)`**）可在 `R3` 表后写入 **15 列（`A..O`）动态公式 `Rev_List` 工作表**。第 2 行 Excel 实时公式统计分为：**`Tổng mã: 677 | OK: 622 | NG Rev: 28 | Thiếu R3: 17 | Trống Rev TK: 10`**；内置 `INDEX/MATCH` 拉取 R3 RevLev（J 列）、`OK/NG` 条件格式（K 列）以及自动关联 `CTTT` 责任人的 **`L列: Người Phụ Trách (CTTT)`**（突出 `J4:L4` 绿底），同时完整保留 VBA 宏与透视表。

![Excel 中的 Rev_List 15 列动态公式工作表（含 CTTT 负责人动态列）](images/g39_excel_rev_list.png)

### 4.15 把新的 PLM、R3 更新到 BOM 文件

点击工具栏 **`Ctrl+U`** 或步骤 4 三枚专项更新按钮，自动继承 O/P/Q 三列说明与负责人并刷新全部数据透视表。使用 **`13/11 → 19/11/2026`** 的真实 PLM 与 `R3_T10C213NL1_19_11_2026.xls`（725 项物料）实测：

1. 扫描机种目录后勾选将旧文件移入 `'capnhat\old\'`，点击 **`Cập nhật cả PLM & R3`**。
2. 经由真实 Excel COM 执行约 **`47.6 秒`** 完成 **`725` 项 R3 更新**、透视表重建与源文件归档。

![BOM 更新对话框：扫描 T10C213NL1 目录之后](images/g08_update_dialog_scanned.png)

![BOM 更新对话框：完成 19/11 数据更新（耗时 47.6 秒）](images/g09_update_dialog_done.png)

![更新完成提示弹窗](images/g10_msg_update_done.png)

| 检查项 | 更新前 (`13/11`) | 更新后 (`19/11`) |
|---|---|---|
| BOM 文件体积 | `1,442,242 字节` | `2,024,012 字节` |
| 工作表数量 | `7` 个表（`Tongket`, `List JIG`, `MSI_7980_7990`, `CTTT`, `PLM`, `R3`, `CTTT_Total`） | `9` 个表（自动备份 **`PLM_old`** 与 **`R3_old`**） |
| 数据透视表数量 | `3` 个 | `5` 个（已刷新并重建缓存） |
| VBA 宏 (`vbaProject.bin`) | 有 | 有 |

### 4.16 筛选不一致数据（NG / #N/A）

更新后点击步骤 4 的 **“Lọc Bất Đồng Bộ (NG/#N/A)”** 隐藏 `OK` 行，仅保留差异与缺失项。`BOM_T10C213NL1.xlsm`（嵌入 `Rev_List` 并完成筛选后总大小 **`2,104,822 字节`**、**10 个工作表**）实测结果：

- **Sheet `CTTT`：** **`70` 项 `NG/#N/A`**
- **Sheet `PLM`：** **`54` 项缺 CTTT (`#N/A`)**
- **Sheet `CTTT_Total`：** **`33` 项总数差异（R3 / PLM）**

![不一致数据筛选结果弹窗（CTTT 70 / PLM 54 / CTTT_Total 33）](images/g11_msg_filter_done.png)

使用真实 Microsoft Excel（只读）打开查看筛选效果：

![Excel 视图：已筛选 CTTT 工作表](images/g12_excel_cttt.png)

![Excel 视图：已筛选 PLM 工作表（显示前 22 行 #N/A 缺项）](images/g13_excel_plm.png)

![Excel 视图：已筛选 CTTT_Total 工作表（33 项差异）](images/g14_excel_cttt_total.png)

### 4.17 向管理者发送 BOM 确认邮件 & 二级 Outlook 邮件系统

点击步骤 4 的 **“Gửi Mail Nhờ Quản Lý Check BOM...”** 或展开 **“4.3 二级 Outlook 邮件发送系统”**，可在 **流程 1（向成员提醒 18 项检查）** 与 **流程 2（向管理层汇报对账报告并自动附带 `BOM_*.xlsm`）** 之间切换。配备 Word/Outlook 级富文本工具栏（字体、字号、**B/I/U**、字色、高亮、对齐、列表、插表、**恢复模板**、**展开/收起**、**大窗口全屏**），并支持“在 Microsoft Outlook 中打开”或“直接发送”。

![步骤 4 二级邮件系统及富文本编辑器工具栏](images/g40_step4_email_2tier.png)

![发给管理层的 BOM 检查确认邮件预览（测试模式开启）](images/g19_mail_manager.png)

*(截图均在测试模式下完成，未发送真实生产邮件。)*

### 4.18 JIG 与 4M 评估（4.2 栏）

步骤 4 的 “4.2 Quản lý Danh Mục Master List JIG & Đánh Giá 4M (KTSX)” 支持选择 JIG 机种、从 Master List 载入、勾选 4M 变更状态、记录评审结论与 KTSX 确认人及日期（本次示例未执行真实 4M 数据录入）。

## 5. 编写本文时已执行与未执行的项目

| 功能模块 | 验证状态（基于 Leo DMT 隔离沙盒） |
|---|---|
| 建立多衍生项目 `T10C213NL1` + `T10C2D3NL1`、分工 9/10 名成员（步骤 1） | 基于 `LEO\DMT_BOM` 副本实测通过 |
| 磁盘导入 PLM/R3 并按 `Leo` 49 条 `BolocBom` 规则过滤（步骤 2） | 实测通过（`2,217→939`、`3,121→1,207`） |
| 成员录入（`Nguyet_mecha1.1` 182 行）、MSI/Label 页签、Self-Check 及 19/19 汇总（步骤 3） | 实测通过（累计汇总 `1,662` 行） |
| 生成总 BOM（`form_ssbom.xlsm` + 透视表）（步骤 4） | 实测通过（`BOM_T10C213NL1.xlsm` 1.44 MB、`BOM_T10C2D3NL1.xlsm` 1.49 MB） |
| 导入 `Leo_DMT_Rev_List_Rev02.xlsx` 对比及 Excel COM 写入 15 列 `Rev_List` | 实测通过（677 项：`622 OK / 28 NG / 17 Thiếu R3 / 10 Trống Rev TK`） |
| `13/11 → 19/11` BOM 增量更新与 `NG/#N/A` 筛选（真实 Excel 打开核验） | 实测通过（`CTTT: 70`、`PLM: 54`、`CTTT_Total: 33`） |
| `CTTT_Total` 快速查看、Undo 还原、BOM 树编辑、系统设置与三语/明暗主题切换 | 已实机运行、拍摄 `v1.2.5` 画面并通过 `pytest` 单元测试 |
| 实时登录 Teamcenter TC24 / SAP R3 在线下载 | 未执行（演练期间仅检查设置界面与下载弹窗状态，不连外库） |
| 真实月度计划表 PCD 扫描 & 4.2 栏 JIG/4M 实际评审 | 未执行 |
| 通过 Outlook 发送真实邮件 & `.mpdelta` 实机自动更新安装 | 未执行（全程启用测试模式／软件更新窗口按 v1.2.5 参数构建） |

## 6. 备注

- **关于成员界面 `Self-Check` 显示 `NG` 的原因：** 成员工作区的预核对函数（`run_preliminary_self_check`）直接以**单名成员各自的 CTTT 明细数量**去对比**整台机种 `PLM` 与 `R3` 的总需求量**。因此，若某一零件（如多工位共用螺丝 `7BB...`）由多名工程师分摊在不同 Sub-Unit 中各自录入，或当 `Rev PLM ≠ Rev R3` 时，即使全组汇总后的 `CTTT_Total` 为 **`OK`**，单人视角下仍可能显示 **`NG`**（数量少于整机总数或 Rev 差异）。总装对账请以步骤 4 汇总后及 **`CTTT_Total` 差异快速查看 (`Ctrl+Shift+V`)** 为准。
- **原始数据隔离与测试模式：** 本手册所有验证及截图均在独立复制的本地沙盒中完成，未对局域网 `LEO\DMT_BOM` 写入任何字节。团队正式启用时，请在 **系统设置 → 邮件与模板 (`Ctrl+,`)** 中确认关闭“测试模式”。
