#!/usr/bin/env python3
"""Audit i18n coverage across src/gui/** and src/ui/**.

Scans Python source files using AST to detect any user-facing string literals
(especially strings containing Vietnamese diacritics or strings passed directly
to Qt UI display APIs/dialogs) that do not go through `t(...)`.

Usage:
    python scripts/audit_i18n_coverage.py [--json]
"""

from __future__ import annotations

import argparse
import ast
import json
import re
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SCAN_DIRS = [
    PROJECT_ROOT / "src" / "gui",
    PROJECT_ROOT / "src" / "ui",
]

# Regex matching any Vietnamese diacritic character
VI_DIACRITIC_RE = re.compile(
    r"[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩ"
    r"òóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ"
    r"ÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨ"
    r"ÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ]"
)

# Translation call names recognized as valid i18n wrappers
I18N_FUNC_NAMES = {"t", "_t", "tr"}

# Logging / non-UI calls whose string arguments are internal technical logs
LOGGING_METHODS = {
    "debug",
    "info",
    "warning",
    "error",
    "critical",
    "exception",
    "log",
}

# Qt UI methods/classes that take display text as arguments
UI_DISPLAY_CALLS = {
    "QLabel",
    "QPushButton",
    "QCheckBox",
    "QRadioButton",
    "QGroupBox",
    "QAction",
    "setWindowTitle",
    "setText",
    "setTitle",
    "setPlaceholderText",
    "setToolTip",
    "setStatusTip",
    "setWhatsThis",
    "setHorizontalHeaderLabels",
    "setHeaderLabels",
    "addTab",
    "addMenu",
    "addRow",
    "showMessage",
    "information",
    "warning",
    "critical",
    "question",
    "about",
    "getOpenFileName",
    "getOpenFileNames",
    "getSaveFileName",
    "getExistingDirectory",
    "getText",
    "getMultiLineText",
    "getItem",
}

# Technical non-UI string exemptions (strictly limited to non-user-facing technical constants,
# Excel/DB schema column names, file system paths, internal tokens, and language self-names).
TECHNICAL_EXEMPT_EXACT: set[str] = {
    # Language native names in src/ui/i18n.py SUPPORTED_LANGUAGES
    "Tiếng Việt",
    "日本語",
    "中文",
    # Excel / DataFrame / DB schema column names & sheet names (data exchange contract, not UI)
    "TRANG CTTT",
    "MÃ LINH KIỆN",
    "TÊN LINH KIỆN",
    "SỐ LƯỢNG",
    "PHỤ TRÁCH",
    "Giải thích",
    "NGƯỜI",
    "MÃ LK",
    "TÊN",
    "TRANG",
    "SL",
    "GT",
    # Canonical MSI Unit identifiers in Excel formnguoidung template (rows 35+)
    "HONTAI(ký tự cố định hontai)",
    "AC CORD(dây điện)",
    "UNIT LOW VOLTAGE(bản mạch nguồn)",
    "PWB ASSY MAIN WITH SOFTWARE(bản mạch Main)",
    "FAX UNIT(bản mạch Fax)",
    "UNIT HIGH VOLTAGE(bản mạch cao áp)",
    "PWB ENGINE ASSY WITH SOFTWARE(bản mạch Engine)",
    "ASSY",
    # Excel workbook cell / header values written to output .xlsx/.xlsm files (data contract, not UI)
    "Mã Máy:",
    "Công đoạn:",
    "Phụ trách:",
    "Nhập dữ liệu chỉ thị thao tác lần đầu để tạo file So sánh BOM",
    "Kết quả",
    "Mã linh kiện",
    "Tên linh kiện",
    "Số lượng",
    "Tên người phụ trách",
    "Số lượng PLM",
    "So sánh số lượng CTTT và PLM",
    "Số lượng R3",
    "So sánh số lượng CTTT và R3",
    "So sánh Rev PLM và R3",
    "Check số lượng PLM và kết quả so sánh Rev PLM/R3",
    "Mã LK Barcode",
    "Mã UNIT/linh kiện bản mạch",
    "Tên UNIT",
    "3 ký tự MSI",
    "Điện áp",
    "Loại Label",
    "Tên phụ trách",
    "Kết quả so sánh",
    "Ghi chú",
    "Công đoạn quản lý",
    "Trang chỉ thị thao tác",
    "Mã label quản lý 7980",
    "Tên label quản lý 7980",
    "Mã label quản lý 7990",
    "Tên label quản lý 7990",
    "MÃ",
    "SỐLƯỢNG",
    # Internal DB / Excel / Session state / Search parser tokens & backward-compatible class constants
    "Tất cả",
    "(Tất cả)",
    "(Tất cả model)",
    "(Tất cả mã máy)",
    "(Không áp dụng)",
    "(Chưa định nghĩa)",
    "(CHƯA ĐẶT TÊN)",
    "Tất cả hướng xuất",
    "Cơ 1",
    "Cơ 2",
    "Cơ 3",
    "Điện",
    "Chờ xác nhận",
    "Đã nộp",
    "Chưa nộp",
    "/(Chưa nộp)",
    "MP (ma1 - tiền tố 110)",
    "không tìm thấy",
    "đang mở",
    "loại bỏ cả cụm",
    "#cụm ảo",
    "cụm ảo",
    "#có con",
    "có con",
    "#cụm",
    "#không con",
    "không con",
    "không có con",
    "#cắt con",
    "#cắt",
    "cắt con",
    "#bỏ cả cụm",
    "#bỏ cụm",
    "bỏ cả cụm",
    "bỏ cụm",
    "#quy tắc",
    "#đã chọn",
    "đã chọn",
    "quy tắc",
    "đ",
    # Backward-compatible class-level constants (UI uses t("leader.wizard.step*") / t("leader.step4.checklist_*"))
    "1. Lập Dự Án && Phân Công",
    "2. Tải && Xử Lý Nguồn BOM",
    "3. Theo dõi tổng hợp file của phụ trách",
    "4. So Sánh BOM Tổng && Báo Cáo",
    "1. Kiểm tra mã máy và hướng xuất chính xác.",
    "2. Đối chiếu số lượng CTTT với BOM PLM Teamcenter.",
    "3. Đối chiếu số lượng CTTT với BOM SAP R3 CS12.",
    "4. Kiểm tra Revision của từng linh kiện đồng bộ giữa PLM và R3.",
    "5. Kiểm tra linh kiện thuộc đúng Unit/Assy phụ trách.",
    "6. Phán định 3 ký tự cố định mã Barcode / MSI với Tool Master.",
    "7. Kiểm tra nhãn dịch vụ LABEL_COMMENT (SERVICE).",
    "8. Kiểm tra tem nhãn LCP 7980 (phần mềm).",
    "9. Kiểm tra tem nhãn 7990 (cảnh báo an toàn).",
    "10. Kiểm tra quy cách đóng gói và bao bì POLYBAG.",
    "11. Xác nhận điện áp và thông số nguồn AC CORD / Low Voltage.",
    "12. Rà soát danh mục linh kiện thay thế đợt này.",
    "13. Kiểm tra linh kiện có hiệu lực ngày sản xuất (không dùng linh kiện hết hạn).",
    "14. Rà soát giải trình cho tất cả linh kiện sai khác (cột O Sheet CTTT).",
    "15. Xác nhận không còn mã linh kiện rỗng hoặc lỗi #N/A.",
    "16. Tự đối soát sơ bộ tại chỗ (Self-Check).",
    "17. Xác nhận với KTSX về các thay đổi 4M liên quan công đoạn.",
    "18. Kiểm tra và xác nhận đóng dấu cờ Q2 = OK trong file CTTT.",
    # Technical tokens / Brand / System identifiers / Units that do not require translation
    "SSBOM",
    "BOM",
    "PLM",
    "SAP",
    "R3",
    "CTTT",
    "MSI",
    "TC14",
    "TC24",
    "TC2412",
    "CS12",
    "OK",
    "NG",
    "#N/A",
    "N/A",
    "SUB",
    "Unit",
    "Model",
    "Rev",
    "Level",
    "MP",
    "PP",
    "DMT",
    "PMT",
    "To:",
    "CC:",
    "Subject:",
    "F5",
    "Ctrl+Q",
    "Ctrl+T",
    "Ctrl+A",
    "Delete",
    "1",
    "2",
    "3",
    "0",
    "0%",
    "100%",
    "-",
    "—",
    "...",
    "•",
    "✓",
    "⚠",
    "✗",
    "⏳",
}

# Regex patterns for technical non-UI strings (e.g. UNC paths, Excel column header regexes, SQL/HTML tags)
TECHNICAL_EXEMPT_PATTERNS: list[re.Pattern[str]] = [
    # UNC or local file paths, URLs, or email address examples
    re.compile(r"^\\\\fstvn01\\", re.IGNORECASE),
    re.compile(r"^[A-Za-z]:\\"),
    re.compile(r"^https?://", re.IGNORECASE),
    re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
    re.compile(r"\.(xlsx|xlsm|xls|csv|json|db|exe|png|svg|ico)$", re.IGNORECASE),
    # Lowercase normalized column header tokens used in Excel/CSV parser matching
    re.compile(
        r"^(mã linh kiện|ma linh kien|tên linh kiện|ten linh kien|số lượng|so luong|"
        r"trang cttt|trang|mã máy|ma may|loại máy|loai may|tên máy|ten may|"
        r"ngày hiệu lực|ngay hieu luc|phụ trách|phu trach|phòng ban|phong ban|"
        r"công đoạn|cong doan|họ và tên|ho va ten|tài khoản|tai khoan|ghi chú|ghi chu|"
        r"nhóm mail|nhom mail|email|stt|no\.|no|model|seri|serial|qty|quantity|"
        r"part no|parts no|part number|item id|description|part name|parts text|sub|unit|"
        r"\(tấtcả\)|\(tấtcảmodel\)|tấtcả|all)$"
    ),
    # Pure punctuation, symbols, format placeholders, regexes, or hex colors
    re.compile(r"^[\s\d\W_]+$"),
    re.compile(r"^#[0-9A-Fa-f]{3,8}$"),
    re.compile(r"^\{[a-zA-Z0-9_:.]+\}$"),
    re.compile(r"^\(\?<"),
]


@dataclass
class AuditFinding:
    file: str
    line: int
    col: int
    kind: str
    text: str


def is_technical_exempt(text: str) -> bool:
    """Return True if the string is an exempted non-UI technical constant."""
    stripped = text.strip()
    if not stripped:
        return True
    if stripped in TECHNICAL_EXEMPT_EXACT:
        return True
    for pat in TECHNICAL_EXEMPT_PATTERNS:
        if pat.search(stripped):
            return True
    return False


def _get_call_name(node: ast.Call) -> str:
    """Extract function or method name from an ast.Call node."""
    func = node.func
    if isinstance(func, ast.Name):
        return func.id
    if isinstance(func, ast.Attribute):
        return func.attr
    return ""


def _is_logger_call(node: ast.Call) -> bool:
    """Check if the call is a logger method call like logger.info(...)."""
    func = node.func
    if isinstance(func, ast.Attribute) and func.attr in LOGGING_METHODS:
        if isinstance(func.value, ast.Name) and func.value.id in {"logger", "log", "logging"}:
            return True
    return False


class I18nCoverageVisitor(ast.NodeVisitor):
    """AST visitor that finds untranslated Vietnamese or UI display string literals."""

    def __init__(self, rel_path: str) -> None:
        self.rel_path = rel_path
        self.findings: list[AuditFinding] = []
        self._in_i18n_call: int = 0
        self._in_logger_call: int = 0
        self._in_stylesheet_call: int = 0
        self._in_subscript_slice: int = 0
        self._call_stack: list[ast.Call] = []
        self._docstring_nodes: set[int] = set()

    def mark_docstrings(self, tree: ast.AST) -> None:
        """Identify module, class, and function docstring AST nodes to ignore."""
        for node in ast.walk(tree):
            if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)):
                if node.body and isinstance(node.body[0], ast.Expr):
                    val = node.body[0].value
                    if isinstance(val, ast.Constant) and isinstance(val.value, str):
                        self._docstring_nodes.add(id(val))

    def visit_Subscript(self, node: ast.Subscript) -> None:
        self.visit(node.value)
        self._in_subscript_slice += 1
        try:
            self.visit(node.slice)
        finally:
            self._in_subscript_slice -= 1

    def visit_Call(self, node: ast.Call) -> None:
        call_name = _get_call_name(node)
        is_i18n = call_name in I18N_FUNC_NAMES
        is_log = _is_logger_call(node)
        is_style = call_name in {"setStyleSheet", "setFont", "QFont", "QColor", "get_styled_icon", "setObjectName", "setProperty"}

        if is_i18n:
            self._in_i18n_call += 1
        if is_log:
            self._in_logger_call += 1
        if is_style:
            self._in_stylesheet_call += 1

        self._call_stack.append(node)
        try:
            self.generic_visit(node)
        finally:
            self._call_stack.pop()
            if is_i18n:
                self._in_i18n_call -= 1
            if is_log:
                self._in_logger_call -= 1
            if is_style:
                self._in_stylesheet_call -= 1

    def visit_Constant(self, node: ast.Constant) -> None:
        if not isinstance(node.value, str):
            return
        if id(node) in self._docstring_nodes:
            return
        if self._in_i18n_call > 0 or self._in_logger_call > 0 or self._in_stylesheet_call > 0:
            return

        text = node.value
        if is_technical_exempt(text):
            return

        # 1. Check for Vietnamese diacritics anywhere outside t()
        if VI_DIACRITIC_RE.search(text):
            self.findings.append(
                AuditFinding(
                    file=self.rel_path,
                    line=node.lineno,
                    col=node.col_offset,
                    kind="vi_literal",
                    text=self._compact(text),
                )
            )
            return

        # 2. Check if directly passed to a Qt UI display call
        if self._call_stack and self._in_subscript_slice == 0:
            parent_call = self._call_stack[-1]
            call_name = _get_call_name(parent_call)
            if call_name in UI_DISPLAY_CALLS:
                # For QFileDialog static helpers, arg index 2 is the initial directory/file path (not UI text)
                if call_name in {"getOpenFileName", "getOpenFileNames", "getSaveFileName", "getExistingDirectory"}:
                    if len(parent_call.args) >= 3 and any(node is sub for sub in ast.walk(parent_call.args[2])):
                        return
                # Ignore pure ASCII technical codes without spaces that look like IDs/keys
                if re.search(r"[A-Za-z]{2,}", text) and not text.startswith("Q") and "{" not in text:
                    self.findings.append(
                        AuditFinding(
                            file=self.rel_path,
                            line=node.lineno,
                            col=node.col_offset,
                            kind=f"ui_call:{call_name}",
                            text=self._compact(text),
                        )
                    )

    @staticmethod
    def _compact(s: str, max_len: int = 90) -> str:
        one_line = s.replace("\n", "\\n").replace("\r", "").strip()
        if len(one_line) > max_len:
            return one_line[: max_len - 3] + "..."
        return one_line


def iter_python_files(dirs: Iterable[Path]) -> Iterable[Path]:
    for base in dirs:
        if not base.exists():
            continue
        for p in sorted(base.rglob("*.py")):
            if "__pycache__" in p.parts:
                continue
            yield p


def run_audit() -> list[AuditFinding]:
    all_findings: list[AuditFinding] = []
    for py_file in iter_python_files(SCAN_DIRS):
        rel = py_file.relative_to(PROJECT_ROOT).as_posix()
        source = py_file.read_text(encoding="utf-8")
        tree = ast.parse(source, filename=rel)
        visitor = I18nCoverageVisitor(rel)
        visitor.mark_docstrings(tree)
        visitor.visit(tree)
        all_findings.extend(visitor.findings)
    return all_findings


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Audit i18n coverage in src/gui and src/ui.")
    parser.add_argument("--json", action="store_true", help="Output findings as JSON")
    args = parser.parse_args()

    findings = run_audit()

    if args.json:
        print(json.dumps([asdict(f) for f in findings], ensure_ascii=False, indent=2))
    else:
        by_file: dict[str, int] = {}
        for f in findings:
            by_file[f.file] = by_file.get(f.file, 0) + 1
            print(f"{f.file}:{f.line}:{f.col} [{f.kind}] {f.text}")
        print("-" * 72)
        print(f"Summary by file ({len(by_file)} files with findings):")
        for file_path, count in sorted(by_file.items()):
            print(f"  {file_path}: {count}")
        print(f"Total hardcoded user-facing strings found: {len(findings)}")

    return 0 if len(findings) == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
