"""
批量搜索替换工具 - Tkinter GUI 版本
支持纯文本文件 + Office 文件 (.docx / .xlsx / .doc)。
功能：左右分栏预览、逐项/逐文件选择性替换、docx 格式化替换。
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, colorchooser
from dataclasses import dataclass, field

# Office 格式后缀集合
DOCX_EXTS = {".docx"}
XLSX_EXTS = {".xlsx"}
DOC_EXTS = {".doc"}
OFFICE_EXTS = DOCX_EXTS | XLSX_EXTS | DOC_EXTS

CONTEXT_LINES = 2


# ===================================================================
# 数据模型
# ===================================================================

@dataclass
class MatchOccurrence:
    index: int                          # 文件内全局匹配序号
    location: str                       # 可读位置描述
    context_before: list[str]           # 上下文前几行
    match_line: str                     # 包含匹配的整行文本
    context_after: list[str]            # 上下文后几行
    match_start: int                    # 关键词在 match_line 中起始偏移
    match_end: int                      # 关键词在 match_line 中结束偏移
    meta: dict = field(default_factory=dict)


@dataclass
class FileMatchResult:
    file_path: str
    file_type: str                      # "text" / "docx" / "xlsx" / "doc"
    total_count: int
    error_msg: str
    occurrences: list[MatchOccurrence] = field(default_factory=list)


# ===================================================================
# 纯文本处理
# ===================================================================

def is_binary(file_path: str, chunk_size: int = 8192) -> bool:
    try:
        with open(file_path, "rb") as f:
            chunk = f.read(chunk_size)
            return b"\x00" in chunk
    except (OSError, IOError):
        return True


def _text_search_detailed(file_path: str, target: str, encoding: str,
                          context_lines: int = CONTEXT_LINES) -> FileMatchResult:
    if is_binary(file_path):
        return FileMatchResult(file_path, "text", 0, "")
    try:
        with open(file_path, "r", encoding=encoding, errors="replace") as f:
            content = f.read()
    except PermissionError:
        return FileMatchResult(file_path, "text", 0, f"[跳过] 权限不足: {file_path}")
    except OSError as e:
        return FileMatchResult(file_path, "text", 0, f"[跳过] 读取失败: {file_path} ({e})")

    lines = content.split("\n")
    occurrences = []
    global_idx = 0
    for line_no, line in enumerate(lines):
        start = 0
        while True:
            pos = line.find(target, start)
            if pos == -1:
                break
            ctx_before = lines[max(0, line_no - context_lines):line_no]
            ctx_after = lines[line_no + 1:line_no + 1 + context_lines]
            occurrences.append(MatchOccurrence(
                index=global_idx,
                location=f"第 {line_no + 1} 行",
                context_before=ctx_before,
                match_line=line,
                context_after=ctx_after,
                match_start=pos,
                match_end=pos + len(target),
                meta={"line_no": line_no, "col": pos},
            ))
            global_idx += 1
            start = pos + len(target)

    return FileMatchResult(file_path, "text", len(occurrences), "", occurrences)


def _text_replace_selective(file_path: str, target: str, replacement: str,
                            encoding: str, selected: set[int] | None) -> tuple[int, str]:
    if is_binary(file_path):
        return 0, ""
    try:
        with open(file_path, "r", encoding=encoding, errors="replace") as f:
            content = f.read()
    except PermissionError:
        return 0, f"[跳过] 权限不足: {file_path}"
    except OSError as e:
        return 0, f"[跳过] 读取失败: {file_path} ({e})"

    if target not in content:
        return 0, ""

    if selected is None:
        count = content.count(target)
        new_content = content.replace(target, replacement)
    else:
        parts = []
        idx = 0
        occurrence = 0
        count = 0
        while idx <= len(content):
            pos = content.find(target, idx)
            if pos == -1:
                parts.append(content[idx:])
                break
            parts.append(content[idx:pos])
            if occurrence in selected:
                parts.append(replacement)
                count += 1
            else:
                parts.append(target)
            occurrence += 1
            idx = pos + len(target)
        new_content = "".join(parts)

    if count == 0:
        return 0, ""
    try:
        with open(file_path, "w", encoding=encoding, newline="") as f:
            f.write(new_content)
    except PermissionError:
        return 0, f"[跳过] 权限不足，无法写入: {file_path}"
    except OSError as e:
        return 0, f"[跳过] 写入失败: {file_path} ({e})"
    return count, ""


# ===================================================================
# .docx 处理 (python-docx)
# ===================================================================

def _docx_collect_paragraphs(doc):
    """收集 docx 中所有段落及其位置标签，返回 [(paragraph, location, area_paragraphs, para_idx_in_area)]。"""
    results = []
    # 正文
    body_paras = list(doc.paragraphs)
    for i, para in enumerate(body_paras):
        results.append((para, f"正文 ¶{i + 1}", body_paras, i))
    # 表格
    for t_idx, table in enumerate(doc.tables):
        _docx_collect_table_paragraphs(table, f"表格{t_idx + 1}", results)
    # 页眉页脚
    for s_idx, section in enumerate(doc.sections):
        for hf, label in ((section.header, "页眉"), (section.footer, "页脚")):
            if hf and hf.is_linked_to_previous is False:
                hf_paras = list(hf.paragraphs)
                for i, para in enumerate(hf_paras):
                    results.append((para, f"{label} ¶{i + 1}", hf_paras, i))
    return results


def _docx_collect_table_paragraphs(table, prefix, results):
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell_paras = list(cell.paragraphs)
            for p_idx, para in enumerate(cell_paras):
                results.append((para, f"{prefix} 行{r_idx + 1}列{c_idx + 1} ¶{p_idx + 1}", cell_paras, p_idx))
            for nt_idx, nested in enumerate(cell.tables):
                _docx_collect_table_paragraphs(nested, f"{prefix} 行{r_idx + 1}列{c_idx + 1} 嵌套表{nt_idx + 1}", results)


def _docx_search_detailed(file_path: str, target: str,
                          context_lines: int = 1) -> FileMatchResult:
    try:
        from docx import Document
    except ImportError:
        return FileMatchResult(file_path, "docx", 0, "[跳过] 缺少 python-docx 库")

    try:
        doc = Document(file_path)
    except PermissionError:
        return FileMatchResult(file_path, "docx", 0, f"[跳过] 权限不足: {file_path}")
    except Exception as e:
        return FileMatchResult(file_path, "docx", 0, f"[跳过] 无法打开: {file_path} ({e})")

    all_paras = _docx_collect_paragraphs(doc)
    occurrences = []
    global_idx = 0

    for para, location, area_paras, area_idx in all_paras:
        text = para.text
        start = 0
        while True:
            pos = text.find(target, start)
            if pos == -1:
                break
            ctx_before = [area_paras[i].text
                          for i in range(max(0, area_idx - context_lines), area_idx)
                          if i < len(area_paras)]
            ctx_after = [area_paras[i].text
                         for i in range(area_idx + 1, min(len(area_paras), area_idx + 1 + context_lines))]
            occurrences.append(MatchOccurrence(
                index=global_idx,
                location=location,
                context_before=ctx_before,
                match_line=text,
                context_after=ctx_after,
                match_start=pos,
                match_end=pos + len(target),
                meta={"para_location": location, "offset_in_para": pos},
            ))
            global_idx += 1
            start = pos + len(target)

    return FileMatchResult(file_path, "docx", len(occurrences), "", occurrences)


def _docx_replace_selective(file_path: str, target: str, replacement: str,
                            selected: set[int] | None,
                            format_opts: dict | None = None) -> tuple[int, str]:
    try:
        from docx import Document
        from docx.shared import RGBColor
    except ImportError:
        return 0, "[跳过] 缺少 python-docx 库"

    try:
        doc = Document(file_path)
    except PermissionError:
        return 0, f"[跳过] 权限不足: {file_path}"
    except Exception as e:
        return 0, f"[跳过] 无法打开: {file_path} ({e})"

    all_paras = _docx_collect_paragraphs(doc)
    total_replaced = 0
    global_idx = 0

    for para, _location, _area_paras, _area_idx in all_paras:
        text = para.text
        count_in_para = text.count(target)
        if count_in_para == 0:
            global_idx_end = global_idx
        else:
            global_idx_end = global_idx + count_in_para

        # 确定本段中需要替换的匹配索引集
        if selected is None:
            indices_in_para = set(range(count_in_para))
        else:
            indices_in_para = set()
            for i in range(count_in_para):
                if (global_idx + i) in selected:
                    indices_in_para.add(i)

        if indices_in_para:
            replaced = _docx_replace_in_para_selective(para, target, replacement,
                                                       indices_in_para, format_opts, RGBColor)
            total_replaced += replaced

        global_idx = global_idx_end

    if total_replaced == 0:
        return 0, ""

    try:
        doc.save(file_path)
    except PermissionError:
        return 0, f"[跳过] 权限不足，无法写入: {file_path}"
    except OSError as e:
        return 0, f"[跳过] 写入失败: {file_path} ({e})"
    return total_replaced, ""


def _docx_replace_in_para_selective(paragraph, target, replacement,
                                    indices_in_para: set[int],
                                    format_opts: dict | None,
                                    RGBColor) -> int:
    """对段落中指定序号的匹配执行替换，支持格式设置。"""
    full_text = paragraph.text
    if target not in full_text:
        return 0

    # 构建替换后的完整文本，记录替换位置区间
    replaced_ranges = []
    new_parts = []
    search_start = 0
    occ_idx = 0
    count = 0
    while True:
        pos = full_text.find(target, search_start)
        if pos == -1:
            new_parts.append(full_text[search_start:])
            break
        new_parts.append(full_text[search_start:pos])
        if occ_idx in indices_in_para:
            new_parts.append(replacement)
            # 记录替换文本在新字符串中的起止
            new_start = sum(len(p) for p in new_parts) - len(replacement)
            replaced_ranges.append((new_start, new_start + len(replacement)))
            count += 1
        else:
            new_parts.append(target)
        occ_idx += 1
        search_start = pos + len(target)

    if count == 0:
        return 0

    new_text = "".join(new_parts)

    # 应用到段落 runs
    runs = paragraph.runs
    if not runs:
        return count

    # 尝试简单情况：所有匹配都要替换 且 无格式要求
    if indices_in_para == set(range(full_text.count(target))) and not format_opts:
        for run in runs:
            if target in run.text:
                run.text = run.text.replace(target, replacement)
        if target not in paragraph.text:
            return count

    # 降级处理：重写到第一个 run，保留其基础格式
    first_run = runs[0]
    first_run.text = new_text
    for run in runs[1:]:
        run.text = ""

    # 如果有格式要求且有替换，对含有替换文本的 run 施加格式
    if format_opts and count > 0:
        _apply_format_to_run(first_run, format_opts, RGBColor)

    return count


def _apply_format_to_run(run, format_opts: dict, RGBColor):
    if format_opts.get("bold"):
        run.bold = True
    if format_opts.get("italic"):
        run.italic = True
    color_hex = format_opts.get("color")
    if color_hex:
        hex_clean = color_hex.lstrip("#")
        if len(hex_clean) == 6:
            run.font.color.rgb = RGBColor(
                int(hex_clean[0:2], 16),
                int(hex_clean[2:4], 16),
                int(hex_clean[4:6], 16),
            )


# ===================================================================
# .xlsx 处理 (openpyxl)
# ===================================================================

def _xlsx_search_detailed(file_path: str, target: str) -> FileMatchResult:
    try:
        from openpyxl import load_workbook
    except ImportError:
        return FileMatchResult(file_path, "xlsx", 0, "[跳过] 缺少 openpyxl 库")

    try:
        wb = load_workbook(file_path, data_only=False)
    except PermissionError:
        return FileMatchResult(file_path, "xlsx", 0, f"[跳过] 权限不足: {file_path}")
    except Exception as e:
        return FileMatchResult(file_path, "xlsx", 0, f"[跳过] 无法打开: {file_path} ({e})")

    occurrences = []
    global_idx = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None or not isinstance(cell.value, str):
                    continue
                val = cell.value
                start = 0
                while True:
                    pos = val.find(target, start)
                    if pos == -1:
                        break
                    occurrences.append(MatchOccurrence(
                        index=global_idx,
                        location=f"{ws.title}!{cell.coordinate}",
                        context_before=[],
                        match_line=val,
                        context_after=[],
                        match_start=pos,
                        match_end=pos + len(target),
                        meta={"sheet": ws.title, "cell": cell.coordinate, "offset": pos},
                    ))
                    global_idx += 1
                    start = pos + len(target)
    wb.close()
    return FileMatchResult(file_path, "xlsx", len(occurrences), "", occurrences)


def _xlsx_replace_selective(file_path: str, target: str, replacement: str,
                            selected: set[int] | None) -> tuple[int, str]:
    try:
        from openpyxl import load_workbook
    except ImportError:
        return 0, "[跳过] 缺少 openpyxl 库"

    try:
        wb = load_workbook(file_path)
    except PermissionError:
        return 0, f"[跳过] 权限不足: {file_path}"
    except Exception as e:
        return 0, f"[跳过] 无法打开: {file_path} ({e})"

    total = 0
    global_idx = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None or not isinstance(cell.value, str):
                    continue
                val = cell.value
                count_in_cell = val.count(target)
                if count_in_cell == 0:
                    continue

                if selected is None:
                    cell.value = val.replace(target, replacement)
                    total += count_in_cell
                    global_idx += count_in_cell
                else:
                    parts = []
                    search_start = 0
                    occ_in_cell = 0
                    replaced_in_cell = 0
                    while True:
                        pos = val.find(target, search_start)
                        if pos == -1:
                            parts.append(val[search_start:])
                            break
                        parts.append(val[search_start:pos])
                        if (global_idx + occ_in_cell) in selected:
                            parts.append(replacement)
                            replaced_in_cell += 1
                        else:
                            parts.append(target)
                        occ_in_cell += 1
                        search_start = pos + len(target)
                    if replaced_in_cell:
                        cell.value = "".join(parts)
                        total += replaced_in_cell
                    global_idx += count_in_cell

    if total == 0:
        wb.close()
        return 0, ""
    try:
        wb.save(file_path)
    except PermissionError:
        return 0, f"[跳过] 权限不足，无法写入: {file_path}"
    except OSError as e:
        return 0, f"[跳过] 写入失败: {file_path} ({e})"
    finally:
        wb.close()
    return total, ""


# ===================================================================
# .doc 处理 (pywin32 COM)
# ===================================================================

def _doc_search_detailed(file_path: str, target: str,
                         context_lines: int = CONTEXT_LINES) -> FileMatchResult:
    try:
        import win32com.client
    except ImportError:
        return FileMatchResult(file_path, "doc", 0, f"[跳过] 缺少 pywin32: {file_path}")

    word = None
    doc = None
    try:
        abs_path = os.path.abspath(file_path)
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(abs_path, ReadOnly=True)
        content = doc.Content.Text or ""
    except PermissionError:
        return FileMatchResult(file_path, "doc", 0, f"[跳过] 权限不足: {file_path}")
    except Exception as e:
        return FileMatchResult(file_path, "doc", 0,
                               f"[跳过] 无法打开 .doc (需要 Microsoft Word): {file_path} ({e})")
    finally:
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except Exception:
            pass

    # 复用文本行搜索逻辑
    lines = content.split("\n")
    occurrences = []
    global_idx = 0
    for line_no, line in enumerate(lines):
        start = 0
        while True:
            pos = line.find(target, start)
            if pos == -1:
                break
            ctx_before = lines[max(0, line_no - context_lines):line_no]
            ctx_after = lines[line_no + 1:line_no + 1 + context_lines]
            occurrences.append(MatchOccurrence(
                index=global_idx,
                location=f"第 {line_no + 1} 行",
                context_before=ctx_before,
                match_line=line,
                context_after=ctx_after,
                match_start=pos,
                match_end=pos + len(target),
                meta={"line_no": line_no, "col": pos},
            ))
            global_idx += 1
            start = pos + len(target)
    return FileMatchResult(file_path, "doc", len(occurrences), "", occurrences)


def _doc_replace_all(file_path: str, target: str, replacement: str) -> tuple[int, str]:
    """doc 仅支持全量替换。"""
    try:
        import win32com.client
    except ImportError:
        return 0, f"[跳过] 缺少 pywin32: {file_path}"

    word = None
    doc = None
    try:
        abs_path = os.path.abspath(file_path)
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(abs_path)
        content_text = doc.Content.Text or ""
        count = content_text.count(target)
        if count == 0:
            return 0, ""
        find = doc.Content.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        find.Text = target
        find.Replacement.Text = replacement
        find.Forward = True
        find.Wrap = 1
        find.MatchCase = True
        find.Execute(Replace=2)
        doc.Save()
        return count, ""
    except PermissionError:
        return 0, f"[跳过] 权限不足: {file_path}"
    except Exception as e:
        return 0, f"[跳过] .doc 处理失败: {file_path} ({e})"
    finally:
        try:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()
        except Exception:
            pass


# ===================================================================
# 统一调度
# ===================================================================

def _get_ext(file_path: str) -> str:
    return os.path.splitext(file_path)[1].lower()


def file_search_detailed(file_path: str, target: str,
                         encoding: str = "utf-8") -> FileMatchResult:
    ext = _get_ext(file_path)
    if ext in DOCX_EXTS:
        return _docx_search_detailed(file_path, target)
    if ext in XLSX_EXTS:
        return _xlsx_search_detailed(file_path, target)
    if ext in DOC_EXTS:
        return _doc_search_detailed(file_path, target)
    return _text_search_detailed(file_path, target, encoding)


def file_replace_selective(file_path: str, target: str, replacement: str,
                           encoding: str = "utf-8",
                           selected: set[int] | None = None,
                           format_opts: dict | None = None) -> tuple[int, str]:
    ext = _get_ext(file_path)
    if ext in DOCX_EXTS:
        return _docx_replace_selective(file_path, target, replacement, selected, format_opts)
    if ext in XLSX_EXTS:
        return _xlsx_replace_selective(file_path, target, replacement, selected)
    if ext in DOC_EXTS:
        return _doc_replace_all(file_path, target, replacement)
    return _text_replace_selective(file_path, target, replacement, encoding, selected)


def search_all_detailed(
    directory: str,
    target: str,
    extensions: list[str] | None = None,
    encoding: str = "utf-8",
    progress_callback=None,
) -> list[FileMatchResult]:
    if not os.path.isdir(directory):
        return []

    results = []
    for root, _dirs, files in os.walk(directory):
        for filename in files:
            ext = os.path.splitext(filename)[1].lower()
            if extensions and ext not in extensions:
                continue
            file_path = os.path.join(root, filename)
            try:
                result = file_search_detailed(file_path, target, encoding)
                if result.error_msg and progress_callback:
                    progress_callback(result)
                elif result.total_count > 0:
                    results.append(result)
                    if progress_callback:
                        progress_callback(result)
            except Exception as e:
                err = FileMatchResult(file_path, "unknown", 0, f"[错误] {file_path} ({e})")
                if progress_callback:
                    progress_callback(err)
    return results


# ===================================================================
# GUI
# ===================================================================

class BatchReplaceApp:
    WINDOW_TITLE = "批量搜索替换工具"
    PAD = 8
    MAX_PREVIEW_ITEMS = 100

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(self.WINDOW_TITLE)
        self.root.minsize(960, 640)
        self._running = False

        # 搜索结果状态
        self._search_results: list[FileMatchResult] = []
        self._search_target: str = ""
        self._file_check_vars: dict[str, tk.BooleanVar] = {}
        self._match_check_vars: dict[tuple[str, int], tk.BooleanVar] = {}
        self._current_preview_file: str | None = None
        self._preview_widgets: list[tk.Widget] = []
        self._search_directory: str = ""

        # 格式选项
        self._format_bold = tk.BooleanVar(value=False)
        self._format_italic = tk.BooleanVar(value=False)
        self._format_color = tk.StringVar(value="")

        self._build_ui()
        self._center_window(1200, 750)

    def _center_window(self, w: int, h: int):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    # ================================================================
    # UI 构建
    # ================================================================

    def _build_ui(self):
        self._build_input_panel()
        self._build_button_bar()
        self._build_main_area()
        self._build_status_bar()

    def _build_input_panel(self):
        pad = self.PAD
        frame = ttk.LabelFrame(self.root, text="参数设置", padding=pad)
        frame.pack(fill=tk.X, padx=pad, pady=(pad, 4))

        # 目录
        r = 0
        ttk.Label(frame, text="目标目录:").grid(row=r, column=0, sticky=tk.W, padx=(0, 4), pady=2)
        self.dir_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.dir_var).grid(row=r, column=1, sticky=tk.EW, pady=2)
        ttk.Button(frame, text="浏览...", width=8, command=self._browse_dir).grid(row=r, column=2, padx=(4, 0), pady=2)

        # 查找
        r = 1
        ttk.Label(frame, text="查找内容:").grid(row=r, column=0, sticky=tk.W, padx=(0, 4), pady=2)
        self.target_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.target_var).grid(row=r, column=1, columnspan=2, sticky=tk.EW, pady=2)

        # 替换 + 格式
        r = 2
        ttk.Label(frame, text="替换为:").grid(row=r, column=0, sticky=tk.W, padx=(0, 4), pady=2)
        self.replace_var = tk.StringVar()
        replace_entry = ttk.Entry(frame, textvariable=self.replace_var)
        replace_entry.grid(row=r, column=1, sticky=tk.EW, pady=2)

        # 格式面板
        fmt_frame = ttk.LabelFrame(frame, text="格式(仅.docx)", padding=2)
        fmt_frame.grid(row=r, column=2, padx=(4, 0), pady=2, sticky=tk.W)
        ttk.Checkbutton(fmt_frame, text="粗体", variable=self._format_bold).pack(side=tk.LEFT, padx=2)
        ttk.Checkbutton(fmt_frame, text="斜体", variable=self._format_italic).pack(side=tk.LEFT, padx=2)
        ttk.Button(fmt_frame, text="选色", width=4, command=self._pick_color).pack(side=tk.LEFT, padx=2)
        self._color_label = tk.Label(fmt_frame, text="  ", width=3, relief=tk.SUNKEN, bg="#ffffff")
        self._color_label.pack(side=tk.LEFT, padx=2)

        # 后缀
        r = 3
        ttk.Label(frame, text="后缀过滤:").grid(row=r, column=0, sticky=tk.W, padx=(0, 4), pady=2)
        self.ext_var = tk.StringVar()
        ttk.Entry(frame, textvariable=self.ext_var).grid(row=r, column=1, columnspan=2, sticky=tk.EW, pady=2)
        ttk.Label(frame, text="  示例: .docx .xlsx .doc .txt (空格分隔，留空处理全部)", foreground="gray"
                  ).grid(row=r + 1, column=1, columnspan=2, sticky=tk.W)

        # 编码
        r = 5
        ttk.Label(frame, text="文件编码:").grid(row=r, column=0, sticky=tk.W, padx=(0, 4), pady=2)
        self.enc_var = tk.StringVar(value="utf-8")
        ttk.Combobox(frame, textvariable=self.enc_var,
                     values=["utf-8", "gbk", "gb2312", "latin-1", "ascii", "utf-16"],
                     width=12, state="readonly").grid(row=r, column=1, sticky=tk.W, pady=2)

        frame.columnconfigure(1, weight=1)

    def _build_button_bar(self):
        pad = self.PAD
        bar = ttk.Frame(self.root, padding=(pad, 4))
        bar.pack(fill=tk.X, padx=pad)

        self.search_btn = ttk.Button(bar, text="搜索（预览）", command=self._on_search)
        self.search_btn.pack(side=tk.LEFT, padx=(0, 4))

        self.replace_sel_btn = ttk.Button(bar, text="替换选中文件", command=self._on_replace_selected_files)
        self.replace_sel_btn.pack(side=tk.LEFT, padx=(0, 4))

        self.replace_all_btn = ttk.Button(bar, text="替换全部", command=self._on_replace_all)
        self.replace_all_btn.pack(side=tk.LEFT, padx=(0, 12))

        self.select_all_btn = ttk.Button(bar, text="全选", command=self._select_all_files)
        self.select_all_btn.pack(side=tk.LEFT, padx=(0, 4))
        self.deselect_all_btn = ttk.Button(bar, text="取消全选", command=self._deselect_all_files)
        self.deselect_all_btn.pack(side=tk.LEFT, padx=(0, 4))

        self.clear_btn = ttk.Button(bar, text="清空", command=self._clear_all)
        self.clear_btn.pack(side=tk.RIGHT)

    def _build_main_area(self):
        pad = self.PAD
        self._paned = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashrelief=tk.RAISED, sashwidth=5)
        self._paned.pack(fill=tk.BOTH, expand=True, padx=pad, pady=(4, 4))

        # --- 左侧文件列表 ---
        left = ttk.Frame(self._paned)
        self._paned.add(left, minsize=220, width=320)

        left_label = ttk.Label(left, text="匹配文件列表")
        left_label.pack(fill=tk.X, pady=(0, 2))

        tree_frame = ttk.Frame(left)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.file_tree = ttk.Treeview(tree_frame, columns=("check", "count", "relpath"),
                                       show="headings", selectmode="browse")
        self.file_tree.heading("check", text="选中")
        self.file_tree.heading("count", text="匹配数")
        self.file_tree.heading("relpath", text="文件路径")
        self.file_tree.column("check", width=50, minwidth=40, anchor=tk.CENTER)
        self.file_tree.column("count", width=60, minwidth=50, anchor=tk.CENTER)
        self.file_tree.column("relpath", width=250, minwidth=120)

        tree_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=tree_scroll.set)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_tree.pack(fill=tk.BOTH, expand=True)

        self.file_tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.file_tree.bind("<ButtonRelease-1>", self._on_tree_click)

        # --- 右侧 Notebook ---
        right = ttk.Frame(self._paned)
        self._paned.add(right, minsize=400)

        self._notebook = ttk.Notebook(right)
        self._notebook.pack(fill=tk.BOTH, expand=True)

        # 预览 tab
        preview_frame = ttk.Frame(self._notebook)
        self._notebook.add(preview_frame, text="  预览  ")

        self.preview_text = tk.Text(preview_frame, wrap=tk.WORD, state=tk.DISABLED,
                                     font=("Consolas", 10), cursor="arrow")
        preview_scroll = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL, command=self.preview_text.yview)
        self.preview_text.configure(yscrollcommand=preview_scroll.set)
        preview_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.preview_text.pack(fill=tk.BOTH, expand=True)

        # 预览区 tag
        self.preview_text.tag_configure("file_header", foreground="#444", font=("Consolas", 10, "bold"))
        self.preview_text.tag_configure("loc_header", foreground="#0055aa", background="#e8f0fe",
                                         font=("Consolas", 10, "bold"))
        self.preview_text.tag_configure("context", foreground="#888888")
        self.preview_text.tag_configure("match_line", foreground="#333333")
        self.preview_text.tag_configure("keyword", foreground="#cc0000", background="#fff3b0",
                                         font=("Consolas", 10, "bold"))
        self.preview_text.tag_configure("separator", foreground="#cccccc")
        self.preview_text.tag_configure("action_line", foreground="#666666")

        # 日志 tab
        log_frame = ttk.Frame(self._notebook)
        self._notebook.add(log_frame, text="  日志  ")

        self.log_text = tk.Text(log_frame, wrap=tk.WORD, state=tk.DISABLED, font=("Consolas", 10))
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.log_text.tag_configure("info", foreground="#333333")
        self.log_text.tag_configure("match", foreground="#0066cc")
        self.log_text.tag_configure("modified", foreground="#008800")
        self.log_text.tag_configure("skip", foreground="#cc6600")
        self.log_text.tag_configure("error", foreground="#cc0000")
        self.log_text.tag_configure("summary", foreground="#8800aa", font=("Consolas", 10, "bold"))

    def _build_status_bar(self):
        pad = self.PAD
        self.status_var = tk.StringVar(value="就绪  |  支持: .docx .xlsx .doc + 纯文本")
        ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W).pack(
            fill=tk.X, padx=pad, pady=(0, pad))

    # ================================================================
    # 日志
    # ================================================================

    def _log(self, message: str, tag: str = "info"):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n", tag)
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _log_threadsafe(self, message: str, tag: str = "info"):
        self.root.after(0, self._log, message, tag)

    def _clear_log(self):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

    # ================================================================
    # 工具方法
    # ================================================================

    def _browse_dir(self):
        path = filedialog.askdirectory(title="选择目标目录")
        if path:
            self.dir_var.set(path)

    def _pick_color(self):
        current = self._format_color.get() or "#000000"
        result = colorchooser.askcolor(color=current, title="选择替换文本颜色")
        if result and result[1]:
            self._format_color.set(result[1])
            self._color_label.configure(bg=result[1])

    def _get_format_opts(self) -> dict | None:
        bold = self._format_bold.get()
        italic = self._format_italic.get()
        color = self._format_color.get()
        if not bold and not italic and not color:
            return None
        return {"bold": bold, "italic": italic, "color": color or None}

    def _validate(self):
        directory = self.dir_var.get().strip()
        target = self.target_var.get()
        encoding = self.enc_var.get().strip() or "utf-8"
        if not directory:
            messagebox.showwarning("提示", "请选择目标目录。")
            return None
        if not os.path.isdir(directory):
            messagebox.showerror("错误", f"目录不存在:\n{directory}")
            return None
        if not target:
            messagebox.showwarning("提示", "请输入要查找的内容。")
            return None
        ext_text = self.ext_var.get().strip()
        extensions = None
        if ext_text:
            extensions = [e if e.startswith(".") else f".{e}" for e in ext_text.split()]
        return directory, target, extensions, encoding

    def _set_running(self, running: bool):
        self._running = running
        state = "disabled" if running else "!disabled"
        for btn in (self.search_btn, self.replace_sel_btn, self.replace_all_btn,
                    self.select_all_btn, self.deselect_all_btn):
            btn.state([state])

    def _clear_all(self):
        self._clear_log()
        self._clear_preview()
        self._search_results = []
        self._file_check_vars.clear()
        self._match_check_vars.clear()
        self._current_preview_file = None
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self.status_var.set("就绪  |  支持: .docx .xlsx .doc + 纯文本")

    def _clear_preview(self):
        for w in self._preview_widgets:
            try:
                w.destroy()
            except Exception:
                pass
        self._preview_widgets.clear()
        self.preview_text.configure(state=tk.NORMAL)
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.configure(state=tk.DISABLED)

    # ================================================================
    # Treeview 文件列表
    # ================================================================

    def _populate_file_tree(self):
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self._file_check_vars.clear()

        for result in self._search_results:
            var = tk.BooleanVar(value=True)
            self._file_check_vars[result.file_path] = var

            try:
                relpath = os.path.relpath(result.file_path, self._search_directory)
            except ValueError:
                relpath = result.file_path

            self.file_tree.insert("", tk.END, iid=result.file_path,
                                  values=("☑", f"{result.total_count} 处", relpath))

    def _on_tree_click(self, event):
        region = self.file_tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        col = self.file_tree.identify_column(event.x)
        if col != "#1":  # 只处理第一列(选中列)的点击
            return
        item = self.file_tree.identify_row(event.y)
        if not item:
            return
        var = self._file_check_vars.get(item)
        if var:
            new_val = not var.get()
            var.set(new_val)
            self.file_tree.set(item, "check", "☑" if new_val else "☐")

    def _on_tree_select(self, _event):
        sel = self.file_tree.selection()
        if not sel:
            return
        file_path = sel[0]
        if file_path == self._current_preview_file:
            return
        self._current_preview_file = file_path
        result = self._find_result(file_path)
        if result:
            self._render_preview(result)
            self._notebook.select(0)  # 切换到预览 tab

    def _find_result(self, file_path: str) -> FileMatchResult | None:
        for r in self._search_results:
            if r.file_path == file_path:
                return r
        return None

    def _select_all_files(self):
        for item in self.file_tree.get_children():
            var = self._file_check_vars.get(item)
            if var:
                var.set(True)
                self.file_tree.set(item, "check", "☑")

    def _deselect_all_files(self):
        for item in self.file_tree.get_children():
            var = self._file_check_vars.get(item)
            if var:
                var.set(False)
                self.file_tree.set(item, "check", "☐")

    # ================================================================
    # 预览渲染
    # ================================================================

    def _render_preview(self, result: FileMatchResult):
        self._clear_preview()
        self.preview_text.configure(state=tk.NORMAL)

        # 文件头
        try:
            relpath = os.path.relpath(result.file_path, self._search_directory)
        except ValueError:
            relpath = result.file_path
        self.preview_text.insert(tk.END, f"文件: {relpath}    (共 {result.total_count} 处匹配)\n\n", "file_header")

        # 限制渲染数量
        render_list = result.occurrences[:self.MAX_PREVIEW_ITEMS]
        is_doc = result.file_type == "doc"

        # 初始化该文件的 match_check_vars
        for occ in render_list:
            key = (result.file_path, occ.index)
            if key not in self._match_check_vars:
                self._match_check_vars[key] = tk.BooleanVar(value=True)

        for i, occ in enumerate(render_list):
            # 位置标签
            self.preview_text.insert(tk.END, f"--- {occ.location} ---\n", "loc_header")

            # 上下文 before
            for line in occ.context_before:
                self.preview_text.insert(tk.END, f"  {line}\n", "context")

            # 匹配行 - 高亮关键词
            self._insert_highlighted_line(occ)

            # 上下文 after
            for line in occ.context_after:
                self.preview_text.insert(tk.END, f"  {line}\n", "context")

            # 操作行: 勾选框 + 替换按钮
            self.preview_text.insert(tk.END, "  ", "action_line")
            key = (result.file_path, occ.index)
            cb_var = self._match_check_vars[key]
            cb = ttk.Checkbutton(self.preview_text, variable=cb_var)
            self.preview_text.window_create(tk.END, window=cb)
            self._preview_widgets.append(cb)

            if is_doc:
                lbl = ttk.Label(self.preview_text, text=" (.doc 仅支持整文件替换)", foreground="gray")
                self.preview_text.window_create(tk.END, window=lbl)
                self._preview_widgets.append(lbl)
            else:
                btn = ttk.Button(self.preview_text, text="替换此处",
                                 command=lambda fp=result.file_path, idx=occ.index: self._on_replace_single(fp, idx))
                self.preview_text.window_create(tk.END, window=btn)
                self._preview_widgets.append(btn)

            self.preview_text.insert(tk.END, "\n", "action_line")

            # 分隔线
            if i < len(render_list) - 1:
                self.preview_text.insert(tk.END, "  " + "· " * 25 + "\n", "separator")

        # 加载更多提示
        if len(result.occurrences) > self.MAX_PREVIEW_ITEMS:
            remaining = len(result.occurrences) - self.MAX_PREVIEW_ITEMS
            self.preview_text.insert(tk.END, f"\n... 还有 {remaining} 处匹配未显示 ...\n", "separator")

        self.preview_text.configure(state=tk.DISABLED)

    def _insert_highlighted_line(self, occ: MatchOccurrence):
        """插入匹配行，高亮所有关键词位置。"""
        line = occ.match_line
        target = self._search_target
        tlen = len(target)

        self.preview_text.insert(tk.END, "  ", "match_line")

        # 找到本行所有匹配位置
        positions = []
        start = 0
        while True:
            pos = line.find(target, start)
            if pos == -1:
                break
            positions.append(pos)
            start = pos + tlen

        if not positions:
            self.preview_text.insert(tk.END, line + "\n", "match_line")
            return

        prev = 0
        for pos in positions:
            if pos > prev:
                self.preview_text.insert(tk.END, line[prev:pos], "match_line")
            self.preview_text.insert(tk.END, line[pos:pos + tlen], "keyword")
            prev = pos + tlen
        if prev < len(line):
            self.preview_text.insert(tk.END, line[prev:], "match_line")
        self.preview_text.insert(tk.END, "\n", "match_line")

    # ================================================================
    # 搜索
    # ================================================================

    def _on_search(self):
        params = self._validate()
        if not params:
            return
        directory, target, extensions, encoding = params

        self._clear_all()
        self._set_running(True)
        self._search_target = target
        self._search_directory = directory
        self._notebook.select(0)  # 预览 tab
        self.status_var.set("正在搜索...")

        def progress(result: FileMatchResult):
            self.root.after(0, self._on_search_progress, result)

        def worker():
            results = search_all_detailed(directory, target, extensions, encoding,
                                          progress_callback=progress)
            self.root.after(0, self._search_done, results)

        threading.Thread(target=worker, daemon=True).start()

    def _on_search_progress(self, result: FileMatchResult):
        if result.error_msg:
            tag = "skip" if result.error_msg.startswith("[跳过]") else "error"
            self._log(result.error_msg, tag)
            return
        # 边搜边加到 Treeview
        try:
            relpath = os.path.relpath(result.file_path, self._search_directory)
        except ValueError:
            relpath = result.file_path
        var = tk.BooleanVar(value=True)
        self._file_check_vars[result.file_path] = var
        self.file_tree.insert("", tk.END, iid=result.file_path,
                              values=("☑", f"{result.total_count} 处", relpath))
        self.status_var.set(f"搜索中... 已找到 {len(self._file_check_vars)} 个文件")

    def _search_done(self, results: list[FileMatchResult]):
        self._search_results = results
        total_matches = sum(r.total_count for r in results)
        self.status_var.set(f"搜索完成 - {len(results)} 个文件, {total_matches} 处匹配")
        self._set_running(False)

        # 自动选中第一个文件并预览
        children = self.file_tree.get_children()
        if children:
            self.file_tree.selection_set(children[0])
            self.file_tree.focus(children[0])

    # ================================================================
    # 替换: 单个匹配
    # ================================================================

    def _on_replace_single(self, file_path: str, occurrence_index: int):
        replacement = self.replace_var.get()
        target = self._search_target
        if not target:
            return

        format_opts = self._get_format_opts()
        encoding = self.enc_var.get().strip() or "utf-8"

        self._notebook.select(1)  # 日志 tab
        self._log(f"替换单项: {file_path} (第 {occurrence_index + 1} 处匹配)", "info")

        def worker():
            count, msg = file_replace_selective(file_path, target, replacement,
                                                encoding, selected={occurrence_index},
                                                format_opts=format_opts)
            self.root.after(0, self._single_replace_done, file_path, count, msg)

        threading.Thread(target=worker, daemon=True).start()

    def _single_replace_done(self, file_path: str, count: int, msg: str):
        if msg:
            tag = "skip" if "[跳过]" in msg else "error"
            self._log(msg, tag)
        elif count > 0:
            self._log(f"[已修改] {file_path}  (替换 {count} 处)", "modified")
        else:
            self._log(f"未找到匹配项: {file_path}", "info")

        # 刷新该文件的搜索结果
        self._refresh_file(file_path)

    # ================================================================
    # 替换: 选中文件
    # ================================================================

    def _on_replace_selected_files(self):
        params = self._validate()
        if not params:
            return
        _, target, _, encoding = params
        replacement = self.replace_var.get()

        # 收集选中文件和匹配
        selected_files = []
        for r in self._search_results:
            var = self._file_check_vars.get(r.file_path)
            if var and var.get():
                # 收集该文件的选中匹配序号
                file_selected = set()
                for occ in r.occurrences:
                    key = (r.file_path, occ.index)
                    mv = self._match_check_vars.get(key)
                    if mv is None or mv.get():
                        file_selected.add(occ.index)
                if file_selected:
                    selected_files.append((r, file_selected))

        if not selected_files:
            messagebox.showinfo("提示", "没有选中任何文件或匹配项。")
            return

        total_matches = sum(len(s) for _, s in selected_files)
        confirm = messagebox.askyesno(
            "确认替换",
            f"即将替换 {len(selected_files)} 个文件中的 {total_matches} 处匹配\n\n"
            f"查找: '{target}'\n"
            f"替换为: '{replacement}'\n\n"
            f"此操作不可撤销，是否继续？",
        )
        if not confirm:
            return

        format_opts = self._get_format_opts()
        self._notebook.select(1)  # 日志 tab
        self._clear_log()
        self._set_running(True)
        self.status_var.set("正在替换...")
        self._log(f"查找: '{target}'  -->  替换为: '{replacement}'", "info")
        self._log(f"选中 {len(selected_files)} 个文件, {total_matches} 处匹配", "info")
        self._log("-" * 50, "info")

        def worker():
            modified = []
            for result, indices in selected_files:
                try:
                    count, msg = file_replace_selective(
                        result.file_path, target, replacement, encoding,
                        selected=indices, format_opts=format_opts)
                    if msg:
                        self._log_threadsafe(msg, "skip" if "[跳过]" in msg else "error")
                    elif count > 0:
                        modified.append(result.file_path)
                        self._log_threadsafe(f"[已修改] {result.file_path}  (替换 {count} 处)", "modified")
                except Exception as e:
                    self._log_threadsafe(f"[错误] {result.file_path} ({e})", "error")
            self.root.after(0, self._batch_replace_done, modified)

        threading.Thread(target=worker, daemon=True).start()

    # ================================================================
    # 替换: 全部
    # ================================================================

    def _on_replace_all(self):
        params = self._validate()
        if not params:
            return
        directory, target, extensions, encoding = params
        replacement = self.replace_var.get()

        confirm = messagebox.askyesno(
            "确认全部替换",
            f"即将在目录中全量替换:\n\n"
            f"目录: {directory}\n"
            f"查找: '{target}'\n"
            f"替换为: '{replacement}'\n"
            f"后缀: {extensions if extensions else '全部文件'}\n\n"
            f"此操作不可撤销，是否继续？",
        )
        if not confirm:
            return

        format_opts = self._get_format_opts()
        self._notebook.select(1)  # 日志 tab
        self._clear_log()
        self._set_running(True)
        self.status_var.set("正在全量替换...")
        self._log(f"目标目录: {directory}", "info")
        self._log(f"查找: '{target}'  -->  替换为: '{replacement}'", "info")
        self._log("-" * 50, "info")

        def worker():
            modified = []
            for root_dir, _dirs, files in os.walk(directory):
                for filename in files:
                    ext = os.path.splitext(filename)[1].lower()
                    if extensions and ext not in extensions:
                        continue
                    file_path = os.path.join(root_dir, filename)
                    try:
                        count, msg = file_replace_selective(
                            file_path, target, replacement, encoding,
                            selected=None, format_opts=format_opts)
                        if msg:
                            self._log_threadsafe(msg, "skip" if "[跳过]" in msg else "error")
                        elif count > 0:
                            modified.append(file_path)
                            self._log_threadsafe(f"[已修改] {file_path}  (替换 {count} 处)", "modified")
                    except Exception as e:
                        self._log_threadsafe(f"[错误] {file_path} ({e})", "error")
            self.root.after(0, self._batch_replace_done, modified)

        threading.Thread(target=worker, daemon=True).start()

    def _batch_replace_done(self, modified: list[str]):
        self._log("-" * 50, "info")
        self._log(f"替换完成! 共修改 {len(modified)} 个文件。", "summary")
        self.status_var.set(f"替换完成 - 共修改 {len(modified)} 个文件")
        self._set_running(False)

        # 刷新搜索结果
        if self._search_target and self._search_directory:
            self._refresh_all()

    # ================================================================
    # 刷新
    # ================================================================

    def _refresh_file(self, file_path: str):
        """替换后重新搜索单个文件并更新 UI。"""
        if not self._search_target:
            return
        encoding = self.enc_var.get().strip() or "utf-8"
        new_result = file_search_detailed(file_path, self._search_target, encoding)

        # 更新 _search_results
        for i, r in enumerate(self._search_results):
            if r.file_path == file_path:
                if new_result.total_count > 0:
                    self._search_results[i] = new_result
                else:
                    self._search_results.pop(i)
                break

        # 更新 Treeview
        if self.file_tree.exists(file_path):
            if new_result.total_count > 0:
                self.file_tree.set(file_path, "count", f"{new_result.total_count} 处")
            else:
                self.file_tree.delete(file_path)
                self._file_check_vars.pop(file_path, None)

        # 清理该文件的 match_check_vars
        keys_to_remove = [k for k in self._match_check_vars if k[0] == file_path]
        for k in keys_to_remove:
            del self._match_check_vars[k]

        # 刷新预览
        if self._current_preview_file == file_path:
            if new_result.total_count > 0:
                self._render_preview(new_result)
            else:
                self._clear_preview()
                self._current_preview_file = None

        # 更新状态栏
        total_matches = sum(r.total_count for r in self._search_results)
        self.status_var.set(f"{len(self._search_results)} 个文件, {total_matches} 处匹配")

    def _refresh_all(self):
        """替换后重新搜索所有文件。"""
        params = self._validate()
        if not params:
            return
        directory, target, extensions, encoding = params
        self._search_target = target
        self._search_directory = directory

        self._set_running(True)
        self.status_var.set("正在刷新...")

        def progress(result: FileMatchResult):
            pass  # 静默刷新

        def worker():
            results = search_all_detailed(directory, target, extensions, encoding,
                                          progress_callback=progress)
            self.root.after(0, self._refresh_done, results)

        threading.Thread(target=worker, daemon=True).start()

    def _refresh_done(self, results: list[FileMatchResult]):
        old_selection = self._current_preview_file
        self._search_results = results
        self._match_check_vars.clear()
        self._current_preview_file = None

        # 保留之前的文件选中状态
        old_checks = {fp: var.get() for fp, var in self._file_check_vars.items()}
        self._populate_file_tree()
        for fp, was_checked in old_checks.items():
            if fp in self._file_check_vars:
                self._file_check_vars[fp].set(was_checked)
                if self.file_tree.exists(fp):
                    self.file_tree.set(fp, "check", "☑" if was_checked else "☐")

        total_matches = sum(r.total_count for r in results)
        self.status_var.set(f"刷新完成 - {len(results)} 个文件, {total_matches} 处匹配")
        self._set_running(False)

        # 恢复预览
        if old_selection:
            result = self._find_result(old_selection)
            if result and self.file_tree.exists(old_selection):
                self.file_tree.selection_set(old_selection)
                self._current_preview_file = old_selection
                self._render_preview(result)
            else:
                self._clear_preview()
        else:
            children = self.file_tree.get_children()
            if children:
                self.file_tree.selection_set(children[0])
                self.file_tree.focus(children[0])


def main():
    root = tk.Tk()
    BatchReplaceApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
