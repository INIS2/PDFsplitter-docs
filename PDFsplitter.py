import argparse
import os
import re
import subprocess
import sys
import tkinter as tk
from contextlib import closing
from functools import partial
from itertools import count, groupby
from pathlib import Path
from queue import Empty, Queue
from tempfile import TemporaryDirectory
from threading import Thread
from tkinter import filedialog, font, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from uuid import uuid4

from PyPDF2 import PdfReader, PdfWriter
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


DATA_DIR = Path(__file__).resolve().parent
LEVELS = ("대분류", "중분류", "소분류")
OPTION = "옵션"
FIELDS = (*LEVELS, OPTION)
PAGES = "페이지 범위"
FILENAME_FIELDS = (*FIELDS, PAGES)
LEGACY_HEADERS = dict(zip(FIELDS, ("챕터", "챕터상세", "점검항목", "항목 코드")))
START, END = "시작페이지", "종료페이지"
PAGE_RANGE_LABEL = f"{START} - {END}"
INDEX_FIELDS = (*FIELDS, START, END)
OFFSET_HEADER = "페이지 보정"
OFFSET_ERROR = "페이지 보정값을 정수로 입력해 주세요."
RANGE_WARNING_NOTES = (
    "* PDF 앞이나 뒤로 벗어난 부분은 잘라내고, PDF에 있는 페이지만 저장합니다.\n"
    "* PDF에 포함되는 페이지가 하나도 없는 구간은 건너뜁니다."
)
LEGACY_SETTINGS_SHEET = "명칭 설정"
TEMPLATE_SHEET = "인덱스 양식"
EXAMPLE_HEADING = "작성 예시 (분할 대상 제외)"
EXAMPLE_PREFIX = "예시)"


def single_file(directory, suffix):
    candidates = [
        path for path in directory.iterdir()
        if path.suffix.lower() == suffix and not path.name.startswith("~$") and path.is_file()
    ]
    return candidates[0] if len(candidates) == 1 else None


def cell_text(value):
    return "" if value is None else str(value).strip()


def load_page_index(path, *, validate=True):
    rows, _ = read_page_index(path)
    if validate:
        resolve_page_ranges(rows)
    return rows


def read_page_index(path):
    with closing(load_workbook(path, read_only=True, data_only=True)) as workbook:
        sheet = next((s for s in workbook.worksheets if s.title != LEGACY_SETTINGS_SHEET), None)
        if sheet is None:
            raise ValueError("페이지 범위를 입력한 인덱스 시트가 필요합니다.")
        values = iter(sheet.values)
        headers = [cell_text(value) for value in next(values, ())]
        named = [name for name in headers if name]
        if len(named) != len(set(named)):
            raise ValueError("인덱스 첫 행에 같은 열 이름이 두 번 있습니다.")
        legacy = LEVELS[0] not in headers and "챕터" in headers
        columns = LEGACY_HEADERS if legacy else {field: field for field in FIELDS}
        if not legacy and OPTION not in headers and "옵션1" in headers:
            columns[OPTION] = "옵션1"
        for required in (columns[LEVELS[0]], START):
            if required not in headers:
                raise ValueError(f"인덱스 첫 행에 ‘{required}’ 열이 필요합니다.")

        # 캐시가 없는 수식은 data_only에서 빈 셀로 읽힙니다.
        page_columns = {field: headers.index(field) for field in (START, END) if field in headers}
        rows = []
        offset = 0
        offset_column = len(INDEX_FIELDS)
        has_offset = len(headers) > offset_column and headers[offset_column] == OFFSET_HEADER
        skip_examples = sheet.title == TEMPLATE_SHEET or EXAMPLE_HEADING in headers
        data_columns = (*columns.values(), START, END)
        with closing(load_workbook(path, read_only=True)) as formulas:
            source_rows = formulas[sheet.title].iter_rows(min_row=2, max_col=len(headers))
            for row_number, (cells, source_cells) in enumerate(zip(values, source_rows), start=2):
                if row_number == 2 and has_offset:
                    try:
                        offset = int(cell_text(source_cells[offset_column].value) or "0")
                    except ValueError:
                        raise ValueError(f"G2: {OFFSET_ERROR}") from None
                record = dict(zip(headers, cells))
                for field, index in page_columns.items():
                    cell = source_cells[index]
                    if cell.data_type == "f":
                        record[field] = cell.value if isinstance(cell.value, str) else "=…"
                if all(record.get(column) is None for column in data_columns):
                    continue
                chapter = cell_text(record.get(columns[LEVELS[0]]))
                if chapter == EXAMPLE_HEADING and all(record.get(column) is None for column in data_columns[1:]):
                    skip_examples = True
                    continue
                if skip_examples and chapter.startswith(EXAMPLE_PREFIX):
                    continue
                row = {field: cell_text(record.get(column)) for field, column in columns.items()}
                if legacy:
                    row = {field: "" if value == "-" else value for field, value in row.items()}
                rows.append({**row, START: record.get(START), END: record.get(END)})
    return rows, offset


def save_page_index(path, rows, *, include_examples=False, offset=0):
    path = Path(path)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = TEMPLATE_SHEET if include_examples else "인덱스"
    sheet.append((*INDEX_FIELDS, OFFSET_HEADER))
    for row in rows:
        sheet.append([row[field] for field in INDEX_FIELDS])
        for cell in sheet[sheet.max_row][:len(FIELDS)]:
            cell.data_type = "s"
    for index, width in enumerate((28, 38, 68, 16, 14, 14, 14), 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for cell in sheet[1]:
        cell.font = Font(name="Malgun Gothic", size=10, bold=True, color="233B50")
        cell.fill = PatternFill("solid", fgColor="F2F2F2")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:F{max(2, len(rows) + 1)}"
    if include_examples:
        example_font = Font(name="Malgun Gothic", size=10, italic=True, color="666666")
        first_example = sheet.max_row + 1
        sheet.append((f"{EXAMPLE_PREFIX} 1장", "소개", "읽기 전에", "A-01", 1, 2))
        sheet.append((f"{EXAMPLE_PREFIX} 1장", "본문", "기본 개념", "A-02", 3, 5))
        sheet.append((f"{EXAMPLE_PREFIX} 2장", "실습", "첫 번째 실습", "B-01", 6, 8))
        for row in sheet.iter_rows(min_row=first_example, max_col=len(INDEX_FIELDS)):
            for cell in row:
                if cell.value is not None:
                    cell.font = example_font
    sheet["G2"] = offset
    sheet.sheet_view.showGridLines = False
    workbook.calculation.calcMode = "autoNoTable"
    workbook.calculation.iterate = True
    workbook.calculation.iterateCount = 100
    workbook.calculation.iterateDelta = 0.001
    staging = path.with_name(f".{uuid4().hex}.tmp")
    try:
        with staging.open("xb") as file:
            workbook.save(file)
        staging.replace(path)
    finally:
        staging.unlink(missing_ok=True)
        workbook.close()


class PageRangeError(ValueError):
    def __init__(self, issues):
        super().__init__(issues[0][0])
        self.positions = {position for _, positions in issues for position in positions}


def resolve_page_ranges(rows):
    if not rows:
        raise PageRangeError([("표에 페이지 범위를 한 행 이상 입력해 주세요.", ())])
    issues = []
    resolved = []
    for position, row in enumerate(rows):
        number = position + 1
        start, end = row[START], row[END]
        last_row = number == len(rows)
        next_start = None if last_row else rows[number][START]
        valid_next = type(next_start) is int and next_start >= 1
        if type(start) is not int or start < 1:
            issues.append((f"표의 {number}번째 행에 시작페이지를 1 이상의 정수로 입력해 주세요.", (position,)))
            continue
        if valid_next and next_start <= start:
            issues.append((f"표의 {number + 1}번째 행의 시작페이지는 {number}번째 행보다 커야 합니다.",
                           (position, position + 1)))
        if end is None or end == "":
            if valid_next and next_start > start:
                end = next_start - 1
            else:
                end = None
        elif type(end) is not int or end < start:
            issues.append((f"표의 {number}번째 행의 종료페이지는 시작페이지 이상의 정수로 입력하거나 비워 주세요.",
                           (position,)))
            end = None
        elif valid_next and next_start > start and end >= next_start:
            issues.append((f"표의 {number}번째 행 종료페이지가 {number + 1}번째 행 시작페이지와 겹칩니다.",
                           (position, position + 1)))
        resolved.append({**row, END: end})
    if issues:
        raise PageRangeError(issues)
    return resolved


def adjusted_page_span(start, end, offset, total_pages):
    first = start + offset
    last = total_pages if end is None else end + offset
    clipped_first, clipped_last = max(1, first), min(total_pages, last)
    if clipped_first > clipped_last:
        clipped = None
    else:
        clipped = (clipped_first, clipped_last)
    return (first, last), clipped


def page_span_warning(requested, clipped, *, open_end):
    first, last = requested
    label = f"{first}쪽부터 PDF 끝까지" if open_end else f"{first}~{last}쪽"
    if clipped is None:
        return f"{label}에 저장할 페이지가 없어 건너뜁니다."
    return f"{label}이 PDF 범위를 벗어나 {clipped[0]}~{clipped[1]}쪽만 저장합니다."


def is_name_placeholder(value):
    text = cell_text(value)
    return not text or re.fullmatch(r"[-‐‑‒–—―−－]+", text) is not None


def build_split_ranges(rows, level):
    if level == PAGES:
        level = START
    keys = LEVELS[:LEVELS.index(level) + 1] if level in LEVELS else (level,)
    ranges = []
    for _, group in groupby(rows, key=lambda row: tuple(row[key] for key in keys)):
        members = list(group)
        # 한 파일에 여러 값이 섞인 열은 파일명에서 생략합니다.
        common = {}
        for field in FIELDS:
            values = {row[field] for row in members}
            if len(values) == 1:
                common[field] = values.pop()
            elif field in LEVELS and all(is_name_placeholder(value) for value in values):
                common[field] = ""
        spans = []
        for row in members:
            start, end = row[START], row[END]
            if spans and spans[-1][1] + 1 == start:
                spans[-1] = (spans[-1][0], end)
            else:
                spans.append((start, end))
        ranges.append((common, spans))
    return ranges


def filename_values(common, fields):
    values = {}
    if not is_name_placeholder(common.get(OPTION)):
        values[OPTION] = common[OPTION]
    parent = None
    parent_used = False
    for field in LEVELS:
        if field not in common:
            # 묶인 행의 분류값이 서로 다르면 이 분류를 지나 상속할 수 없습니다.
            parent = None
        elif not is_name_placeholder(common[field]):
            parent = common[field]
            parent_used = field in fields
            values[field] = parent
        elif parent is not None and not parent_used and field in fields:
            values[field] = parent
            parent_used = True
    return values


def output_filename(common, fields, start, end, include_page_range, *, has_gaps=False):
    end_label = "끝" if end is None else f"{end}p"
    range_label = f"{start}~{'끝' if end is None else end}페이지"
    page_range = f"{start}p_to_{end_label}"
    if has_gaps:
        page_range += "_부분"
    values = filename_values(common, fields)
    values[PAGES] = page_range
    if include_page_range and PAGES not in fields:
        fields = (*fields, PAGES)
    parts = [values[field] for field in fields if values.get(field)]
    if not parts:
        raise ValueError(f"{range_label}의 파일명이 비었습니다. 분류 또는 페이지 범위를 켜 주세요.")
    stem = "_".join("_".join(parts).split())
    stem = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", stem).strip(" .")
    if not stem:
        raise ValueError(f"{range_label}에 사용할 파일명 항목을 확인해 주세요.")
    if re.fullmatch(r"(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(\..*)?", stem, re.I):
        stem = "_" + stem
    return stem + ".pdf"


def plan_output_files(rows, level, fields, *, include_page_range):
    outputs = []
    filenames = set()
    for common, spans in build_split_ranges(rows, level):
        filename = output_filename(common, fields, spans[0][0], spans[-1][1],
                                   include_page_range, has_gaps=len(spans) > 1)
        if filename.casefold() in filenames:
            raise ValueError(f"파일명 ‘{filename}’이 겹칩니다. 파일명 항목을 추가하거나 페이지 범위를 켜 주세요.")
        filenames.add(filename.casefold())
        outputs.append((filename, spans))
    return outputs


def publish_result_folder(staging_dir, output_dir):
    for number in count(1):
        candidate = output_dir if number == 1 else output_dir.with_name(f"{output_dir.name} ({number})")
        if os.path.lexists(candidate):
            continue
        try:
            return staging_dir.rename(candidate)
        except OSError:
            # 다른 분할이 먼저 이 이름으로 저장했다면 다음 번호로 시도합니다.
            if not os.path.lexists(candidate):
                raise


def prepare_split_outputs(rows, level, fields, *, include_page_range, offset, total_pages):
    fields = tuple(OPTION if field == "옵션1" else field for field in fields)
    rows = resolve_page_ranges(rows)
    planned = plan_output_files(rows, level, fields, include_page_range=include_page_range)

    outputs = []
    warnings = []
    for filename, spans in planned:
        saved_spans = []
        for start, end in spans:
            requested, clipped = adjusted_page_span(start, end, offset, total_pages)
            if clipped != requested:
                warning = page_span_warning(requested, clipped, open_end=end is None)
                warnings.append(f"{filename} · {warning}")
            if clipped is not None:
                saved_spans.append(clipped)
        if saved_spans:
            outputs.append((filename, saved_spans))
    return outputs, warnings


def write_split_outputs(reader, outputs, output_dir, *, report=None):
    if not outputs:
        return []

    # 모든 PDF가 저장되면 임시 폴더를 결과 폴더로 옮깁니다.
    if report is not None:
        report(f"PDF {len(outputs)}개를 분할합니다.")
    with TemporaryDirectory(prefix=".pdf-split-", dir=output_dir.parent) as temp:
        staging_dir = Path(temp) / "pdfs"
        staging_dir.mkdir()
        for number, (filename, spans) in enumerate(outputs, 1):
            if report is not None:
                report(f"[{number}/{len(outputs)}] {filename}")
            writer = PdfWriter()
            for start, end in spans:
                for page_index in range(start - 1, end):
                    writer.add_page(reader.pages[page_index])
            with (staging_dir / filename).open("wb") as file:
                writer.write(file)
        output_dir = publish_result_folder(staging_dir, output_dir)

    return [(filename, spans[0][0], spans[-1][1], output_dir / filename) for filename, spans in outputs]


def split_pdf(pdf_path, index, output_dir, level, fields, *, include_page_range=True, offset=None, report=None):
    if report is not None:
        report("PDF를 읽고 분할 범위를 확인합니다.")
    reader = PdfReader(str(pdf_path))
    total_pages = len(reader.pages)
    if isinstance(index, (str, os.PathLike)):
        rows, saved_offset = read_page_index(index)
    else:
        rows, saved_offset = index, 0
    if offset is None:
        offset = saved_offset
    outputs, warnings = prepare_split_outputs(rows, level, fields, include_page_range=include_page_range,
                                              offset=offset, total_pages=total_pages)
    if report is not None:
        if offset:
            report(f"페이지 보정 {offset:+d} 적용.")
        for warning in warnings:
            report(warning)
    return total_pages, write_split_outputs(reader, outputs, Path(output_dir), report=report)


def open_result_folder(path):
    if sys.platform == "win32":
        os.startfile(path)
    else:
        command = "open" if sys.platform == "darwin" else "xdg-open"
        subprocess.Popen([command, str(path)])


class GridTreeview(ttk.Treeview):
    def __init__(self, parent, **options):
        super().__init__(parent, **options)
        self.grid_lines = []
        self.grid_redraw_pending = False
        self.bind("<Configure>", self.schedule_grid_redraw, add="+")

    def schedule_grid_redraw(self, _event=None):
        if not self.grid_redraw_pending:
            self.grid_redraw_pending = True
            self.after_idle(self.redraw_grid)

    def redraw_grid(self):
        self.grid_redraw_pending = False
        rectangles = []
        rows = self.get_children()
        if rows:
            height = self.winfo_height()
            first = next((item for y in range(height) if (item := self.identify_row(y))), "")
            bounds = self.bbox(first) if first else ()
            if bounds:
                x, top, width, row_height = bounds
                left = max(1, x)
                right = min(self.winfo_width() - 1, x + width)
                inside_top = max(1, top)
                bottom = min(height - 1, top + row_height * (len(rows) - self.index(first)))
                if left < right and inside_top < bottom:
                    for y in range(top + row_height - 1, bottom, row_height):
                        if y >= inside_top:
                            rectangles.append((left, y, right - left, 1))
                    for column in self["columns"][:-1]:
                        bounds = self.bbox(first, column)
                        if bounds:
                            edge = bounds[0] + bounds[2] - 1
                            if left <= edge < right:
                                rectangles.append((edge, inside_top, 1, bottom - inside_top))

        for index, (x, y, width, height) in enumerate(rectangles):
            if index == len(self.grid_lines):
                line = tk.Frame(self, background="#000000", borderwidth=0, highlightthickness=0)
                for event in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                    line.bind(event, self.forward_grid_wheel)
                self.grid_lines.append(line)
            line = self.grid_lines[index]
            line.place(x=x, y=y, width=width, height=height, bordermode="ignore")
            line.lower()
        for line in self.grid_lines[len(rectangles):]:
            line.place_forget()

    def forward_grid_wheel(self, event):
        if event.num in (4, 5):
            self.event_generate(f"<Button-{event.num}>")
        else:
            self.event_generate("<MouseWheel>", delta=event.delta)
        return "break"


def scroll_table(parent, columns):
    frame = ttk.Frame(parent)
    frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(1, weight=1)
    table = GridTreeview(frame, columns=[key for key, _ in columns], show="", height=3)
    for key, width in columns:
        table.column(key, width=width, minwidth=width, anchor=tk.W)
    vertical = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=table.yview)
    horizontal = ttk.Scrollbar(frame, orient=tk.HORIZONTAL, command=table.xview)
    def update_scrollbar(scrollbar, first, last):
        scrollbar.set(first, last)
        table.schedule_grid_redraw()

    table.configure(yscrollcommand=lambda first, last: update_scrollbar(vertical, first, last),
                    xscrollcommand=lambda first, last: update_scrollbar(horizontal, first, last))
    table.grid(row=1, column=0, sticky=tk.NSEW)
    vertical.grid(row=1, column=1, sticky=tk.NS)
    horizontal.grid(row=2, column=0, sticky=tk.EW)
    return table


def latch(parent, label, variable, command, **options):
    return tk.Checkbutton(
        parent, text=label, variable=variable, command=command, indicatoron=False,
        selectcolor="#b9ddf6", background="#f3f4f5", activebackground="#dcebf5",
        foreground="#182632", relief=tk.RAISED, borderwidth=1, pady=4, width=1,
        **options,
    )


class SplitWindow:
    def __init__(self, root):
        self.root = root
        self.pdf_path = tk.StringVar(master=root)
        self.index_path = tk.StringVar(master=root)
        self.offset = tk.StringVar(master=root, value="0")
        self.total_pages = None
        self.level = tk.StringVar(master=root, value=LEVELS[2])
        self.enabled = {f: tk.BooleanVar(master=root, value=True) for f in FILENAME_FIELDS}
        self.order = list(FILENAME_FIELDS)
        self.rows = []
        self.cell_editor = None
        self.press_x = None
        self.dragging = False
        self.table_font = font.nametofont("TkDefaultFont", root=root)
        self.events = Queue()
        self.running = False
        self.controls = []

        root.title("PDFsplitter")
        root.geometry("960x760")
        root.minsize(740, 610)
        root.protocol("WM_DELETE_WINDOW", self.close)
        frame = ttk.Frame(root, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)
        frame.rowconfigure(3, weight=1)

        source = ttk.LabelFrame(frame, text="파일", padding=10)
        source.grid(row=0, column=0, sticky=tk.EW)
        source.columnconfigure(1, weight=1)
        for row, (label, variable, suffix) in enumerate((
            ("PDF", self.pdf_path, ".pdf"), ("인덱스 엑셀", self.index_path, ".xlsx")
        )):
            ttk.Label(source, text=label).grid(row=row, column=0, sticky=tk.W, padx=(0, 8))
            ttk.Entry(source, textvariable=variable, state="readonly").grid(row=row, column=1, sticky=tk.EW)
            button = ttk.Button(source, text="불러오기…", command=lambda ext=suffix: self.choose_file(ext))
            button.grid(row=row, column=2, padx=(8, 0), pady=2)
            self.controls.append(button)
        self.export_button = ttk.Button(source, text="내보내기…", command=lambda: self.save_index())
        self.export_button.grid(row=1, column=3, padx=(6, 0))
        template = ttk.Button(source, text="양식 다운로드…", command=lambda: self.save_index(template=True))
        template.grid(row=1, column=4, padx=(6, 0))
        self.controls.extend((self.export_button, template))

        modes = ttk.LabelFrame(frame, text="input 목차", padding=(8, 4))
        modes.grid(row=1, column=0, sticky=tk.NSEW, pady=(6, 0))
        self.index_table = scroll_table(modes, [(field, 100) for field in INDEX_FIELDS])
        self.index_table.tag_configure("range_error", background="#ffe2e2", foreground="#811e24")
        mode_bar = ttk.Frame(self.index_table.master)
        mode_bar.grid(row=0, column=0, sticky=tk.EW, pady=(0, 5))
        for i in range(len(INDEX_FIELDS)):
            mode_bar.columnconfigure(i, weight=1, uniform="mode")
        for i, field in enumerate((*FIELDS, PAGES)):
            label = PAGE_RANGE_LABEL if field == PAGES else field
            button = latch(mode_bar, label, self.level, self.refresh_preview,
                           onvalue=field, offvalue="")
            span = 2 if field == PAGES else 1
            button.grid(row=0, column=i, columnspan=span, sticky=tk.EW)
            self.controls.append(button)
        row_bar = ttk.Frame(self.index_table.master)
        row_bar.grid(row=3, column=0, sticky=tk.EW, pady=(4, 0))
        row_actions = ttk.Frame(row_bar)
        row_actions.pack(side=tk.RIGHT)
        add = ttk.Button(row_actions, text="행 추가", command=self.add_index_row)
        self.delete_rows_button = ttk.Button(row_actions, text="선택 행 삭제", command=self.delete_index_rows)
        for widget in (add, self.delete_rows_button):
            widget.pack(side=tk.LEFT, padx=(6, 0))
            self.controls.append(widget)
        ttk.Label(row_bar, text="종료 생략 시 다음 시작 전까지, 마지막 행은 PDF 끝까지").pack(side=tk.LEFT)
        for field in INDEX_FIELDS:
            self.index_table.column(field, minwidth=0, stretch=False)
        self.index_table.bind("<Configure>", self.resize_index_columns, add="+")
        self.index_table.bind("<Double-Button-1>", self.edit_index_cell)
        self.index_table.bind("<<TreeviewSelect>>", lambda _: self.update_delete_rows_button())
        self.index_table.bind("<MouseWheel>", lambda _: self.finish_cell_edit())
        for widget in self.index_table.master.winfo_children():
            if isinstance(widget, ttk.Scrollbar):
                widget.bind("<ButtonPress-1>", lambda _: self.finish_cell_edit())

        correction = ttk.LabelFrame(frame, text="페이지 보정 (Page Offset)", padding=(8, 4))
        correction.grid(row=2, column=0, sticky=tk.EW, pady=(6, 0))
        minus = ttk.Button(correction, text="−", command=lambda: self.step_offset(-1))
        number = ttk.Entry(correction, textvariable=self.offset, justify=tk.CENTER)
        plus = ttk.Button(correction, text="+", command=lambda: self.step_offset(1))
        for column, widget in enumerate((minus, number, plus)):
            correction.columnconfigure(column, weight=1, uniform="offset")
            widget.grid(row=0, column=column, sticky=tk.EW)
            self.controls.append(widget)

        naming = ttk.LabelFrame(frame, text="output 파일명", padding=(8, 4))
        naming.grid(row=3, column=0, sticky=tk.NSEW, pady=(6, 0))
        tools = ttk.Frame(naming)
        tools.pack(fill=tk.X)
        ttk.Label(tools, text="클릭으로 포함 여부를 바꾸고, 좌우로 끌어 순서를 바꿉니다.").pack(side=tk.LEFT)
        self.filename_table = scroll_table(naming, (("filename", 360),))
        self.filename_table.tag_configure("range_error", background="#ffe2e2", foreground="#811e24")
        self.fields_frame = ttk.Frame(self.filename_table.master)
        self.fields_frame.grid(row=0, column=0, sticky=tk.EW)
        self.field_buttons = {}
        for i in range(len(INDEX_FIELDS)):
            self.fields_frame.columnconfigure(i, weight=1, uniform="filename")
        for field in FILENAME_FIELDS:
            label = PAGE_RANGE_LABEL if field == PAGES else field
            button = latch(self.fields_frame, label, self.enabled[field], self.refresh_preview)
            button.bind("<ButtonPress-1>", self.press_field)
            button.bind("<B1-Motion>", self.drag_field)
            button.bind("<ButtonRelease-1>", self.release_field)
            self.field_buttons[field] = button
            self.controls.append(button)
        self.layout_filename_buttons()

        progress = ttk.LabelFrame(frame, text="진행 로그", padding=(8, 3))
        progress.grid(row=4, column=0, sticky=tk.EW, pady=6)
        self.log = ScrolledText(progress, height=2, wrap=tk.CHAR, state=tk.DISABLED,
                                font="TkTextFont", padx=4, pady=2)
        self.log.pack(fill=tk.X)

        self.start_button = ttk.Button(frame, command=self.start_split, padding=(16, 13))
        self.start_button.grid(row=5, column=0, sticky=tk.EW)
        self.offset.trace_add("write", lambda *_: self.refresh_preview())
        self.load_selection(pdf_path=single_file(DATA_DIR, ".pdf"), index_path=single_file(DATA_DIR, ".xlsx"))

    def choose_file(self, suffix):
        self.finish_cell_edit()
        pdf = suffix == ".pdf"
        variable, other = (self.pdf_path, self.index_path) if pdf else (self.index_path, self.pdf_path)
        selected = filedialog.askopenfilename(
            parent=self.root, title="PDF 불러오기" if pdf else "인덱스 엑셀 불러오기",
            initialdir=Path(variable.get()).parent if variable.get() else DATA_DIR,
            filetypes=[("PDF" if pdf else "Excel", "*" + suffix)],
        )
        if not selected:
            return
        match = None
        if not other.get() and (not pdf or not self.rows):
            match = single_file(Path(selected).parent, ".xlsx" if pdf else ".pdf")
        if pdf:
            self.load_selection(pdf_path=selected, index_path=match)
        else:
            self.load_selection(pdf_path=match, index_path=selected)

    def save_index(self, *, template=False):
        self.finish_cell_edit()
        offset = 0
        if not template:
            try:
                resolve_page_ranges(self.rows)
            except ValueError as error:
                self.write_log(f"인덱스를 내보낼 수 없습니다. {error}")
                return
            try:
                offset = int(self.offset.get())
            except ValueError:
                self.write_log(f"인덱스를 내보낼 수 없습니다. {OFFSET_ERROR}")
                return
        selected = filedialog.asksaveasfilename(
            parent=self.root, title="인덱스 양식 저장" if template else "인덱스 내보내기",
            initialfile="index-template.xlsx" if template else "index-export.xlsx",
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if selected:
            try:
                save_page_index(selected, [] if template else self.rows, include_examples=template, offset=offset)
            except OSError as error:
                self.write_log(f"엑셀 파일을 저장할 수 없습니다. {error}")
            else:
                self.write_log(f"엑셀 파일 저장 완료\n{selected}")

    def load_selection(self, *, pdf_path=None, index_path=None):
        if pdf_path:
            try:
                with Path(pdf_path).open("rb") as pdf:
                    total_pages = len(PdfReader(pdf).pages)
            except Exception as error:
                self.write_log(f"PDF를 읽을 수 없습니다. {error}")
            else:
                self.pdf_path.set(str(pdf_path))
                self.total_pages = total_pages
        if index_path:
            try:
                rows, offset = read_page_index(index_path)
            except Exception as error:
                self.write_log(f"인덱스를 읽을 수 없습니다. {error}")
            else:
                self.index_path.set(str(index_path))
                self.rows = rows
                self.show_index()
                self.offset.set(str(offset))
                return  # 보정값 변경 시 미리보기가 갱신됩니다.
        self.refresh_preview()

    def step_offset(self, change):
        try:
            value = int(self.offset.get())
        except ValueError:
            value = 0
        self.offset.set(str(value + change))

    def press_field(self, event):
        if not self.running:
            self.press_x = event.x_root
            self.dragging = False
            event.widget.focus_set()
            event.widget.grab_set()
        return "break"

    def drag_field(self, event):
        if self.press_x is None:
            return "break"
        if not self.dragging:
            if abs(event.x_root - self.press_x) < 6:
                return "break"
            self.dragging = True
            event.widget.configure(cursor="fleur")

        field = next(field for field, button in self.field_buttons.items() if button == event.widget)
        target = sum(
            event.x_root > button.winfo_rootx() + button.winfo_width() / 2
            for button in self.field_buttons.values() if button != event.widget
        )
        pos = self.order.index(field)
        if target != pos:
            self.order.insert(target, self.order.pop(pos))
            self.layout_filename_buttons()
            self.refresh_preview()
        return "break"

    def layout_filename_buttons(self):
        column = 0
        for field in self.order:
            span = 2 if field == PAGES else 1
            self.field_buttons[field].grid(row=0, column=column, columnspan=span, sticky=tk.EW)
            column += span

    def release_field(self, event):
        if self.press_x is not None:
            self.drag_field(event)
            button = event.widget
            button.grab_release()
            button.configure(cursor="")
            inside = 0 <= event.x < button.winfo_width() and 0 <= event.y < button.winfo_height()
            if not self.dragging and inside:
                button.invoke()
            self.press_x = None
            self.dragging = False
        return "break"

    def selected_fields(self):
        return [field for field in self.order if self.enabled[field].get()]

    def show_index(self):
        self.finish_cell_edit(save=False)
        table = self.index_table
        table.delete(*table.get_children())
        for position, row in enumerate(self.rows):
            values = tuple(cell_text(row[key]) for key in INDEX_FIELDS)
            table.insert("", tk.END, iid=str(position), values=values)
        self.update_delete_rows_button()

    def add_index_row(self):
        self.finish_cell_edit()
        position = len(self.rows)
        row = dict.fromkeys(INDEX_FIELDS, "")
        self.rows.append(row)
        self.index_table.insert("", tk.END, iid=str(position), values=tuple(row.values()))
        self.refresh_preview()
        self.open_cell_editor(position, INDEX_FIELDS.index(START))

    def delete_index_rows(self):
        self.finish_cell_edit()
        selected = set(self.index_table.selection())
        self.rows = [row for position, row in enumerate(self.rows) if str(position) not in selected]
        self.show_index()
        self.refresh_preview()

    def update_delete_rows_button(self):
        enabled = self.index_table.selection() and not self.running
        self.delete_rows_button.state(["!disabled" if enabled else "disabled"])

    def edit_index_cell(self, event):
        table = self.index_table
        if self.running or table.identify_region(event.x, event.y) != "cell":
            return
        item = table.identify_row(event.y)
        if not item:
            return
        column = int(table.identify_column(event.x)[1:]) - 1
        self.open_cell_editor(int(item), column)
        return "break"

    def open_cell_editor(self, position, column):
        self.finish_cell_edit()
        table = self.index_table
        item = str(position)
        field = INDEX_FIELDS[column]
        table.selection_set(item)
        table.focus(item)
        table.see(item)
        table.update_idletasks()
        bounds = table.bbox(item, field)
        if not bounds:
            return
        entry = ttk.Entry(table)
        self.cell_editor = (entry, position, column)
        entry.insert(0, cell_text(self.rows[position][field]))
        x, y, width, height = bounds
        entry.place(x=x, y=y, width=width, height=height)
        for key, row_step, column_step in (
            ("Return", 1, 0), ("Shift-Return", -1, 0),
            ("Down", 1, 0), ("Up", -1, 0),
            ("Tab", 0, 1), ("Shift-Tab", 0, -1), ("ISO_Left_Tab", 0, -1),
        ):
            entry.bind(f"<{key}>", lambda _, dy=row_step, dx=column_step: self.move_cell_editor(dy, dx))
        entry.bind("<Escape>", self.cancel_cell_edit)
        entry.bind("<FocusOut>", lambda _: self.finish_cell_edit())
        entry.focus_set()
        entry.selection_range(0, tk.END)

    def move_cell_editor(self, row_step, column_step):
        _, position, column = self.cell_editor
        position_delta, next_column = divmod(column + column_step, len(INDEX_FIELDS))
        next_position = position + row_step + position_delta
        if 0 <= next_position < len(self.rows):
            self.open_cell_editor(next_position, next_column)
        else:
            self.finish_cell_edit()
            self.index_table.focus_set()
        return "break"

    def cancel_cell_edit(self, _event):
        self.finish_cell_edit(save=False)
        self.index_table.focus_set()
        return "break"

    def finish_cell_edit(self, *, save=True):
        if self.cell_editor is None:
            return
        entry, position, column = self.cell_editor
        value = entry.get().strip()
        self.cell_editor = None
        entry.destroy()
        if not save:
            return
        field = INDEX_FIELDS[column]
        if field in (START, END):
            try:
                value = int(value)
            except ValueError:
                pass
        row = self.rows[position]
        if row[field] != value:
            row[field] = value
            self.index_table.set(str(position), field, value)
            self.refresh_preview()

    def resize_index_columns(self, event):
        self.finish_cell_edit()
        # Leave room for the Treeview border before splitting the available width.
        width, remainder = divmod(max(0, event.width - 2), len(INDEX_FIELDS))
        for index, field in enumerate(INDEX_FIELDS):
            self.index_table.column(field, width=width + (index < remainder))

    def refresh_preview(self):
        table = self.filename_table
        top = table.yview()[0]
        table.delete(*table.get_children())
        fields = self.selected_fields()
        level = self.level.get()
        width = 360
        split_error = None
        self.split_warning = None
        invalid_positions = set()
        warning_positions = set()
        resolved = []
        outputs = []
        offset = None
        if self.rows:
            try:
                offset = int(self.offset.get())
            except ValueError:
                split_error = OFFSET_ERROR
            try:
                resolved = resolve_page_ranges(self.rows)
            except PageRangeError as error:
                split_error = split_error or str(error)
                invalid_positions = error.positions
        if resolved and offset is not None and self.total_pages is not None:
            details = []
            skipped = 0
            for position, row in enumerate(resolved):
                end = row[END]
                requested, clipped = adjusted_page_span(row[START], end, offset, self.total_pages)
                if clipped == requested:
                    continue
                warning_positions.add(position)
                if clipped is None:
                    skipped += 1
                if len(details) < 5:
                    detail = page_span_warning(requested, clipped, open_end=end is None)
                    details.append(f"목차 {position + 1}번째 행의 보정 후 {detail}")
            if warning_positions:
                count = len(warning_positions)
                summary = f"PDF 범위를 벗어난 목차 구간이 {count}개 있습니다."
                if skipped == len(resolved):
                    summary = "저장할 페이지가 없어 결과 PDF가 생성되지 않습니다."
                if count > len(details):
                    details.append(f"외 {count - len(details)}개 구간")
                self.split_warning = "\n".join([summary, *details])
        for position in range(len(self.rows)):
            tags = ("range_error",) if position in invalid_positions or position in warning_positions else ()
            self.index_table.item(str(position), tags=tags)
        if level and resolved:
            try:
                outputs = plan_output_files(resolved, level, fields, include_page_range=False)
            except ValueError as error:
                split_error = split_error or str(error)
        if split_error:
            table.insert("", tk.END, values=(split_error,), tags=("range_error",))
            width = max(width, self.table_font.measure(split_error) + 20)
        for name, spans in outputs:
            outside_pdf = False
            if warning_positions:
                requested, clipped = adjusted_page_span(spans[0][0], spans[-1][1], offset, self.total_pages)
                outside_pdf = clipped != requested
            tags = ("range_error",) if outside_pdf else ()
            table.insert("", tk.END, values=(name,), tags=tags)
            width = max(width, self.table_font.measure(name) + 20)
        table.column("filename", width=width, minwidth=width)
        table.xview_moveto(0)
        table.yview_moveto(top)
        table.schedule_grid_redraw()
        self.index_table.schedule_grid_redraw()
        self.update_start_button(split_error)

    def start_split(self):
        self.finish_cell_edit()
        if self.start_button.instate(["disabled"]):
            return
        if self.split_warning:
            proceed = messagebox.askyesno(
                parent=self.root, title="페이지 범위 확인", icon=messagebox.WARNING, default=messagebox.NO,
                message=f"{self.split_warning}\n\n{RANGE_WARNING_NOTES}\n\n계속 분할하시겠어요?",
            )
            if not proceed:
                return
        pdf_path = Path(self.pdf_path.get())
        level = self.level.get()
        output_dir = pdf_path.parent / f"{pdf_path.stem}_{level}"
        self.set_running(True)
        source = self.index_path.get() or "분할 방식 표"
        label = PAGE_RANGE_LABEL if level == PAGES else level
        self.write_log(f"\n{label} 분할 시작\nPDF: {pdf_path}\n"
                       f"분할 범위: {source}\n저장 위치: {output_dir.parent}")
        args = (pdf_path, [row.copy() for row in self.rows], output_dir, level,
                self.selected_fields(), int(self.offset.get()))
        Thread(target=self.run_split, args=args).start()
        self.root.after(60, self.read_events)

    def run_split(self, pdf_path, rows, output_dir, level, fields, offset):
        try:
            total_pages, saved = split_pdf(
                pdf_path, rows, output_dir, level, fields, include_page_range=False, offset=offset,
                report=lambda line: self.events.put(("log", line)),
            )
        except Exception as error:
            self.events.put(("error", f"{type(error).__name__}: {error}"))
        else:
            saved_dir = saved[0][-1].parent if saved else None
            self.events.put(("done", (saved_dir, total_pages, len(saved))))

    def read_events(self):
        for _ in range(100):
            try:
                event, data = self.events.get_nowait()
            except Empty:
                break

            if event == "log":
                self.write_log(data)
                continue

            self.set_running(False)
            if event == "error":
                self.write_log(f"오류: {data}")
            else:
                output_dir, total_pages, saved_count = data
                if output_dir is None:
                    self.write_log("완료: PDF 범위에 포함되는 페이지가 없어 저장한 파일이 없습니다.")
                else:
                    self.write_log(f"완료: 원본 {total_pages}페이지에서 PDF {saved_count}개를 저장했습니다.\n{output_dir}")
                    try:
                        open_result_folder(output_dir)
                    except OSError as error:
                        self.write_log(f"결과 폴더 열기 실패: {error}")
            return
        self.root.after(60, self.read_events)

    def set_running(self, running):
        self.running = running
        for widget in self.controls:
            widget.configure(state=tk.DISABLED if running else tk.NORMAL)
        self.update_delete_rows_button()
        self.refresh_preview()

    def update_start_button(self, split_error):
        self.export_button.state(["!disabled"] if self.rows and not self.running else ["disabled"])
        ready = False
        if self.running:
            label = "분할 중…"
        elif not self.pdf_path.get():
            label = "PDF를 선택해 주세요."
        elif not self.rows:
            label = "표에 행을 추가하거나 인덱스 엑셀을 불러오세요."
        elif not self.level.get():
            label = "분할 방식을 선택해 주세요."
        elif self.total_pages is None:
            label = "PDF를 확인한 뒤 다시 선택해 주세요."
        elif split_error:
            label = split_error
        else:
            label = "분할 시작"
            ready = True
        self.start_button.configure(text=label)
        self.start_button.state(["!disabled"] if ready else ["disabled"])

    def write_log(self, text):
        self.log.configure(state=tk.NORMAL)
        self.log.insert(tk.END, text + "\n")
        self.log.see(tk.END)
        self.log.configure(state=tk.DISABLED)

    def close(self):
        if self.running:
            self.write_log("분할이 끝난 뒤 창을 닫을 수 있습니다.")
        else:
            self.root.destroy()


def read_cli_value(value, label, parse, *, default=None):
    if value is not None:
        return parse(value)
    suffix = f" [{default}]" if default is not None else ""
    while True:
        entry = input(f"{label}{suffix}: ").strip()
        if not entry and default is not None:
            entry = str(default)
        try:
            return parse(entry)
        except ValueError as error:
            print(error, file=sys.stderr)


def cli_path(value, *, source=False):
    value = value.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in {'"', "'"}:
        value = value[1:-1]
    if not value:
        raise ValueError("경로를 입력해 주세요.")
    path = Path(value).expanduser().resolve()
    if source and not path.is_file():
        raise ValueError(f"파일을 찾을 수 없습니다. {path}")
    if not source and (not path.name or not path.parent.is_dir()):
        raise ValueError(f"기존 상위 폴더 아래에 결과 폴더를 지정해 주세요. {path}")
    return path


def cli_choice(value, choices):
    if value in choices:
        return value
    options = {str(number): choice for number, choice in enumerate(choices, 1)}
    if value in options:
        return options[value]
    raise ValueError(f"항목 이름 또는 번호를 입력해 주세요. {', '.join(choices)}")


def cli_fields(value):
    fields = tuple(cli_choice(item.strip(), FILENAME_FIELDS) for item in value.split(","))
    if len(set(fields)) != len(fields):
        raise ValueError("파일명 항목은 한 번씩만 입력해 주세요.")
    return fields


def run_cli(args):
    source_path = partial(cli_path, source=True)
    pdf_path = read_cli_value(args.pdf, "PDF 경로", source_path)
    index_path = read_cli_value(args.index, "인덱스 엑셀 경로", source_path)
    reader = PdfReader(str(pdf_path))
    rows, saved_offset = read_page_index(index_path)

    levels = (*FIELDS, PAGES)
    menu = " / ".join(f"{number}. {choice}" for number, choice in enumerate(levels, 1))
    level = read_cli_value(args.level, f"분할 기준 ({menu})",
                           lambda value: cli_choice(value.strip(), levels), default=LEVELS[2])
    fields = read_cli_value(args.fields, "파일명 항목 (쉼표로 구분하며 입력 순서대로 적용)",
                            cli_fields, default=",".join(FILENAME_FIELDS))
    output_dir = read_cli_value(args.output, "결과 폴더", cli_path,
                                default=pdf_path.with_name(f"{pdf_path.stem}_{level}"))
    offset = read_cli_value(args.offset, "페이지 보정", int, default=saved_offset)
    print(f"페이지 보정 {offset:+d} 적용.")

    outputs, warnings = prepare_split_outputs(rows, level, fields, include_page_range=False,
                                              offset=offset, total_pages=len(reader.pages))
    if warnings:
        print("PDF 범위를 벗어난 구간이 있습니다.")
        for warning in warnings:
            print(warning)
        print(RANGE_WARNING_NOTES)
        if not outputs:
            print("저장할 페이지가 없어 결과 PDF가 생성되지 않습니다.")
    if args.dry_run:
        print(f"저장 예정 PDF {len(outputs)}개")
        for filename, _ in outputs:
            print(filename)
        return 0
    if warnings and not args.yes:
        answer = input("계속 분할하시겠어요? [y/N]: ").strip().casefold()
        if answer not in {"y", "yes", "예"}:
            print("분할을 취소했습니다.")
            return 0

    saved = write_split_outputs(reader, outputs, output_dir, report=print)
    if saved:
        print(f"완료: PDF {len(saved)}개를 저장했습니다.\n{saved[0][-1].parent}")
    else:
        print("완료: 저장한 파일이 없습니다.")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description="PDF를 목차 엑셀의 페이지 범위로 분할합니다.", allow_abbrev=False)
    parser.add_argument("-cli", action="store_true", help="터미널에서 빠진 값을 차례대로 입력합니다.")
    parser.add_argument("--pdf", help="원본 PDF 경로")
    parser.add_argument("--index", help="인덱스 엑셀 경로")
    parser.add_argument("--level", help="분할 기준")
    parser.add_argument("--fields", help="파일명 항목을 원하는 순서대로 쉼표로 구분")
    parser.add_argument("--output", help="결과 폴더 경로")
    parser.add_argument("--offset", type=int, help="페이지 보정 정수값")
    parser.add_argument("--dry-run", action="store_true", help="저장 예정 파일명과 경고만 표시")
    parser.add_argument("--yes", action="store_true", help="범위 초과 경고에서 확인 없이 진행")
    argv = sys.argv[1:] if argv is None else argv
    if argv:
        args = parser.parse_args(argv)
        if not args.cli:
            parser.error("명령줄 옵션을 사용하려면 -cli를 넣어 주세요.")
        try:
            return run_cli(args)
        except (EOFError, KeyboardInterrupt):
            print("\n입력을 종료했습니다.", file=sys.stderr)
            return 1
        except Exception as error:
            print(f"오류: {error}", file=sys.stderr)
            return 1
    root = tk.Tk()
    SplitWindow(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
