from __future__ import annotations

import copy
import os
import platform
import re
import sys
import subprocess
import threading
import traceback
from collections import Counter
from datetime import datetime
from pathlib import Path
from tkinter import Tk, StringVar, filedialog, messagebox
from tkinter import ttk

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange


APP_NAME = "上海企微日报小工具"
EXCLUDED_STATES = {
    "", "null", "qjxt-yrym-special-qywx",
    "twork_location_state",
}
# The supplied hand-calculated workbook keeps the five fan rows and two bind
# rows whose state is QYWX-YRYM-IMU-MG-qywx.  Keep that state online here so the
# generated totals reconcile with the user's reference workbook.
SPECIAL_RECIPIENTS = {"商圈": "商圈企微运营组", "集约": "私域运营组"}
CATEGORY_SOURCES = {
    "新装类": "新装",
    "存量加约类": "存量加约类",
    "小合约类": "小合约",
    "服务类": "0+服务",
}
# The exported reception sheet contains two forms of the service category:
# numeric 0 and the text 服务. Both are shown under the report's 0+服务 column.
CATEGORY_ALIASES = {
    "新装类": {"新装", "新装类"},
    "存量加约类": {"存量加约类"},
    "小合约类": {"小合约", "小合约类"},
    "服务类": {"0", "0+服务", "服务", "服务类"},
}


def open_output_folder(path: Path):
    """Open the output folder on Windows, macOS, or Linux."""
    folder = str(path)
    system = platform.system()
    if system == "Windows":
        os.startfile(folder)
    elif system == "Darwin":
        subprocess.Popen(["open", folder])
    else:
        subprocess.Popen(["xdg-open", folder])


class ProcessingError(Exception):
    pass


def value_text(value) -> str:
    return "" if value is None else str(value).strip()


def header_map(sheet):
    headers = {}
    for cell in sheet[1]:
        key = value_text(cell.value).casefold()
        if key:
            headers[key] = cell.column
    return headers


def find_header(headers, *names):
    for name in names:
        column = headers.get(name.casefold())
        if column:
            return column
    raise ProcessingError("未找到必需字段：" + " / ".join(names))


def find_sheet(workbook, *names):
    lookup = {name.casefold(): name for name in workbook.sheetnames}
    for name in names:
        actual = lookup.get(name.casefold())
        if actual:
            return workbook[actual]
    raise ProcessingError("未找到工作表：" + " / ".join(names))


def state_is_online(value) -> bool:
    state = value_text(value).casefold()
    return state not in EXCLUDED_STATES and not state.startswith("ymt") and not state.startswith("yrym")


def count_by_region(sheet, region_names, state_field=None):
    headers = header_map(sheet)
    region_col = find_header(headers, "区局", "qw_ditem_name", "ditem_name")
    state_col = find_header(headers, *state_field) if state_field else None
    all_counts, online_counts = Counter(), Counter()
    total = online_total = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        region = value_text(row[region_col - 1])
        all_counts[region] += 1
        total += 1
        if state_col and state_is_online(row[state_col - 1]):
            online_counts[region] += 1
            online_total += 1
    return all_counts, total, online_counts, online_total


def copy_column_style(sheet, source_col, target_col):
    sheet.column_dimensions[get_column_letter(target_col)].width = sheet.column_dimensions[get_column_letter(source_col)].width
    for row in range(1, sheet.max_row + 1):
        source = sheet.cell(row, source_col)
        target = sheet.cell(row, target_col)
        if source.has_style:
            target._style = copy.copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        target.font = copy.copy(source.font)
        target.fill = copy.copy(source.fill)
        target.border = copy.copy(source.border)
        target.alignment = copy.copy(source.alignment)
        target.protection = copy.copy(source.protection)


def shift_merged_cells(sheet, insert_at, amount):
    merges = [CellRange(str(item)) for item in sheet.merged_cells.ranges]
    for item in list(sheet.merged_cells.ranges):
        sheet.unmerge_cells(str(item))
    for merge in merges:
        min_col = merge.min_col + amount if merge.min_col >= insert_at else merge.min_col
        max_col = merge.max_col + amount if merge.max_col >= insert_at else merge.max_col
        sheet.merge_cells(start_row=merge.min_row, start_column=min_col, end_row=merge.max_row, end_column=max_col)


def last_daily_start(report_sheet):
    summary_headers = {"日目标达成率", "日吸粉量环比", "三季度日均吸粉量", "三季度累计吸粉量"}
    for col in range(1, report_sheet.max_column + 1):
        if value_text(report_sheet.cell(2, col).value) in summary_headers:
            return col
    raise ProcessingError("日报“申报结果”中未找到汇总列（如“日目标达成率”）。")


def add_report_day(sheet, date_label):
    insert_at = last_daily_start(sheet)
    source_start = insert_at - 3
    shift_merged_cells(sheet, insert_at, 3)
    sheet.insert_cols(insert_at, 3)
    for offset in range(3):
        copy_column_style(sheet, source_start + offset, insert_at + offset)
    sheet.merge_cells(start_row=1, start_column=insert_at, end_row=1, end_column=insert_at + 2)
    # Existing report headers are numeric values (e.g. 8011/8012). Keep the
    # filename as 0812, but write the worksheet header in the same numeric form.
    if str(date_label).isdigit() and len(str(date_label)) == 4:
        month, day = int(str(date_label)[:2]), int(str(date_label)[2:])
        sheet.cell(1, insert_at).value = int(f"{month}0{day}")
    else:
        sheet.cell(1, insert_at).value = date_label
    for offset, label in enumerate(("日吸粉量", "日绑定量", "整体绑定率")):
        cell = sheet.cell(2, insert_at + offset)
        cell.value = label
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return insert_at


def report_row_lookup(sheet):
    return {value_text(sheet.cell(row, 1).value): row for row in range(4, 22) if value_text(sheet.cell(row, 1).value)}


def fill_declaration_sheet(sheet, fan_counts, fan_total, fan_online, bind_counts, bind_total, bind_online, date_label):
    insert_at = add_report_day(sheet, date_label)
    fan_col, bind_col, rate_col = insert_at, insert_at + 1, insert_at + 2
    rows = report_row_lookup(sheet)
    standard_rows = [row for name, row in rows.items() if name not in {"其他", "合计", "其中-线上做工"}]

    for name, row in rows.items():
        if row in standard_rows:
            sheet.cell(row, fan_col).value = fan_counts.get(name, 0)
            sheet.cell(row, bind_col).value = bind_counts.get(name, 0)
    other_row = rows.get("其他")
    if other_row:
        sheet.cell(other_row, fan_col).value = max(0, fan_total - sum(sheet.cell(row, fan_col).value or 0 for row in standard_rows))
        sheet.cell(other_row, bind_col).value = max(0, bind_total - sum(sheet.cell(row, bind_col).value or 0 for row in standard_rows))
    total_row = rows.get("合计")
    if total_row:
        sheet.cell(total_row, fan_col).value = f"=SUM({get_column_letter(fan_col)}4:{get_column_letter(fan_col)}{other_row or 19})"
        sheet.cell(total_row, bind_col).value = f"=SUM({get_column_letter(bind_col)}4:{get_column_letter(bind_col)}{other_row or 19})"
    online_row = rows.get("其中-线上做工")
    if online_row:
        sheet.cell(online_row, fan_col).value = fan_online
        sheet.cell(online_row, bind_col).value = bind_online
    for row in range(4, 22):
        sheet.cell(row, rate_col).value = f"=IFERROR({get_column_letter(bind_col)}{row}/{get_column_letter(fan_col)}{row},0)"

    # Rebuild the formula columns so the new day is included without relying on Excel's insert-column rewrite.
    headers = {value_text(sheet.cell(2, col).value): col for col in range(1, sheet.max_column + 1)}
    prior_fan_col = fan_col - 3
    all_fan_cols = [col for col in range(3, fan_col + 1, 3)]
    fan_refs = ",".join(f"{get_column_letter(col)}{{row}}" for col in all_fan_cols)
    for row in range(4, 22):
        if row not in {18, 19}:  # rows 18-19 have no daily target in the supplied template.
            if "日目标达成率" in headers:
                sheet.cell(row, headers["日目标达成率"]).value = f"=IFERROR({get_column_letter(fan_col)}{row}/B{row},0)"
        # “其他” is intentionally displayed as '-' in the supplied report.
        if row != 19 and "日吸粉量环比" in headers:
            sheet.cell(row, headers["日吸粉量环比"]).value = f"=IFERROR(({get_column_letter(fan_col)}{row}-{get_column_letter(prior_fan_col)}{row})/{get_column_letter(prior_fan_col)}{row},0)"
        if row != 19 and "三季度日均吸粉量" in headers:
            sheet.cell(row, headers["三季度日均吸粉量"]).value = f"=AVERAGE({fan_refs.format(row=row)})"
        if row != 19 and "三季度累计吸粉量" in headers:
            sheet.cell(row, headers["三季度累计吸粉量"]).value = f"=SUM({fan_refs.format(row=row)})"
        if row != 19 and "季度目标\n达成率" in headers:
            sheet.cell(row, headers["季度目标\n达成率"]).value = f"=IFERROR({get_column_letter(headers['三季度日均吸粉量'])}{row}/B{row},0)"
    return {"fan_col": fan_col, "bind_col": bind_col, "fan_total": fan_total, "bind_total": bind_total, "fan_online": fan_online, "bind_online": bind_online}


def read_reception_rows(sheet):
    headers = header_map(sheet)
    required = {
        "attribute": find_header(headers, "属性"),
        "region": find_header(headers, "区局"),
        "status": find_header(headers, "链接状态"),
        "category": find_header(headers, "类别"),
        "classification": find_header(headers, "分类"),
    }
    records = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        records.append({key: value_text(row[col - 1]) for key, col in required.items()})
    return records


def recipient_key(record):
    attribute, region = record["attribute"], record["region"]
    return attribute if attribute in {"名单制政企", "商客", "商圈企微运营组", "私域运营组"} else region


def fill_reception_sheet(sheet, records):
    # Rows 18 and 23 are the template's 小计/合计 rows. Their formulas must
    # remain intact; only populate the ordinary region rows and attribute rows.
    data_rows = list(range(4, 18)) + list(range(19, 23))
    rows = {value_text(sheet.cell(row, 2).value): row for row in data_rows if value_text(sheet.cell(row, 2).value)}
    sent, ordered, self_sent, self_ordered = Counter(), Counter(), Counter(), Counter()
    classifications = {display: Counter() for display in CATEGORY_ALIASES}
    for record in records:
        key = recipient_key(record)
        sent[key] += 1
        is_ordered = record["status"] == "已下单"
        if is_ordered:
            ordered[key] += 1
        # “前置页”不计入员工自做工；其余类别与步骤文档的透视表筛选一致。
        if record["category"] != "前置页":
            self_sent[key] += 1
            if is_ordered:
                self_ordered[key] += 1
        classification = value_text(record["classification"])
        for display, aliases in CATEGORY_ALIASES.items():
            if classification in aliases:
                classifications[display][key] += 1
    for label, row in rows.items():
        source_label = SPECIAL_RECIPIENTS.get(label, label)
        # Keep the report's convention: ordinary-region employee-work cells
        # show zero, while zero order/special-row values stay blank.
        sheet.cell(row, 3).value = sent[source_label] or None
        sheet.cell(row, 4).value = self_sent[source_label] if row < 18 else (self_sent[source_label] or None)
        sheet.cell(row, 6).value = ordered[source_label] or None
        sheet.cell(row, 7).value = self_ordered[source_label] if row < 18 else (self_ordered[source_label] or None)
        for col in range(12, 16):
            display = value_text(sheet.cell(3, col).value)
            if display in classifications:
                sheet.cell(row, col).value = classifications[display][source_label] or None
    return {"sent_total": sum(sent.values()), "order_total": sum(ordered.values()), "self_sent_total": sum(self_sent.values()), "self_order_total": sum(self_ordered.values())}


def add_audit_sheet(workbook, declaration, reception, date_label):
    if "处理明细" in workbook.sheetnames:
        del workbook["处理明细"]
    sheet = workbook.create_sheet("处理明细")
    sheet.append(["上海企微日报自动处理明细", None, None])
    sheet.merge_cells("A1:C1")
    sheet["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    sheet["A1"].fill = PatternFill("solid", fgColor="1677FF")
    sheet["A1"].alignment = Alignment(horizontal="center")
    sheet.append(["生成日期", date_label, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    sheet.append(["项目", "数量", "说明"])
    items = [
        ("日吸粉量总计", declaration["fan_total"], "企微吸粉日报 _2 全量统计"),
        ("日吸粉量-线上做工", declaration["fan_online"], "按手工口径剔除 state；保留 QYWX-YRYM-IMU-MG-qywx"),
        ("日绑定量总计", declaration["bind_total"], "企微通报数据清单 Sheet1 全量统计"),
        ("日绑定量-线上做工", declaration["bind_online"], "按手工口径剔除 qw_STATE/state；保留 QYWX-YRYM-IMU-MG-qywx"),
        ("受理台链接发送总量", reception["sent_total"], "企微受理台订单清单 Sheet1"),
        ("受理台链接下单总量", reception["order_total"], "链接状态=已下单"),
        ("受理台员工自做工发送", reception["self_sent_total"], "类别不等于前置页"),
        ("受理台员工自做工下单", reception["self_order_total"], "类别不等于前置页且已下单"),
    ]
    for item in items:
        sheet.append(item)
    for column, width in {"A": 28, "B": 18, "C": 42}.items():
        sheet.column_dimensions[column].width = width
    for cell in sheet[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="335C99")
    sheet.freeze_panes = "A4"


def extract_date_label(path: str) -> str:
    match = re.search(r"(20\d{6})", Path(path).name)
    if not match:
        return datetime.now().strftime("%m%d")
    return match.group(1)[4:]


def process_files(report_path, fan_path, bind_path, reception_path, output_dir):
    report = openpyxl.load_workbook(report_path)
    fan_book = openpyxl.load_workbook(fan_path, read_only=True, data_only=True)
    bind_book = openpyxl.load_workbook(bind_path, read_only=True, data_only=True)
    reception_book = openpyxl.load_workbook(reception_path, read_only=True, data_only=True)
    declaration_sheet = find_sheet(report, "申报结果")
    reception_sheet = find_sheet(report, "受理台发送情况")
    fan_sheet = find_sheet(fan_book, "_2")
    bind_sheet = find_sheet(bind_book, "Sheet1")
    reception_data_sheet = find_sheet(reception_book, "Sheet1")
    fan_counts, fan_total, _, fan_online = count_by_region(fan_sheet, None, ("state",))
    bind_counts, bind_total, _, bind_online = count_by_region(bind_sheet, None, ("qw_state", "state"))
    date_label = extract_date_label(report_path)
    declaration = fill_declaration_sheet(declaration_sheet, fan_counts, fan_total, fan_online, bind_counts, bind_total, bind_online, date_label)
    reception = fill_reception_sheet(reception_sheet, read_reception_rows(reception_data_sheet))
    add_audit_sheet(report, declaration, reception, date_label)
    report.calculation.fullCalcOnLoad = True
    report.calculation.forceFullCalc = True
    output = Path(output_dir) / f"上海企微日报_{date_label}_已处理.xlsx"
    report.save(output)
    return output


class DailyReportApp:
    def __init__(self, root):
        self.root = root
        root.title(APP_NAME)
        root.geometry("920x650")
        root.minsize(860, 600)
        root.configure(bg="#F3F6FA")
        self.paths = {key: StringVar() for key in ("report", "fan", "bind", "reception")}
        self.status = StringVar(value="还需选择 4 份文件")
        self.path_labels = {}
        self.state_labels = {}
        self.file_rows = {}
        self._build()

    def _build(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("App.TFrame", background="#F3F6FA")
        style.configure("Surface.TFrame", background="#FFFFFF")
        style.configure("Header.TFrame", background="#0F3D68")
        style.configure("Title.TLabel", background="#0F3D68", font=("Microsoft YaHei UI", 21, "bold"), foreground="#FFFFFF")
        style.configure("HeaderSub.TLabel", background="#0F3D68", font=("Microsoft YaHei UI", 10), foreground="#CFE1F3")
        style.configure("Section.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 12, "bold"), foreground="#17324D")
        style.configure("Body.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 10), foreground="#5C6F82")
        style.configure("FileTitle.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 10, "bold"), foreground="#203549")
        style.configure("FileMeta.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 9), foreground="#728296")
        style.configure("Hint.TLabel", background="#F3F6FA", font=("Microsoft YaHei UI", 9), foreground="#7A8998")
        style.configure("Ready.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 9, "bold"), foreground="#23754A")
        style.configure("Pending.TLabel", background="#FFFFFF", font=("Microsoft YaHei UI", 9), foreground="#8B98A5")
        style.configure("Choose.TButton", font=("Microsoft YaHei UI", 9, "bold"), foreground="#17578E", background="#E8F1F8", padding=(14, 7))
        style.map("Choose.TButton", foreground=[("active", "#0F3D68")], background=[("active", "#E6F0F8")])
        style.configure("Primary.TButton", font=("Microsoft YaHei UI", 11, "bold"), foreground="#FFFFFF", background="#0F5E9C", padding=(20, 11))
        style.map("Primary.TButton", background=[("active", "#0A4A7C"), ("disabled", "#A5B5C4")], foreground=[("disabled", "#F5F7FA")])

        app = ttk.Frame(self.root, style="App.TFrame", padding=(34, 28))
        app.pack(fill="both", expand=True)
        header = ttk.Frame(app, style="Header.TFrame", padding=(28, 23))
        header.pack(fill="x")
        ttk.Label(header, text=APP_NAME, style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="本地日报处理 | 文件不上传 | 原始数据不会被修改 | 输出至模板文件夹", style="HeaderSub.TLabel").pack(anchor="w", pady=(7, 0))

        shell = ttk.Frame(app, padding=(28, 24), style="Surface.TFrame")
        shell.pack(fill="both", expand=True, pady=(18, 0))
        ttk.Label(shell, text="选择今日数据文件", style="Section.TLabel").pack(anchor="w")
        ttk.Label(shell, text="请按顺序选择四份 Excel 文件。程序会自动识别日期并输出处理完成的日报。", style="Body.TLabel").pack(anchor="w", pady=(5, 17))
        form = ttk.Frame(shell, style="Surface.TFrame")
        form.pack(fill="x")
        labels = [
            ("report", "企微日报模板", "作为输出基础，保留原日报格式与历史数据"),
            ("fan", "企微吸粉日报", "用于统计日吸粉量和线上做工数据"),
            ("bind", "企微通报数据清单", "用于统计日绑定量和线上做工数据"),
            ("reception", "企微受理台订单清单", "用于更新发送、下单与订单分类数据"),
        ]
        for index, (key, label, description) in enumerate(labels):
            row = ttk.Frame(form, style="Surface.TFrame", padding=(0, 8))
            row.grid(row=index, column=0, sticky="ew")
            self.file_rows[key] = row
            index_label = ttk.Label(row, text=f"{index + 1:02d}", width=4, anchor="center", style="FileTitle.TLabel")
            index_label.grid(row=0, column=0, rowspan=2, padx=(0, 12), sticky="ns")
            ttk.Label(row, text=label, style="FileTitle.TLabel").grid(row=0, column=1, sticky="w")
            meta = ttk.Label(row, text=description, style="FileMeta.TLabel")
            meta.grid(row=1, column=1, sticky="w", pady=(3, 0))
            path_label = ttk.Label(row, text="未选择文件", style="FileMeta.TLabel", anchor="e", width=42)
            path_label.grid(row=0, column=2, rowspan=2, sticky="ew", padx=(18, 10))
            self.path_labels[key] = path_label
            state_label = ttk.Label(row, text="待选择", style="Pending.TLabel", width=7, anchor="center")
            state_label.grid(row=0, column=3, rowspan=2, padx=(0, 10))
            self.state_labels[key] = state_label
            ttk.Button(row, text="选择", style="Choose.TButton", command=lambda k=key: self.choose(k)).grid(row=0, column=4, rowspan=2, sticky="e")
            row.columnconfigure(2, weight=1)
        form.columnconfigure(0, weight=1)

        ttk.Separator(shell).pack(fill="x", pady=(17, 16))
        actions = ttk.Frame(shell, style="Surface.TFrame")
        actions.pack(fill="x")
        left = ttk.Frame(actions, style="Surface.TFrame")
        left.pack(side="left", fill="x", expand=True)
        ttk.Label(left, text="准备就绪后开始生成", style="FileTitle.TLabel").pack(anchor="w")
        ttk.Label(left, textvariable=self.status, style="FileMeta.TLabel").pack(anchor="w", pady=(4, 0))
        self.run_button = ttk.Button(actions, text="生成日报", style="Primary.TButton", command=self.start)
        self.run_button.pack(side="right")

    def choose(self, key):
        selected = filedialog.askopenfilename(title="选择 Excel 文件", filetypes=[("Excel 文件", "*.xlsx")])
        if selected:
            self.paths[key].set(selected)
            self.path_labels[key].configure(text=Path(selected).name, style="FileMeta.TLabel")
            self.state_labels[key].configure(text="已就绪", style="Ready.TLabel")
            self._refresh_status()

    def _refresh_status(self):
        selected = sum(bool(var.get()) for var in self.paths.values())
        if selected == 4:
            self.status.set("4 份文件已就绪，可以开始生成日报")
        else:
            self.status.set(f"还需选择 {4 - selected} 份文件")

    def start(self):
        paths = {key: var.get() for key, var in self.paths.items()}
        missing = [key for key, path in paths.items() if not path]
        if missing:
            messagebox.showwarning(APP_NAME, "请先选择四份 Excel 文件。")
            return
        self.run_button.configure(state="disabled")
        self.status.set("正在读取数据并生成日报，请稍候...")
        threading.Thread(target=self._run, args=(paths,), daemon=True).start()

    def _run(self, paths):
        try:
            output = process_files(paths["report"], paths["fan"], paths["bind"], paths["reception"], str(Path(paths["report"]).parent))
            self.root.after(0, lambda: self.done(output))
        except Exception as exc:
            detail = f"{exc}\n\n{traceback.format_exc()}"
            self.root.after(0, lambda: self.failed(detail))

    def done(self, output):
        self.run_button.configure(state="normal")
        self.status.set("日报已生成，已打开输出文件夹")
        messagebox.showinfo(APP_NAME, f"处理完成\n\n日报已生成：\n{output}")
        open_output_folder(Path(output).parent)

    def failed(self, detail):
        self.run_button.configure(state="normal")
        self.status.set("处理失败，请检查文件类型和字段名称。")
        messagebox.showerror(APP_NAME, "处理失败：\n" + detail[:1500])


if __name__ == "__main__":
    root = Tk()
    DailyReportApp(root)
    root.mainloop()
