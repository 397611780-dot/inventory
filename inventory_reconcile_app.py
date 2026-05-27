from __future__ import annotations

import datetime as dt
import os
import traceback
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ITEM_KEYWORDS = (
    "품목코드",
    "상품코드",
    "제품코드",
    "바코드",
    "sku",
    "item",
    "code",
    "품목",
    "상품",
    "제품",
    "항목",
    "명칭",
    "이름",
)

QTY_KEYWORDS = (
    "수량",
    "재고수량",
    "재고",
    "실사수량",
    "조사수량",
    "갯수",
    "개수",
    "qty",
    "quantity",
    "count",
)

REMARK_KEYWORDS = (
    "비고란",
    "비고",
    "메모",
    "사유",
    "내용",
    "remark",
    "remarks",
    "note",
    "notes",
    "comment",
)

SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}
MATCH_FILL = PatternFill("solid", fgColor="FFF2CC")
MISMATCH_FILL = PatternFill("solid", fgColor="F4CCCC")


@dataclass
class ExcelTable:
    path: Path
    sheet_name: str
    headers: list[str]
    rows: list[list[object]]


@dataclass
class AggregateResult:
    totals: dict[str, float]
    source_rows: list[dict[str, object]]
    blank_item_rows: int
    invalid_qty_rows: int


@dataclass
class DifferenceResult:
    remarks_by_item_qty: dict[tuple[str, float], str]
    rows: list[dict[str, object]]
    blank_item_rows: int
    invalid_qty_rows: int


def normalize_header(value: object, fallback_index: int) -> str:
    text = "" if value is None else str(value).strip()
    return text or f"빈 제목 {fallback_index}"


def normalize_key(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def parse_quantity(value: object) -> float | None:
    if value is None or value == "":
        return 0.0
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if not text:
        return 0.0

    negative = text.startswith("(") and text.endswith(")")
    cleaned = (
        text.replace(",", "")
        .replace("개", "")
        .replace("EA", "")
        .replace("ea", "")
        .replace(" ", "")
    )
    if negative:
        cleaned = "-" + cleaned[1:-1]
    try:
        return float(cleaned)
    except ValueError:
        return None


def load_first_sheet(path: Path) -> ExcelTable:
    if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"{path.name}: .xlsx 또는 .xlsm 파일만 지원합니다.")

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    iterator = ws.iter_rows(values_only=True)

    try:
        raw_headers = next(iterator)
    except StopIteration as exc:
        raise ValueError(f"{path.name}: 비어 있는 파일입니다.") from exc

    headers = [normalize_header(value, idx + 1) for idx, value in enumerate(raw_headers)]
    rows = [list(row) for row in iterator]
    wb.close()
    return ExcelTable(path=path, sheet_name=ws.title, headers=headers, rows=rows)


def find_best_column(headers: Iterable[str], keywords: Iterable[str]) -> str:
    normalized = [(header, header.replace(" ", "").lower()) for header in headers]
    for keyword in keywords:
        target = keyword.replace(" ", "").lower()
        for original, header in normalized:
            if target == header:
                return original
    for keyword in keywords:
        target = keyword.replace(" ", "").lower()
        for original, header in normalized:
            if target in header:
                return original
    return ""


def column_index(headers: list[str], selected: str) -> int:
    try:
        return headers.index(selected)
    except ValueError as exc:
        raise ValueError(f"컬럼을 찾을 수 없습니다: {selected}") from exc


def aggregate_tables(tables: list[ExcelTable], item_column: str, qty_column: str) -> AggregateResult:
    totals: dict[str, float] = defaultdict(float)
    source_rows: list[dict[str, object]] = []
    blank_item_rows = 0
    invalid_qty_rows = 0

    for table in tables:
        item_idx = column_index(table.headers, item_column)
        qty_idx = column_index(table.headers, qty_column)

        for row_number, row in enumerate(table.rows, start=2):
            item_value = row[item_idx] if item_idx < len(row) else None
            qty_value = row[qty_idx] if qty_idx < len(row) else None
            item_key = normalize_key(item_value)
            qty = parse_quantity(qty_value)

            if not item_key:
                blank_item_rows += 1
                continue
            if qty is None:
                invalid_qty_rows += 1
                continue

            totals[item_key] += qty
            source_rows.append(
                {
                    "파일": table.path.name,
                    "시트": table.sheet_name,
                    "행": row_number,
                    "항목": item_key,
                    "수량": qty,
                }
            )

    return AggregateResult(
        totals=dict(sorted(totals.items())),
        source_rows=source_rows,
        blank_item_rows=blank_item_rows,
        invalid_qty_rows=invalid_qty_rows,
    )


def load_difference_table(
    table: ExcelTable,
    item_column: str,
    qty_column: str,
    remark_column: str,
) -> DifferenceResult:
    item_idx = column_index(table.headers, item_column)
    qty_idx = column_index(table.headers, qty_column)
    remark_idx = column_index(table.headers, remark_column)
    remarks_by_item_qty: dict[tuple[str, float], str] = {}
    rows: list[dict[str, object]] = []
    blank_item_rows = 0
    invalid_qty_rows = 0

    for row_number, row in enumerate(table.rows, start=2):
        item_value = row[item_idx] if item_idx < len(row) else None
        qty_value = row[qty_idx] if qty_idx < len(row) else None
        remark_value = row[remark_idx] if remark_idx < len(row) else ""
        item_key = normalize_key(item_value)
        qty = parse_quantity(qty_value)

        if not item_key:
            blank_item_rows += 1
            continue
        if qty is None:
            invalid_qty_rows += 1
            continue

        remark = "" if remark_value is None else str(remark_value).strip()
        key = (item_key, qty)
        if key in remarks_by_item_qty and remark:
            remarks_by_item_qty[key] = f"{remarks_by_item_qty[key]} / {remark}"
        else:
            remarks_by_item_qty[key] = remark
        rows.append({"항목": item_key, "수량": qty, "비고란": remark, "행": row_number})

    return DifferenceResult(
        remarks_by_item_qty=remarks_by_item_qty,
        rows=rows,
        blank_item_rows=blank_item_rows,
        invalid_qty_rows=invalid_qty_rows,
    )


def compare_totals(master: dict[str, float], inventory: dict[str, float]) -> list[dict[str, object]]:
    all_items = sorted(set(master) | set(inventory))
    rows: list[dict[str, object]] = []
    for item in all_items:
        master_qty = master.get(item, 0.0)
        inventory_qty = inventory.get(item, 0.0)
        diff = inventory_qty - master_qty

        if item not in master:
            status = "마스터에 없음"
        elif item not in inventory:
            status = "재고조사에 없음"
        elif diff != 0:
            status = "수량 불일치"
        else:
            status = "일치"

        if status != "일치":
            rows.append(
                {
                    "상태": status,
                    "항목": item,
                    "마스터 수량": master_qty,
                    "재고조사 수량": inventory_qty,
                    "차이(재고조사-마스터)": diff,
                }
            )
    return rows


def apply_difference_remarks(
    discrepancy_rows: list[dict[str, object]],
    difference_result: DifferenceResult,
) -> int:
    matched_count = 0
    for row in discrepancy_rows:
        item = str(row["항목"])
        diff_qty = float(row["차이(재고조사-마스터)"])
        remark = difference_result.remarks_by_item_qty.get((item, diff_qty))
        if remark is None:
            row["차이내역 일치"] = "불일치"
            row["비고란"] = ""
        else:
            row["차이내역 일치"] = "일치"
            row["비고란"] = remark
            matched_count += 1
    return matched_count


def auto_fit_columns(ws) -> None:
    for column_cells in ws.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 10), 45)


def write_rows(ws, headers: list[str], rows: list[dict[str, object]]) -> None:
    ws.append(headers)
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append([row.get(header, "") for header in headers])
    ws.freeze_panes = "A2"
    auto_fit_columns(ws)


def color_discrepancy_rows(ws, match_header: str = "차이내역 일치") -> None:
    header_map = {cell.value: cell.column for cell in ws[1]}
    match_col = header_map.get(match_header)
    if not match_col:
        return

    for row_idx in range(2, ws.max_row + 1):
        matched = ws.cell(row=row_idx, column=match_col).value == "일치"
        fill = MATCH_FILL if matched else MISMATCH_FILL
        for col_idx in range(1, ws.max_column + 1):
            ws.cell(row=row_idx, column=col_idx).fill = fill


def save_report(
    output_path: Path,
    master_result: AggregateResult,
    inventory_result: AggregateResult,
    difference_result: DifferenceResult,
    discrepancy_rows: list[dict[str, object]],
    master_path: Path,
    inventory_paths: list[Path],
    difference_path: Path,
) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "요약"

    matched_count = len(set(master_result.totals) & set(inventory_result.totals))
    missing_in_inventory = sum(1 for row in discrepancy_rows if row["상태"] == "재고조사에 없음")
    extra_in_inventory = sum(1 for row in discrepancy_rows if row["상태"] == "마스터에 없음")
    qty_mismatch = sum(1 for row in discrepancy_rows if row["상태"] == "수량 불일치")
    difference_matched = sum(1 for row in discrepancy_rows if row.get("차이내역 일치") == "일치")

    summary_rows = [
        ("생성일시", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("마스터 파일", str(master_path)),
        ("재고조사 파일 수", len(inventory_paths)),
        ("차이내역 파일", str(difference_path)),
        ("마스터 항목 수", len(master_result.totals)),
        ("재고조사 항목 수", len(inventory_result.totals)),
        ("차이내역 항목+수량 건수", len(difference_result.remarks_by_item_qty)),
        ("양쪽 모두 존재하는 항목 수", matched_count),
        ("전체 상이건 수", len(discrepancy_rows)),
        ("차이내역 일치 상이건 수", difference_matched),
        ("차이내역 불일치 상이건 수", len(discrepancy_rows) - difference_matched),
        ("수량 불일치", qty_mismatch),
        ("재고조사에 없음", missing_in_inventory),
        ("마스터에 없음", extra_in_inventory),
        ("마스터 빈 항목 제외 행", master_result.blank_item_rows),
        ("마스터 수량 오류 제외 행", master_result.invalid_qty_rows),
        ("재고조사 빈 항목 제외 행", inventory_result.blank_item_rows),
        ("재고조사 수량 오류 제외 행", inventory_result.invalid_qty_rows),
        ("차이내역 빈 항목 제외 행", difference_result.blank_item_rows),
        ("차이내역 수량 오류 제외 행", difference_result.invalid_qty_rows),
    ]
    for row in summary_rows:
        summary.append(row)
    summary["A1"].font = Font(bold=True)
    summary["B1"].font = Font(bold=True)
    auto_fit_columns(summary)

    ws = wb.create_sheet("상이건")
    write_rows(
        ws,
        ["차이내역 일치", "상태", "항목", "마스터 수량", "재고조사 수량", "차이(재고조사-마스터)", "비고란"],
        discrepancy_rows,
    )
    color_discrepancy_rows(ws)

    ws = wb.create_sheet("마스터 집계")
    write_rows(
        ws,
        ["항목", "수량"],
        [{"항목": item, "수량": qty} for item, qty in master_result.totals.items()],
    )

    ws = wb.create_sheet("재고조사 집계")
    write_rows(
        ws,
        ["항목", "수량"],
        [{"항목": item, "수량": qty} for item, qty in inventory_result.totals.items()],
    )

    ws = wb.create_sheet("재고조사 원천행")
    write_rows(ws, ["파일", "시트", "행", "항목", "수량"], inventory_result.source_rows)

    ws = wb.create_sheet("차이내역")
    write_rows(ws, ["행", "항목", "수량", "비고란"], difference_result.rows)

    wb.save(output_path)


class InventoryReconcileApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("재고조사 대조 프로그램")
        self.geometry("1080x680")
        self.minsize(980, 620)

        self.master_table: ExcelTable | None = None
        self.inventory_tables: list[ExcelTable] = []
        self.difference_table: ExcelTable | None = None

        self.master_item_var = tk.StringVar()
        self.master_qty_var = tk.StringVar()
        self.inventory_item_var = tk.StringVar()
        self.inventory_qty_var = tk.StringVar()
        self.difference_item_var = tk.StringVar()
        self.difference_qty_var = tk.StringVar()
        self.difference_remark_var = tk.StringVar()
        self.status_var = tk.StringVar(value="마스터, 재고조사, 차이내역 파일을 업로드하세요.")

        self._build_ui()

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)

        title = ttk.Label(root, text="재고조사 파일 대조", font=("맑은 고딕", 18, "bold"))
        title.pack(anchor="w")

        upload_frame = ttk.Frame(root)
        upload_frame.pack(fill="x", pady=(16, 8))
        ttk.Button(upload_frame, text="마스터 파일 업로드", command=self.choose_master).pack(side="left")
        ttk.Button(upload_frame, text="재고조사 파일 업로드", command=self.choose_inventory).pack(side="left", padx=8)
        ttk.Button(upload_frame, text="차이내역 파일 업로드", command=self.choose_difference).pack(side="left")
        ttk.Button(upload_frame, text="대조 후 결과 저장", command=self.run_compare).pack(side="right")

        columns = ttk.LabelFrame(root, text="대조 기준 컬럼")
        columns.pack(fill="x", pady=10)
        columns.columnconfigure(1, weight=1)
        columns.columnconfigure(3, weight=1)

        ttk.Label(columns, text="마스터 항목").grid(row=0, column=0, sticky="w", padx=8, pady=8)
        self.master_item_combo = ttk.Combobox(columns, textvariable=self.master_item_var, state="readonly")
        self.master_item_combo.grid(row=0, column=1, sticky="ew", padx=8, pady=8)
        ttk.Label(columns, text="마스터 수량").grid(row=0, column=2, sticky="w", padx=8, pady=8)
        self.master_qty_combo = ttk.Combobox(columns, textvariable=self.master_qty_var, state="readonly")
        self.master_qty_combo.grid(row=0, column=3, sticky="ew", padx=8, pady=8)

        ttk.Label(columns, text="재고조사 항목").grid(row=1, column=0, sticky="w", padx=8, pady=8)
        self.inventory_item_combo = ttk.Combobox(columns, textvariable=self.inventory_item_var, state="readonly")
        self.inventory_item_combo.grid(row=1, column=1, sticky="ew", padx=8, pady=8)
        ttk.Label(columns, text="재고조사 수량").grid(row=1, column=2, sticky="w", padx=8, pady=8)
        self.inventory_qty_combo = ttk.Combobox(columns, textvariable=self.inventory_qty_var, state="readonly")
        self.inventory_qty_combo.grid(row=1, column=3, sticky="ew", padx=8, pady=8)

        ttk.Label(columns, text="차이내역 항목").grid(row=2, column=0, sticky="w", padx=8, pady=8)
        self.difference_item_combo = ttk.Combobox(columns, textvariable=self.difference_item_var, state="readonly")
        self.difference_item_combo.grid(row=2, column=1, sticky="ew", padx=8, pady=8)
        ttk.Label(columns, text="차이내역 수량").grid(row=2, column=2, sticky="w", padx=8, pady=8)
        self.difference_qty_combo = ttk.Combobox(columns, textvariable=self.difference_qty_var, state="readonly")
        self.difference_qty_combo.grid(row=2, column=3, sticky="ew", padx=8, pady=8)

        ttk.Label(columns, text="차이내역 비고란").grid(row=3, column=0, sticky="w", padx=8, pady=8)
        self.difference_remark_combo = ttk.Combobox(columns, textvariable=self.difference_remark_var, state="readonly")
        self.difference_remark_combo.grid(row=3, column=1, columnspan=3, sticky="ew", padx=8, pady=8)

        body = ttk.PanedWindow(root, orient="horizontal")
        body.pack(fill="both", expand=True, pady=8)

        master_panel = ttk.LabelFrame(body, text="마스터 파일")
        inventory_panel = ttk.LabelFrame(body, text="재고조사 파일")
        difference_panel = ttk.LabelFrame(body, text="차이내역 파일")
        body.add(master_panel, weight=1)
        body.add(inventory_panel, weight=1)
        body.add(difference_panel, weight=1)

        self.master_list = tk.Listbox(master_panel, height=12)
        self.master_list.pack(fill="both", expand=True, padx=8, pady=8)
        self.inventory_list = tk.Listbox(inventory_panel, height=12)
        self.inventory_list.pack(fill="both", expand=True, padx=8, pady=8)
        self.difference_list = tk.Listbox(difference_panel, height=12)
        self.difference_list.pack(fill="both", expand=True, padx=8, pady=8)

        status = ttk.Label(root, textvariable=self.status_var, anchor="w")
        status.pack(fill="x", pady=(8, 0))

    def choose_master(self) -> None:
        path = filedialog.askopenfilename(
            title="마스터 파일 선택",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            self.master_table = load_first_sheet(Path(path))
            self.master_list.delete(0, tk.END)
            self.master_list.insert(tk.END, self.master_table.path.name)
            self.master_list.insert(tk.END, f"시트: {self.master_table.sheet_name}")
            self.master_list.insert(tk.END, f"데이터 행 수: {len(self.master_table.rows):,}")
            self._set_combo_values(
                self.master_item_combo,
                self.master_item_var,
                self.master_table.headers,
                find_best_column(self.master_table.headers, ITEM_KEYWORDS),
            )
            self._set_combo_values(
                self.master_qty_combo,
                self.master_qty_var,
                self.master_table.headers,
                find_best_column(self.master_table.headers, QTY_KEYWORDS),
            )
            self.status_var.set("마스터 파일을 불러왔습니다.")
        except Exception as exc:
            self._show_error(exc)

    def choose_inventory(self) -> None:
        paths = filedialog.askopenfilenames(
            title="재고조사 파일 선택",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not paths:
            return
        try:
            tables = [load_first_sheet(Path(path)) for path in paths]
            if not tables:
                return
            self.inventory_tables = tables
            self.inventory_list.delete(0, tk.END)
            for table in tables:
                self.inventory_list.insert(
                    tk.END,
                    f"{table.path.name} / {table.sheet_name} / {len(table.rows):,}행",
                )
            headers = tables[0].headers
            self._set_combo_values(
                self.inventory_item_combo,
                self.inventory_item_var,
                headers,
                find_best_column(headers, ITEM_KEYWORDS),
            )
            self._set_combo_values(
                self.inventory_qty_combo,
                self.inventory_qty_var,
                headers,
                find_best_column(headers, QTY_KEYWORDS),
            )
            self.status_var.set(f"재고조사 파일 {len(tables)}개를 불러왔습니다.")
        except Exception as exc:
            self._show_error(exc)

    def choose_difference(self) -> None:
        path = filedialog.askopenfilename(
            title="차이내역 파일 선택",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            self.difference_table = load_first_sheet(Path(path))
            self.difference_list.delete(0, tk.END)
            self.difference_list.insert(tk.END, self.difference_table.path.name)
            self.difference_list.insert(tk.END, f"시트: {self.difference_table.sheet_name}")
            self.difference_list.insert(tk.END, f"데이터 행 수: {len(self.difference_table.rows):,}")
            self._set_combo_values(
                self.difference_item_combo,
                self.difference_item_var,
                self.difference_table.headers,
                find_best_column(self.difference_table.headers, ITEM_KEYWORDS),
            )
            self._set_combo_values(
                self.difference_qty_combo,
                self.difference_qty_var,
                self.difference_table.headers,
                find_best_column(self.difference_table.headers, QTY_KEYWORDS),
            )
            self._set_combo_values(
                self.difference_remark_combo,
                self.difference_remark_var,
                self.difference_table.headers,
                find_best_column(self.difference_table.headers, REMARK_KEYWORDS),
            )
            self.status_var.set("차이내역 파일을 불러왔습니다.")
        except Exception as exc:
            self._show_error(exc)

    def run_compare(self) -> None:
        if self.master_table is None:
            messagebox.showwarning("확인 필요", "마스터 파일을 먼저 업로드하세요.")
            return
        if not self.inventory_tables:
            messagebox.showwarning("확인 필요", "재고조사 파일을 업로드하세요.")
            return
        if self.difference_table is None:
            messagebox.showwarning("확인 필요", "차이내역 파일을 업로드하세요.")
            return

        values = [
            self.master_item_var.get(),
            self.master_qty_var.get(),
            self.inventory_item_var.get(),
            self.inventory_qty_var.get(),
            self.difference_item_var.get(),
            self.difference_qty_var.get(),
            self.difference_remark_var.get(),
        ]
        if not all(values):
            messagebox.showwarning("확인 필요", "항목, 수량, 비고란 컬럼을 모두 선택하세요.")
            return

        output_path = filedialog.asksaveasfilename(
            title="결과 파일 저장",
            defaultextension=".xlsx",
            initialfile=f"재고조사_대조결과_{dt.datetime.now():%Y%m%d_%H%M}.xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not output_path:
            return

        try:
            self.status_var.set("대조 중입니다...")
            self.update_idletasks()

            master_result = aggregate_tables(
                [self.master_table],
                self.master_item_var.get(),
                self.master_qty_var.get(),
            )
            inventory_result = aggregate_tables(
                self.inventory_tables,
                self.inventory_item_var.get(),
                self.inventory_qty_var.get(),
            )
            difference_result = load_difference_table(
                self.difference_table,
                self.difference_item_var.get(),
                self.difference_qty_var.get(),
                self.difference_remark_var.get(),
            )
            discrepancy_rows = compare_totals(master_result.totals, inventory_result.totals)
            difference_matched = apply_difference_remarks(discrepancy_rows, difference_result)
            save_report(
                Path(output_path),
                master_result,
                inventory_result,
                difference_result,
                discrepancy_rows,
                self.master_table.path,
                [table.path for table in self.inventory_tables],
                self.difference_table.path,
            )

            self.status_var.set(
                f"완료: 상이건 {len(discrepancy_rows):,}건 / 차이내역 일치 {difference_matched:,}건"
            )
            messagebox.showinfo(
                "완료",
                "대조가 완료되었습니다.\n"
                f"상이건: {len(discrepancy_rows):,}건\n"
                f"차이내역 일치: {difference_matched:,}건\n\n"
                f"저장 위치:\n{output_path}",
            )
            self._open_folder(Path(output_path).parent)
        except Exception as exc:
            self._show_error(exc)

    def _set_combo_values(
        self,
        combo: ttk.Combobox,
        variable: tk.StringVar,
        values: list[str],
        preferred: str,
    ) -> None:
        combo["values"] = values
        variable.set(preferred or (values[0] if values else ""))

    def _show_error(self, exc: Exception) -> None:
        self.status_var.set("오류가 발생했습니다.")
        detail = "".join(traceback.format_exception_only(type(exc), exc)).strip()
        messagebox.showerror("오류", detail)

    def _open_folder(self, folder: Path) -> None:
        try:
            os.startfile(folder)  # type: ignore[attr-defined]
        except Exception:
            pass


if __name__ == "__main__":
    app = InventoryReconcileApp()
    app.mainloop()
