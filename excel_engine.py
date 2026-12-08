from contextlib import contextmanager
import os
import re
import shutil
import tempfile
import time
import pythoncom
import win32com.client
import win32timezone

# Excel COM Constants
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_COLUMN_FIELD = 2
XL_PAGE_FIELD = 3
XL_DATA_FIELD = 4

XL_SUM = -4157
XL_COUNT = -4112
XL_AVERAGE = -4106
XL_TO_LEFT = -4159
XL_UP = -4162
XL_FREE_FLOATING = 3
XL_CALCULATION_AUTOMATIC = -4105
XL_CALCULATION_MANUAL = -4135

CHART_TYPES = {
    "column": 51,       # xlColumnClustered
    "bar": 57,          # xlBarClustered
    "line": 4,          # xlLine
    "area": 1,          # xlArea
    "pie": 5,           # xlPie
    "donut": -4120,     # xlDoughnut
    "doughnut": -4120,  # xlDoughnut
}

REV_CHART_TYPES = {
    51: "column",
    52: "column",
    53: "column",
    54: "column",
    57: "bar",
    58: "bar",
    59: "bar",
    60: "bar",
    4: "line",
    65: "line",
    1: "area",
    76: "area",
    5: "pie",
    69: "pie",
    70: "pie",
    -4120: "doughnut",
    80: "doughnut",
}

XL_ASCENDING = 1
XL_DESCENDING = 2
XL_YES = 1
XL_CELL_VALUE = 1
XL_FILTER_VALUES = 7

CF_OPERATORS = {
    "greater": 5,
    "greaterthan": 5,
    "gt": 5,
    ">": 5,
    "less": 6,
    "lessthan": 6,
    "lt": 6,
    "<": 6,
    "equal": 3,
    "equals": 3,
    "equalto": 3,
    "eq": 3,
    "=": 3,
    "==": 3,
    "notequal": 4,
    "notequalto": 4,
    "neq": 4,
    "!=": 4,
    "<>": 4,
    "between": 1,
    "notbetween": 2,
    "greaterequal": 7,
    "greaterthanorequal": 7,
    "greaterthanorequalto": 7,
    "gte": 7,
    ">=": 7,
    "lessequal": 8,
    "lessthanorequal": 8,
    "lessthanorequalto": 8,
    "lte": 8,
    "<=": 8,
}

# Excel COM uses BGR integer colors
CF_COLORS = {
    "green": 198 + (239 << 8) + (206 << 16),        # Soft green (#C6EFCE)
    "light green": 198 + (239 << 8) + (206 << 16),
    "soft green": 198 + (239 << 8) + (206 << 16),
    "red": 255 + (199 << 8) + (206 << 16),          # Soft red (#FFC7CE)
    "light red": 255 + (199 << 8) + (206 << 16),
    "soft red": 255 + (199 << 8) + (206 << 16),
    "pink": 255 + (199 << 8) + (206 << 16),
    "yellow": 255 + (235 << 8) + (156 << 16),       # Soft yellow (#FFEB9C)
    "light yellow": 255 + (235 << 8) + (156 << 16),
    "orange": 252 + (228 << 8) + (214 << 16),       # Soft orange (#FCE4D6)
    "blue": 189 + (215 << 8) + (238 << 16),         # Soft blue (#BDD7EE)
    "light blue": 189 + (215 << 8) + (238 << 16),
    "deep blue": 0 + (112 << 8) + (192 << 16),      # Deep blue (#0070C0)
    "dark blue": 31 + (78 << 8) + (120 << 16),      # Dark blue (#1F4E78)
}

KPI_HEADER_COLORS = {
    "navy": 27 + (54 << 8) + (93 << 16),        # #1B365D
    "teal": 75 + (172 << 8) + (198 << 16),      # #4BACC6
    "cyan": 75 + (172 << 8) + (198 << 16),      # #4BACC6
    "blue": 79 + (129 << 8) + (189 << 16),      # #4F81BD
    "green": 112 + (173 << 8) + (71 << 16),     # #70AD47
    "amber": 237 + (125 << 8) + (49 << 16),     # #ED7D31
    "purple": 128 + (100 << 8) + (162 << 16),   # #8064A2
}

KPI_VALUE_FILL = 146 + (208 << 8) + (80 << 16)  # #92D050
_CURRENCY_SYMBOLS = ("₹", "$", "€", "£", "¥")
_HELPER_SHEET_KEYWORDS = ("prompt", "instruction", "readme", "note", "guide", "help")

_UNDO_STACK: list[dict] = []
_UNDO_DIR = os.path.join(tempfile.gettempdir(), "KDBC_PivotGen", "undo_stack")


def _parse_bgr_color(color: str | None, default_bgr: int) -> int:
    """Resolves color names or #RRGGBB hex strings into Windows Excel BGR integers."""
    if not color:
        return default_bgr
    raw = color.strip().lower()
    if re.fullmatch(r"#?[0-9a-f]{6}", raw):
        h = raw.lstrip("#")
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return r + (g << 8) + (b << 16)
    key = re.sub(r"[\s_\-]+", " ", raw).strip()
    return CF_COLORS.get(key, default_bgr)


def _normalize_chart_type(raw: str | None) -> str | None:
    """Maps natural or misspelled chart descriptions to CHART_TYPES keys."""
    if not raw:
        return None
    s = raw.strip().lower()
    if any(k in s for k in ("doughnut", "donut", "dounut", "donat", "doughtnut")):
        return "doughnut"
    if "pie" in s:
        return "pie"
    if "line" in s:
        return "line"
    if "area" in s:
        return "area"
    if any(k in s for k in ("bar", "horizontal", "horizantal")):
        return "bar"
    if any(k in s for k in ("column", "collum", "colum", "coloumn", "vertical")):
        return "column"
    return s if s in CHART_TYPES else None


def _style_chart(chart, xl_chart_type: int, title: str | None = None) -> None:
    """Applies clean typography, title, and appropriate data labels for the target chart type."""
    try:
        if title:
            chart.HasTitle = True
            chart.ChartTitle.Text = title
            chart.ChartTitle.Font.Name = "Calibri"
            chart.ChartTitle.Font.Size = 12
            chart.ChartTitle.Font.Bold = True
        if xl_chart_type == -4120:  # xlDoughnut
            chart.ChartGroups(1).DoughnutHoleSize = 55
            chart.HasLegend = True
            chart.ApplyDataLabels(2)
            for s in chart.SeriesCollection():
                s.DataLabels().ShowPercentage = True
                s.DataLabels().ShowValue = False
        elif xl_chart_type == 5:  # xlPie
            chart.HasLegend = True
            chart.ApplyDataLabels(2)
            for s in chart.SeriesCollection():
                s.DataLabels().ShowPercentage = True
                s.DataLabels().ShowValue = False
        else:
            for s in chart.SeriesCollection():
                try:
                    if s.HasDataLabels:
                        s.DataLabels().ShowPercentage = False
                        s.DataLabels().ShowValue = True
                except Exception:
                    pass
    except Exception:
        pass


def get_excel_app():
    """Connects to the currently running Microsoft Excel instance with brief COM retries."""
    pythoncom.CoInitialize()
    last_err = None
    for _ in range(5):
        try:
            return win32com.client.GetActiveObject("Excel.Application")
        except Exception as e:
            last_err = e
            time.sleep(0.2)
    raise last_err


def _get_active_workbook(excel):
    """Safely retrieves ActiveWorkbook with brief COM-busy retries and Workbooks(1) fallback."""
    last_err = None
    for _ in range(6):
        try:
            wb = excel.ActiveWorkbook
            if wb is not None:
                return wb
            if excel.Workbooks.Count >= 1:
                return excel.Workbooks(1)
        except Exception as e:
            last_err = e
        time.sleep(0.25)
    if last_err:
        raise last_err
    raise RuntimeError("No open Excel workbook found.")


@contextmanager
def _fast_excel_ui(excel):
    """Pauses screen redraws, events, and mid-build recalculations for 10x faster COM execution."""
    prev_updating = True
    prev_events = True
    prev_calc = XL_CALCULATION_AUTOMATIC
    try:
        try:
            prev_updating = excel.ScreenUpdating
            prev_events = excel.EnableEvents
            prev_calc = excel.Calculation
        except Exception:
            pass
        try:
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            excel.Calculation = XL_CALCULATION_MANUAL
        except Exception:
            pass
        yield
    finally:
        try:
            excel.Calculation = (
                prev_calc
                if prev_calc in (XL_CALCULATION_AUTOMATIC, XL_CALCULATION_MANUAL)
                else XL_CALCULATION_AUTOMATIC
            )
            excel.Calculate()
        except Exception:
            pass
        try:
            excel.EnableEvents = prev_events
            excel.ScreenUpdating = prev_updating
        except Exception:
            pass


def has_undo() -> bool:
    return len(_UNDO_STACK) > 0


def _find_workbook_by_name(excel, name: str):
    for i in range(1, excel.Workbooks.Count + 1):
        wb = excel.Workbooks(i)
        if wb.Name.lower() == (name or "").lower():
            return wb
    return None


def push_undo_snapshot(label: str = "") -> None:
    """Saves a lightweight pre-action copy of the active workbook without altering its path/state."""
    try:
        excel = get_excel_app()
        wb = _get_active_workbook(excel)
        os.makedirs(_UNDO_DIR, exist_ok=True)
        orig_name = str(wb.Name)
        ext = os.path.splitext(orig_name)[1] or ".xlsx"
        snap_path = os.path.join(_UNDO_DIR, f"snap_{int(time.time() * 1000)}{ext}")
        orig_full_name = str(wb.FullName)
        orig_path = str(wb.Path or "")
        active_sheet = str(excel.ActiveSheet.Name)

        wb.SaveCopyAs(snap_path)
        _UNDO_STACK.append({
            "snap_path": snap_path,
            "orig_full_name": orig_full_name,
            "orig_path": orig_path,
            "orig_name": orig_name,
            "active_sheet": active_sheet,
            "label": label.strip(),
        })

        while len(_UNDO_STACK) > 10:
            oldest = _UNDO_STACK.pop(0)
            try:
                if os.path.exists(oldest["snap_path"]):
                    os.remove(oldest["snap_path"])
            except Exception:
                pass
    except Exception:
        pass


def undo_last_action() -> tuple[bool, str, bool]:
    """
    Restores the workbook to its exact state before the last KDBC PivotGen action.
    Returns (success, message, has_more_undo).
    """
    if not _UNDO_STACK:
        return False, "Nothing from KDBC PivotGen to undo.", False

    entry = _UNDO_STACK.pop()
    snap_path = entry["snap_path"]
    if not os.path.exists(snap_path):
        return False, "Undo snapshot file was no longer available.", has_undo()

    excel = get_excel_app()
    with _fast_excel_ui(excel):
        prev_alerts = True
        try:
            prev_alerts = excel.DisplayAlerts
            excel.DisplayAlerts = False
        except Exception:
            pass

        try:
            target_wb = _find_workbook_by_name(excel, entry["orig_name"]) or _get_active_workbook(excel)
            target_wb.Close(SaveChanges=False)

            if entry["orig_path"] and os.path.exists(entry["orig_full_name"]):
                for _ in range(5):
                    try:
                        shutil.copy2(snap_path, entry["orig_full_name"])
                        break
                    except Exception:
                        time.sleep(0.2)
                restored_wb = excel.Workbooks.Open(entry["orig_full_name"])
            else:
                restored_wb = excel.Workbooks.Open(snap_path)

            target_sheet = _find_sheet_case_insensitive(restored_wb, entry["active_sheet"])
            if target_sheet is not None:
                target_sheet.Activate()
        finally:
            try:
                excel.DisplayAlerts = prev_alerts
            except Exception:
                pass

    try:
        os.remove(snap_path)
    except Exception:
        pass

    label = entry.get("label") or "last action"
    return True, f"Undid: {label}", has_undo()


def _col_to_letter(col_idx: int) -> str:
    """Converts 1-based column index to Excel letter (1 -> A, 27 -> AA)."""
    letters = []
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _letter_to_col(letters: str) -> int:
    """Converts Excel column letters to 1-based index (A -> 1, AA -> 27)."""
    col = 0
    for ch in letters.upper():
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return col


def _detect_currency_from_cell(cell) -> str | None:
    """Inspects an Excel cell's displayed text and NumberFormat for an explicit currency symbol."""
    try:
        disp = str(cell.Text or "")
        fmt = str(cell.NumberFormat or "")
        for sym in _CURRENCY_SYMBOLS:
            if sym in disp or sym in fmt:
                return sym
        if "[$" in fmt:
            m = re.search(r'\[\$([^\-\]]+)', fmt)
            if m and m.group(1).strip():
                return m.group(1).strip()
    except Exception:
        pass
    return None


def _match_source_number_format(default_sheet, raw_formula: str, num_fmt: str | None) -> str | None:
    """
    Matches number formatting to the referenced source column's actual currency.
    If the source column has no currency symbol, strips any assumed '$' symbol.
    """
    if not num_fmt:
        return None
    fmt = num_fmt.strip()
    upper_f = (raw_formula or "").upper()
    if "%" in fmt or any(fn in upper_f for fn in ("COUNTA(", "COUNT(", "COUNTIF(", "COUNTIFS(")):
        for sym in _CURRENCY_SYMBOLS:
            fmt = fmt.replace(sym, "")
        return fmt.strip() or "#,##0"

    source_currency = None
    has_source_ref = False
    m = re.search(
        r"(?:(?:'([^']+)'|([A-Za-z0-9_]+))!)?\$?([A-Za-z]{1,3})\$?\d+",
        raw_formula or "",
    )
    if m:
        s_name = m.group(1) or m.group(2)
        col_let = m.group(3)
        try:
            wb = default_sheet.Parent
            src_sheet = _find_sheet_case_insensitive(wb, s_name) if s_name else default_sheet
            if src_sheet is not None:
                has_source_ref = True
                col_idx = _letter_to_col(col_let)
                for r_check in (2, 3):
                    curr = _detect_currency_from_cell(src_sheet.Cells(r_check, col_idx))
                    if curr:
                        source_currency = curr
                        break
        except Exception:
            pass

    if has_source_ref:
        cleaned = fmt
        for sym in _CURRENCY_SYMBOLS:
            cleaned = cleaned.replace(sym, "")
        cleaned = re.sub(r'\[\$[^\]]+\]', '', cleaned).strip() or "#,##0"
        if source_currency:
            return f"{source_currency}{cleaned}"
        return cleaned

    return fmt


def _shift_formula_columns(formula: str, inserted_col_idx: int) -> str:
    """Shifts any Excel column reference >= inserted_col_idx right by 1 column."""
    def repl(match):
        abs_col, col_letters, row_part = match.groups()
        if _letter_to_col(col_letters) >= inserted_col_idx:
            col_letters = _col_to_letter(_letter_to_col(col_letters) + 1)
        return f"{abs_col}{col_letters}{row_part}"

    return re.sub(r'(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?\d+)(?!\()', repl, formula)


def _get_sheet_header_map(sheet) -> dict[str, str]:
    """Reads ONLY Row 1 headers and maps each header name to its Excel column letter."""
    last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column
    header_map = {}
    for c in range(1, last_col + 1):
        val = sheet.Cells(1, c).Value
        if val is not None:
            header_map[str(val).strip()] = _col_to_letter(c)
    return header_map


def _is_pivot_sheet(sheet) -> bool:
    try:
        return sheet.PivotTables().Count > 0
    except Exception:
        return False


def _is_helper_sheet_name(name: str) -> bool:
    low = (name or "").strip().lower()
    return any(k in low for k in _HELPER_SHEET_KEYWORDS)


def _is_blank_sheet(sheet) -> bool:
    try:
        if sheet.PivotTables().Count > 0 or sheet.Shapes.Count > 0:
            return False
        used = sheet.UsedRange
        return (
            used.Rows.Count == 1
            and used.Columns.Count == 1
            and sheet.Cells(1, 1).Value is None
        )
    except Exception:
        return False


def _resolve_best_source_sheet(wb, requested_name: str | None, required_fields: list[str] | None = None):
    """Finds the best tabular data sheet matching the requested sheet name and required fields."""
    req_set = {f.strip().lower() for f in (required_fields or []) if f and f.strip()}
    candidate = _find_sheet_case_insensitive(wb, requested_name)

    def _sheet_score(s) -> tuple[int, int, int, int]:
        if _is_pivot_sheet(s):
            return (-1, 0, 0, 0)
        hm = _get_sheet_header_map(s)
        if len(hm) < 2:
            return (-1, 0, 0, 0)
        headers_low = {h.lower() for h in hm}
        matched = len(req_set & headers_low) if req_set else 0
        is_non_helper = 0 if _is_helper_sheet_name(s.Name) else 1
        has_data_tag = 1 if ("raw" in s.Name.lower() or "data" in s.Name.lower()) else 0
        rows = s.Cells(s.Rows.Count, 1).End(XL_UP).Row
        return (matched, is_non_helper, has_data_tag, rows)

    if candidate is not None and not _is_pivot_sheet(candidate):
        hm = _get_sheet_header_map(candidate)
        headers_low = {h.lower() for h in hm}
        if not req_set or req_set.issubset(headers_low):
            if not _is_helper_sheet_name(candidate.Name):
                return candidate

    best_sheet = candidate
    best_score = (-1, -1, -1, -1)
    for s in wb.Worksheets:
        sc = _sheet_score(s)
        if sc > best_score:
            best_score = sc
            best_sheet = s

    return best_sheet or wb.Worksheets(1)


def _get_pivot_state(sheet) -> dict | None:
    """Reads all existing PivotTables, charts, and slicers on a sheet for in-place editing."""
    try:
        if sheet.PivotTables().Count == 0:
            return None
        pt = sheet.PivotTables(1)
        rows = [str(f.SourceName) for f in pt.RowFields]
        filters = [str(f.SourceName) for f in pt.PageFields]

        agg_rev = {XL_SUM: "sum", XL_COUNT: "count", XL_AVERAGE: "average"}
        values = [
            {"field": str(df.SourceName), "agg": agg_rev.get(df.Function, "sum")}
            for df in pt.DataFields
        ]

        charts = []
        for i in range(1, sheet.Shapes.Count + 1):
            sh = sheet.Shapes.Item(i)
            try:
                if sh.HasChart:
                    c_title = sh.Chart.ChartTitle.Text if sh.Chart.HasTitle else ""
                    charts.append({
                        "index": i,
                        "type": REV_CHART_TYPES.get(sh.Chart.ChartType, "column"),
                        "title": str(c_title).strip(),
                    })
            except Exception:
                pass

        slicers = []
        try:
            wb = sheet.Parent
            for sc in wb.SlicerCaches:
                for sl in sc.Slicers:
                    if sl.Parent.Name == sheet.Name:
                        slicers.append(str(sc.SourceName))
        except Exception:
            pass

        return {
            "pivot_count": sheet.PivotTables().Count,
            "row_fields": rows,
            "value_fields": values,
            "filter_fields": filters,
            "charts": charts,
            "chart_types": [c["type"] for c in charts],
            "slicer_fields": slicers,
        }
    except Exception:
        return None


def _find_sheet_case_insensitive(wb, name: str | None):
    if not name:
        return None
    target = name.strip().lower()
    for s in wb.Worksheets:
        if s.Name.lower() == target:
            return s
    return None


def _extract_sheet_blueprint(sheet) -> dict:
    """Extracts title, KPI labels/formulas, chart types, and pivot metrics from a reference sheet."""
    blueprint = {
        "sheet_name": sheet.Name,
        "title": str(sheet.Cells(1, 2).Value or sheet.Cells(1, 1).Value or "").strip(),
        "subtitle": str(sheet.Cells(2, 2).Value or sheet.Cells(2, 1).Value or "").strip(),
        "kpi_labels_and_formulas": [],
        "charts": [],
        "pivots": [],
    }

    seen_labels = set()
    for r in range(3, 18):
        for c in range(1, 28):
            cell = sheet.Cells(r, c)
            val = cell.Value
            formula = str(cell.Formula or "")
            if isinstance(val, str) and 2 <= len(val.strip()) <= 40 and not formula.startswith("="):
                below_formula = str(sheet.Cells(r + 1, c).Formula or "")
                if below_formula.startswith("=") and val.strip() not in seen_labels:
                    seen_labels.add(val.strip())
                    blueprint["kpi_labels_and_formulas"].append({
                        "title": val.strip(),
                        "sample_formula": below_formula,
                    })

    for i in range(1, sheet.Shapes.Count + 1):
        sh = sheet.Shapes.Item(i)
        try:
            if sh.HasChart:
                c_title = ""
                if sh.Chart.HasTitle:
                    c_title = str(sh.Chart.ChartTitle.Text or "").strip()
                blueprint["charts"].append({
                    "type": REV_CHART_TYPES.get(sh.Chart.ChartType, "column"),
                    "title": c_title,
                })
        except Exception:
            pass

    try:
        for i in range(1, sheet.PivotTables().Count + 1):
            pt = sheet.PivotTables(i)
            blueprint["pivots"].append({
                "row_fields": [str(f.SourceName) for f in pt.RowFields],
                "value_fields": [str(df.SourceName) for df in pt.DataFields],
            })
    except Exception:
        pass

    return blueprint


def _read_reference_info(excel, active_wb, reference_file: str | None) -> tuple[dict | None, str | None]:
    """
    Returns (excel_blueprint, image_path) depending on whether the user uploaded
    an Excel reference workbook or a dashboard mockup image.
    """
    if reference_file and os.path.exists(reference_file):
        ext = os.path.splitext(reference_file)[1].lower()
        if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp"):
            return (
                {"source_image": os.path.basename(reference_file), "note": "Match the attached reference dashboard image layout, KPI cards, and chart types."},
                os.path.abspath(reference_file),
            )

        ref_wb = None
        try:
            ref_wb = excel.Workbooks.Open(
                os.path.abspath(reference_file),
                UpdateLinks=0,
                ReadOnly=True,
                AddToMru=False,
            )
            best_sheet = ref_wb.Worksheets(1)
            for s in ref_wb.Worksheets:
                if s.Shapes.Count > 0 or _is_pivot_sheet(s) or any(
                    k in s.Name.lower() for k in ("dash", "kpi", "report", "summary", "template")
                ):
                    best_sheet = s
                    break
            bp = _extract_sheet_blueprint(best_sheet)
            bp["source_file"] = os.path.basename(reference_file)
            return bp, None
        except Exception as e:
            return {"error": f"Could not read reference file: {e}"}, None
        finally:
            if ref_wb is not None:
                try:
                    ref_wb.Close(SaveChanges=False)
                except Exception:
                    pass

    for s in active_wb.Worksheets:
        if any(k in s.Name.lower() for k in ("template", "reference", "ref_")):
            return _extract_sheet_blueprint(s), None

    return None, None


def _write_dashboard_banner(
    target_sheet,
    title: str | None,
    subtitle: str | None,
    start_col: int = 2,
    end_col: int = 12,
    dark_banner: bool = False,
) -> None:
    """Writes Row 1 main title and Row 2 subtitle aligned to start_col."""
    if start_col >= 2:
        target_sheet.Columns(start_col - 1).ColumnWidth = 3.0

    if dark_banner:
        hdr_rng = target_sheet.Range(
            target_sheet.Cells(1, start_col),
            target_sheet.Cells(1, max(start_col, end_col)),
        )
        hdr_rng.Interior.Color = KPI_HEADER_COLORS["navy"]
        c1 = target_sheet.Cells(1, start_col)
        c1.Value = (title or "DASHBOARD").strip().upper()
        c1.Font.Name = "Calibri"
        c1.Font.Size = 16
        c1.Font.Bold = True
        c1.Font.Color = 16777215  # White
        c1.VerticalAlignment = -4108
        target_sheet.Rows(1).RowHeight = 30
        target_sheet.Rows(2).RowHeight = 8
        target_sheet.Rows(3).RowHeight = 6
        return

    if title:
        c1 = target_sheet.Cells(1, start_col)
        c1.Value = title.strip().upper()
        c1.Font.Name = "Calibri"
        c1.Font.Size = 18
        c1.Font.Bold = True
        c1.Font.Color = KPI_HEADER_COLORS["navy"]
        target_sheet.Rows(1).RowHeight = 28

    if subtitle:
        c2 = target_sheet.Cells(2, start_col)
        c2.Value = subtitle.strip()
        c2.Font.Name = "Calibri"
        c2.Font.Size = 11
        c2.Font.Bold = False
        c2.Font.Color = 5592405  # Slate gray
        target_sheet.Rows(2).RowHeight = 20

    if title or subtitle:
        rule_rng = target_sheet.Range(
            target_sheet.Cells(2, start_col),
            target_sheet.Cells(2, max(start_col, end_col)),
        )
        b = rule_rng.Borders(9)  # xlEdgeBottom
        b.LineStyle = 1
        b.Weight = -4138
        b.Color = KPI_HEADER_COLORS["navy"]
        target_sheet.Rows(3).RowHeight = 10


def _render_kpi_card_grid(
    target_sheet,
    cards: list[dict],
    start_row: int = 4,
    start_col: int = 2,
    columns_per_row: int = 4,
    card_col_width: float | None = None,
    clean_light_style: bool = False,
) -> tuple[int, int]:
    """
    Renders styled 3-column-wide x 4-row-tall KPI cards with live Excel formulas
    and source-matched currency/number formatting.
    """
    if not cards:
        return start_row, start_col

    per_row = max(1, min(6, int(columns_per_row or 4)))
    if start_col >= 2:
        target_sheet.Columns(start_col - 1).ColumnWidth = 3.0

    if card_col_width is not None:
        col_w = card_col_width
    elif per_row >= 5:
        col_w = 11.2
    elif per_row == 3:
        col_w = 18.0
    elif per_row == 4:
        col_w = 13.5
    elif per_row == 1:
        col_w = 10.5
    else:
        col_w = 27.5

    max_right_col = start_col
    for idx, card in enumerate(cards):
        grid_r = idx // per_row
        grid_c = idx % per_row

        top_row = start_row + grid_r * 5
        left_col = start_col + grid_c * 4  # 3 columns per card + 1 spacer column
        right_col = left_col + 2
        if right_col > max_right_col:
            max_right_col = right_col

        title = (card.get("title") or f"KPI {idx + 1}").strip()
        if not clean_light_style:
            title = title.upper()
        raw_formula = (card.get("formula") or "").strip()
        if raw_formula and not raw_formula.startswith("="):
            raw_formula = "=" + raw_formula
        num_fmt = _match_source_number_format(target_sheet, raw_formula, card.get("number_format"))

        default_color = "navy" if idx == 0 else ("teal" if idx == 1 else "blue")
        accent_key = (card.get("accent_color") or default_color).strip().lower()
        header_bgr = KPI_HEADER_COLORS.get(accent_key, KPI_HEADER_COLORS[default_color])

        # 1. Header Banner (merged 3 cols)
        hdr_rng = target_sheet.Range(
            target_sheet.Cells(top_row, left_col),
            target_sheet.Cells(top_row, right_col),
        )
        hdr_rng.Merge()
        hdr_rng.Value = title
        hdr_rng.Font.Name = "Calibri"
        hdr_rng.Font.Size = 10
        hdr_rng.HorizontalAlignment = -4108  # xlCenter
        hdr_rng.VerticalAlignment = -4108    # xlCenter

        if clean_light_style:
            hdr_rng.Interior.Color = 15921906  # Soft card gray (#F2F2F2)
            hdr_rng.Font.Bold = False
            hdr_rng.Font.Color = 4210752       # Dark slate
        else:
            hdr_rng.Interior.Color = header_bgr
            hdr_rng.Font.Bold = True
            hdr_rng.Font.Color = 16777215 if accent_key == "navy" else 0

        # 2. Value Box (merged 3 cols x 3 rows)
        val_rng = target_sheet.Range(
            target_sheet.Cells(top_row + 1, left_col),
            target_sheet.Cells(top_row + 3, right_col),
        )
        val_rng.Merge()
        top_left_cell = target_sheet.Cells(top_row + 1, left_col)
        if raw_formula:
            top_left_cell.Formula = raw_formula
        if num_fmt:
            val_rng.NumberFormat = num_fmt

        val_rng.Font.Name = "Calibri"
        val_rng.Font.Size = 20 if clean_light_style else 18
        val_rng.Font.Bold = True
        val_rng.HorizontalAlignment = -4108  # xlCenter
        val_rng.VerticalAlignment = -4108    # xlCenter

        if clean_light_style:
            val_rng.Interior.Color = 16448250  # Clean off-white (#FAFAFA)
            val_rng.Font.Color = 2105376       # Charcoal
            card_box = target_sheet.Range(
                target_sheet.Cells(top_row, left_col),
                target_sheet.Cells(top_row + 3, right_col),
            )
            for edge in (7, 8, 9, 10):
                b = card_box.Borders(edge)
                b.LineStyle = 1
                b.Weight = 2
                b.Color = 14277081  # Subtle light gray border
        else:
            val_rng.Interior.Color = KPI_VALUE_FILL
            val_rng.Font.Color = 0
            for edge in (7, 8, 9, 10):  # Left, Top, Bottom, Right
                b = val_rng.Borders(edge)
                b.LineStyle = 1      # xlContinuous
                b.Weight = -4138     # xlMedium
                b.Color = 0          # Black

        target_sheet.Rows(top_row).RowHeight = 21
        target_sheet.Rows(top_row + 1).RowHeight = 19
        target_sheet.Rows(top_row + 2).RowHeight = 19
        target_sheet.Rows(top_row + 3).RowHeight = 19
        target_sheet.Rows(top_row + 4).RowHeight = 12

        for c_off in (0, 1, 2):
            target_sheet.Columns(left_col + c_off).ColumnWidth = col_w
        target_sheet.Columns(left_col + 3).ColumnWidth = 2.2

    num_grid_rows = (len(cards) - 1) // per_row + 1
    return start_row + num_grid_rows * 5, max_right_col


def get_workbook_context(reference_file: str | None = None):
    """
    Reads workbook metadata, active live sheet state, optional reference workbook/image,
    and auto-detects the primary raw data sheet.
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    current_sheet = excel.ActiveSheet
    all_sheets = [s.Name for s in wb.Worksheets]

    current_is_pivot = _is_pivot_sheet(current_sheet)
    pivot_state = _get_pivot_state(current_sheet) if current_is_pivot else None

    candidates = []
    all_sheet_headers = {}
    for s in wb.Worksheets:
        if not _is_pivot_sheet(s):
            hm = _get_sheet_header_map(s)
            if len(hm) >= 2:
                rows = s.Cells(s.Rows.Count, 1).End(XL_UP).Row
                candidates.append((s, hm, rows))
                all_sheet_headers[s.Name] = {"rows": rows, "header_map": hm}

    data_sheet = current_sheet
    header_map = _get_sheet_header_map(current_sheet) if not current_is_pivot else {}

    if len(header_map) < 2 or _is_helper_sheet_name(current_sheet.Name):
        non_helper = [c for c in candidates if not _is_helper_sheet_name(c[0].Name)]
        pool = non_helper if non_helper else candidates
        if pool:
            preferred = [
                c for c in pool
                if "raw" in c[0].Name.lower() or "data" in c[0].Name.lower()
            ]
            chosen = preferred[0] if preferred else max(pool, key=lambda x: x[2])
            data_sheet, header_map, _ = chosen

    last_row = data_sheet.Cells(data_sheet.Rows.Count, 1).End(XL_UP).Row
    last_col = data_sheet.Cells(1, data_sheet.Columns.Count).End(XL_TO_LEFT).Column

    sample_row = {}
    column_formats = {}
    if last_row >= 2:
        for header, col_let in header_map.items():
            col_idx = _letter_to_col(col_let)
            cell = data_sheet.Cells(2, col_idx)
            val = cell.Value
            disp = str(cell.Text or "").strip()
            sample_row[header] = disp if disp else ("" if val is None else str(val))
            column_formats[header] = {
                "display_text": disp,
                "number_format": str(cell.NumberFormat or "General").strip(),
                "currency": _detect_currency_from_cell(cell),
            }

    ref_blueprint, ref_image_path = _read_reference_info(excel, wb, reference_file)

    return {
        "workbook_name": wb.Name,
        "data_sheet": data_sheet.Name,
        "active_sheet": current_sheet.Name,
        "current_active_sheet": current_sheet.Name,
        "is_open_sheet_dashboard": current_is_pivot,
        "is_open_sheet_blank": _is_blank_sheet(current_sheet),
        "current_pivot_state": pivot_state,
        "reference_blueprint": ref_blueprint,
        "reference_image_path": ref_image_path,
        "all_sheets": all_sheets,
        "all_sheet_headers": all_sheet_headers,
        "headers": list(header_map.keys()),
        "header_map": header_map,
        "sample_row": sample_row,
        "column_formats": column_formats,
        "last_row": last_row,
        "next_col_letter": _col_to_letter(last_col + 1),
    }


def add_calculated_columns(sheet_name: str, columns: list[dict]) -> list[str]:
    """Adds one or more calculated/value columns to the target sheet and auto-fills down."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
        added_details = []

        for col_spec in columns:
            header = (col_spec.get("header") or "Calculated").strip()
            raw_expr = (col_spec.get("formula") or "").strip()
            num_fmt = col_spec.get("number_format")
            insert_after = (col_spec.get("insert_after") or "").strip()
            insert_before = (col_spec.get("insert_before") or "").strip()

            last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column
            header_to_idx = {}
            for c in range(1, last_col + 1):
                val = sheet.Cells(1, c).Value
                if val is not None:
                    header_to_idx[str(val).strip().lower()] = c

            def _resolve_col(key: str) -> int | None:
                if not key:
                    return None
                idx = header_to_idx.get(key.lower())
                if idx is None and re.fullmatch(r"[A-Za-z]{1,3}", key):
                    idx = sheet.Range(f"{key.upper()}1").Column
                return idx

            inserted = False
            existing_col = header_to_idx.get(header.lower())
            if existing_col:
                target_col = existing_col
            else:
                after_idx = _resolve_col(insert_after)
                before_idx = _resolve_col(insert_before)

                if after_idx is not None:
                    target_col = after_idx + 1
                    sheet.Columns(target_col).Insert()
                    inserted = True
                elif before_idx is not None:
                    target_col = before_idx
                    sheet.Columns(target_col).Insert()
                    inserted = True
                else:
                    target_col = last_col + 1

            if inserted and raw_expr.startswith("="):
                raw_expr = _shift_formula_columns(raw_expr, target_col)

            sheet.Cells(1, target_col).Value = header
            sheet.Cells(1, target_col).Font.Bold = True

            if last_row >= 2 and raw_expr:
                fill_range = sheet.Range(sheet.Cells(2, target_col), sheet.Cells(last_row, target_col))
                if raw_expr.startswith("="):
                    fill_range.Formula = raw_expr
                else:
                    fill_range.Value = raw_expr
                resolved_fmt = _match_source_number_format(sheet, raw_expr, num_fmt)
                if resolved_fmt:
                    fill_range.NumberFormat = resolved_fmt

            sheet.Columns(target_col).AutoFit()
            col_letter = _col_to_letter(target_col)
            added_details.append(f"{col_letter} ('{header}': {raw_expr})")

        sheet.Activate()
        return added_details


def add_row(sheet_name: str, row_entries: list[dict]) -> str:
    """Appends a new data row or summary/total row at the bottom of the target sheet."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
        last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column
        new_row = last_row + 1

        header_to_idx = {}
        for c in range(1, last_col + 1):
            val = sheet.Cells(1, c).Value
            if val is not None:
                header_to_idx[str(val).strip().lower()] = c

        has_formula = False
        for entry in row_entries:
            col_key = (entry.get("column") or "").strip()
            val_str = (entry.get("value") or "").strip()
            if not col_key:
                continue

            col_idx = header_to_idx.get(col_key.lower())
            if col_idx:
                cell = sheet.Cells(new_row, col_idx)
            elif re.fullmatch(r"[A-Za-z]{1,3}", col_key):
                cell = sheet.Range(f"{col_key.upper()}{new_row}")
            else:
                continue

            if val_str.startswith("="):
                cell.Formula = val_str
                has_formula = True
            else:
                cell.Value = val_str

        if has_formula:
            sheet.Range(sheet.Cells(new_row, 1), sheet.Cells(new_row, last_col)).Font.Bold = True

        sheet.Activate()
        return f"Row {new_row} on {sheet.Name}"


def add_summary_formula(
    sheet_name: str,
    label: str,
    formula: str,
    target_cell: str | None = None,
) -> str:
    """Writes a single summary Excel formula with a bold label."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        clean_formula = formula.strip()
        if not clean_formula.startswith("="):
            clean_formula = "=" + clean_formula

        if target_cell:
            val_cell = sheet.Range(target_cell.strip().upper())
            if val_cell.Column > 1 and sheet.Cells(val_cell.Row, val_cell.Column - 1).Value is None:
                lbl_cell = sheet.Cells(val_cell.Row, val_cell.Column - 1)
                lbl_cell.Value = label
                lbl_cell.Font.Bold = True
            val_cell.Formula = clean_formula
            val_cell.Font.Bold = True
            loc = f"{target_cell.strip().upper()} on {sheet.Name}"
        else:
            last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
            out_row = last_row + 2
            sheet.Cells(out_row, 1).Value = label
            sheet.Cells(out_row, 1).Font.Bold = True
            sheet.Cells(out_row, 2).Formula = clean_formula
            sheet.Cells(out_row, 2).Font.Bold = True
            loc = f"B{out_row} on {sheet.Name}"

        sheet.Activate()
        return loc


def delete_columns(sheet_name: str, columns: list[str]) -> list[str]:
    """Deletes one or more columns by header name or column letter (right-to-left)."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column
        header_to_idx = {}
        for c in range(1, last_col + 1):
            val = sheet.Cells(1, c).Value
            if val is not None:
                header_to_idx[str(val).strip().lower()] = c

        targets: list[tuple[int, str]] = []
        seen = set()
        for col in columns:
            key = (col or "").strip()
            if not key:
                continue
            idx = header_to_idx.get(key.lower())
            if idx is None and re.fullmatch(r"[A-Za-z]{1,3}", key):
                idx = sheet.Range(f"{key.upper()}1").Column
            if idx and idx not in seen:
                seen.add(idx)
                targets.append((idx, key))

        deleted = []
        for idx, label in sorted(targets, key=lambda x: x[0], reverse=True):
            sheet.Columns(idx).Delete()
            deleted.append(label)

        sheet.Activate()
        return list(reversed(deleted))


def delete_rows(sheet_name: str, row_numbers: list[int]) -> list[int]:
    """Deletes one or more 1-based Excel rows (bottom-to-top)."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        valid_rows = sorted({int(r) for r in row_numbers if int(r) >= 1}, reverse=True)
        for r in valid_rows:
            sheet.Rows(r).Delete()

        sheet.Activate()
        return sorted(valid_rows)


def delete_sheets(sheet_names: list[str]) -> list[str]:
    """Deletes one or more sheets without Excel's confirmation popup."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    deleted = []

    with _fast_excel_ui(excel):
        excel.DisplayAlerts = False
        try:
            for name in sheet_names:
                if wb.Worksheets.Count <= 1:
                    break
                sheet = _find_sheet_case_insensitive(wb, name)
                if sheet is not None:
                    actual_name = sheet.Name
                    sheet.Delete()
                    deleted.append(actual_name)
        finally:
            excel.DisplayAlerts = True

    return deleted


def apply_conditional_formatting(
    sheet_name: str,
    column: str,
    rule_type: str = "highlight",
    operator: str | None = None,
    value1: str | None = None,
    value2: str | None = None,
    color: str = "green",
) -> str:
    """Applies highlight rules, data bars, color scales, or clears formatting on a column."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
        last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column

        target_col = None
        for c in range(1, last_col + 1):
            val = sheet.Cells(1, c).Value
            if val is not None and str(val).strip().lower() == column.strip().lower():
                target_col = c
                break
        if target_col is None and re.fullmatch(r"[A-Za-z]{1,3}", column.strip()):
            target_col = sheet.Range(f"{column.strip().upper()}1").Column
        if target_col is None:
            raise ValueError(f"Column '{column}' not found on {sheet.Name}")

        data_range = sheet.Range(sheet.Cells(2, target_col), sheet.Cells(last_row, target_col))
        rtype = re.sub(r"[\s_\-]+", "", (rule_type or "highlight").strip().lower())
        if rtype == "highlight" and not operator and value1 is None:
            rtype = "databar"

        if rtype == "clear":
            data_range.FormatConditions.Delete()
            sheet.Activate()
            return f"Cleared conditional formatting on '{column}' ({sheet.Name})"

        if rtype in ("databar", "databars"):
            db = data_range.FormatConditions.AddDatabar()
            try:
                db.BarColor.Color = _parse_bgr_color(color, CF_COLORS["deep blue"])
            except Exception:
                pass
            sheet.Activate()
            return f"Added Data Bars to '{column}' ({sheet.Name})"

        if rtype in ("colorscale", "colorscales"):
            data_range.FormatConditions.AddColorScale(3)
            sheet.Activate()
            return f"Added 3-Color Scale to '{column}' ({sheet.Name})"

        op_key = re.sub(r"[\s_\-]+", "", (operator or "greater").strip().lower())
        xl_op = CF_OPERATORS.get(op_key, 5)

        def _clean_cf_val(v: str | None, fallback: str = "0") -> str:
            if v is None:
                return fallback
            s = str(v).strip()
            if s.endswith("%"):
                try:
                    return str(float(s[:-1].strip()) / 100.0)
                except ValueError:
                    pass
            return s

        f1 = _clean_cf_val(value1, "0")
        if xl_op in (1, 2) and value2 is not None:
            fc = data_range.FormatConditions.Add(XL_CELL_VALUE, xl_op, f1, _clean_cf_val(value2, "0"))
        else:
            fc = data_range.FormatConditions.Add(XL_CELL_VALUE, xl_op, f1)

        color_key = (color or "green").strip().lower()
        fc.Interior.Color = _parse_bgr_color(color_key, CF_COLORS["green"])
        if color_key in ("deep blue", "dark blue"):
            fc.Font.Color = 16777215
        fc.SetFirstPriority()
        fc.StopIfTrue = True
        sheet.Activate()
        return f"Highlighted '{column}' ({operator} {f1}) in {color} on {sheet.Name}"


def sort_and_filter(
    sheet_name: str,
    sort_column: str | None = None,
    sort_order: str = "asc",
    filter_column: str | None = None,
    filter_values: list[str] | None = None,
    clear_filters: bool = False,
) -> str:
    """Sorts and/or filters the data table on the target sheet."""
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        sheet = _find_sheet_case_insensitive(wb, sheet_name) or wb.Worksheets(sheet_name)

        last_row = sheet.Cells(sheet.Rows.Count, 1).End(XL_UP).Row
        last_col = sheet.Cells(1, sheet.Columns.Count).End(XL_TO_LEFT).Column
        full_range = sheet.Range(sheet.Cells(1, 1), sheet.Cells(last_row, last_col))

        header_to_idx = {}
        for c in range(1, last_col + 1):
            val = sheet.Cells(1, c).Value
            if val is not None:
                header_to_idx[str(val).strip().lower()] = c

        actions_done = []

        if clear_filters:
            if sheet.FilterMode:
                sheet.ShowAllData()
            actions_done.append("cleared all filters")

        if filter_column and filter_values:
            col_idx = header_to_idx.get(filter_column.strip().lower())
            if col_idx is None:
                raise ValueError(f"Filter column '{filter_column}' not found on {sheet.Name}")
            if len(filter_values) == 1:
                full_range.AutoFilter(Field=col_idx, Criteria1=str(filter_values[0]))
            else:
                full_range.AutoFilter(
                    Field=col_idx,
                    Criteria1=[str(v) for v in filter_values],
                    Operator=XL_FILTER_VALUES,
                )
            actions_done.append(f"filtered '{filter_column}' by {filter_values}")

        if sort_column:
            col_idx = header_to_idx.get(sort_column.strip().lower())
            if col_idx is None:
                raise ValueError(f"Sort column '{sort_column}' not found on {sheet.Name}")
            order = XL_DESCENDING if (sort_order or "asc").strip().lower().startswith("desc") else XL_ASCENDING
            full_range.Sort(
                Key1=sheet.Cells(2, col_idx),
                Order1=order,
                Header=XL_YES,
            )
            dir_label = "descending" if order == XL_DESCENDING else "ascending"
            actions_done.append(f"sorted by '{sort_column}' ({dir_label})")

        sheet.Activate()
        return f"Updated {sheet.Name}: " + ", ".join(actions_done) if actions_done else f"No changes on {sheet.Name}"


def create_kpi_cards(
    source_sheet_name: str,
    target_sheet_name: str | None,
    cards: list[dict],
    columns_per_row: int = 4,
    title: str | None = None,
    subtitle: str | None = None,
    create_new_sheet: bool = False,
) -> str:
    """
    Creates styled, live-formula KPI cards directly on the currently open sheet by default
    (or on a new sheet only if create_new_sheet=True).
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        open_sheet = excel.ActiveSheet

        created_new = False
        if create_new_sheet:
            clean_name = re.sub(r'[\\/*?:\[\]]', '', target_sheet_name or "KPI_Dashboard").strip()[:25] or "KPI_Dashboard"
            existing_names = [s.Name for s in wb.Worksheets]
            final_name = clean_name
            counter = 1
            while final_name in existing_names:
                final_name = f"{clean_name}_{counter}"
                counter += 1
            target_sheet = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            target_sheet.Name = final_name
            created_new = True
        else:
            target_sheet = _find_sheet_case_insensitive(wb, target_sheet_name) or open_sheet

        is_data_sheet = (not _is_pivot_sheet(target_sheet)) and len(_get_sheet_header_map(target_sheet)) >= 2
        start_col = (target_sheet.Cells(1, target_sheet.Columns.Count).End(XL_TO_LEFT).Column + 2) if is_data_sheet else 2

        per_row = 3 if len(cards) in (5, 6) else min(4, max(1, int(columns_per_row or 4)))
        next_row, max_right_col = _render_kpi_card_grid(
            target_sheet=target_sheet,
            cards=cards,
            start_row=4,
            start_col=start_col,
            columns_per_row=per_row,
        )

        banner_title = title or (target_sheet.Name.replace("_", " ").upper() if created_new else None)
        _write_dashboard_banner(target_sheet, banner_title, subtitle, start_col=start_col, end_col=max_right_col)

        min_chart_top = max(170, int(target_sheet.Cells(next_row, start_col).Top) + 8)
        for i in range(1, target_sheet.Shapes.Count + 1):
            sh = target_sheet.Shapes.Item(i)
            if sh.Top < min_chart_top:
                sh.Top = min_chart_top

        target_sheet.Activate()
        if created_new or (_is_pivot_sheet(target_sheet) and not is_data_sheet):
            try:
                excel.ActiveWindow.DisplayGridlines = False
            except Exception:
                pass

        return target_sheet.Name


def add_slicers(
    slicer_fields: list[str],
    target_sheet_name: str | None = None,
    source_sheet_name: str | None = None,
) -> str:
    """
    Adds one or more slicers directly onto the currently open live sheet and connects
    each slicer to ALL PivotTables and charts on that sheet.
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        target_sheet = _find_sheet_case_insensitive(wb, target_sheet_name) or excel.ActiveSheet

        pt_count = 0
        try:
            pt_count = target_sheet.PivotTables().Count
        except Exception:
            pt_count = 0

        if pt_count == 0:
            hm = _get_sheet_header_map(target_sheet)
            if len(hm) >= 2:
                last_row = target_sheet.Cells(target_sheet.Rows.Count, 1).End(XL_UP).Row
                last_col = target_sheet.Cells(1, target_sheet.Columns.Count).End(XL_TO_LEFT).Column
                if not target_sheet.AutoFilterMode:
                    target_sheet.Range(target_sheet.Cells(1, 1), target_sheet.Cells(last_row, last_col)).AutoFilter()
                target_sheet.Activate()
                return f"Enabled interactive column filters for {', '.join(slicer_fields)} on live sheet {target_sheet.Name}"
            raise ValueError(f"No PivotTables or data table found on open sheet '{target_sheet.Name}' to attach slicers.")

        pts = [target_sheet.PivotTables(i) for i in range(1, pt_count + 1)]

        existing_slicers = []
        try:
            for sc in wb.SlicerCaches:
                for sl in sc.Slicers:
                    if sl.Parent.Name == target_sheet.Name:
                        existing_slicers.append(sl)
        except Exception:
            pass

        chart_shapes = []
        for i in range(1, target_sheet.Shapes.Count + 1):
            sh = target_sheet.Shapes.Item(i)
            try:
                if sh.HasChart:
                    chart_shapes.append(sh)
            except Exception:
                pass

        slicer_w = 185.0
        slicer_h = 165.0
        if existing_slicers:
            slicer_left = existing_slicers[0].Left
            slicer_w = existing_slicers[0].Width
            slicer_top = max(sl.Top + sl.Height for sl in existing_slicers) + 14.0
        elif chart_shapes:
            slicer_left = max(sh.Left + sh.Width for sh in chart_shapes) + 16.0
            slicer_top = min(sh.Top for sh in chart_shapes)
        else:
            slicer_left = pts[0].TableRange2.Left + pts[0].TableRange2.Width + 24.0
            slicer_top = max(40.0, pts[0].TableRange2.Top)

        added = []
        for field in slicer_fields:
            clean_field = (field or "").strip()
            if not clean_field:
                continue
            sc = wb.SlicerCaches.Add2(pts[0], clean_field)
            for other_pt in pts[1:]:
                sc.PivotTables.AddPivotTable(other_pt)
            sl = sc.Slicers.Add(target_sheet)
            sl.Placement = XL_FREE_FLOATING
            sl.Left = slicer_left
            sl.Top = slicer_top
            sl.Width = slicer_w
            sl.Height = slicer_h
            slicer_top += slicer_h + 14.0
            added.append(clean_field)

        target_sheet.Activate()
        return f"Added slicer(s) {', '.join(added)} on {target_sheet.Name} and connected to all {len(pts)} PivotTables/charts"


def update_charts(
    chart_type: str,
    target_chart: str | None = None,
    target_sheet_name: str | None = None,
) -> str:
    """
    Changes the chart type of matching chart(s) (or the currently selected ActiveChart)
    directly in place on the open live sheet without deleting anything or creating a new sheet.
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        target_sheet = _find_sheet_case_insensitive(wb, target_sheet_name) or excel.ActiveSheet

        new_key = _normalize_chart_type(chart_type)
        if not new_key or new_key not in CHART_TYPES:
            raise ValueError(f"Unsupported chart type: '{chart_type}'")
        new_xl_type = CHART_TYPES[new_key]

        charts = []
        for i in range(1, target_sheet.Shapes.Count + 1):
            sh = target_sheet.Shapes.Item(i)
            try:
                if sh.HasChart:
                    charts.append(sh)
            except Exception:
                pass

        if not charts:
            raise ValueError(f"No charts found on open sheet '{target_sheet.Name}'")

        matched = []
        if target_chart:
            tc_low = target_chart.strip().lower()
            tc_type_key = _normalize_chart_type(tc_low)
            for sh in charts:
                cur_key = REV_CHART_TYPES.get(sh.Chart.ChartType, "")
                c_title = str(sh.Chart.ChartTitle.Text).lower() if sh.Chart.HasTitle else ""
                if (tc_type_key and cur_key == tc_type_key) or (tc_low in c_title):
                    matched.append(sh)

        if not matched:
            try:
                active_ch = excel.ActiveChart
                if active_ch is not None:
                    active_name = active_ch.Parent.Name
                    for sh in charts:
                        if sh.Name == active_name:
                            matched.append(sh)
                            break
            except Exception:
                pass

        if not matched:
            matched = [charts[0]]

        updated_titles = []
        for sh in matched:
            left, top, width, height = sh.Left, sh.Top, sh.Width, sh.Height
            existing_title = str(sh.Chart.ChartTitle.Text).strip() if sh.Chart.HasTitle else None
            sh.Chart.ChartType = new_xl_type
            sh.Placement = XL_FREE_FLOATING
            sh.Left, sh.Top, sh.Width, sh.Height = left, top, width, height
            _style_chart(sh.Chart, new_xl_type, title=existing_title)
            updated_titles.append(existing_title or new_key)

        target_sheet.Activate()
        return f"Updated chart(s) ({', '.join(updated_titles)}) to {new_key} in place on {target_sheet.Name}"


def create_pivot_and_chart(
    source_sheet_name: str,
    target_sheet_name: str | None,
    row_fields: list[str],
    value_fields: list[dict],
    filter_fields: list[str] | None = None,
    slicer_fields: list[str] | None = None,
    chart_types: list[str] | None = None,
    output_mode: str = "existing",
    current_active_sheet: str | None = None,
):
    """
    Builds or edits a native Excel PivotTable, PivotChart(s), and Slicers.
    Works directly on the currently open live sheet by default; only creates a new
    sheet when output_mode='new' is explicitly requested.
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        open_sheet = excel.ActiveSheet

        valid_charts = [
            _normalize_chart_type(c)
            for c in (chart_types or [])
            if _normalize_chart_type(c) in CHART_TYPES
        ]

        if slicer_fields and not valid_charts and (not row_fields or not value_fields) and _is_pivot_sheet(open_sheet):
            return add_slicers(slicer_fields=slicer_fields, target_sheet_name=open_sheet.Name)

        req_fields = list(row_fields) + [vf["field"] for vf in value_fields] + (filter_fields or []) + (slicer_fields or [])
        source_sheet = _resolve_best_source_sheet(wb, source_sheet_name, req_fields)

        last_row = source_sheet.Cells(source_sheet.Rows.Count, 1).End(XL_UP).Row
        last_col = source_sheet.Cells(1, source_sheet.Columns.Count).End(XL_TO_LEFT).Column
        source_range = source_sheet.Range(
            source_sheet.Cells(1, 1), source_sheet.Cells(last_row, last_col)
        )

        raw_mode = (output_mode or "existing").strip().lower()
        if raw_mode in ("new", "new_sheet", "new_tab", "separate"):
            mode = "new"
        elif raw_mode in ("edit", "update", "replace", "overwrite", "inplace", "in_place", "modify"):
            mode = "edit"
        else:
            mode = "existing"

        target_sheet = None
        dest_row = 3
        dest_col = 1

        if mode in ("edit", "existing"):
            lookup_sheet = _find_sheet_case_insensitive(wb, target_sheet_name) if (
                target_sheet_name and target_sheet_name.strip().lower() != source_sheet.Name.lower()
            ) else open_sheet
            target_sheet = lookup_sheet or open_sheet
            is_raw_data = target_sheet.Name.lower() == source_sheet.Name.lower()

            if mode == "edit" and not is_raw_data:
                for i in range(target_sheet.Shapes.Count, 0, -1):
                    target_sheet.Shapes.Item(i).Delete()
                target_sheet.Cells.Clear()
                dest_row, dest_col = 3, 1
            elif is_raw_data:
                used_last_col = target_sheet.Cells(1, target_sheet.Columns.Count).End(XL_TO_LEFT).Column
                dest_row, dest_col = 3, max(last_col + 2, used_last_col + 2)
            elif _is_blank_sheet(target_sheet):
                dest_row, dest_col = 3, 1
            else:
                used = target_sheet.UsedRange
                dest_row = used.Row + used.Rows.Count + 3
                dest_col = 1

        if mode == "new" or target_sheet is None:
            clean_name = re.sub(r'[\\/*?:\[\]]', '', target_sheet_name or "KDBC_Report").strip()[:25] or "KDBC_Report"
            existing_names = [s.Name for s in wb.Worksheets]
            final_name = clean_name
            counter = 1
            while final_name in existing_names:
                final_name = f"{clean_name}_{counter}"
                counter += 1

            target_sheet = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            target_sheet.Name = final_name

        dest_cell = target_sheet.Cells(dest_row, dest_col)
        unique_id = int(time.time() * 1000) % 1000000
        pivot_cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=source_range)
        pivot_table = pivot_cache.CreatePivotTable(
            TableDestination=dest_cell,
            TableName=f"KDBC_Pivot_{unique_id}",
        )
        pivot_table.HasAutoFormat = False

        for field in row_fields:
            pf = pivot_table.PivotFields(field)
            pf.Orientation = XL_ROW_FIELD

        if filter_fields:
            for field in filter_fields:
                pf = pivot_table.PivotFields(field)
                pf.Orientation = XL_PAGE_FIELD

        agg_map = {"sum": XL_SUM, "count": XL_COUNT, "average": XL_AVERAGE}
        for vf in value_fields:
            field_name = vf["field"]
            agg_func = agg_map.get(vf.get("agg", "sum").lower(), XL_SUM)
            pivot_table.AddDataField(
                pivot_table.PivotFields(field_name),
                f"{vf.get('agg', 'Sum').title()} of {field_name}",
                agg_func,
            )

        base_left = dest_cell.Left + 320
        base_top = max(30, dest_cell.Top)

        chart_top = base_top
        for c_type in valid_charts:
            xl_chart_type = CHART_TYPES[c_type]
            chart_shape = target_sheet.Shapes.AddChart2(
                -1, xl_chart_type, Left=base_left, Top=chart_top, Width=420, Height=280
            )
            chart_shape.Placement = XL_FREE_FLOATING
            chart_shape.Chart.SetSourceData(pivot_table.TableRange2)
            chart_shape.Left = base_left
            chart_shape.Top = chart_top
            chart_shape.Width = 420
            chart_shape.Height = 280
            _style_chart(chart_shape.Chart, xl_chart_type)
            chart_top += 300

        if slicer_fields:
            slicer_left = base_left + 440 if valid_charts else base_left
            slicer_top = base_top
            for field in slicer_fields:
                slicer_cache = wb.SlicerCaches.Add2(pivot_table, field)
                sl = slicer_cache.Slicers.Add(
                    target_sheet,
                    Top=slicer_top,
                    Left=slicer_left,
                    Width=180,
                    Height=180,
                )
                sl.Placement = XL_FREE_FLOATING
                slicer_top += 195

        target_sheet.Activate()
        return target_sheet.Name


def create_dashboard(
    source_sheet_name: str,
    dashboard_name: str | None,
    pivots: list[dict],
    shared_slicers: list[str] | None = None,
    kpi_cards: list[dict] | None = None,
    kpi_columns_per_row: int = 4,
    dashboard_title: str | None = None,
    dashboard_subtitle: str | None = None,
    dashboard_template: str = "executive",
    create_new_sheet: bool = False,
) -> str:
    """
    Creates or updates a multi-visual dashboard directly on the currently open live sheet
    by default, supporting 6 layouts (executive, spotlight, split_kpi, financial,
    distribution, and reference 1-3-1 bento grid with 2-column right slicer sidebar).
    """
    excel = get_excel_app()
    wb = _get_active_workbook(excel)
    with _fast_excel_ui(excel):
        open_sheet = excel.ActiveSheet

        req_fields = list(shared_slicers or [])
        for p in pivots:
            req_fields.extend(p.get("row_fields") or [])
            req_fields.extend(vf["field"] for vf in (p.get("value_fields") or []) if vf.get("field"))

        source_sheet = _resolve_best_source_sheet(wb, source_sheet_name, req_fields)
        src_headers = _get_sheet_header_map(source_sheet)

        last_row = source_sheet.Cells(source_sheet.Rows.Count, 1).End(XL_UP).Row
        last_col = source_sheet.Cells(1, source_sheet.Columns.Count).End(XL_TO_LEFT).Column
        source_range = source_sheet.Range(
            source_sheet.Cells(1, 1), source_sheet.Cells(last_row, last_col)
        )

        if create_new_sheet:
            clean_name = re.sub(r'[\\/*?:\[\]]', '', dashboard_name or "KDBC_Dashboard").strip()[:25] or "KDBC_Dashboard"
            existing_names = [s.Name for s in wb.Worksheets]
            final_name = clean_name
            counter = 1
            while final_name in existing_names:
                final_name = f"{clean_name}_{counter}"
                counter += 1

            target_sheet = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
            target_sheet.Name = final_name
            is_raw_data_sheet = False
            base_start_col = 2
        else:
            target_sheet = open_sheet
            is_raw_data_sheet = target_sheet.Name.lower() == source_sheet.Name.lower()
            if is_raw_data_sheet:
                base_start_col = last_col + 2
            else:
                for i in range(target_sheet.Shapes.Count, 0, -1):
                    target_sheet.Shapes.Item(i).Delete()
                target_sheet.Cells.Clear()
                base_start_col = 2

        tpl = (dashboard_template or "executive").strip().lower()
        is_ref_tpl = tpl == "reference"
        banner_title = dashboard_title or ("DASHBOARD" if is_ref_tpl else f"{target_sheet.Name.replace('_', ' ').upper()}")
        banner_sub = dashboard_subtitle or f"{source_sheet.Name} | {tpl.title()} Analytics & Live KPI Summary"

        patched_kpis = []
        for card in (kpi_cards or []):
            c_copy = dict(card)
            f = (c_copy.get("formula") or "").strip()
            if f and source_sheet.Name != source_sheet_name:
                f = re.sub(
                    rf"(?:'?{re.escape(source_sheet_name)}'?!)([A-Z]{{1,3}}\d+:[A-Z]{{1,3}}\d+)",
                    rf"{source_sheet.Name}!\1",
                    f,
                    flags=re.IGNORECASE,
                )
                c_copy["formula"] = f
            patched_kpis.append(c_copy)

        valid_slicers = [f for f in (shared_slicers or []) if f in src_headers]

        # 1. Render KPI Cards & compute chart/slicer canvas geometry
        if is_ref_tpl:
            per_row = min(6, max(1, len(patched_kpis))) if patched_kpis else 5
            after_kpi_row, kpi_right_col = _render_kpi_card_grid(
                target_sheet=target_sheet,
                cards=patched_kpis,
                start_row=4,
                start_col=base_start_col,
                columns_per_row=per_row,
                card_col_width=11.0,
                clean_light_style=True,
            )
            chart_base_left = target_sheet.Cells(after_kpi_row, base_start_col).Left
            if patched_kpis:
                charts_area_width = max(820.0, float(target_sheet.Cells(4, kpi_right_col + 1).Left - chart_base_left))
            else:
                for c_idx in range(base_start_col, base_start_col + 20):
                    target_sheet.Columns(c_idx).ColumnWidth = 11.0
                kpi_right_col = base_start_col + 19
                charts_area_width = float(target_sheet.Cells(4, kpi_right_col + 1).Left - chart_base_left)

            chart_base_top = max(62, int(target_sheet.Cells(after_kpi_row, base_start_col).Top) + 6)
            slicer_gap = 16.0 if valid_slicers else 0.0
            slicer_col_w = 135.0
            banner_end_col = kpi_right_col + (6 if valid_slicers else 0)
            _write_dashboard_banner(
                target_sheet,
                banner_title,
                None,
                start_col=base_start_col,
                end_col=banner_end_col,
                dark_banner=True,
            )
        elif tpl == "split_kpi" and patched_kpis:
            after_kpi_row, kpi_right_col = _render_kpi_card_grid(
                target_sheet=target_sheet,
                cards=patched_kpis,
                start_row=4,
                start_col=base_start_col,
                columns_per_row=1,
                card_col_width=10.5,
            )
            chart_base_left = target_sheet.Cells(4, kpi_right_col + 2).Left
            chart_base_top = max(62, int(target_sheet.Cells(4, base_start_col).Top))
            canvas_width = 760.0
            banner_end_col = base_start_col + 13
            _write_dashboard_banner(target_sheet, banner_title, banner_sub, start_col=base_start_col, end_col=banner_end_col)
            slicer_w = 185.0 if valid_slicers else 0.0
            slicer_gap = 16.0 if valid_slicers else 0.0
            charts_area_width = max(580.0, canvas_width - slicer_w - slicer_gap)
        else:
            if patched_kpis:
                if tpl == "financial" and len(patched_kpis) >= 5:
                    per_row = 3
                elif len(patched_kpis) in (5, 6):
                    per_row = 3
                else:
                    per_row = min(4, max(1, int(kpi_columns_per_row or 4)))
                after_kpi_row, kpi_right_col = _render_kpi_card_grid(
                    target_sheet=target_sheet,
                    cards=patched_kpis,
                    start_row=4,
                    start_col=base_start_col,
                    columns_per_row=per_row,
                )
                chart_base_left = target_sheet.Cells(after_kpi_row, base_start_col).Left
                kpi_right_pt = target_sheet.Cells(4, kpi_right_col + 1).Left
                canvas_width = max(860.0, float(kpi_right_pt - chart_base_left))
                banner_end_col = kpi_right_col
            else:
                after_kpi_row = 4
                for c_idx in range(base_start_col, base_start_col + 12):
                    target_sheet.Columns(c_idx).ColumnWidth = 14.5
                chart_base_left = target_sheet.Cells(4, base_start_col).Left
                canvas_width = float(target_sheet.Cells(4, base_start_col + 12).Left - chart_base_left)
                banner_end_col = base_start_col + 11

            chart_base_top = max(62, int(target_sheet.Cells(after_kpi_row, base_start_col).Top) + 6)
            _write_dashboard_banner(target_sheet, banner_title, banner_sub, start_col=base_start_col, end_col=banner_end_col)
            slicer_w = 185.0 if valid_slicers else 0.0
            slicer_gap = 16.0 if valid_slicers else 0.0
            charts_area_width = max(580.0, canvas_width - slicer_w - slicer_gap)

        # 2. Compute non-overlapping chart slots
        charted_specs = [
            p for p in pivots
            if _normalize_chart_type(p.get("chart_type")) in CHART_TYPES
        ]
        n_charts = len(charted_specs)
        chart_slots: list[tuple[float, float, float, float]] = []

        if is_ref_tpl and n_charts >= 4:
            gap = 14.0
            h_top = 185.0
            h_mid = 215.0
            h_bot = 185.0
            w3 = round((charts_area_width - 2 * gap) / 3, 1)

            chart_slots.append((chart_base_left, chart_base_top, charts_area_width, h_top))
            mid_top = chart_base_top + h_top + gap
            for c_i in range(3):
                chart_slots.append((chart_base_left + c_i * (w3 + gap), mid_top, w3, h_mid))

            if n_charts >= 5:
                bot_top = mid_top + h_mid + gap
                chart_slots.append((chart_base_left, bot_top, charts_area_width, h_bot))

            extra_top = chart_base_top + h_top + h_mid + h_bot + 3 * gap
            w2 = round((charts_area_width - gap) / 2, 1)
            for extra_idx in range(5, n_charts):
                r_e = (extra_idx - 5) // 2
                c_e = (extra_idx - 5) % 2
                chart_slots.append((
                    chart_base_left + c_e * (w2 + gap),
                    extra_top + r_e * (220.0 + gap),
                    w2,
                    220.0,
                ))
        elif tpl == "spotlight" and n_charts >= 2:
            gap = 16.0
            wide_w = round(charts_area_width * 0.62, 1)
            right_w = round(charts_area_width - wide_w - gap, 1)
            wide_h = 225.0
            left_count = n_charts - 1
            for i in range(left_count):
                chart_slots.append((
                    chart_base_left,
                    chart_base_top + i * (wide_h + gap),
                    wide_w,
                    wide_h,
                ))
            tall_h = max(wide_h, left_count * wide_h + (left_count - 1) * gap)
            chart_slots.append((
                chart_base_left + wide_w + gap,
                chart_base_top,
                right_w,
                tall_h,
            ))
        elif tpl == "split_kpi" and n_charts >= 2:
            gap = 16.0
            col_w = round((charts_area_width - gap) / 2, 1)
            top_h = 230.0
            chart_slots.append((chart_base_left, chart_base_top, col_w, top_h))
            chart_slots.append((chart_base_left + col_w + gap, chart_base_top, col_w, top_h))
            for extra_i in range(2, n_charts):
                row_offset = extra_i - 1
                chart_slots.append((
                    chart_base_left,
                    chart_base_top + row_offset * (top_h + gap),
                    charts_area_width,
                    220.0,
                ))
        elif tpl == "distribution" and n_charts >= 3:
            gap = 14.0
            w3 = round((charts_area_width - 2 * gap) / 3, 1)
            h3 = 255.0
            for i in range(n_charts):
                r_i = i // 3
                c_i = i % 3
                chart_slots.append((
                    chart_base_left + c_i * (w3 + gap),
                    chart_base_top + r_i * (h3 + gap),
                    w3,
                    h3,
                ))
        else:
            gap = 16.0
            w2 = round((charts_area_width - gap) / 2, 1)
            h2 = 245.0
            for i in range(n_charts):
                r_i = i // 2
                c_i = i % 2
                if i == n_charts - 1 and n_charts % 2 == 1:
                    chart_slots.append((
                        chart_base_left,
                        chart_base_top + r_i * (h2 + gap),
                        charts_area_width,
                        235.0,
                    ))
                else:
                    chart_slots.append((
                        chart_base_left + c_i * (w2 + gap),
                        chart_base_top + r_i * (h2 + gap),
                        w2,
                        h2,
                    ))

        max_chart_bottom = max((t + h for _, t, _, h in chart_slots), default=chart_base_top + 245.0)
        total_charts_h = max(245.0, max_chart_bottom - chart_base_top)

        # 3. Shared slicers stacked on the right (2-column grid in reference mode, 1-column otherwise)
        max_slicer_bottom = chart_base_top
        slicer_left = chart_base_left + charts_area_width + slicer_gap
        slicer_positions: list[tuple[str, float, float, float, float]] = []
        if valid_slicers:
            n_sl = len(valid_slicers)
            if is_ref_tpl:
                sl_start_top = float(target_sheet.Cells(4, base_start_col).Top)
                total_ref_h = max(450.0, max_chart_bottom - sl_start_top)
                sl_gap_y = 12.0
                sl_gap_x = 10.0
                cols = 2 if n_sl >= 2 else 1
                rows_cnt = (n_sl + cols - 1) // cols
                sl_h = round(max(130.0, min(220.0, (total_ref_h - (rows_cnt - 1) * sl_gap_y) / rows_cnt)), 1)
                for s_idx, field in enumerate(valid_slicers):
                    r_s = s_idx // cols
                    c_s = s_idx % cols
                    if s_idx == n_sl - 1 and n_sl % 2 == 1 and cols == 2:
                        w_this = slicer_col_w * 2 + sl_gap_x
                        l_this = slicer_left
                    else:
                        w_this = slicer_col_w
                        l_this = slicer_left + c_s * (slicer_col_w + sl_gap_x)
                    t_this = sl_start_top + r_s * (sl_h + sl_gap_y)
                    slicer_positions.append((field, l_this, t_this, w_this, sl_h))
                    max_slicer_bottom = max(max_slicer_bottom, t_this + sl_h)
            else:
                sl_gap = 16.0
                sl_h = round(max(145.0, min(260.0, (total_charts_h - (n_sl - 1) * sl_gap) / n_sl)), 1)
                for s_idx, field in enumerate(valid_slicers):
                    s_top = chart_base_top + s_idx * (sl_h + sl_gap)
                    slicer_positions.append((field, slicer_left, s_top, 185.0, sl_h))
                    max_slicer_bottom = s_top + sl_h

        # 4. Supporting PivotTables placed cleanly below a structured section header
        kpi_bottom_pt = target_sheet.Cells(after_kpi_row, base_start_col).Top
        overall_visual_bottom = max(kpi_bottom_pt, max_chart_bottom, max_slicer_bottom) + 28

        pivot_start_row = after_kpi_row
        while target_sheet.Cells(pivot_start_row, base_start_col).Top < overall_visual_bottom:
            pivot_start_row += 1

        sec_hdr = target_sheet.Cells(pivot_start_row, base_start_col)
        sec_hdr.Value = "SUPPORTING PIVOT TABLES (INTERACTIVE WITH SLICERS)"
        sec_hdr.Font.Name = "Calibri"
        sec_hdr.Font.Size = 11
        sec_hdr.Font.Bold = True
        sec_hdr.Font.Color = KPI_HEADER_COLORS["navy"]
        sec_rng = target_sheet.Range(
            target_sheet.Cells(pivot_start_row, base_start_col),
            target_sheet.Cells(pivot_start_row, banner_end_col),
        )
        sec_border = sec_rng.Borders(8)  # xlEdgeTop
        sec_border.LineStyle = 1
        sec_border.Weight = 2
        sec_border.Color = KPI_HEADER_COLORS["navy"]

        current_row = pivot_start_row + 2
        pivot_cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=source_range)
        agg_map = {"sum": XL_SUM, "count": XL_COUNT, "average": XL_AVERAGE}
        created_pivots = []
        unique_base = int(time.time() * 1000) % 1000000
        chart_idx = 0

        for idx, spec in enumerate(pivots, start=1):
            title = (spec.get("title") or f"Summary {idx}").strip()
            row_fields = spec.get("row_fields") or []
            value_fields = spec.get("value_fields") or []
            chart_type = _normalize_chart_type(spec.get("chart_type"))

            target_sheet.Cells(current_row, base_start_col).Value = title
            target_sheet.Cells(current_row, base_start_col).Font.Bold = True
            target_sheet.Cells(current_row, base_start_col).Font.Size = 10
            dest_cell = target_sheet.Cells(current_row + 1, base_start_col)

            pt = pivot_cache.CreatePivotTable(
                TableDestination=dest_cell,
                TableName=f"KDBC_DashPT_{unique_base}_{idx}",
            )
            pt.HasAutoFormat = False

            for field in row_fields:
                pt.PivotFields(field).Orientation = XL_ROW_FIELD

            for vf in value_fields:
                field_name = vf["field"]
                agg_func = agg_map.get(vf.get("agg", "sum").lower(), XL_SUM)
                pt.AddDataField(
                    pt.PivotFields(field_name),
                    f"{vf.get('agg', 'Sum').title()} of {field_name}",
                    agg_func,
                )

            created_pivots.append(pt)

            if chart_type in CHART_TYPES and chart_idx < len(chart_slots):
                left_pos, top_pos, w_pos, h_pos = chart_slots[chart_idx]
                xl_chart_type = CHART_TYPES[chart_type]
                chart_shape = target_sheet.Shapes.AddChart2(
                    -1, xl_chart_type, Left=left_pos, Top=top_pos, Width=w_pos, Height=h_pos
                )
                chart_shape.Placement = XL_FREE_FLOATING
                chart_shape.Chart.SetSourceData(pt.TableRange2)
                chart_shape.Left = left_pos
                chart_shape.Top = top_pos
                chart_shape.Width = w_pos
                chart_shape.Height = h_pos
                _style_chart(chart_shape.Chart, xl_chart_type, title=title)
                chart_idx += 1

            try:
                pt_rows = pt.TableRange2.Rows.Count
            except Exception:
                pt_rows = 10
            current_row += pt_rows + 3

        if slicer_positions and created_pivots:
            for field, s_left, s_top, s_width, s_height in slicer_positions:
                sc = wb.SlicerCaches.Add2(created_pivots[0], field)
                for other_pt in created_pivots[1:]:
                    sc.PivotTables.AddPivotTable(other_pt)
                sl = sc.Slicers.Add(target_sheet)
                sl.Placement = XL_FREE_FLOATING
                sl.Left = s_left
                sl.Top = s_top
                sl.Width = s_width
                sl.Height = s_height

        target_sheet.Activate()
        if not is_raw_data_sheet:
            try:
                excel.ActiveWindow.DisplayGridlines = False
            except Exception:
                pass

        return target_sheet.Name