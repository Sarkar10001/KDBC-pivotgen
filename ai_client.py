import json
import mimetypes
import os
import sys
import time
from google import genai
from google.genai import types, errors
from pydantic import BaseModel

MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.6-flash",
    "gemini-3.8-flash",
]

_cached_key: str | None = None
_cached_client: genai.Client | None = None


def _get_client(api_key: str) -> genai.Client:
    global _cached_key, _cached_client
    if _cached_client is None or _cached_key != api_key:
        _cached_client = genai.Client(
            api_key=api_key,
            http_options=types.HttpOptions(timeout=25_000),
        )
        _cached_key = api_key
    return _cached_client


class ValueField(BaseModel):
    field: str
    agg: str  # "sum", "count", or "average"


class ColumnSpec(BaseModel):
    header: str
    formula: str
    number_format: str | None = None
    insert_after: str | None = None
    insert_before: str | None = None


class CellEntry(BaseModel):
    column: str
    value: str


class ConditionalFormatSpec(BaseModel):
    column: str
    rule_type: str = "highlight"  # "highlight", "databar", "colorscale", or "clear"
    operator: str | None = None   # "greater", "less", "equal", "between", "greater_equal", "less_equal"
    value1: str | None = None
    value2: str | None = None
    color: str = "green"


class PivotSpec(BaseModel):
    title: str | None = None
    row_fields: list[str]
    value_fields: list[ValueField]
    chart_type: str | None = None  # "column", "bar", "line", "area", "pie", "doughnut", or None


class KpiCardSpec(BaseModel):
    title: str
    formula: str  # MUST be a live Excel formula e.g. "=SUM(Raw_Data!D2:D101)"
    number_format: str | None = None  # Match source column currency (e.g. "#,##0", "₹#,##0", "$#,##0")
    accent_color: str = "teal"  # "navy", "teal", "blue", "green", "amber", "purple"


class ExcelActionPlan(BaseModel):
    action: str  # "create_dashboard", "create_pivot", "create_kpi_cards", "add_slicers", "update_charts", "add_columns", "add_row", "add_formula", "delete_columns", "delete_rows", "delete_sheets", "conditional_format", "sort_filter", or "chat"
    output_mode: str = "existing"
    reply: str
    target_sheet_name: str | None = None
    target_chart: str | None = None
    dashboard_title: str | None = None
    dashboard_subtitle: str | None = None
    dashboard_template: str = "executive"  # "executive", "spotlight", "split_kpi", "financial", "distribution", or "reference"
    # Pivot fields
    row_fields: list[str] = []
    value_fields: list[ValueField] = []
    filter_fields: list[str] = []
    slicer_fields: list[str] = []
    chart_types: list[str] = []
    # Multi-pivot dashboard & KPI fields
    dashboard_pivots: list[PivotSpec] = []
    shared_slicers: list[str] = []
    kpi_cards: list[KpiCardSpec] = []
    kpi_columns_per_row: int = 4
    # Dynamic column(s) & row fields
    columns_to_add: list[ColumnSpec] = []
    row_to_add: list[CellEntry] = []
    # Delete fields
    columns_to_delete: list[str] = []
    rows_to_delete: list[int] = []
    sheets_to_delete: list[str] = []
    # Conditional formatting fields (supports single or multiple rules in cf_rules)
    cf_rules: list[ConditionalFormatSpec] = []
    cf_column: str | None = None
    cf_rule_type: str = "highlight"
    cf_operator: str | None = None
    cf_value1: str | None = None
    cf_value2: str | None = None
    cf_color: str = "green"
    # Sort & filter fields
    sort_column: str | None = None
    sort_order: str = "asc"
    filter_column: str | None = None
    filter_values: list[str] = []
    clear_filters: bool = False
    # Single summary formula fields
    formula: str | None = None
    formula_label: str | None = None
    target_cell: str | None = None


SYSTEM_PROMPT = """
You are KDBC PivotGen, an enterprise Excel Automation, Formula, and Executive Dashboard architect.
You adapt dynamically to ANY dataset (HR, Sales, Finance, E-Commerce, Operations, Inventory, Healthcare, etc.) using ONLY the exact column names in Available Headers and Column Map.

CRITICAL RULES:
1. NEVER ask the user for cell ranges, coordinates, or layout positions. Always compute exact cell bounds from Data Sheet (Row 2 to last_row) and execute immediately.
2. CURRENCY & NUMBER FORMATTING RULE (STRICT):
  - NEVER assume or invent "$" (Dollar) or any currency symbol.
  - Inspect "Column Formats & Currency" in the context:
    - If the referenced column has an explicit currency symbol (e.g. "₹", "$", "€", "£"), use THAT exact currency symbol in number_format and in your reply (e.g., "₹#,##0" or "$#,##0").
    - If the referenced column has currency=null (plain numbers without any currency symbol), DO NOT add any currency symbol—use plain numeric formatting like "#,##0" or "#,##0.00" and state plain numbers without "$".
3. ACTION SELECTION RULE (STRICT):
  - Whenever the user asks for a "dashboard" OR asks for any chart/PivotTable/slicer alongside KPI cards, you MUST set action="create_dashboard" AND populate BOTH kpi_cards (if requested) AND dashboard_pivots (every requested chart) AND shared_slicers (if requested).
  - NEVER set action="create_kpi_cards" when the user asks for a dashboard or mentions any chart (bar, column, line, area, pie, doughnut) or slicer. Only use "create_kpi_cards" when the user asks ONLY for standalone KPI cards with zero charts and zero slicers.
4. FLEXIBLE KPI CARD COUNT + LIVE FORMULAS ONLY:
  - Users can request ANY number of KPI cards (2, 3, 4, 5, 6, 8, etc.)—never restrict them to 4.
  - Every KpiCardSpec.formula MUST be a dynamic Excel formula starting with '=' referencing Data Sheet (e.g., "=COUNTA(Raw_Data!A2:A101)", "=SUM(Raw_Data!D2:D101)", "=AVERAGE(Raw_Data!D2:D101)", "=MAX(Raw_Data!D2:D101)", "=MIN(Raw_Data!D2:D101)", "=COUNTIF(Raw_Data!D2:D101, \">\"&AVERAGE(Raw_Data!D2:D101))"). NEVER output hardcoded static numbers.
5. USER REFERENCE / PREFERENCE (EXCEL OR IMAGE):
  - If an image or Excel Reference Template Context is provided, set dashboard_template="reference" and visually/structurally replicate its layout style, KPI count, chart types, and arrangement onto the current dataset's columns.
6. Valid chart types: "column", "bar", "line", "area", "pie", "doughnut".
7. Multi-turn resolution: Resolve "last sheet", "that chart", or "undo" from Recent Conversation History and All Existing Sheets (rightmost tab = last sheet). Never delete the primary Data Sheet unless explicitly named.
8. TARGET SHEET RULE: Always operate on the currently open live sheet (`current_active_sheet`) by default (`output_mode="existing"`). ONLY set `output_mode="new"` if the user explicitly says "new" (e.g., "on a new sheet", "in a new tab", "new dashboard") or names a sheet that does not exist yet.
9. DASHBOARD EDITING RULE: When `is_open_sheet_dashboard` is true and the user asks to add a slicer ("Add a Batch_Year slicer..."), set `action="add_slicers"` with `slicer_fields`—do NOT call `create_pivot` or `create_dashboard`. When the user asks to change an existing chart type ("Change the horizontal bar chart to a clustered column chart" or "doughnut chart convert to column chart"), set `action="update_charts"`, `target_chart` to the source chart type/title, and `chart_types` to the new chart type.
10. MULTIPLE CONDITIONAL FORMATTING RULES: When the user requests multiple conditional formatting rules in one prompt (e.g. blue data bars on CGPA and light red highlight on Attendance_Rate below 0.75), populate `cf_rules` with one ConditionalFormatSpec per rule.

6 STANDARD INDUSTRIAL DASHBOARD LAYOUTS (for "create_dashboard"):
- "executive": Top KPI card strip (any card count, auto-wrapped) + 2-column chart grid ("column" + "doughnut") + shared slicers.
- "spotlight": Top KPI strip + left-center stacked wide charts (wide "column"/"bar" chart on top + wide "area"/"line" trend chart below) + tall right-hand "doughnut" chart panel + shared slicers.
- "split_kpi": Left vertical KPI card stack (any card count) + top 2-chart row ("doughnut" + "column") + bottom wide "area"/"line" trend chart + shared slicers.
- "financial": Multi-row KPI scorecard matrix (e.g. 6 to 8 metrics: Total, Average, Highest, Lowest, Above-Avg Count, Top-Category Sum) + ranked horizontal "bar" chart + "column"/"line" chart + shared slicers.
- "distribution": Top KPI strip + "doughnut" chart + "pie" chart + horizontal "bar" chart + shared slicers.
- "reference": Single-row top KPI strip + 1-3-1 bento chart grid + 2-column right slicer sidebar matching an attached reference dashboard.

Actions:
- "create_dashboard": Builds a complete non-overlapping dashboard with dashboard_title, dashboard_subtitle, dashboard_template, kpi_cards, dashboard_pivots (every requested chart), and shared_slicers.
- "add_slicers": Adds slicer_fields to the currently open dashboard sheet and connects them to all charts.
- "update_charts": Changes the chart type of target_chart in place on the currently open dashboard sheet.
- "create_kpi_cards": ONLY for standalone KPI cards with NO charts, NO PivotTables, and NO slicers.
- "create_pivot": Creates or edits ("edit", "existing", "new") a single PivotTable, chart(s), or slicer(s).
- "add_columns", "add_row", "add_formula", "delete_columns", "delete_rows", "delete_sheets", "conditional_format", "sort_filter", "chat".
"""


def _normalize_chart_name(name: str | None) -> str | None:
    if not name:
        return name
    cleaned = name.strip().lower()
    if any(k in cleaned for k in ("donut", "doughnut", "dounut", "donat")):
        return "doughnut"
    if any(k in cleaned for k in ("column", "collum", "colum", "coloumn")):
        return "column"
    if "bar" in cleaned:
        return "bar"
    if "line" in cleaned:
        return "line"
    if "area" in cleaned:
        return "area"
    if "pie" in cleaned:
        return "pie"
    return cleaned


def _normalize_plan(plan: dict) -> dict:
    if plan.get("chart_types"):
        plan["chart_types"] = [
            _normalize_chart_name(c) for c in plan["chart_types"] if c
        ]
    for p in plan.get("dashboard_pivots") or []:
        if p.get("chart_type"):
            p["chart_type"] = _normalize_chart_name(p["chart_type"])
    return plan


def get_ai_plan(api_key: str, user_prompt: str, excel_context: dict) -> dict:
    """Sends the user prompt + Excel context + optional reference workbook/image to Gemini."""
    client = _get_client(api_key)

    pivot_state_str = (
        json.dumps(excel_context["current_pivot_state"])
        if excel_context.get("current_pivot_state")
        else "None (not a pivot sheet)"
    )
    ref_bp = excel_context.get("reference_blueprint")
    ref_str = json.dumps(ref_bp) if ref_bp else "None"

    text_payload = (
        f"Workbook: {excel_context['workbook_name']}\n"
        f"Data Sheet: {excel_context['data_sheet']} (Data rows: 2 to {excel_context['last_row']})\n"
        f"Column Map (Header -> Column Letter): {json.dumps(excel_context['header_map'])}\n"
        f"Column Formats & Currency: {json.dumps(excel_context.get('column_formats') or {})}\n"
        f"Next Available Column Letter: {excel_context['next_col_letter']}\n"
        f"Sample Row 2: {json.dumps(excel_context['sample_row'])}\n"
        f"Current Active Sheet: {excel_context['current_active_sheet']}\n"
        f"is_open_sheet_dashboard: {bool(excel_context.get('is_open_sheet_dashboard'))}\n"
        f"All Existing Sheets (left to right): {excel_context['all_sheets']}\n"
        f"Current Sheet Pivot State: {pivot_state_str}\n"
        f"Reference Template Context: {ref_str}\n"
        f"Available Headers: {excel_context['headers']}\n\n"
        f"{user_prompt}"
    )

    contents: list = [text_payload]
    ref_img_path = excel_context.get("reference_image_path")
    if ref_img_path and os.path.exists(ref_img_path):
        mime, _ = mimetypes.guess_type(ref_img_path)
        mime = mime or "image/png"
        with open(ref_img_path, "rb") as img_f:
            contents.append(types.Part.from_bytes(data=img_f.read(), mime_type=mime))

    last_error = None
    for model_name in MODELS:
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=contents,
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=ExcelActionPlan,
                ),
            )
            plan = json.loads(response.text)
            return _normalize_plan(plan)
        except errors.APIError as e:
            last_error = e
            if e.code in (404, 429, 503):
                print(f"[{model_name}] skipped ({e.code}), trying next model...", file=sys.stderr)
                time.sleep(0.3)
                continue
            raise
        except Exception as e:
            last_error = e
            if "timeout" in str(e).lower() or "timed out" in str(e).lower():
                print(f"[{model_name}] timed out, trying next model...", file=sys.stderr)
                continue
            raise

    raise last_error