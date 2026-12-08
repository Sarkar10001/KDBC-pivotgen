import socket
_orig_getaddrinfo = socket.getaddrinfo
socket.getaddrinfo = lambda *args, **kwargs: [r for r in _orig_getaddrinfo(*args, **kwargs) if r[0] == socket.AF_INET]

import json
import os
import re
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import excel_engine
import ai_client


def get_config_path() -> str:
    appdata = os.getenv("APPDATA") or os.path.expanduser("~")
    config_dir = os.path.join(appdata, "KDBC_PivotGen")
    os.makedirs(config_dir, exist_ok=True)
    return os.path.join(config_dir, "config.json")


CONFIG_PATH = get_config_path()


def load_api_key() -> str:
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f).get("api_key", "").strip()
    return os.environ.get("GEMINI_API_KEY", "").strip()


def build_contextual_prompt(prompt: str, history: list[dict] | None) -> str:
    if not history:
        return prompt

    recent = history[-6:]
    lines = ["Recent conversation history (resolve references like 'last sheet', 'that chart', or 'undo' from this):"]
    for turn in recent:
        role = "User" if turn.get("role") == "user" else "Assistant"
        text = (turn.get("text") or "").strip()
        if text:
            lines.append(f"{role}: {text}")
    lines.append(f"\nCurrent user request: {prompt}")
    return "\n".join(lines)


def _wants_new_sheet(prompt: str) -> bool:
    """Returns True ONLY when the user explicitly requests creating a new sheet/tab."""
    p = (prompt or "").lower()
    patterns = (
        r"\bnew\s+(?:work)?sheet\b",
        r"\bnew\s+tab\b",
        r"\bnew\s+page\b",
        r"\bnew\s+dashboard\b",
        r"\bnew\s+report\b",
        r"\bnew\s+pivot\b",
        r"\bon\s+a\s+new\b",
        r"\bin\s+a\s+new\b",
        r"\bseparate\s+(?:work)?sheet\b",
        r"\banother\s+(?:work)?sheet\b",
        r"\bcreate\s+(?:a\s+)?(?:work)?sheet\b",
        r"\badd\s+(?:a\s+)?(?:work)?sheet\b",
    )
    return any(re.search(pat, p) for pat in patterns)


def _extract_mentioned_headers(prompt: str, headers: list[str]) -> list[str]:
    """Finds exact data-table column headers referenced in the prompt (preserving header casing)."""
    p_low = (prompt or "").lower()
    found = []
    for h in sorted(headers, key=len, reverse=True):
        if re.search(rf"(?<![A-Za-z0-9_]){re.escape(h.lower())}(?![A-Za-z0-9_])", p_low):
            if h not in found:
                found.append(h)
    return found


def _is_slicer_only_edit(prompt: str, ctx: dict) -> bool:
    """Detects requests to add slicers to an already-open dashboard/pivot sheet."""
    if _wants_new_sheet(prompt):
        return False
    p = (prompt or "").lower()
    if "slicer" not in p:
        return False
    if any(k in p for k in ("build a ", "build an ", "create a dashboard", "full dashboard", "scorecard")):
        return False
    return bool(ctx.get("is_open_sheet_dashboard")) or any(
        k in p for k in ("to the dashboard", "on the dashboard", "to this sheet", "current sheet", "connect it")
    )


def _is_chart_type_edit(prompt: str, ctx: dict) -> bool:
    """Detects requests to change an existing chart's type on the currently open sheet."""
    if _wants_new_sheet(prompt) or not ctx.get("is_open_sheet_dashboard"):
        return False
    p = (prompt or "").lower()
    has_edit_verb = any(k in p for k in ("change", "switch", "convert", "turn", "make", "update", "replace", "modify"))
    has_chart_word = any(
        k in p for k in (
            "chart", "graph", "bar", "column", "collum", "colum",
            "line", "pie", "doughnut", "donut", "dounut", "area",
        )
    )
    is_full_build = any(k in p for k in ("build a ", "build an ", "full dashboard", "scorecard", "kpi card"))
    return has_edit_verb and has_chart_word and not is_full_build


def _parse_chart_edit_intent(prompt: str, plan: dict) -> tuple[str, str | None]:
    """Extracts (new_chart_type, target_chart_hint) from the user's chart-modification prompt."""
    p = (prompt or "").lower()
    chart_aliases = {
        "doughnut": "doughnut",
        "donut": "doughnut",
        "dounut": "doughnut",
        "donat": "doughnut",
        "doughtnut": "doughnut",
        "pie": "pie",
        "line": "line",
        "area": "area",
        "bar": "bar",
        "horizontal": "bar",
        "horizantal": "bar",
        "column": "column",
        "collum": "column",
        "colum": "column",
        "coloumn": "column",
        "vertical": "column",
    }

    target_chart = plan.get("target_chart")
    new_chart = None

    parts = re.split(r"\b(?:in)?to\b", p, maxsplit=1)
    if len(parts) == 2:
        before_to, after_to = parts[0], parts[1]
        for kw, ctype in chart_aliases.items():
            if kw in after_to:
                new_chart = ctype
                break
        if not target_chart:
            for kw, ctype in chart_aliases.items():
                if kw in before_to:
                    target_chart = ctype
                    break

    if not new_chart:
        plan_charts = plan.get("chart_types") or []
        if plan_charts:
            new_chart = plan_charts[0]
        elif plan.get("chart_type"):
            new_chart = plan["chart_type"]
        else:
            for kw, ctype in chart_aliases.items():
                if kw in p:
                    new_chart = ctype
                    break

    return (new_chart or "column"), target_chart


def _extract_additional_cf_rules(prompt: str, headers: list[str], existing_cols: set[str]) -> list[dict]:
    """Extracts secondary conditional formatting rules when multiple rules are chained in one prompt."""
    extra_rules = []
    clauses = re.split(r"\b(?:and|also|then|,)\b", prompt or "", flags=re.IGNORECASE)
    for clause in clauses:
        c_low = clause.strip().lower()
        if not c_low:
            continue
        matched_hdr = None
        for h in sorted(headers, key=len, reverse=True):
            if re.search(rf"(?<![A-Za-z0-9_]){re.escape(h.lower())}(?![A-Za-z0-9_])", c_low):
                matched_hdr = h
                break
        if not matched_hdr or matched_hdr.lower() in existing_cols:
            continue

        color_m = re.search(
            r"\b(light\s+red|soft\s+red|red|light\s+green|soft\s+green|green|light\s+blue|deep\s+blue|dark\s+blue|blue|yellow|orange)\b",
            c_low,
        )
        color_val = color_m.group(1) if color_m else "green"

        if "data bar" in c_low or "databar" in c_low:
            extra_rules.append({
                "column": matched_hdr,
                "rule_type": "databar",
                "operator": None,
                "value1": None,
                "value2": None,
                "color": color_m.group(1) if color_m else "deep blue",
            })
            existing_cols.add(matched_hdr.lower())
            continue

        if "color scale" in c_low or "colorscale" in c_low:
            extra_rules.append({
                "column": matched_hdr,
                "rule_type": "colorscale",
                "operator": None,
                "value1": None,
                "value2": None,
                "color": color_val,
            })
            existing_cols.add(matched_hdr.lower())
            continue

        op_m = re.search(
            r"\b(below|under|less\s+than|<|above|over|greater\s+than|>|at\s+least|>=|at\s+most|<=|equal\s+to|equals|=)\s*(-?\d+(?:\.\d+)?%?)",
            c_low,
        )
        if op_m:
            op_raw, val1 = op_m.group(1), op_m.group(2)
            if any(k in op_raw for k in ("below", "under", "less", "<")) and "=" not in op_raw:
                op_norm = "less"
            elif "<=" in op_raw or "most" in op_raw:
                op_norm = "less_equal"
            elif ">=" in op_raw or "least" in op_raw:
                op_norm = "greater_equal"
            elif "equal" in op_raw or op_raw == "=":
                op_norm = "equal"
            else:
                op_norm = "greater"

            extra_rules.append({
                "column": matched_hdr,
                "rule_type": "highlight",
                "operator": op_norm,
                "value1": val1,
                "value2": None,
                "color": color_m.group(1) if color_m else ("light red" if op_norm in ("less", "less_equal") else "green"),
            })
            existing_cols.add(matched_hdr.lower())

    return extra_rules


def _wants_full_dashboard(prompt: str) -> bool:
    p = (prompt or "").lower()
    keywords = (
        "dashboard", "chart", "slicer", "pivot",
        "bar ", "column ", "line ", "area ", "pie ", "doughnut", "donut",
    )
    return any(k in p for k in keywords)


def _has_reference_context(prompt: str, ctx: dict) -> bool:
    p = (prompt or "").lower()
    return bool(ctx.get("reference_image_path") or ctx.get("reference_blueprint")) or any(
        k in p for k in ("like ref", "reference", "mirror", "same as ref", "template")
    )


def _build_reference_plan(ctx: dict) -> tuple[list[dict], list[dict], list[str]]:
    """
    Constructs a 5-KPI + 5-chart (column, doughnut, bar, doughnut, column) + multi-slicer
    specification matching the reference bento dashboard layout on the active dataset.
    """
    headers = ctx.get("headers") or []
    hmap = ctx.get("header_map") or {}
    formats = ctx.get("column_formats") or {}
    sheet = ctx.get("data_sheet") or "Sheet1"
    last_row = ctx.get("last_row") or 2

    def _pick(*candidates: str) -> str | None:
        for cand in candidates:
            for h in headers:
                if h.lower() == cand.lower():
                    return h
        for cand in candidates:
            for h in headers:
                if cand.lower() in h.lower():
                    return h
        return None

    id_col = _pick("Student_ID", "Employee_ID", "ID") or headers[0]
    time_col = _pick("Batch_Year", "Year", "Batch", "Enrollment_Date", "Date") or headers[0]
    gender_col = _pick("Gender", "Sex") or headers[min(1, len(headers) - 1)]
    city_col = _pick("Campus_City", "Location", "City", "Region") or headers[min(2, len(headers) - 1)]
    status_col = _pick("Placement_Status", "Hire_Source", "Status", "Fee_Status") or headers[min(3, len(headers) - 1)]
    dept_col = _pick("Department", "Category", "Division") or headers[min(4, len(headers) - 1)]
    fee_status_col = _pick("Fee_Status")
    cgpa_col = _pick("CGPA", "Score")
    att_col = _pick("Attendance_Rate", "Attendance")
    schol_col = _pick("Scholarship_Grant", "Scholarship")
    net_fee_col = _pick("Net_Fee_Payable", "Annual_Fee")

    kpis = [
        {
            "title": "Total Students",
            "formula": f"=COUNTA({sheet}!{hmap[id_col]}2:{hmap[id_col]}{last_row})",
            "number_format": "#,##0",
            "accent_color": "navy",
        }
    ]
    if cgpa_col:
        kpis.append({
            "title": f"Average {cgpa_col}",
            "formula": f"=AVERAGE({sheet}!{hmap[cgpa_col]}2:{hmap[cgpa_col]}{last_row})",
            "number_format": "0.00",
            "accent_color": "teal",
        })
    if att_col:
        kpis.append({
            "title": "Average Attendance",
            "formula": f"=AVERAGE({sheet}!{hmap[att_col]}2:{hmap[att_col]}{last_row})",
            "number_format": "0.0%",
            "accent_color": "blue",
        })
    if schol_col:
        curr = (formats.get(schol_col) or {}).get("currency") or ""
        kpis.append({
            "title": f"Total {schol_col.replace('_', ' ')}",
            "formula": f"=SUM({sheet}!{hmap[schol_col]}2:{hmap[schol_col]}{last_row})",
            "number_format": f"{curr}#,##0",
            "accent_color": "green",
        })
    if net_fee_col:
        curr = (formats.get(net_fee_col) or {}).get("currency") or ""
        kpis.append({
            "title": f"Total {net_fee_col.replace('_', ' ')}",
            "formula": f"=SUM({sheet}!{hmap[net_fee_col]}2:{hmap[net_fee_col]}{last_row})",
            "number_format": f"{curr}#,##0",
            "accent_color": "amber",
        })

    pivots = [
        {
            "title": f"Students by {time_col}",
            "row_fields": [time_col],
            "value_fields": [{"field": id_col, "agg": "count"}],
            "chart_type": "column",
        },
        {
            "title": f"Students by {gender_col}",
            "row_fields": [gender_col],
            "value_fields": [{"field": id_col, "agg": "count"}],
            "chart_type": "doughnut",
        },
        {
            "title": f"Students by {city_col}",
            "row_fields": [city_col],
            "value_fields": [{"field": id_col, "agg": "count"}],
            "chart_type": "bar",
        },
        {
            "title": f"Students by {status_col}",
            "row_fields": [status_col],
            "value_fields": [{"field": id_col, "agg": "count"}],
            "chart_type": "doughnut",
        },
        {
            "title": f"Students by {dept_col}",
            "row_fields": [dept_col],
            "value_fields": [{"field": id_col, "agg": "count"}],
            "chart_type": "column",
        },
    ]

    slicers = [c for c in (gender_col, city_col, dept_col, time_col, fee_status_col, status_col) if c]
    unique_slicers = list(dict.fromkeys(slicers))[:6]
    return kpis[:5], pivots, unique_slicers


def _build_fallback_pivots(ctx: dict) -> list[dict]:
    """Builds schema-valid PivotSpecs from ctx headers/sample_row if Gemini omits dashboard_pivots."""
    headers = ctx.get("headers") or []
    sample = ctx.get("sample_row") or {}
    if not headers:
        return []

    numeric_cols = []
    cat_cols = []
    for h in headers:
        val = str(sample.get(h, "")).strip()
        h_low = h.lower()
        cleaned_num = val.replace(",", "").replace("$", "").replace("₹", "").strip()
        try:
            float(cleaned_num)
            if not any(k in h_low for k in ("phone", "id", "code", "zip", "pin")):
                numeric_cols.append(h)
                continue
        except ValueError:
            pass

        if any(k in h_low for k in ("id", "name", "email", "phone", "date", "time", "address")):
            continue
        if "@" in val or re.search(r"\d{4}", val):
            continue
        cat_cols.append(h)

    if not cat_cols:
        cat_cols = [headers[0]]

    val_field = {"field": numeric_cols[-1], "agg": "sum"} if numeric_cols else {"field": headers[0], "agg": "count"}
    pivots = [
        {
            "title": f"{val_field['field']} by {cat_cols[0]}",
            "row_fields": [cat_cols[0]],
            "value_fields": [val_field],
            "chart_type": "bar" if len(cat_cols) > 1 else "column",
        }
    ]
    if len(cat_cols) > 1:
        pivots.append({
            "title": f"Count by {cat_cols[1]}",
            "row_fields": [cat_cols[1]],
            "value_fields": [{"field": headers[0], "agg": "count"}],
            "chart_type": "doughnut",
        })
    return pivots


def handle_prompt(
    prompt: str,
    history: list[dict] | None = None,
    reference_file: str | None = None,
) -> str:
    try:
        # Direct Undo command (via Ctrl+Z or typing "undo")
        if re.fullmatch(r"\s*(?:undo|ctrl\s*\+?\s*z|revert(?:\s+last)?)\s*", prompt or "", flags=re.IGNORECASE):
            _, msg, _ = excel_engine.undo_last_action()
            return msg

        api_key = load_api_key()
        if not api_key:
            return "API Key missing. Click the 'Key' button at the top right to save your Gemini key."

        ctx = excel_engine.get_workbook_context(reference_file=reference_file)
        if not ctx["headers"]:
            return "No data table with Row 1 headers found in this workbook."

        ctx["chat_history"] = history or []
        create_new = _wants_new_sheet(prompt)
        open_sheet_name = ctx["current_active_sheet"]

        # Fast in-place dashboard edits on the currently open live sheet (snapshot saved first)
        if _is_slicer_only_edit(prompt, ctx):
            mentioned = _extract_mentioned_headers(prompt, ctx["headers"])
            if mentioned:
                excel_engine.push_undo_snapshot(prompt[:60])
                msg = excel_engine.add_slicers(
                    slicer_fields=mentioned,
                    target_sheet_name=open_sheet_name,
                    source_sheet_name=ctx["data_sheet"],
                )
                return f"Updated live sheet '{open_sheet_name}'.\n{msg}"

        if _is_chart_type_edit(prompt, ctx):
            excel_engine.push_undo_snapshot(prompt[:60])
            new_chart, target_chart = _parse_chart_edit_intent(prompt, {})
            msg = excel_engine.update_charts(
                chart_type=new_chart,
                target_chart=target_chart,
                target_sheet_name=open_sheet_name,
            )
            return f"Updated live sheet '{open_sheet_name}'.\n{msg}"

        effective_prompt = build_contextual_prompt(prompt, history)
        plan = ai_client.get_ai_plan(api_key, effective_prompt, ctx)
        action = plan.get("action")

        # Save a pre-action snapshot before any spreadsheet/dashboard mutation
        if action and action != "chat":
            excel_engine.push_undo_snapshot(prompt[:60])

        # Handle explicit or AI-routed in-place slicer / chart updates on the live open sheet
        if action == "add_slicers" or _is_slicer_only_edit(prompt, ctx):
            slicers = (
                plan.get("slicer_fields")
                or plan.get("shared_slicers")
                or _extract_mentioned_headers(prompt, ctx["headers"])
            )
            if not slicers:
                return "No valid column headers were found to create slicers."
            msg = excel_engine.add_slicers(
                slicer_fields=slicers,
                target_sheet_name=open_sheet_name,
                source_sheet_name=ctx["data_sheet"],
            )
            return f"{plan.get('reply', 'Added slicer(s).')}\n{msg}"

        if action == "update_charts" or _is_chart_type_edit(prompt, ctx):
            new_chart, target_chart = _parse_chart_edit_intent(prompt, plan)
            msg = excel_engine.update_charts(
                chart_type=new_chart,
                target_chart=target_chart,
                target_sheet_name=open_sheet_name,
            )
            return f"{plan.get('reply', 'Updated chart.')}\n{msg}"

        # Ensure full dashboard and reference-template requests include all charts, KPIs, and slicers
        is_ref_req = _has_reference_context(prompt, ctx)
        if action in ("create_dashboard", "create_kpi_cards", "create_pivot") and (_wants_full_dashboard(prompt) or is_ref_req):
            if not plan.get("dashboard_pivots") and plan.get("row_fields") and plan.get("value_fields"):
                charts = plan.get("chart_types") or []
                plan["dashboard_pivots"] = [{
                    "title": f"{plan['value_fields'][0]['field']} by {plan['row_fields'][0]}",
                    "row_fields": plan["row_fields"],
                    "value_fields": plan["value_fields"],
                    "chart_type": charts[0] if charts else "column",
                }]

            if is_ref_req and len(plan.get("dashboard_pivots") or []) < 4:
                ref_kpis, ref_pivots, ref_slicers = _build_reference_plan(ctx)
                plan["dashboard_pivots"] = ref_pivots
                if len(plan.get("kpi_cards") or []) < 4:
                    plan["kpi_cards"] = ref_kpis
                if not plan.get("shared_slicers"):
                    plan["shared_slicers"] = ref_slicers
                plan["dashboard_template"] = "reference"
                action = "create_dashboard"
            elif action in ("create_dashboard", "create_kpi_cards") and _wants_full_dashboard(prompt):
                if not plan.get("shared_slicers") and plan.get("slicer_fields"):
                    plan["shared_slicers"] = plan["slicer_fields"]

                if not plan.get("dashboard_pivots"):
                    plan["dashboard_pivots"] = _build_fallback_pivots(ctx)

                if is_ref_req:
                    plan["dashboard_template"] = "reference"

                action = "create_dashboard"

        if action == "add_columns":
            cols = plan.get("columns_to_add") or []
            if not cols:
                return "No columns were specified in the plan."
            sheet = plan.get("target_sheet_name") or ctx["data_sheet"]
            details = excel_engine.add_calculated_columns(sheet, cols)
            return f"{plan['reply']}\nAdded on {sheet}: " + ", ".join(details)

        if action == "add_row":
            entries = plan.get("row_to_add") or []
            if not entries:
                return "No row values were specified in the plan."
            sheet = plan.get("target_sheet_name") or ctx["data_sheet"]
            loc = excel_engine.add_row(sheet, entries)
            return f"{plan['reply']}\nAdded {loc}"

        if action == "add_formula":
            loc = excel_engine.add_summary_formula(
                sheet_name=plan.get("target_sheet_name") or ctx["data_sheet"],
                label=plan.get("formula_label") or "Result",
                formula=plan.get("formula") or "",
                target_cell=plan.get("target_cell"),
            )
            return f"{plan['reply']}\nWritten to {loc} (Formula: {plan.get('formula')})"

        if action == "delete_columns":
            cols = plan.get("columns_to_delete") or []
            if not cols:
                return "No columns were specified to delete."
            sheet = plan.get("target_sheet_name") or ctx["data_sheet"]
            removed = excel_engine.delete_columns(sheet, cols)
            if not removed:
                return f"Could not find matching columns ({', '.join(cols)}) on {sheet}."
            return f"{plan['reply']}\nDeleted column(s) on {sheet}: {', '.join(removed)}"

        if action == "delete_rows":
            rows = plan.get("rows_to_delete") or []
            if not rows:
                return "No row numbers were specified to delete."
            sheet = plan.get("target_sheet_name") or ctx["data_sheet"]
            removed = excel_engine.delete_rows(sheet, rows)
            return f"{plan['reply']}\nDeleted row(s) on {sheet}: {', '.join(map(str, removed))}"

        if action == "delete_sheets":
            sheets = plan.get("sheets_to_delete") or []
            if not sheets:
                return "No sheets were specified to delete."
            removed = excel_engine.delete_sheets(sheets)
            if not removed:
                return "Could not delete the requested sheet (not found or it is the only sheet left)."
            return f"{plan['reply']}\nDeleted sheet(s): {', '.join(removed)}"

        if action == "conditional_format":
            sheet = plan.get("target_sheet_name") or ctx["data_sheet"]
            rules = list(plan.get("cf_rules") or [])
            if not rules:
                rules.append({
                    "column": plan.get("cf_column") or "",
                    "rule_type": plan.get("cf_rule_type") or "highlight",
                    "operator": plan.get("cf_operator"),
                    "value1": plan.get("cf_value1"),
                    "value2": plan.get("cf_value2"),
                    "color": plan.get("cf_color") or "green",
                })
            seen_cols = {(r.get("column") or "").strip().lower() for r in rules if r.get("column")}
            rules.extend(_extract_additional_cf_rules(prompt, ctx["headers"], seen_cols))

            msgs = []
            for r in rules:
                msgs.append(
                    excel_engine.apply_conditional_formatting(
                        sheet_name=sheet,
                        column=r.get("column") or "",
                        rule_type=r.get("rule_type") or "highlight",
                        operator=r.get("operator"),
                        value1=r.get("value1"),
                        value2=r.get("value2"),
                        color=r.get("color") or "green",
                    )
                )
            return f"{plan['reply']}\n" + "\n".join(msgs)

        if action == "sort_filter":
            msg = excel_engine.sort_and_filter(
                sheet_name=plan.get("target_sheet_name") or ctx["data_sheet"],
                sort_column=plan.get("sort_column"),
                sort_order=plan.get("sort_order") or "asc",
                filter_column=plan.get("filter_column"),
                filter_values=plan.get("filter_values") or None,
                clear_filters=bool(plan.get("clear_filters")),
            )
            return f"{plan['reply']}\n{msg}"

        if action == "create_kpi_cards":
            cards = plan.get("kpi_cards") or []
            if not cards:
                return "No KPI cards were specified in the plan."
            sheet_name = excel_engine.create_kpi_cards(
                source_sheet_name=ctx["data_sheet"],
                target_sheet_name=plan.get("target_sheet_name") if create_new else open_sheet_name,
                cards=cards,
                columns_per_row=plan.get("kpi_columns_per_row") or 4,
                title=plan.get("dashboard_title"),
                subtitle=plan.get("dashboard_subtitle"),
                create_new_sheet=create_new,
            )
            verb = "Created new sheet with" if create_new else "Added"
            return f"{plan['reply']}\n{verb} {len(cards)} live-formula KPI card(s) on {sheet_name}"

        if action == "create_dashboard":
            pivots = plan.get("dashboard_pivots") or []
            cards = plan.get("kpi_cards") or []
            if not pivots and cards:
                sheet_name = excel_engine.create_kpi_cards(
                    source_sheet_name=ctx["data_sheet"],
                    target_sheet_name=plan.get("target_sheet_name") if create_new else open_sheet_name,
                    cards=cards,
                    columns_per_row=plan.get("kpi_columns_per_row") or 4,
                    title=plan.get("dashboard_title"),
                    subtitle=plan.get("dashboard_subtitle"),
                    create_new_sheet=create_new,
                )
                verb = "Created new sheet with" if create_new else "Added"
                return f"{plan['reply']}\n{verb} {len(cards)} live-formula KPI card(s) on {sheet_name}"
            if not pivots:
                return "No pivot sections were specified for the dashboard."
            sheet_name = excel_engine.create_dashboard(
                source_sheet_name=ctx["data_sheet"],
                dashboard_name=plan.get("target_sheet_name") if create_new else open_sheet_name,
                pivots=pivots,
                shared_slicers=plan.get("shared_slicers") or None,
                kpi_cards=cards or None,
                kpi_columns_per_row=plan.get("kpi_columns_per_row") or 4,
                dashboard_title=plan.get("dashboard_title"),
                dashboard_subtitle=plan.get("dashboard_subtitle"),
                dashboard_template=plan.get("dashboard_template") or "executive",
                create_new_sheet=create_new,
            )
            verb = "Created new" if create_new else "Updated live sheet with"
            return f"{plan['reply']}\n{verb} {plan.get('dashboard_template', 'executive').title()} Dashboard: {sheet_name}"

        if action == "create_pivot":
            if create_new:
                mode = "new"
            elif (plan.get("output_mode") or "").strip().lower() in ("edit", "update", "replace", "inplace", "in_place", "modify"):
                mode = "edit"
            else:
                mode = "existing"

            sheet_name = excel_engine.create_pivot_and_chart(
                source_sheet_name=ctx["data_sheet"],
                target_sheet_name=plan.get("target_sheet_name") if create_new else open_sheet_name,
                row_fields=plan.get("row_fields") or [],
                value_fields=plan.get("value_fields") or [],
                filter_fields=plan.get("filter_fields") or None,
                slicer_fields=plan.get("slicer_fields") or None,
                chart_types=plan.get("chart_types") or None,
                output_mode=mode,
                current_active_sheet=open_sheet_name,
            )
            verb = {"edit": "Updated sheet", "existing": "Added to live sheet"}.get(mode, "Created new sheet")
            return f"{plan['reply']}\n{verb}: {sheet_name} (from {ctx['data_sheet']})"

        return plan.get("reply", "Done.")
    except Exception as e:
        return f"Error: {e}"


class BridgeHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path == "/health":
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"ok")
        elif self.path == "/undo-status":
            payload = json.dumps({"can_undo": excel_engine.has_undo()}).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        if self.path == "/ask":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            reply = handle_prompt(
                body.get("prompt", ""),
                body.get("history") or [],
                body.get("reference_file") or None,
            )
            payload = json.dumps({
                "reply": reply,
                "can_undo": excel_engine.has_undo(),
            }).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
        elif self.path == "/undo":
            ok, msg, can_undo = excel_engine.undo_last_action()
            payload = json.dumps({
                "ok": ok,
                "reply": msg,
                "can_undo": can_undo,
            }).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
        else:
            self.send_response(404)
            self.end_headers()

    def log_message(self, format, *args):
        pass


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--server":
        ThreadingHTTPServer(("127.0.0.1", 5055), BridgeHandler).serve_forever()
    elif len(sys.argv) > 1:
        print(handle_prompt(" ".join(sys.argv[1:])))
    else:
        print("Usage: python cli_bridge.py \"your prompt\" OR python cli_bridge.py --server")