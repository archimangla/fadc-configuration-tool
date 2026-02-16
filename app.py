from flask import Flask, render_template, request, send_file, abort, redirect, url_for
from datetime import datetime
import csv
import io
import zipfile
from openpyxl import load_workbook
from logic import calculate
from logic_import import calculate_import

app = Flask(__name__)

@app.route("/", methods=["GET", "POST"])
def index():
    try:
        result = None
        error = None
        inputs = None

        if request.method == "POST":
            dp = int(request.form["dp"])
            ts = int(request.form["ts"])
            application = request.form["application"]
            evaluators = int(request.form["evaluators"])
            corporate_panel = 0

            result = calculate(dp, ts, application, evaluators, corporate_panel)
            inputs = {
                "dp": dp,
                "ts": ts,
                "application": application,
                "evaluators": evaluators,
                "corporate_panel": corporate_panel,
            }

            if "error" in result:
                error = result["error"]
                result = None

        return render_template(
            "index.html",
            result=result,
            error=error,
            inputs=inputs,
            warnings=None
        )

    except Exception as e:
        return f"App error: {str(e)}", 200

def _parse_excel(file_stream):
    wb = load_workbook(file_stream, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))

    header_row_idx = None
    for i, row in enumerate(rows):
        if row and any(isinstance(v, str) and "Evaluator" in v for v in row if v):
            header_row_idx = i
            break
    if header_row_idx is None or header_row_idx + 1 >= len(rows):
        return None, "Could not find evaluator header row."

    header_row = rows[header_row_idx]
    label_row = rows[header_row_idx + 1]

    try:
        location_idx = next(
            i for i, v in enumerate(label_row) if isinstance(v, str) and v.strip().lower() == "location"
        )
    except StopIteration:
        return None, "Could not find Location column."

    evaluator_cols = []
    for i, v in enumerate(header_row):
        if isinstance(v, str) and v.strip().lower().startswith("total"):
            break
        if isinstance(v, str) and v.strip().lower().startswith("evaluator"):
            evaluator_cols.append((i, i + 1))

    if not evaluator_cols:
        return None, "No evaluator columns found."

    evaluator_names = []
    evaluator_totals = []
    for i, v in enumerate(header_row):
        if isinstance(v, str) and v.strip().lower().startswith("total"):
            break
        if isinstance(v, str) and v.strip().lower().startswith("evaluator"):
            evaluator_names.append(v.strip())
            evaluator_totals.append({"name": v.strip(), "dp": 0, "ts": 0})
    data_start = header_row_idx + 2

    locations = []
    for row in rows[data_start:]:
        if not row or len(row) <= location_idx:
            break
        location = row[location_idx]
        if location is None or str(location).strip() == "":
            break
        if isinstance(location, str) and location.strip().lower().startswith("total"):
            break

        location_evaluators = []
        for idx, (dp_col, ts_col) in enumerate(evaluator_cols):
            dp_val = row[dp_col] if dp_col < len(row) else 0
            ts_val = row[ts_col] if ts_col < len(row) else 0
            try:
                evaluator_totals[idx]["dp"] += int(dp_val or 0)
            except (TypeError, ValueError):
                return None, f"Invalid DP value at {location}."
            try:
                evaluator_totals[idx]["ts"] += int(ts_val or 0)
            except (TypeError, ValueError):
                return None, f"Invalid TS value at {location}."
            location_evaluators.append({
                "name": evaluator_totals[idx]["name"],
                "dp": int(dp_val or 0),
                "ts": int(ts_val or 0),
            })

        locations.append({
            "name": str(location).strip(),
            "evaluators": location_evaluators,
        })

    return {
        "evaluators": evaluator_totals,
        "dp": sum(e["dp"] for e in evaluator_totals),
        "ts": sum(e["ts"] for e in evaluator_totals),
        "locations": locations,
    }, None


def _parse_export_form():
    dp = int(request.form["dp"])
    ts = int(request.form["ts"])
    application = request.form["application"]
    evaluators = int(request.form["evaluators"])
    corporate_panel = 0
    bgt_format = request.form.get("bgt_format", "10dp_10ts")
    return dp, ts, application, evaluators, corporate_panel, bgt_format


def _parse_import_export_form():
    application = request.form["application"]
    corporate_panel = 0
    location_name = request.form.get("location_name") or "Location"
    evaluators = int(request.form["evaluators"])
    bgt_format = request.form.get("bgt_format", "10dp_10ts")

    evaluator_rows = []
    for i in range(1, evaluators + 1):
        name = request.form.get(f"ev_name_{i}") or f"Evaluator-{i}"
        ev_dp = int(request.form.get(f"ev_dp_{i}") or 0)
        ev_ts = int(request.form.get(f"ev_ts_{i}") or 0)
        evaluator_rows.append({"name": name, "dp": ev_dp, "ts": ev_ts})

    return evaluator_rows, application, corporate_panel, location_name, bgt_format


def _parse_import_export_all_form():
    application = request.form["application"]
    corporate_panel = 0
    sensor_mode = request.form.get("sensor_mode", "single")
    locations = int(request.form["locations"])
    bgt_format = request.form.get("bgt_format", "10dp_10ts")

    all_locations = []
    for loc_index in range(1, locations + 1):
        location_name = request.form.get(f"loc_name_{loc_index}") or f"Location-{loc_index}"
        evaluators = int(request.form.get(f"loc_{loc_index}_evaluators") or 0)
        evaluator_rows = []
        for ev_index in range(1, evaluators + 1):
            name = request.form.get(f"loc_{loc_index}_ev_name_{ev_index}") or f"Evaluator-{ev_index}"
            ev_dp = int(request.form.get(f"loc_{loc_index}_ev_dp_{ev_index}") or 0)
            ev_ts = int(request.form.get(f"loc_{loc_index}_ev_ts_{ev_index}") or 0)
            evaluator_rows.append({"name": name, "dp": ev_dp, "ts": ev_ts})
        all_locations.append({
            "name": location_name,
            "evaluators": evaluator_rows,
        })

    return all_locations, application, corporate_panel, sensor_mode, bgt_format


def _sensor_split(total_dp, application, sensor_mode):
    app = application.strip().upper().replace(" ", "").replace("-", "")
    mode = (sensor_mode or "single").strip().lower()

    if app in ["ABS", "ABSOLUTE", "IBH"]:
        if mode == "dual":
            p48, p98, p148 = 50, 50, 0
        else:
            p48, p98, p148 = 100, 0, 0
    else:
        if mode == "dual":
            p48, p98, p148 = 75, 15, 10
        else:
            p48, p98, p148 = 50, 30, 20

    s48 = int(total_dp * p48 / 100)
    s98 = int(total_dp * p98 / 100)
    s148 = total_dp - s48 - s98
    return {"s48": s48, "s98": s98, "s148": s148}


def _cubicle_values(summary, cubicles, key):
    if isinstance(summary, dict) and "Cubicle Totals" in summary:
        totals = summary["Cubicle Totals"].get(key)
        if totals and len(totals) >= cubicles:
            return totals[:cubicles]
    total = summary[f"Total {key}"]
    values = []
    for c in range(1, cubicles + 1):
        val = total - (c - 1) * 40
        values.append(40 if val > 40 else (0 if val < 0 else val))
    return values


def _build_tables(result):
    evaluators = result["Evaluators"]
    summary = result["Summary"]
    cubicles = summary["Cubicles Required"]

    cubicle_counts = {c: 0 for c in range(1, cubicles + 1)}
    for ev in evaluators:
        cubicle_counts[ev["Cubicle"]] += 1

    header_row_1 = ["Components"]
    for c in range(1, cubicles + 1):
        header_row_1.extend([f"Cubicle {c}"] * cubicle_counts[c])
    header_row_1.append("Total")

    header_row_2 = [""]
    for ev in evaluators:
        header_row_2.append(f"Eval {ev['Evaluator']}")
    header_row_2.append("")

    main_rows = [header_row_1, header_row_2]

    infra_labels = ["Sensor", "BSI", "AEB", "TLJB", "Deflector", "SRC"]
    for label in infra_labels:
        row = [label] + [ev["DP"] for ev in evaluators] + [summary["Total DP"]]
        main_rows.append(row)

    main_rows.append(["Switch"] + [""] * len(evaluators) + [summary["Switch"]])
    main_rows.append(["FDS"] + [""] * len(evaluators) + [summary["FDS"]])
    main_rows.append(["Reset Box"] + [""] * len(evaluators) + [summary["Total TS"]])

    if summary.get("Corporate Panel"):
        main_rows.append(
            ["Corporate Panel"] + [""] * len(evaluators) + [summary["Corporate Panel"]]
        )

    config_rows = [
        ("IO", "IO"),
        ("PSC", "PSC"),
        ("BP-EXB-4", "EXB4"),
        ("BP-EXB-2", "EXB2"),
        ("BP-EXB-1", "EXB1"),
        ("BP-PWR-8", "PWR8"),
        ("BP-PWR-4", "PWR4"),
        ("BP-PWR-0", "PWR0"),
        ("COM", "COM"),
    ]
    for label, key in config_rows:
        if key == "IO":
            values = [ev["IO"] for ev in evaluators]
        elif key == "PSC":
            values = [ev["PSC"] for ev in evaluators]
        else:
            values = [ev["Config"][key] for ev in evaluators]
        row = [label] + values + [summary["Totals"][key]]
        main_rows.append(row)

    cubicle_header = [""] + [f"Cubicle {c}" for c in range(1, cubicles + 1)]
    cubicle_dp_row = ["DP"] + _cubicle_values(summary, cubicles, "DP")
    cubicle_ts_row = ["TS"] + _cubicle_values(summary, cubicles, "TS")
    cubicle_rows = [cubicle_header, cubicle_dp_row, cubicle_ts_row]

    return main_rows, cubicle_rows


@app.route("/export/xlsx", methods=["POST"])
def export_xlsx():
    from openpyxl import Workbook
    from openpyxl.styles import Font

    dp, ts, application, evaluators, corporate_panel, bgt_format = _parse_export_form()
    result = calculate(dp, ts, application, evaluators, corporate_panel, bgt_format)
    if "error" in result:
        return abort(400, result["error"])

    main_rows, cubicle_rows = _build_tables(result)

    wb = Workbook()
    ws_main = wb.active
    ws_main.title = "Configuration"

    for row in main_rows:
        ws_main.append(row)

    bold_font = Font(bold=True)
    for cell in ws_main[1]:
        cell.font = bold_font
    for cell in ws_main[2]:
        cell.font = bold_font
    ws_main.freeze_panes = "A3"

    ws_cub = wb.create_sheet(title="Cubicle DP-TS")
    for row in cubicle_rows:
        ws_cub.append(row)
    for cell in ws_cub[1]:
        cell.font = bold_font

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    ts_label = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"fadc_configuration_{ts_label}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/export/csv", methods=["POST"])
def export_csv():
    dp, ts, application, evaluators, corporate_panel, bgt_format = _parse_export_form()
    result = calculate(dp, ts, application, evaluators, corporate_panel, bgt_format)
    if "error" in result:
        return abort(400, result["error"])

    main_rows, cubicle_rows = _build_tables(result)

    def rows_to_csv_bytes(rows):
        text_io = io.StringIO()
        writer = csv.writer(text_io)
        writer.writerows(rows)
        return text_io.getvalue().encode("utf-8")

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("configuration.csv", rows_to_csv_bytes(main_rows))
        zf.writestr("cubicle_dp_ts.csv", rows_to_csv_bytes(cubicle_rows))

    zip_buffer.seek(0)
    ts_label = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"fadc_configuration_{ts_label}.zip"

    return send_file(
        zip_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype="application/zip",
    )


@app.route("/export/import/xlsx", methods=["POST"])
def export_import_xlsx():
    from openpyxl import Workbook
    from openpyxl.styles import Font

    evaluator_rows, application, corporate_panel, location_name, bgt_format = _parse_import_export_form()
    result, warnings = calculate_import(evaluator_rows, application, corporate_panel, bgt_format)
    if "error" in result:
        return abort(400, result["error"])

    main_rows, cubicle_rows = _build_tables(result)

    wb = Workbook()
    ws_main = wb.active
    ws_main.title = "Configuration"

    for row in main_rows:
        ws_main.append(row)

    bold_font = Font(bold=True)
    for cell in ws_main[1]:
        cell.font = bold_font
    for cell in ws_main[2]:
        cell.font = bold_font
    ws_main.freeze_panes = "A3"

    ws_cub = wb.create_sheet(title="Cubicle DP-TS")
    for row in cubicle_rows:
        ws_cub.append(row)
    for cell in ws_cub[1]:
        cell.font = bold_font

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    ts_label = datetime.now().strftime("%Y%m%d_%H%M")
    safe_loc = "".join(c for c in location_name if c.isalnum() or c in ("-", "_")).strip() or "location"
    filename = f"fadc_{safe_loc}_{ts_label}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/export/import/csv", methods=["POST"])
def export_import_csv():
    evaluator_rows, application, corporate_panel, location_name, bgt_format = _parse_import_export_form()
    result, warnings = calculate_import(evaluator_rows, application, corporate_panel, bgt_format)
    if "error" in result:
        return abort(400, result["error"])

    main_rows, cubicle_rows = _build_tables(result)

    def rows_to_csv_bytes(rows):
        text_io = io.StringIO()
        writer = csv.writer(text_io)
        writer.writerows(rows)
        return text_io.getvalue().encode("utf-8")

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("configuration.csv", rows_to_csv_bytes(main_rows))
        zf.writestr("cubicle_dp_ts.csv", rows_to_csv_bytes(cubicle_rows))

    zip_buffer.seek(0)
    ts_label = datetime.now().strftime("%Y%m%d_%H%M")
    safe_loc = "".join(c for c in location_name if c.isalnum() or c in ("-", "_")).strip() or "location"
    filename = f"fadc_{safe_loc}_{ts_label}.zip"

    return send_file(
        zip_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype="application/zip",
    )


@app.route("/export/import/xlsx/all", methods=["POST"])
def export_import_xlsx_all():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    all_locations, application, corporate_panel, sensor_mode, bgt_format = _parse_import_export_all_form()
    if not all_locations:
        return abort(400, "No locations found.")

    location_results = []
    for loc in all_locations:
        result, warnings = calculate_import(loc["evaluators"], application, corporate_panel, bgt_format)
        if "error" in result:
            return abort(400, result["error"])
        location_results.append({
            "name": loc["name"],
            "result": result,
        })

    agg = {
        "total_dp": sum(item["result"]["Summary"]["Total DP"] for item in location_results),
        "total_ts": sum(item["result"]["Summary"]["Total TS"] for item in location_results),
        "bgt": sum(item["result"]["Summary"]["BGT"] for item in location_results),
        "cubicles": sum(item["result"]["Summary"]["Cubicles Required"] for item in location_results),
        "switch": sum(item["result"]["Summary"]["Switch"] for item in location_results),
        "fds": sum(item["result"]["Summary"]["FDS"] for item in location_results),
        "eval_count": sum(len(item["result"]["Evaluators"]) for item in location_results),
        "totals": {
            "IO": sum(item["result"]["Summary"]["Totals"]["IO"] for item in location_results),
            "PSC": sum(item["result"]["Summary"]["Totals"]["PSC"] for item in location_results),
            "EXB4": sum(item["result"]["Summary"]["Totals"]["EXB4"] for item in location_results),
            "EXB2": sum(item["result"]["Summary"]["Totals"]["EXB2"] for item in location_results),
            "EXB1": sum(item["result"]["Summary"]["Totals"]["EXB1"] for item in location_results),
            "PWR8": sum(item["result"]["Summary"]["Totals"]["PWR8"] for item in location_results),
            "PWR4": sum(item["result"]["Summary"]["Totals"]["PWR4"] for item in location_results),
            "PWR0": sum(item["result"]["Summary"]["Totals"]["PWR0"] for item in location_results),
            "COM": sum(item["result"]["Summary"]["Totals"]["COM"] for item in location_results),
        },
    }
    sensor_split = _sensor_split(agg["total_dp"], application, sensor_mode)

    wb = Workbook()
    ws = wb.active
    ws.title = "BOM"

    bold_font = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="E7E7E7")
    section_fill_blue = PatternFill("solid", fgColor="BDD7EE")
    section_fill_light = PatternFill("solid", fgColor="DDEBF7")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def apply_style(cell, bold=False, fill=None):
        if bold:
            cell.font = bold_font
        if fill:
            cell.fill = fill
        cell.alignment = center
        cell.border = border

    # Build evaluator column layout
    loc_headers = []
    cubicle_headers = []
    eval_headers = []
    loc_spans = []
    cubicle_spans = []
    loc_start_idx = []
    col_cursor = 4  # Columns: A section, B Column1, C Description

    for loc in location_results:
        result = loc["result"]
        evaluators = result["Evaluators"]
        loc_start_idx.append(col_cursor)
        loc_headers.append((col_cursor, col_cursor + len(evaluators) - 1, loc["name"]))
        # cubicle headers
        cubicle_counts = {}
        for ev in evaluators:
            cubicle_counts[ev["Cubicle"]] = cubicle_counts.get(ev["Cubicle"], 0) + 1
        for c in sorted(cubicle_counts.keys()):
            span = cubicle_counts[c]
            cubicle_headers.append((col_cursor, col_cursor + span - 1, f"Cubicle {c}"))
            col_cursor += span
        # evaluator headers in order
        for ev in evaluators:
            eval_headers.append(f"Eval {ev['Evaluator']}")

    main_qty_col = col_cursor
    spare_col = col_cursor + 1
    total_col = col_cursor + 2

    # Row 1: Location headers
    row = 1
    ws.cell(row, 1, "")
    ws.cell(row, 2, "Column1")
    ws.cell(row, 3, "Description")
    for start, end, name in loc_headers:
        ws.merge_cells(start_row=row, start_column=start, end_row=row, end_column=end)
        ws.cell(row, start, name)
    ws.cell(row, main_qty_col, "Main Qty")
    ws.cell(row, spare_col, "Spare")
    ws.cell(row, total_col, "Total")
    for col in range(1, total_col + 1):
        apply_style(ws.cell(row, col), bold=True, fill=header_fill)

    # Row 2: Cubicle headers
    row = 2
    ws.cell(row, 1, "")
    ws.cell(row, 2, "")
    ws.cell(row, 3, "")
    for start, end, name in cubicle_headers:
        ws.merge_cells(start_row=row, start_column=start, end_row=row, end_column=end)
        ws.cell(row, start, name)
        apply_style(ws.cell(row, start), bold=True, fill=header_fill)
        for c in range(start, end + 1):
            apply_style(ws.cell(row, c), bold=True, fill=header_fill)
    for col in (1, 2, 3, main_qty_col, spare_col, total_col):
        apply_style(ws.cell(row, col), bold=True, fill=header_fill)

    # Row 3: Evaluator headers
    row = 3
    ws.cell(row, 1, "")
    ws.cell(row, 2, "")
    ws.cell(row, 3, "")
    col = 4
    for label in eval_headers:
        ws.cell(row, col, label)
        apply_style(ws.cell(row, col), bold=True, fill=header_fill)
        col += 1
    for col in (1, 2, 3, main_qty_col, spare_col, total_col):
        apply_style(ws.cell(row, col), bold=True, fill=header_fill)

    def row_cells(section_label=None):
        nonlocal row
        row += 1
        if section_label:
            ws.cell(row, 1, section_label)
        return row

    def fill_row(row_idx, col1, desc, values, main_qty="", spare="", total="", row_fill=None):
        ws.cell(row_idx, 2, col1)
        ws.cell(row_idx, 3, desc)
        col = 4
        for v in values:
            ws.cell(row_idx, col, v)
            col += 1
        ws.cell(row_idx, main_qty_col, main_qty)
        ws.cell(row_idx, spare_col, spare)
        ws.cell(row_idx, total_col, total)
        for c in range(1, total_col + 1):
            apply_style(ws.cell(row_idx, c), fill=row_fill)

    # Precompute per-location evaluator lists
    loc_evals = [item["result"]["Evaluators"] for item in location_results]

    # Outdoor section rows
    outdoor_start = row + 1
    row_cells("Outdoor")
    fill_row(row, "L", "SK140-011RSR180GS05BBIKM12-22GS02,IN4.8m",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=sensor_split["s48"], spare="", total=sensor_split["s48"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "SK140-011RSR180GS05BBIKM12-22GS02,IN9.8m",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=sensor_split["s98"], spare="", total=sensor_split["s98"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "SK140-011,RSR180GS05,BBIK M12-22,IN14.8m",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=sensor_split["s148"], spare="", total=sensor_split["s148"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Track lead junction box TLJB-01",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=agg["total_dp"], spare="", total=agg["total_dp"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Frauscher Rail Deflector FRD001 GS02 60kg",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=agg["total_dp"], spare="", total=agg["total_dp"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Strain relief clamp SRC- IN make",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=agg["total_dp"], spare="", total=agg["total_dp"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Line Verification Box LVB-01",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)

    ws.merge_cells(start_row=outdoor_start, start_column=1, end_row=row, end_column=1)
    for r in range(outdoor_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_blue)

    # Indoor section
    indoor_start = row + 1
    row_cells("Indoor")
    fill_row(row, "L", "Overvoltage protection BSI004 GS01 CC !",
             [ev["DP"] for evals in loc_evals for ev in evals],
             main_qty=agg["total_dp"], spare="", total=agg["total_dp"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Board rack BGT07 84TE",
             [ev["BGT"] for evals in loc_evals for ev in evals],
             main_qty=agg["bgt"], spare="", total=agg["bgt"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-PWR-0",
             [ev["Config"]["PWR0"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["PWR0"], spare="", total=agg["totals"]["PWR0"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-PWR-4",
             [ev["Config"]["PWR4"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["PWR4"], spare="", total=agg["totals"]["PWR4"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-PWR-8",
             [ev["Config"]["PWR8"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["PWR8"], spare="", total=agg["totals"]["PWR8"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-EXB101-1",
             [ev["Config"]["EXB1"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["EXB1"], spare="", total=agg["totals"]["EXB1"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-EXB101-2",
             [ev["Config"]["EXB2"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["EXB2"], spare="", total=agg["totals"]["EXB2"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane BP-EXB101-4",
             [ev["Config"]["EXB4"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["EXB4"], spare="", total=agg["totals"]["EXB4"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Extension Board IO-EXB",
             [ev["IO"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["IO"], spare="", total=agg["totals"]["IO"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Backplane connector",
             [ev["IO"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["IO"], spare="", total=agg["totals"]["IO"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Power supply and Fuse Board PSC",
             [ev["PSC"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["PSC"], spare="", total=agg["totals"]["PSC"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Communication Board COM-AdC101 GS02",
             [ev["Config"]["COM"] for evals in loc_evals for ev in evals],
             main_qty=agg["totals"]["COM"], spare="", total=agg["totals"]["COM"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Evaluation board AEB101 GS09",
             [1 for evals in loc_evals for ev in evals],
             main_qty=agg["eval_count"], spare="", total=agg["eval_count"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "FDS102 GS01 for FAdC",
             ["" for evals in loc_evals for ev in evals],
             main_qty=agg["fds"], spare="", total=agg["fds"], row_fill=section_fill_light)

    ws.merge_cells(start_row=indoor_start, start_column=1, end_row=row, end_column=1)
    for r in range(indoor_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_light)

    # Cubical section
    cub_start = row + 1
    row_cells("Cubical")
    fill_row(row, "L", "Axle counter cubicle FAR-002 with glass door and fan- 35 U Cubicle",
             ["" for evals in loc_evals for ev in evals],
             main_qty=agg["cubicles"], spare="", total=agg["cubicles"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Axle counter cubicle - 20U (Half cubicle) FAR-004",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Axle counter cubicle FAR-007 wall mount 15UH , IP-50",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Wiring and Spares Materials",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)

    ws.merge_cells(start_row=cub_start, start_column=1, end_row=row, end_column=1)
    for r in range(cub_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_blue)

    # Reset section
    reset_start = row + 1
    row_cells("Reset")
    fill_row(row, "L", "Reset box RSTBOXV01",
             [ev["TS"] for evals in loc_evals for ev in evals],
             main_qty=agg["total_ts"], spare="", total=agg["total_ts"], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Reset cubicle GS02 with name plate and serial number plate",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Co-operation reset panel GS02",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)

    ws.merge_cells(start_row=reset_start, start_column=1, end_row=row, end_column=1)
    for r in range(reset_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_light)

    # Switch section
    switch_start = row + 1
    row_cells("Switch")
    fill_row(row, "L", "Etherwan L3 Managed Switch Part ref: Etherwan/EX73934E-0VB",
             ["" for evals in loc_evals for ev in evals],
             main_qty=agg["switch"], spare="", total=agg["switch"], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Etherwan L2 Managed switch",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Etherwan SFP",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Phoenix Modem TC Extender 6004 ETH-2S",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Surge arrester module DEHN , BXT ML4 BE 180 for DDW-225",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Surge arrester module DEHN , DG S 275 for DDW-225",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)
    row_cells()
    fill_row(row, "L", "Base Part + Rail Adapters + Protective Conductor Terminal",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)

    ws.merge_cells(start_row=switch_start, start_column=1, end_row=row, end_column=1)
    for r in range(switch_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_blue)

    # Misc section
    misc_start = row + 1
    row_cells("Misc.")
    fill_row(row, "L", "Surge Protector 24V DC",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "ON Delay Timer (External)( EAPL MAKE)",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "RESET Relay OEN",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Patch Cables (average for 0.5m to 2m) (Straight)",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)
    row_cells()
    fill_row(row, "L", "Rack-mounted fan 24 V (DC) for 482.6 mm (19\") air throughput 320-480 m3/h",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_light)

    ws.merge_cells(start_row=misc_start, start_column=1, end_row=row, end_column=1)
    for r in range(misc_start, row + 1):
        apply_style(ws.cell(r, 1), bold=True, fill=section_fill_light)

    # Tools section
    tools_start = row + 1
    row_cells("Tools")
    fill_row(row, "L", "Mainline Toolkit+ASD101+Multimeter Fluke",
             ["" for evals in loc_evals for ev in evals], row_fill=section_fill_blue)

    ws.merge_cells(start_row=tools_start, start_column=1, end_row=row, end_column=1)
    apply_style(ws.cell(tools_start, 1), bold=True, fill=section_fill_blue)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    ts_label = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"fadc_all_locations_{ts_label}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/import", methods=["POST"])
def import_excel():
    if "excel_file" not in request.files:
        return render_template("index.html", result=None, error="No file uploaded.", inputs=None)

    file = request.files["excel_file"]
    if not file.filename.lower().endswith(".xlsx"):
        return render_template("index.html", result=None, error="Please upload a .xlsx file.", inputs=None)

    parsed, error = _parse_excel(file)
    if error:
        return render_template("index.html", result=None, error=error, inputs=None)

    return render_template("import.html", parsed=parsed, error=None)


@app.route("/import/confirm", methods=["POST"])
def import_confirm():
    dp = int(request.form["dp"])
    ts = int(request.form["ts"])
    evaluators = int(request.form["evaluators"])
    locations = int(request.form["locations"])
    application = request.form["application"]
    sensor_mode = request.form.get("sensor_mode", "single")
    bgt_format = request.form.get("bgt_format", "10dp_10ts")
    corporate_panel = 0

    location_results = []
    for loc_index in range(1, locations + 1):
        loc_name = request.form.get(f"loc_name_{loc_index}") or f"Loc-{loc_index}"
        evaluator_rows = []
        for ev_index in range(1, evaluators + 1):
            name = request.form.get(f"loc_{loc_index}_ev_name_{ev_index}") or f"Evaluator-{ev_index}"
            ev_dp = int(request.form.get(f"loc_{loc_index}_ev_dp_{ev_index}") or 0)
            ev_ts = int(request.form.get(f"loc_{loc_index}_ev_ts_{ev_index}") or 0)
            evaluator_rows.append({"name": name, "dp": ev_dp, "ts": ev_ts})

        result, warnings = calculate_import(evaluator_rows, application, corporate_panel, bgt_format)
        if "error" in result:
            return render_template("import.html", parsed=None, error=result["error"])

        location_results.append({
            "name": loc_name,
            "result": result,
            "warnings": warnings,
        })

    agg = {
        "total_dp": sum(item["result"]["Summary"]["Total DP"] for item in location_results),
        "total_ts": sum(item["result"]["Summary"]["Total TS"] for item in location_results),
        "bgt": sum(item["result"]["Summary"]["BGT"] for item in location_results),
        "cubicles": sum(item["result"]["Summary"]["Cubicles Required"] for item in location_results),
        "switch": sum(item["result"]["Summary"]["Switch"] for item in location_results),
        "fds": sum(item["result"]["Summary"]["FDS"] for item in location_results),
        "eval_count": sum(len(item["result"]["Evaluators"]) for item in location_results),
        "totals": {
            "IO": sum(item["result"]["Summary"]["Totals"]["IO"] for item in location_results),
            "PSC": sum(item["result"]["Summary"]["Totals"]["PSC"] for item in location_results),
            "EXB4": sum(item["result"]["Summary"]["Totals"]["EXB4"] for item in location_results),
            "EXB2": sum(item["result"]["Summary"]["Totals"]["EXB2"] for item in location_results),
            "EXB1": sum(item["result"]["Summary"]["Totals"]["EXB1"] for item in location_results),
            "PWR8": sum(item["result"]["Summary"]["Totals"]["PWR8"] for item in location_results),
            "PWR4": sum(item["result"]["Summary"]["Totals"]["PWR4"] for item in location_results),
            "PWR0": sum(item["result"]["Summary"]["Totals"]["PWR0"] for item in location_results),
            "COM": sum(item["result"]["Summary"]["Totals"]["COM"] for item in location_results),
        },
    }

    return render_template(
        "import_results.html",
        location_results=location_results,
        application=application,
        corporate_panel=corporate_panel,
        totals={"dp": dp, "ts": ts},
        agg=agg,
        sensor_mode=sensor_mode,
        sensor_split=_sensor_split(agg["total_dp"], application, sensor_mode),
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)