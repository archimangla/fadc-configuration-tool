from flask import Flask, render_template, request, send_file
from openpyxl import Workbook
import io
from logic import calculate, calculate_cubicles

app = Flask(__name__)

@app.route("/", methods=["GET", "POST"])
def index():
    result = None
    error = None

    if request.method == "POST":
        dp = int(request.form["dp"])
        ts = int(request.form["ts"])
        application = request.form["application"]
        evaluators = int(request.form["evaluators"])

        temp_bgt = 1
        cubicles = calculate_cubicles(dp, ts, temp_bgt)

        max_evaluators = 4 * cubicles

        if evaluators > max_evaluators:
            error = f"Maximum {max_evaluators} evaluators allowed for {cubicles} cubicle(s)."
        else:
            result = calculate(dp, ts, application, evaluators)
            app.config["LAST_RESULT"] = result

    return render_template(
        "index.html",
        result=result,
        error=error,
        show_actions=(result is not None)
    )

@app.route("/export-excel", methods=["POST"])
def export_excel():
    result = app.config.get("LAST_RESULT")
    if not result:
        return "No data to export", 400

    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Border, Side, Alignment
    import io

    wb = Workbook()
    ws = wb.active
    ws.title = "FAdC BOM"

    evaluators = result["Evaluators"]
    totals = result["Summary"]["Totals"]
    cubicles = result["Summary"]["Cubicles Required"]

    thick = Border(right=Side(style="thick"))
    center = Alignment(horizontal="center", vertical="center")

    total_evals = len(evaluators)

    # cubicle headers
    ws.cell(row=1, column=1, value="Components")
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)

    col = 2
    for c in range(1, cubicles + 1):
        start = (c - 1) * 4
        remaining = total_evals - start
        if remaining <= 0:
            break

        span = min(4, remaining)
        ws.merge_cells(
            start_row=1,
            start_column=col,
            end_row=1,
            end_column=col + span - 1
        )
        cell = ws.cell(row=1, column=col, value=f"Cubicle {c}")
        cell.alignment = center

        col += span

    ws.cell(row=1, column=col, value="Total")
    ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)

    # evaluators
    col = 2
    for i, ev in enumerate(evaluators, start=1):
        cell = ws.cell(row=2, column=col, value=f"Eval{ev['Evaluator']}")
        cell.alignment = center

        if i % 4 == 0:
            cell.border = thick

        col += 1

    # datarows
    rows = [
        ("DP", "DP"),
        ("TS", "TS"),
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

    r = 3
    for label, key in rows:
        ws.cell(row=r, column=1, value=label)

        col = 2
        for i, ev in enumerate(evaluators, start=1):
            value = ev[key] if key in ev else ev["Config"][key]
            cell = ws.cell(row=r, column=col, value=value)

            if i % 4 == 0:
                cell.border = thick

            col += 1

        ws.cell(row=r, column=col, value=totals[key])
        r += 1

    # colwidth
    ws.column_dimensions["A"].width = 18
    for c in range(2, col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12

    # save
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        download_name="FAdC_BOM.xlsx",
        as_attachment=True
    )

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)
