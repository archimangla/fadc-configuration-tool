import math

def ceil_div(a, b):
    return (a + b - 1) // b

def _split_evaluator(ev):
    dp = max(0, int(ev.get("dp", 0)))
    ts = max(0, int(ev.get("ts", 0)))
    name = ev.get("name", "Evaluator")

    chunks = max(ceil_div(dp, 40), ceil_div(ts, 40), 1)
    if chunks == 1:
        return [{"name": name, "dp": dp, "ts": ts}], None

    splits = []
    dp_remaining = dp
    ts_remaining = ts
    for i in range(chunks):
        dp_part = min(40, dp_remaining)
        ts_part = min(40, ts_remaining)
        dp_remaining -= dp_part
        ts_remaining -= ts_part
        splits.append({"name": f"{name} (Part {i+1})", "dp": dp_part, "ts": ts_part})

    warning = (
        f"{name} exceeded 40 DP/TS and was split into {chunks} evaluators "
        f"to fit cubicle limits."
    )
    return splits, warning


def calculate_import(evaluators, application, corporate_panel=0, bgt_format="10dp_10ts"):
    application = application.strip().upper().replace(" ", "").replace("-", "")

    warnings = []
    expanded = []
    for ev in evaluators:
        parts, warn = _split_evaluator(ev)
        expanded.extend(parts)
        if warn:
            warnings.append(warn)

    if not expanded:
        return {"error": "No evaluators found in the import."}, warnings

    evaluator_results = []
    total_config = {
        "EXB4": 0, "EXB2": 0, "EXB1": 0,
        "PWR8": 0, "PWR4": 0, "PWR0": 0,
        "COM": 0
    }

    cubicle_totals = []
    current_cub = {"dp": 0, "ts": 0, "count": 0}
    cubicle_index = 0

    def start_new_cubicle():
        nonlocal current_cub, cubicle_index
        cubicle_index += 1
        current_cub = {"dp": 0, "ts": 0, "count": 0}
        cubicle_totals.append(current_cub)

    start_new_cubicle()

    for idx, ev in enumerate(expanded):
        dp_val = ev["dp"]
        ts_val = ev["ts"]

        if (
            current_cub["count"] >= 4
            or current_cub["dp"] + dp_val > 40
            or current_cub["ts"] + ts_val > 40
        ):
            start_new_cubicle()

        current_cub["dp"] += dp_val
        current_cub["ts"] += ts_val
        current_cub["count"] += 1
        cubicle = cubicle_index

        io = ceil_div(ts_val, 2)

        exb4 = 0
        exb2 = 0
        exb1 = 0

        if application in ["ABS", "ABSOLUTE", "IBH"]:
            exb4 = io // 4
            rem_io = io % 4
            if 1 <= rem_io <= 2:
                exb2 = 1
            elif rem_io == 3:
                exb4 += 1
        elif application in ["YARD", "STATION"]:
            exb2 = io // 2
            if io % 2 == 1:
                exb1 = 1

        pwr8 = dp_val // 8
        rem_dp = dp_val % 8
        pwr4 = 1 if 1 <= rem_dp <= 4 else 0
        pwr0 = 0

        psc = pwr8 + pwr4 + pwr0
        com = 1
        
        # Calculate BGT for this evaluator
        if bgt_format == "4dp_4ts":
            bgt_dp_capacity = 4
            bgt_ts_capacity = 4
        else:
            bgt_dp_capacity = 10
            bgt_ts_capacity = 10
        
        eval_bgt_for_dp = ceil_div(dp_val, bgt_dp_capacity) if dp_val > 0 else 0
        eval_bgt_for_ts = ceil_div(ts_val, bgt_ts_capacity) if ts_val > 0 else 0
        eval_bgt = max(eval_bgt_for_dp, eval_bgt_for_ts)

        config = {
            "EXB4": exb4,
            "EXB2": exb2,
            "EXB1": exb1,
            "PWR8": pwr8,
            "PWR4": pwr4,
            "PWR0": pwr0,
            "COM": com
        }

        for k in total_config:
            total_config[k] += config[k]

        evaluator_results.append({
            "Evaluator": idx + 1,
            "EvaluatorName": ev.get("name", f"Evaluator-{idx+1}"),
            "Cubicle": cubicle,
            "DP": dp_val,
            "TS": ts_val,
            "BGT": eval_bgt,
            "IO": io,
            "PSC": psc,
            "Config": config
        })

    total_dp = sum(e["DP"] for e in evaluator_results)
    total_ts = sum(e["TS"] for e in evaluator_results)
    cubicles = len(cubicle_totals)
    
    # Calculate BGT based on format
    if bgt_format == "4dp_4ts":
        bgt_dp_capacity = 4
        bgt_ts_capacity = 4
    else:  # default to 10dp_10ts
        bgt_dp_capacity = 10
        bgt_ts_capacity = 10
    
    bgt_for_dp = ceil_div(total_dp, bgt_dp_capacity)
    bgt_for_ts = ceil_div(total_ts, bgt_ts_capacity)
    bgt_required = max(bgt_for_dp, bgt_for_ts)

    summary = {
        "Total DP": total_dp,
        "Total TS": total_ts,
        "BGT": bgt_required,
        "Cubicles Required": cubicles,
        "Switch": cubicles * 2,
        "FDS": ceil_div(total_dp, 100),
        "Reset Box": total_ts,
        "Corporate Panel": 0 if application in ["YARD", "STATION"] else corporate_panel,
        "Cubicle Totals": {
            "DP": [c["dp"] for c in cubicle_totals],
            "TS": [c["ts"] for c in cubicle_totals],
        },
        "Totals": {
            "IO": sum(e["IO"] for e in evaluator_results),
            "PSC": sum(e["PSC"] for e in evaluator_results),
            "EXB4": total_config["EXB4"],
            "EXB2": total_config["EXB2"],
            "EXB1": total_config["EXB1"],
            "PWR8": total_config["PWR8"],
            "PWR4": total_config["PWR4"],
            "PWR0": total_config["PWR0"],
            "COM": total_config["COM"]
        }
    }

    return {
        "Evaluators": evaluator_results,
        "Summary": summary
    }, warnings
