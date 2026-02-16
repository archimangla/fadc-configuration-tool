import math

def ceil_div(a, b):
    return (a + b - 1) // b


def calculate(dp, ts, application, evaluators, corporate_panel=0, bgt_format="10dp_10ts"):

    application = application.strip().upper().replace(" ", "").replace("-", "")
    
    # Calculate BGT based on format
    if bgt_format == "4dp_4ts":
        bgt_dp_capacity = 4
        bgt_ts_capacity = 4
    else:  # default to 10dp_10ts
        bgt_dp_capacity = 10
        bgt_ts_capacity = 10
    
    bgt_for_dp = ceil_div(dp, bgt_dp_capacity)
    bgt_for_ts = ceil_div(ts, bgt_ts_capacity)
    bgt_required = max(bgt_for_dp, bgt_for_ts)

    # cubicle calculation
    cubicles = max(
        ceil_div(dp, 40),
        ceil_div(ts, 40)
    )

    if evaluators < cubicles:
        return {"error": f"Minimum {cubicles} evaluators required."}

    # eval distribution
    base_eval = evaluators // cubicles
    extra_eval = evaluators % cubicles

    cubicle_eval_distribution = []
    for i in range(cubicles):
        count = base_eval
        if i < extra_eval:
            count += 1
        cubicle_eval_distribution.append(count)

    # sequential fill
    dp_remaining = max(0, dp)
    ts_remaining = max(0, ts)

    evaluator_results = []
    eval_number = 1

    total_config = {
        "EXB4": 0, "EXB2": 0, "EXB1": 0,
        "PWR8": 0, "PWR4": 0, "PWR0": 0,
        "COM": 0
    }

    for cub_index in range(cubicles):

        # safe allocation
        dp_in_cub = min(40, dp_remaining) if dp_remaining > 0 else 0
        ts_in_cub = min(40, ts_remaining) if ts_remaining > 0 else 0

        dp_remaining -= dp_in_cub
        ts_remaining -= ts_in_cub

        evals = cubicle_eval_distribution[cub_index]

        # Safety guard (should never be zero, but engineering tools must not assume)
        if evals <= 0:
            continue

        dp_per = dp_in_cub // evals
        dp_extra = dp_in_cub % evals

        ts_per = ts_in_cub // evals
        ts_extra = ts_in_cub % evals

        for e in range(evals):

            dp_val = dp_per + (1 if e < dp_extra else 0)
            ts_val = ts_per + (1 if e < ts_extra else 0)

            # config

            # io
            io = ceil_div(ts_val, 2)

            # bp-exb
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

            # bp-pwr
            pwr8 = dp_val // 8
            rem_dp = dp_val % 8
            pwr4 = 1 if 1 <= rem_dp <= 4 else 0
            pwr0 = 0

            # psc
            psc = pwr8 + pwr4 + pwr0

            # com
            com = 1
            
            # Calculate BGT for this evaluator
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
                "Evaluator": eval_number,
                "Cubicle": cub_index + 1,
                "DP": dp_val,
                "TS": ts_val,
                "BGT": eval_bgt,
                "IO": io,
                "PSC": psc,
                "Config": config
            })

            eval_number += 1

    summary = {
        "Total DP": dp,
        "Total TS": ts,
        "BGT": bgt_required,
        "Cubicles Required": cubicles,
        "Switch": cubicles * 2,
        "FDS": ceil_div(dp, 100),
        "Reset Box": ts,
        "Corporate Panel": 0 if application in ["YARD", "STATION"] else corporate_panel,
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
    }
