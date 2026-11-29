"""
Golf-Sport Deep-Dive Analytics & Excel Solver Cross-Check Generator
Run in the same folder as golf_sport_master.py.
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pandas as pd
import pulp

from golf_sport_master import (
    PLANTS, MONTHS, COMPONENTS, SETS, BOM,
    LABOR_TIME, PACK_TIME, AD_CASH,
    LABOR_CAP, PACK_CAP, ASM_TIME, ASM_CAP,
    AD_BUDGET_CAP, GRAPHITE_CAP_LB, GRAPHITE_LB_PER_SHAFT,
    DEMAND_COMP, DEMAND_SET, COST_COMP, COST_SET_TOTAL, COST_SET_INC,
    REV_COMP, REV_SET, COST_MULT, HOLD_RATE, BASE_RESOURCES,
    solve_golf_sport, analyze_resource_sensitivity,
)


def print_missing_m2_sensitivity(base):
    print("=" * 80)
    print("1. REMAINING MONTH-2 SENSITIVITY ROWS (GLENDALE M2 & TUCSON M2)")
    print("=" * 80)
    targets = [
        "Labor_Glendale_M2", "Packing_Glendale_M2", "Assembly_Glendale_M2",
        "Labor_Tucson_M2", "Packing_Tucson_M2", "Assembly_Tucson_M2",
    ]
    rows = []
    for cname in targets:
        info = analyze_resource_sensitivity(base, cname)
        rows.append({
            "Resource": cname,
            "Base_RHS": info["Base_RHS"],
            "Used": round(info["Used"], 2),
            "Slack": round(info["Slack"], 2),
            "Status": info["Status"],
            "Shadow_min": round(info["Shadow_Right"], 6),
            "Shadow_hr": round(info["Shadow_Per_Hr_or_Unit"], 4),
            "Allow_Dec_min": round(info["Allow_Dec"], 2),
            "Allow_Inc_min": round(info["Allow_Inc"], 2) if info["Allow_Inc"] < 1e9 else "inf",
            "Allow_Inc_hr": round(info["Allow_Inc_Hr_or_Unit"], 4) if info["Allow_Inc"] < 1e9 else "inf",
            "Degenerate": info["Degenerate"],
        })
    print(pd.DataFrame(rows).to_string(index=False))


def print_how_extra_hours_are_used(base):
    print("\n" + "=" * 80)
    print("2. HOW EXTRA CAPACITY IS USED (END OF TIER 1 FOR EACH BINDING BOTTLENECK)")
    print("=" * 80)
    binding = [
        "Packing_Chandler_M1", "Labor_Glendale_M1", "Packing_Tucson_M1",
        "Packing_Chandler_M2", "Labor_Glendale_M2", "Packing_Tucson_M2",
    ]
    for cname in binding:
        info = analyze_resource_sensitivity(base, cname)
        inc = info["Allow_Inc"]
        b0 = info["Base_RHS"]
        # Probe just before breakpoint to see exact Tier-1 activity changes
        res_end = solve_golf_sport(rhs_overrides={cname: b0 + inc - 0.1})
        print(f"\n>>> {cname}: +{inc:.2f} min (+{inc/60:.2f} hr) @ ${info['Shadow_Per_Hr_or_Unit']:.2f}/hr")
        print(f"    Profit Gain across Tier 1: +${res_end['obj'] - base['obj']:,.2f}")
        changes = []
        for (p, s, t), val in res_end["S_s"].items():
            diff = val - base["S_s"][p, s, t]
            if abs(diff) > 0.05:
                changes.append(f"Sell {p} {s} M{t}: {base['S_s'][p,s,t]:.2f} -> {val:.2f} ({diff:+.2f})")
        for (p, c, t), val in res_end["S_c"].items():
            diff = val - base["S_c"][p, c, t]
            if abs(diff) > 0.05:
                changes.append(f"Sell {p} {c} M{t}: {base['S_c'][p,c,t]:.2f} -> {val:.2f} ({diff:+.2f})")
        for ch in changes:
            print(f"    - {ch}")
        # Check which other resource becomes newly binding at breakpoint
        newly_tight = []
        for rname, (rb0, _, _) in BASE_RESOURCES.items():
            if rname == cname:
                continue
            if (rb0 - base["usage"][rname]) > 1.0 and (rb0 - res_end["usage"][rname]) < 5.0:
                newly_tight.append(f"{rname} (slack -> {rb0 - res_end['usage'][rname]:.2f})")
        if newly_tight:
            print(f"    * Breakpoint Triggered By Resource: {', '.join(newly_tight)}")
        else:
            print("    * Breakpoint Triggered By: Product demand bound (min/max cap hit)")


def print_pure_ip_comparison(base):
    print("\n" + "=" * 80)
    print("3. PURE INTEGER PROGRAM (BRANCH-AND-BOUND) VS LP RELAXATION COMPARISON")
    print("=" * 80)
    ip = solve_golf_sport(integer=True)
    print(f"LP Profit: ${base['obj']:,.4f} | IP Profit: ${ip['obj']:,.4f} | Gap: ${base['obj']-ip['obj']:.4f}")
    rows = []
    for p in PLANTS:
        for s in SETS:
            for t in MONTHS:
                v_lp = base["A"][p, s, t]
                v_ip = ip["A"][p, s, t]
                if v_lp > 0.01 or v_ip > 0.01:
                    rows.append({
                        "Plant": p, "Set": s, "Month": t,
                        "LP_Sets": round(v_lp, 4), "IP_Sets": int(round(v_ip)),
                    })
    print("\nActive Sets (LP vs Pure IP):")
    print(pd.DataFrame(rows).to_string(index=False))

    c_rows = []
    for p in PLANTS:
        for c in COMPONENTS:
            for t in MONTHS:
                v_lp = base["S_c"][p, c, t]
                v_ip = ip["S_c"][p, c, t]
                if abs(v_lp - v_ip) > 0.01:
                    c_rows.append({
                        "Plant": p, "Component": c, "Month": t,
                        "LP_Sell": round(v_lp, 4), "IP_Sell": int(round(v_ip)),
                    })
    print("\nStandalone Component Sales Differing Between LP and Pure IP:")
    if c_rows:
        print(pd.DataFrame(c_rows).to_string(index=False))
    else:
        print("  None — all standalone component sales are already integer in the LP!")


def print_marketing_deepdive(base):
    print("\n" + "=" * 80)
    print("4. MARKETING (+50% MAX DEMAND) — CURRENT CAPACITY & STEADY-STATE EXPANSION")
    print("=" * 80)
    mkt_curr = solve_golf_sport(demand_max_mult=1.5, unlimited_resources=False)
    print("A) Product Sales Shifts Under CURRENT Capacities (+50% Max Demand):")
    for p in PLANTS:
        for c in COMPONENTS:
            for t in MONTHS:
                d = mkt_curr["S_c"][p, c, t] - base["S_c"][p, c, t]
                if abs(d) > 0.05:
                    print(f"   {p:8s} {c:16s} M{t}: {base['S_c'][p,c,t]:7.2f} -> {mkt_curr['S_c'][p,c,t]:7.2f} ({d:+8.2f})")
        for s in SETS:
            for t in MONTHS:
                d = mkt_curr["S_s"][p, s, t] - base["S_s"][p, s, t]
                if abs(d) > 0.05:
                    print(f"   {p:8s} {s:19s} M{t}: {base['S_s'][p,s,t]:7.2f} -> {mkt_curr['S_s'][p,s,t]:7.2f} ({d:+8.2f})")

    # Steady-State Expansion: solve each month independently (no M1 infinite-factory arbitrage)
    print("\nB) Realistic STEADY-STATE Expansion (Each Month Produces Its Own Profitable +50% Demand):")
    # Check unit profit of every product in M1 and M2 to see which products are profitable at max demand
    tot_rev, tot_prod_asm, tot_ad = 0.0, 0.0, 0.0
    req_usage = {k: 0.0 for k in BASE_RESOURCES}
    for t in MONTHS:
        for p in PLANTS:
            # Standalone components
            for c in COMPONENTS:
                unit_net = REV_COMP[p][c] - COST_MULT[t] * COST_COMP[p][c] - AD_CASH[p][c]
                qty = DEMAND_COMP[p][c][1] * 1.5 if unit_net > 0 else DEMAND_COMP[p][c][0]
                tot_rev += REV_COMP[p][c] * qty
                tot_prod_asm += COST_MULT[t] * COST_COMP[p][c] * qty
                tot_ad += AD_CASH[p][c] * qty
                req_usage[f"Labor_{p}_M{t}"] += LABOR_TIME[p][c] * qty
                req_usage[f"Packing_{p}_M{t}"] += PACK_TIME[p][c] * qty
                req_usage[f"AdCash_M{t}"] += AD_CASH[p][c] * qty
                if c == "Graphite_Shaft":
                    req_usage[f"Graphite_M{t}"] += GRAPHITE_LB_PER_SHAFT * qty
            # Club sets
            for s in SETS:
                comp_ad = sum(BOM[s][c] * AD_CASH[p][c] for c in BOM[s])
                unit_net = REV_SET[p][s] - COST_MULT[t] * COST_SET_TOTAL[p][s] - comp_ad
                qty = DEMAND_SET[p][s][1] * 1.5 if unit_net > 0 else DEMAND_SET[p][s][0]
                tot_rev += REV_SET[p][s] * qty
                tot_prod_asm += COST_MULT[t] * COST_SET_TOTAL[p][s] * qty
                tot_ad += comp_ad * qty
                req_usage[f"Assembly_{p}_M{t}"] += ASM_TIME[p] * qty
                for c, bq in BOM[s].items():
                    req_usage[f"Labor_{p}_M{t}"] += LABOR_TIME[p][c] * bq * qty
                    req_usage[f"Packing_{p}_M{t}"] += PACK_TIME[p][c] * bq * qty
                    req_usage[f"AdCash_M{t}"] += AD_CASH[p][c] * bq * qty
                    if c == "Graphite_Shaft":
                        req_usage[f"Graphite_M{t}"] += GRAPHITE_LB_PER_SHAFT * bq * qty

    net_ss = tot_rev - tot_prod_asm - tot_ad
    print(f"   Steady-State Net Profit : ${net_ss:,.2f}  (Delta vs Base: +${net_ss - base['obj']:,.2f})")
    print(f"   Steady-State Revenue    : ${tot_rev:,.2f}  (Delta vs Base: +${tot_rev - base['revenue']:,.2f})")
    print(f"   Steady-State Prod+Asm   : ${tot_prod_asm:,.2f}  (Delta vs Base: +${tot_prod_asm - base['prod_asm_cost']:,.2f})")
    print(f"   Steady-State Ad Expense : ${tot_ad:,.2f}  (Delta vs Base: +${tot_ad - base['ad_expense']:,.2f})")
    print("   Monthly Resource Expansion Required (Identical in Month 1 & Month 2):")
    ss_rows = []
    for cname, (b0, unit, hr_mult) in BASE_RESOURCES.items():
        if cname.endswith("_M2"):
            continue
        req = req_usage[cname]
        extra = max(0.0, req - b0)
        ss_rows.append({
            "Resource (Per Month)": cname.replace("_M1", ""),
            "Unit": unit,
            "Current_Cap": b0,
            "Required": round(req, 1),
            "Extra_Needed": round(extra, 1),
            "Extra_Hr_or_Unit": round(extra / hr_mult, 2),
            "Expansion_Factor": f"{req / b0:.2f}x",
        })
    print(pd.DataFrame(ss_rows).to_string(index=False))


def build_excel_solver_workbook():
    """
    Creates a 100% formula-driven Excel workbook with 135 variables in D5:D139
    and 76 constraints in rows 145:220 so Excel Solver runs in 4 entries!
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LP_Solver_Model"

    # Styling
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF")
    var_fill = PatternFill("solid", fgColor="FFF2CC")
    obj_fill = PatternFill("solid", fgColor="D9EAD3")
    bold = Font(bold=True)

    ws["A1"] = "GOLF-SPORT LP MODEL — EXCEL SOLVER CROSS-CHECK WORKBOOK"
    ws["A1"].font = Font(bold=True, size=13, color="1F4E79")
    ws["A2"] = "Objective (Maximize Net Operating Profit Z*):"
    ws["A2"].font = bold
    ws["D2"] = "=SUMPRODUCT(D5:D139,F5:F139)"
    ws["D2"].font = Font(bold=True, size=12)
    ws["D2"].fill = obj_fill
    ws["D2"].number_format = "$#,##0.00"

    headers = ["Variable_Name", "Type", "Lower_Bound", "Value (Changing Cells)", "Upper_Bound", "Obj_Coeff ($)"]
    for col_idx, text in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=text)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center")

    # Build ordered list of all 135 variables (grouping all 54 Sales contiguously in rows 59..112!)
    var_rows = {}  # key -> row number
    r = 5

    # 1) P (30 vars: rows 5..34)
    for p in PLANTS:
        for c in COMPONENTS:
            for t in MONTHS:
                obj_c = -(COST_MULT[t] * COST_COMP[p][c] + AD_CASH[p][c])
                ws.cell(r, 1, f"P_{p}_{c}_M{t}")
                ws.cell(r, 2, "Prod_Comp")
                ws.cell(r, 3, 0.0)
                ws.cell(r, 4, 0.0).fill = var_fill
                ws.cell(r, 6, round(obj_c, 6))
                var_rows[("P", p, c, t)] = r
                r += 1

    # 2) A (24 vars: rows 35..58)
    for p in PLANTS:
        for s in SETS:
            for t in MONTHS:
                obj_c = -(COST_MULT[t] * COST_SET_INC[p][s])
                ws.cell(r, 1, f"A_{p}_{s}_M{t}")
                ws.cell(r, 2, "Asm_Set")
                ws.cell(r, 3, 0.0)
                ws.cell(r, 4, 0.0).fill = var_fill
                ws.cell(r, 6, round(obj_c, 6))
                var_rows[("A", p, s, t)] = r
                r += 1

    # 3) S_c (30 vars: rows 59..88)
    for p in PLANTS:
        for c in COMPONENTS:
            for t in MONTHS:
                lb, ub = DEMAND_COMP[p][c]
                ws.cell(r, 1, f"Sc_{p}_{c}_M{t}")
                ws.cell(r, 2, "Sell_Comp")
                ws.cell(r, 3, float(lb))
                ws.cell(r, 4, 0.0).fill = var_fill
                ws.cell(r, 5, float(ub))
                ws.cell(r, 6, float(REV_COMP[p][c]))
                var_rows[("Sc", p, c, t)] = r
                r += 1

    # 4) S_s (24 vars: rows 89..112)
    for p in PLANTS:
        for s in SETS:
            for t in MONTHS:
                lb, ub = DEMAND_SET[p][s]
                ws.cell(r, 1, f"Ss_{p}_{s}_M{t}")
                ws.cell(r, 2, "Sell_Set")
                ws.cell(r, 3, float(lb))
                ws.cell(r, 4, 0.0).fill = var_fill
                ws.cell(r, 5, float(ub))
                ws.cell(r, 6, float(REV_SET[p][s]))
                var_rows[("Ss", p, s, t)] = r
                r += 1

    # 5) I_c & I_s (27 vars: rows 113..139)
    for p in PLANTS:
        for c in COMPONENTS:
            ws.cell(r, 1, f"Ic_{p}_{c}_M1")
            ws.cell(r, 2, "Inv_Comp")
            ws.cell(r, 3, 0.0)
            ws.cell(r, 4, 0.0).fill = var_fill
            ws.cell(r, 6, round(-HOLD_RATE * COST_COMP[p][c], 6))
            var_rows[("Ic", p, c)] = r
            r += 1
    for p in PLANTS:
        for s in SETS:
            ws.cell(r, 1, f"Is_{p}_{s}_M1")
            ws.cell(r, 2, "Inv_Set")
            ws.cell(r, 3, 0.0)
            ws.cell(r, 4, 0.0).fill = var_fill
            ws.cell(r, 6, round(-HOLD_RATE * COST_SET_TOTAL[p][s], 6))
            var_rows[("Is", p, s)] = r
            r += 1

    # Constraints section starting at row 144 (header) -> rows 145..220 (76 constraints)
    con_hdrs = ["Constraint_Name", "Group", "LHS_Formula", "Sign", "RHS", "Slack"]
    for col_idx, text in enumerate(con_hdrs, 1):
        cell = ws.cell(row=144, column=col_idx, value=text)
        cell.fill = hdr_fill
        cell.font = hdr_font

    cr = 145

    def add_xl_con(name, group, terms, sign, rhs):
        nonlocal cr
        # terms: list of (coeff, var_key)
        expr_parts = []
        for coeff, vkey in terms:
            row_idx = var_rows[vkey]
            expr_parts.append(f"({coeff}*D{row_idx})")
        formula = "=" + "+".join(expr_parts)
        ws.cell(cr, 1, name)
        ws.cell(cr, 2, group)
        ws.cell(cr, 3, formula)
        ws.cell(cr, 4, sign)
        ws.cell(cr, 5, float(rhs))
        ws.cell(cr, 6, f"=E{cr}-C{cr}")
        cr += 1

    # Block A: 22 <= Resource Constraints (rows 145..166)
    for t in MONTHS:
        add_xl_con(
            f"Graphite_M{t}", "Corporate",
            [(GRAPHITE_LB_PER_SHAFT, ("P", p, "Graphite_Shaft", t)) for p in PLANTS],
            "<=", GRAPHITE_CAP_LB,
        )
        add_xl_con(
            f"AdCash_M{t}", "Corporate",
            [(AD_CASH[p][c], ("P", p, c, t)) for p in PLANTS for c in COMPONENTS],
            "<=", AD_BUDGET_CAP,
        )
        for p in PLANTS:
            add_xl_con(
                f"Labor_{p}_M{t}", "Plant",
                [(LABOR_TIME[p][c], ("P", p, c, t)) for c in COMPONENTS],
                "<=", LABOR_CAP[p],
            )
            add_xl_con(
                f"Packing_{p}_M{t}", "Plant",
                [(PACK_TIME[p][c], ("P", p, c, t)) for c in COMPONENTS],
                "<=", PACK_CAP[p],
            )
            add_xl_con(
                f"Assembly_{p}_M{t}", "Plant",
                [(ASM_TIME[p], ("A", p, s, t)) for s in SETS],
                "<=", ASM_CAP[p],
            )

    # Block B: 54 == Balance Constraints (rows 167..220)
    for p in PLANTS:
        for c in COMPONENTS:
            terms_m1 = [(1, ("P", p, c, 1)), (-1, ("Sc", p, c, 1)), (-1, ("Ic", p, c))]
            for s in SETS:
                if c in BOM[s]:
                    terms_m1.append((-BOM[s][c], ("A", p, s, 1)))
            add_xl_con(f"Bal_Comp_{p}_{c}_M1", "BOM_Bal", terms_m1, "=", 0.0)

            terms_m2 = [(1, ("Ic", p, c)), (1, ("P", p, c, 2)), (-1, ("Sc", p, c, 2))]
            for s in SETS:
                if c in BOM[s]:
                    terms_m2.append((-BOM[s][c], ("A", p, s, 2)))
            add_xl_con(f"Bal_Comp_{p}_{c}_M2", "BOM_Bal", terms_m2, "=", 0.0)

    for p in PLANTS:
        for s in SETS:
            add_xl_con(
                f"Bal_Set_{p}_{s}_M1", "Set_Bal",
                [(1, ("A", p, s, 1)), (-1, ("Ss", p, s, 1)), (-1, ("Is", p, s))],
                "=", 0.0,
            )
            add_xl_con(
                f"Bal_Set_{p}_{s}_M2", "Set_Bal",
                [(1, ("Is", p, s)), (1, ("A", p, s, 2)), (-1, ("Ss", p, s, 2))],
                "=", 0.0,
            )

    # Instructions Box in Columns H:J
    ws["H2"] = "EXCEL SOLVER SETUP (4 ENTRIES ONLY)"
    ws["H2"].font = Font(bold=True, size=11, color="1F4E79")
    steps = [
        "1. Go to Data -> Solver (enable Solver Add-in if hidden).",
        "2. Set Objective: $D$2   |   To: Max",
        "3. By Changing Variable Cells: $D$5:$D$139",
        "4. Add ONLY these 4 Constraints:",
        "   (a) $C$145:$C$166 <= $E$145:$E$166   (22 Resource Caps)",
        "   (b) $C$167:$C$220 =  $E$167:$E$220   (54 BOM/Inv Balances)",
        "   (c) $D$59:$D$112  >= $C$59:$C$112    (54 Min Demands)",
        "   (d) $D$59:$D$112  <= $E$59:$E$112    (54 Max Demands)",
        "5. Check 'Make Unconstrained Variables Non-Negative'.",
        "6. Solving Method: Simplex LP -> Click Solve.",
        "7. Select BOTH 'Answer' and 'Sensitivity' Reports -> OK!",
        "8. Verify $D$2 matches Python exactly: $221,659.88",
    ]
    for idx, line in enumerate(steps, 3):
        ws.cell(idx, 8, line)

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["H"].width = 58

    out_path = "outputs/Golf_Sport_Solver_Ready.xlsx"
    wb.save(out_path)
    print(f"\n[SAVED] {out_path} — Ready for 30-second Excel Solver Cross-Check!")


def main():
    os.makedirs("outputs", exist_ok=True)
    base = solve_golf_sport()
    print_missing_m2_sensitivity(base)
    print_how_extra_hours_are_used(base)
    print_pure_ip_comparison(base)
    print_marketing_deepdive(base)
    build_excel_solver_workbook()


if __name__ == "__main__":
    main()