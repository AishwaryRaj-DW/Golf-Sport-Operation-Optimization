"""
OR-I Computer-Based Assignment: Golf-Sport Operations Optimization
Methodology: Multi-Period LP Relaxation (Revised Simplex / Two-Phase),
             Duality & Classical Sensitivity Analysis, Parametric Ranging,
             Scenario Analysis (+50% Demand), and Pure IP (Branch-and-Bound).
Compatible with PuLP 4.x (HiGHS / COIN_CMD) and PuLP 3.x.
"""

import math
import os
import pulp
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# 1. COMPLETE INPUT DATA (VERIFIED AGAINST TABLES 1–7)
# ==============================================================================
PLANTS = ["Chandler", "Glendale", "Tucson"]
MONTHS = [1, 2]

COMPONENTS = [
    "Steel_Shaft",
    "Graphite_Shaft",
    "Iron_Head",
    "Metal_Wood",
    "Titanium_Insert",
]

SETS = [
    "Set_Steel_Metal",
    "Set_Steel_Insert",
    "Set_Graphite_Metal",
    "Set_Graphite_Insert",
]

# Bill of Materials (BOM): Components required per prebuilt set
BOM = {
    "Set_Steel_Metal":     {"Steel_Shaft": 13, "Iron_Head": 10, "Metal_Wood": 3},
    "Set_Steel_Insert":    {"Steel_Shaft": 13, "Iron_Head": 10, "Titanium_Insert": 3},
    "Set_Graphite_Metal":  {"Graphite_Shaft": 13, "Iron_Head": 10, "Metal_Wood": 3},
    "Set_Graphite_Insert": {"Graphite_Shaft": 13, "Iron_Head": 10, "Titanium_Insert": 3},
}

# Tables 1–3: Labor (min/unit), Packing (min/unit), Advertising ($/unit)
LABOR_TIME = {
    "Chandler": {"Steel_Shaft": 1.0, "Graphite_Shaft": 1.5, "Iron_Head": 1.5, "Metal_Wood": 3.0, "Titanium_Insert": 4.0},
    "Glendale": {"Steel_Shaft": 3.5, "Graphite_Shaft": 3.5, "Iron_Head": 4.5, "Metal_Wood": 4.5, "Titanium_Insert": 5.0},
    "Tucson":   {"Steel_Shaft": 3.0, "Graphite_Shaft": 3.5, "Iron_Head": 4.0, "Metal_Wood": 4.5, "Titanium_Insert": 5.5},
}

PACK_TIME = {
    "Chandler": {"Steel_Shaft": 4.0, "Graphite_Shaft": 4.0, "Iron_Head": 5.0, "Metal_Wood": 6.0, "Titanium_Insert": 6.0},
    "Glendale": {"Steel_Shaft": 7.0, "Graphite_Shaft": 7.0, "Iron_Head": 8.0, "Metal_Wood": 9.0, "Titanium_Insert": 7.0},
    "Tucson":   {"Steel_Shaft": 7.5, "Graphite_Shaft": 7.5, "Iron_Head": 8.5, "Metal_Wood": 9.5, "Titanium_Insert": 8.0},
}

AD_CASH = {
    "Chandler": {"Steel_Shaft": 1.0, "Graphite_Shaft": 1.5, "Iron_Head": 1.1, "Metal_Wood": 1.5, "Titanium_Insert": 1.9},
    "Glendale": {"Steel_Shaft": 1.1, "Graphite_Shaft": 1.1, "Iron_Head": 1.1, "Metal_Wood": 1.2, "Titanium_Insert": 1.9},
    "Tucson":   {"Steel_Shaft": 1.3, "Graphite_Shaft": 1.3, "Iron_Head": 1.3, "Metal_Wood": 1.3, "Titanium_Insert": 1.9},
}

# Tables 1–4: Monthly Plant Capacities (minutes) & Assembly Time (min/set)
LABOR_CAP = {"Chandler": 12000.0, "Glendale": 15000.0, "Tucson": 22000.0}
PACK_CAP  = {"Chandler": 20000.0, "Glendale": 40000.0, "Tucson": 35000.0}
ASM_TIME  = {"Chandler": 65.0,    "Glendale": 60.0,    "Tucson": 65.0}
ASM_CAP   = {"Chandler": 5500.0,  "Glendale": 5000.0,  "Tucson": 6000.0}

# Corporate Monthly Caps
AD_BUDGET_CAP = 20000.0   # $/month (no carry-over)
GRAPHITE_CAP_LB = 1000.0  # lbs/month (4 oz = 0.25 lb per graphite shaft => 4,000 shafts/month)
GRAPHITE_LB_PER_SHAFT = 0.25

# Table 5: Monthly Demand [Min, Max]
DEMAND_COMP = {
    "Chandler": {
        "Steel_Shaft": (0, 2000), "Graphite_Shaft": (100, 2000), "Iron_Head": (200, 2000),
        "Metal_Wood": (30, 2000), "Titanium_Insert": (100, 2000),
    },
    "Glendale": {
        "Steel_Shaft": (0, 2000), "Graphite_Shaft": (100, 2000), "Iron_Head": (200, 2000),
        "Metal_Wood": (30, 2000), "Titanium_Insert": (100, 2000),
    },
    "Tucson": {
        "Steel_Shaft": (0, 2000), "Graphite_Shaft": (50, 2000), "Iron_Head": (100, 2000),
        "Metal_Wood": (15, 2000), "Titanium_Insert": (100, 2000),
    },
}

DEMAND_SET = {
    p: {
        "Set_Steel_Metal": (0, 200),
        "Set_Steel_Insert": (0, 100),
        "Set_Graphite_Metal": (0, 300),
        "Set_Graphite_Insert": (0, 400),
    }
    for p in PLANTS
}

# Table 6: Month 1 Unit Costs ($)
COST_COMP = {
    "Chandler": {"Steel_Shaft": 6, "Graphite_Shaft": 19, "Iron_Head": 4, "Metal_Wood": 10, "Titanium_Insert": 26},
    "Glendale": {"Steel_Shaft": 5, "Graphite_Shaft": 18, "Iron_Head": 5, "Metal_Wood": 11, "Titanium_Insert": 24},
    "Tucson":   {"Steel_Shaft": 7, "Graphite_Shaft": 20, "Iron_Head": 5, "Metal_Wood": 12, "Titanium_Insert": 27},
}

COST_SET_TOTAL = {
    "Chandler": {"Set_Steel_Metal": 178, "Set_Steel_Insert": 228, "Set_Graphite_Metal": 350, "Set_Graphite_Insert": 420},
    "Glendale": {"Set_Steel_Metal": 175, "Set_Steel_Insert": 220, "Set_Graphite_Metal": 360, "Set_Graphite_Insert": 435},
    "Tucson":   {"Set_Steel_Metal": 180, "Set_Steel_Insert": 240, "Set_Graphite_Metal": 370, "Set_Graphite_Insert": 450},
}

# Incremental Assembly Cost (Prevents Double-Counting Component Costs)
COST_SET_INC = {
    p: {
        s: COST_SET_TOTAL[p][s] - sum(BOM[s][c] * COST_COMP[p][c] for c in BOM[s])
        for s in SETS
    }
    for p in PLANTS
}

# Table 7: Unit Selling Prices / Revenues ($)
REV_COMP = {
    "Chandler": {"Steel_Shaft": 10, "Graphite_Shaft": 25, "Iron_Head": 8,  "Metal_Wood": 18, "Titanium_Insert": 40},
    "Glendale": {"Steel_Shaft": 10, "Graphite_Shaft": 25, "Iron_Head": 8,  "Metal_Wood": 18, "Titanium_Insert": 40},
    "Tucson":   {"Steel_Shaft": 12, "Graphite_Shaft": 30, "Iron_Head": 10, "Metal_Wood": 22, "Titanium_Insert": 45},
}

REV_SET = {
    "Chandler": {"Set_Steel_Metal": 290, "Set_Steel_Insert": 380, "Set_Graphite_Metal": 560, "Set_Graphite_Insert": 650},
    "Glendale": {"Set_Steel_Metal": 290, "Set_Steel_Insert": 380, "Set_Graphite_Metal": 560, "Set_Graphite_Insert": 650},
    "Tucson":   {"Set_Steel_Metal": 310, "Set_Steel_Insert": 420, "Set_Graphite_Metal": 640, "Set_Graphite_Insert": 720},
}

COST_MULT = {1: 1.00, 2: 1.12}   # +12% cost inflation in Month 2
HOLD_RATE = 0.08                 # 8% of Table 6 base cost for Month 1 ending inventory

# Map of all 22 resource constraint names -> (base RHS, unit label, multiplier to hourly if time)
BASE_RESOURCES = {}
for t in MONTHS:
    BASE_RESOURCES[f"Graphite_M{t}"] = (GRAPHITE_CAP_LB, "lb", 1.0)
    BASE_RESOURCES[f"AdCash_M{t}"]   = (AD_BUDGET_CAP, "$", 1.0)
    for p in PLANTS:
        BASE_RESOURCES[f"Labor_{p}_M{t}"]    = (LABOR_CAP[p], "min", 60.0)
        BASE_RESOURCES[f"Packing_{p}_M{t}"]  = (PACK_CAP[p],  "min", 60.0)
        BASE_RESOURCES[f"Assembly_{p}_M{t}"] = (ASM_CAP[p],   "min", 60.0)


# ==============================================================================
# 2. SOLVER & VERSION-COMPATIBLE MODEL BUILDER
# ==============================================================================
def get_solver():
    avail = pulp.listSolvers(onlyAvailable=True)
    if "HiGHS" in avail:
        return pulp.HiGHS(msg=False), "HiGHS"
    if "HiGHS_CMD" in avail:
        return pulp.HiGHS_CMD(msg=False), "HiGHS_CMD"
    if "COIN_CMD" in avail:
        return pulp.COIN_CMD(msg=False), "COIN_CMD"
    if "PULP_CBC_CMD" in avail:
        return pulp.PULP_CBC_CMD(msg=False), "PULP_CBC_CMD"
    raise RuntimeError(
        f"No LP/MIP solver found (available: {avail}). "
        'Install HiGHS with: pip install "pulp[highs]"'
    )


def make_var(prob, name, lowBound=None, upBound=None, cat=pulp.LpContinuous):
    """Works seamlessly on both PuLP 4.x and PuLP 3.x."""
    if hasattr(prob, "add_variable"):
        return prob.add_variable(name, lowBound=lowBound, upBound=upBound, cat=cat)
    return pulp.LpVariable(name, lowBound=lowBound, upBound=upBound, cat=cat)


def add_con(prob, expr, name):
    """Adds a named constraint and returns the stored constraint object."""
    if hasattr(prob, "addConstraint") and hasattr(prob, "add_variable"):
        return prob.addConstraint(expr, name)
    prob += expr, name
    return prob.constraints[name]


SOLVER, SOLVER_NAME = get_solver()


def solve_golf_sport(
    rhs_overrides=None,
    demand_max_mult=1.0,
    integer=False,
    include_ad_in_obj=True,
    unlimited_resources=False,
    export_lp_path=None,
):
    """Builds and solves the Golf-Sport LP (or Pure IP)."""
    rhs_overrides = rhs_overrides or {}
    cat = pulp.LpInteger if integer else pulp.LpContinuous
    prob = pulp.LpProblem("Golf_Sport_Operations", pulp.LpMaximize)

    # Decision Variables (135 total)
    P = {
        (p, c, t): make_var(prob, f"P_{p}_{c}_M{t}", lowBound=0, cat=cat)
        for p in PLANTS for c in COMPONENTS for t in MONTHS
    }
    A = {
        (p, s, t): make_var(prob, f"A_{p}_{s}_M{t}", lowBound=0, cat=cat)
        for p in PLANTS for s in SETS for t in MONTHS
    }
    S_c = {
        (p, c, t): make_var(
            prob,
            f"Sc_{p}_{c}_M{t}",
            lowBound=DEMAND_COMP[p][c][0],
            upBound=DEMAND_COMP[p][c][1] * demand_max_mult,
            cat=cat,
        )
        for p in PLANTS for c in COMPONENTS for t in MONTHS
    }
    S_s = {
        (p, s, t): make_var(
            prob,
            f"Ss_{p}_{s}_M{t}",
            lowBound=DEMAND_SET[p][s][0],
            upBound=DEMAND_SET[p][s][1] * demand_max_mult,
            cat=cat,
        )
        for p in PLANTS for s in SETS for t in MONTHS
    }
    I_c = {
        (p, c): make_var(prob, f"Ic_{p}_{c}_M1", lowBound=0, cat=cat)
        for p in PLANTS for c in COMPONENTS
    }
    I_s = {
        (p, s): make_var(prob, f"Is_{p}_{s}_M1", lowBound=0, cat=cat)
        for p in PLANTS for s in SETS
    }

    # Objective Function Components
    total_rev = (
        pulp.lpSum(REV_COMP[p][c] * S_c[p, c, t] for p in PLANTS for c in COMPONENTS for t in MONTHS)
        + pulp.lpSum(REV_SET[p][s] * S_s[p, s, t] for p in PLANTS for s in SETS for t in MONTHS)
    )
    prod_asm_cost = (
        pulp.lpSum(COST_MULT[t] * COST_COMP[p][c] * P[p, c, t] for p in PLANTS for c in COMPONENTS for t in MONTHS)
        + pulp.lpSum(COST_MULT[t] * COST_SET_INC[p][s] * A[p, s, t] for p in PLANTS for s in SETS for t in MONTHS)
    )
    ad_expense = pulp.lpSum(AD_CASH[p][c] * P[p, c, t] for p in PLANTS for c in COMPONENTS for t in MONTHS)
    hold_cost = (
        pulp.lpSum(HOLD_RATE * COST_COMP[p][c] * I_c[p, c] for p in PLANTS for c in COMPONENTS)
        + pulp.lpSum(HOLD_RATE * COST_SET_TOTAL[p][s] * I_s[p, s] for p in PLANTS for s in SETS)
    )

    if include_ad_in_obj:
        prob += total_rev - prod_asm_cost - ad_expense - hold_cost, "Net_Operating_Profit"
    else:
        prob += total_rev - prod_asm_cost - hold_cost, "Gross_Operating_Profit"

    def get_rhs(name):
        if unlimited_resources:
            return 1e9
        return rhs_overrides.get(name, BASE_RESOURCES[name][0])

    con_map = {}

    # 1–3. Plant Resource Constraints (18 total)
    for t in MONTHS:
        for p in PLANTS:
            cname_l = f"Labor_{p}_M{t}"
            con_map[cname_l] = add_con(
                prob,
                pulp.lpSum(LABOR_TIME[p][c] * P[p, c, t] for c in COMPONENTS) <= get_rhs(cname_l),
                cname_l,
            )
            cname_k = f"Packing_{p}_M{t}"
            con_map[cname_k] = add_con(
                prob,
                pulp.lpSum(PACK_TIME[p][c] * P[p, c, t] for c in COMPONENTS) <= get_rhs(cname_k),
                cname_k,
            )
            cname_a = f"Assembly_{p}_M{t}"
            con_map[cname_a] = add_con(
                prob,
                pulp.lpSum(ASM_TIME[p] * A[p, s, t] for s in SETS) <= get_rhs(cname_a),
                cname_a,
            )

    # 4–5. Corporate Shared Resource Constraints (4 total)
    for t in MONTHS:
        cname_ad = f"AdCash_M{t}"
        con_map[cname_ad] = add_con(
            prob,
            pulp.lpSum(AD_CASH[p][c] * P[p, c, t] for p in PLANTS for c in COMPONENTS) <= get_rhs(cname_ad),
            cname_ad,
        )
        cname_gr = f"Graphite_M{t}"
        con_map[cname_gr] = add_con(
            prob,
            pulp.lpSum(GRAPHITE_LB_PER_SHAFT * P[p, "Graphite_Shaft", t] for p in PLANTS) <= get_rhs(cname_gr),
            cname_gr,
        )

    # 6. Component Material / BOM & Inventory Balance (30 total)
    for p in PLANTS:
        for c in COMPONENTS:
            add_con(
                prob,
                P[p, c, 1]
                - S_c[p, c, 1]
                - pulp.lpSum(BOM[s].get(c, 0) * A[p, s, 1] for s in SETS)
                - I_c[p, c]
                == 0,
                f"Bal_Comp_{p}_{c}_M1",
            )
            add_con(
                prob,
                I_c[p, c]
                + P[p, c, 2]
                - S_c[p, c, 2]
                - pulp.lpSum(BOM[s].get(c, 0) * A[p, s, 2] for s in SETS)
                == 0,
                f"Bal_Comp_{p}_{c}_M2",
            )

    # 7. Set Inventory Balance (24 total)
    for p in PLANTS:
        for s in SETS:
            add_con(prob, A[p, s, 1] - S_s[p, s, 1] - I_s[p, s] == 0, f"Bal_Set_{p}_{s}_M1")
            add_con(prob, I_s[p, s] + A[p, s, 2] - S_s[p, s, 2] == 0, f"Bal_Set_{p}_{s}_M2")

    if export_lp_path:
        prob.writeLP(export_lp_path)

    res = prob.solve(SOLVER)
    if hasattr(res, "status_str"):
        status_str = res.status_str
    else:
        status_str = pulp.LpStatus[res]

    if status_str != "Optimal":
        return {"status": status_str, "obj": None}

    usage = {}
    for t in MONTHS:
        usage[f"Graphite_M{t}"] = sum(GRAPHITE_LB_PER_SHAFT * pulp.value(P[p, "Graphite_Shaft", t]) for p in PLANTS)
        usage[f"AdCash_M{t}"]   = sum(AD_CASH[p][c] * pulp.value(P[p, c, t]) for p in PLANTS for c in COMPONENTS)
        for p in PLANTS:
            usage[f"Labor_{p}_M{t}"]    = sum(LABOR_TIME[p][c] * pulp.value(P[p, c, t]) for c in COMPONENTS)
            usage[f"Packing_{p}_M{t}"]  = sum(PACK_TIME[p][c] * pulp.value(P[p, c, t]) for c in COMPONENTS)
            usage[f"Assembly_{p}_M{t}"] = sum(ASM_TIME[p] * pulp.value(A[p, s, t]) for s in SETS)

    n_cons = len(prob.constraints()) if callable(prob.constraints) else len(prob.constraints)

    return {
        "status": "Optimal",
        "prob": prob,
        "obj": pulp.value(prob.objective),
        "revenue": pulp.value(total_rev),
        "prod_asm_cost": pulp.value(prod_asm_cost),
        "ad_expense": pulp.value(ad_expense),
        "hold_cost": pulp.value(hold_cost),
        "P": {k: pulp.value(v) for k, v in P.items()},
        "A": {k: pulp.value(v) for k, v in A.items()},
        "S_c": {k: pulp.value(v) for k, v in S_c.items()},
        "S_s": {k: pulp.value(v) for k, v in S_s.items()},
        "I_c": {k: pulp.value(v) for k, v in I_c.items()},
        "I_s": {k: pulp.value(v) for k, v in I_s.items()},
        "usage": usage,
        "duals": {name: con_map[name].pi for name in BASE_RESOURCES},
        "num_vars": len(prob.variables()),
        "num_cons": n_cons,
    }


# ==============================================================================
# 3. EXACT SENSITIVITY RANGING & MULTI-TIER PARAMETRIC TRACER
# ==============================================================================
def analyze_resource_sensitivity(base_res, cname):
    b0, unit, hr_mult = BASE_RESOURCES[cname]
    Z0 = base_res["obj"]
    used = base_res["usage"][cname]
    slack = max(0.0, b0 - used)
    eps = max(1e-3, b0 * 1e-6)

    res_up = solve_golf_sport(rhs_overrides={cname: b0 + eps})
    y_right = (res_up["obj"] - Z0) / eps if res_up["status"] == "Optimal" else 0.0
    if abs(y_right) < 1e-6:
        y_right = 0.0

    res_dn = solve_golf_sport(rhs_overrides={cname: max(0.0, b0 - eps)})
    if res_dn["status"] == "Optimal" and b0 >= eps:
        y_left = (Z0 - res_dn["obj"]) / eps
        if abs(y_left) < 1e-6:
            y_left = 0.0
    else:
        y_left = float("inf")

    degenerate = (y_left != float("inf") and abs(y_right - y_left) > 1e-3)

    def find_break_up(start_b, start_Z, slope):
        if slope <= 1e-6:
            return float("inf")
        step = max(1.0, b0 * 0.02)
        max_step = b0 * 25.0
        while step <= max_step:
            r = solve_golf_sport(rhs_overrides={cname: start_b + step})
            if r["obj"] < start_Z + slope * step - 1e-3:
                break
            step *= 2.0
        else:
            return float("inf")
        lo, hi = 0.0, step
        for _ in range(36):
            mid = 0.5 * (lo + hi)
            r = solve_golf_sport(rhs_overrides={cname: start_b + mid})
            if r["obj"] >= start_Z + slope * mid - 1e-3:
                lo = mid
            else:
                hi = mid
        return lo

    def find_break_down(start_b, start_Z, slope):
        if slope <= 1e-6:
            return slack
        if slope == float("inf"):
            return 0.0
        lo, hi = 0.0, start_b
        r0 = solve_golf_sport(rhs_overrides={cname: 0.0})
        if r0["status"] == "Optimal" and abs((start_Z - r0["obj"]) - slope * start_b) <= 1e-3:
            return start_b
        for _ in range(36):
            mid = 0.5 * (lo + hi)
            r = solve_golf_sport(rhs_overrides={cname: start_b - mid})
            if r["status"] == "Optimal" and abs((start_Z - r["obj"]) - slope * mid) <= 1e-3:
                lo = mid
            else:
                hi = mid
        return lo

    allow_inc = find_break_up(b0, Z0, y_right)
    allow_dec = find_break_down(b0, Z0, y_left)

    tiers = []
    if y_right > 1e-6:
        cur_b = b0
        cur_Z = Z0
        for tier_idx in range(1, 16):
            r_probe = solve_golf_sport(rhs_overrides={cname: cur_b + eps})
            slope = (r_probe["obj"] - cur_Z) / eps
            if slope <= 1e-5:
                break
            delta = find_break_up(cur_b, cur_Z, slope)
            if math.isinf(delta) or delta > b0 * 20:
                tiers.append({
                    "tier": tier_idx,
                    "from_extra": cur_b - b0,
                    "to_extra": float("inf"),
                    "width": float("inf"),
                    "shadow_unit": slope,
                    "shadow_hr": slope * hr_mult,
                })
                break
            tiers.append({
                "tier": tier_idx,
                "from_extra": cur_b - b0,
                "to_extra": (cur_b + delta) - b0,
                "width": delta,
                "shadow_unit": slope,
                "shadow_hr": slope * hr_mult,
            })
            cur_b = cur_b + delta + 1e-3
            cur_Z = solve_golf_sport(rhs_overrides={cname: cur_b})["obj"]

    return {
        "Resource": cname,
        "Unit": unit,
        "Base_RHS": b0,
        "Used": used,
        "Slack": slack,
        "Status": "BINDING" if slack < 1e-4 else "Non-Binding",
        "Shadow_Right": y_right,
        "Shadow_Left": y_left,
        "Degenerate": degenerate,
        "Shadow_Per_Hr_or_Unit": y_right * hr_mult,
        "Allow_Dec": allow_dec,
        "Allow_Inc": allow_inc,
        "Allow_Inc_Hr_or_Unit": allow_inc / hr_mult if not math.isinf(allow_inc) else float("inf"),
        "Tiers": tiers,
    }


# ==============================================================================
# 4. MAIN EXECUTION & REPORTING
# ==============================================================================
def main():
    os.makedirs("outputs", exist_ok=True)

    print("=" * 80)
    print(f"GOLF-SPORT OPERATIONS RESEARCH MODEL — SOLVER: {SOLVER_NAME}")
    print("=" * 80)

    print("\n[AUDIT 1] Incremental Assembly Costs (Table 6 Set Cost - Sum of 26 BOM Parts):")
    inc_df = pd.DataFrame(COST_SET_INC)
    print(inc_df.to_string())

    base = solve_golf_sport(export_lp_path="outputs/golf_sport_base.lp")
    print(f"\n[AUDIT 2] Model Size: {base['num_vars']} Decision Variables | {base['num_cons']} Functional Constraints")
    print(f"Solver Status : {base['status']}")
    print(f"Total Revenue : ${base['revenue']:,.2f}")
    print(f"Prod+Asm Cost : ${base['prod_asm_cost']:,.2f}")
    print(f"Ad Expense    : ${base['ad_expense']:,.2f}")
    print(f"Holding Cost  : ${base['hold_cost']:,.2f}")
    print(f"NET PROFIT Z* : ${base['obj']:,.2f}")

    no_ad_obj = solve_golf_sport(include_ad_in_obj=False)
    max_plan_diff = max(abs(base["P"][k] - no_ad_obj["P"][k]) for k in base["P"])
    print("\n[AUDIT 3] Assumption Robustness Check (Advertising in Obj vs. Budget-Only):")
    print(f"  Gross Profit (if Ad excluded from obj): ${no_ad_obj['obj']:,.2f}")
    print(f"  Gross Profit minus Ad Spend           : ${no_ad_obj['obj'] - no_ad_obj['ad_expense']:,.2f}")
    print(f"  Max difference in component production: {max_plan_diff:.4f} units")

    comp_rows = []
    for p in PLANTS:
        for c in COMPONENTS:
            comp_rows.append({
                "Plant": p, "Component": c,
                "Prod_M1": round(base["P"][p, c, 1], 2),
                "Sell_M1": round(base["S_c"][p, c, 1], 2),
                "Inv_M1":  round(base["I_c"][p, c], 2),
                "Prod_M2": round(base["P"][p, c, 2], 2),
                "Sell_M2": round(base["S_c"][p, c, 2], 2),
            })
    df_comp = pd.DataFrame(comp_rows)

    set_rows = []
    for p in PLANTS:
        for s in SETS:
            set_rows.append({
                "Plant": p, "Set": s,
                "Asm_M1":  round(base["A"][p, s, 1], 2),
                "Sell_M1": round(base["S_s"][p, s, 1], 2),
                "Inv_M1":  round(base["I_s"][p, s], 2),
                "Asm_M2":  round(base["A"][p, s, 2], 2),
                "Sell_M2": round(base["S_s"][p, s, 2], 2),
            })
    df_sets = pd.DataFrame(set_rows)

    print("\n" + "=" * 80)
    print("OPTIMAL PLAN — COMPONENTS (PRODUCTION, STANDALONE SALES & MONTH-1 INVENTORY)")
    print("=" * 80)
    print(df_comp.to_string(index=False))

    print("\n" + "=" * 80)
    print("OPTIMAL PLAN — GOLF CLUB SETS (ASSEMBLY, SALES & MONTH-1 INVENTORY)")
    print("=" * 80)
    print(df_sets.to_string(index=False))

    print("\n" + "=" * 80)
    print("SENSITIVITY ANALYSIS — ALL 22 RESOURCE CONSTRAINTS")
    print("=" * 80)
    sens_records = []
    tier_records = []
    for cname in BASE_RESOURCES:
        info = analyze_resource_sensitivity(base, cname)
        sens_records.append({k: v for k, v in info.items() if k != "Tiers"})
        for tr in info["Tiers"]:
            tier_records.append({"Resource": cname, "Unit": info["Unit"], **tr})

    df_sens = pd.DataFrame(sens_records)
    print(df_sens[[
        "Resource", "Unit", "Base_RHS", "Used", "Slack", "Status",
        "Shadow_Right", "Shadow_Per_Hr_or_Unit", "Allow_Dec", "Allow_Inc",
        "Allow_Inc_Hr_or_Unit", "Degenerate"
    ]].to_string(index=False))

    df_tiers = pd.DataFrame(tier_records)
    print("\n" + "=" * 80)
    print("MULTI-TIER PARAMETRIC MARGINAL VALUE SCHEDULE (UNTIL SHADOW PRICE = $0)")
    print("=" * 80)
    if not df_tiers.empty:
        print(df_tiers.to_string(index=False))

    if not df_tiers.empty:
        binding_names = df_tiers["Resource"].unique().tolist()
        n_plots = len(binding_names)
        cols = 2
        rows = math.ceil(n_plots / cols)
        fig, axes = plt.subplots(rows, cols, figsize=(13, 3.8 * rows))
        axes = axes.flatten() if n_plots > 1 else [axes]
        for idx, rname in enumerate(binding_names):
            ax = axes[idx]
            sub = df_tiers[df_tiers["Resource"] == rname]
            unit = sub["Unit"].iloc[0]
            hr_div = 60.0 if unit == "min" else 1.0
            x_label = "Extra Hours" if unit == "min" else f"Extra {unit}"
            y_label = "Shadow Price ($/hr)" if unit == "min" else f"Shadow Price ($/{unit})"

            xs, ys = [], []
            for _, row in sub.iterrows():
                if math.isinf(row["to_extra"]):
                    continue
                x0 = row["from_extra"] / hr_div
                x1 = row["to_extra"] / hr_div
                y_val = row["shadow_hr"]
                xs.extend([x0, x1])
                ys.extend([y_val, y_val])
            if xs:
                xs.extend([xs[-1], xs[-1] * 1.15])
                ys.extend([0.0, 0.0])
                ax.plot(xs, ys, linewidth=2.2, color="#1f4e79")
                ax.fill_between(xs, ys, alpha=0.15, color="#1f4e79")
            ax.set_title(rname, fontsize=11, fontweight="bold")
            ax.set_xlabel(x_label)
            ax.set_ylabel(y_label)
            ax.grid(True, linestyle="--", alpha=0.5)
        for j in range(n_plots, len(axes)):
            axes[j].axis("off")
        plt.tight_layout()
        plt.savefig("outputs/sensitivity_step_curves.png", dpi=300)
        plt.close()
        print("\n[SAVED] outputs/sensitivity_step_curves.png")

    print("\n" + "=" * 80)
    print("MARKETING SCENARIO: +50% INCREASE IN MAXIMUM DEMAND")
    print("=" * 80)
    mkt_curr = solve_golf_sport(demand_max_mult=1.5, unlimited_resources=False)
    mkt_unlim = solve_golf_sport(demand_max_mult=1.5, unlimited_resources=True)

    print("1) With CURRENT Resource Capacities (+50% Max Demand):")
    print(f"   Net Profit     : ${mkt_curr['obj']:,.2f}  (Delta vs Base: +${mkt_curr['obj'] - base['obj']:,.2f})")
    print(f"   Total Revenue  : ${mkt_curr['revenue']:,.2f}  (Delta: +${mkt_curr['revenue'] - base['revenue']:,.2f})")
    print(f"   Prod+Asm Cost  : ${mkt_curr['prod_asm_cost']:,.2f}  (Delta: +${mkt_curr['prod_asm_cost'] - base['prod_asm_cost']:,.2f})")
    print(f"   Ad Expense     : ${mkt_curr['ad_expense']:,.2f}  (Delta: +${mkt_curr['ad_expense'] - base['ad_expense']:,.2f})")
    print(f"   Holding Cost   : ${mkt_curr['hold_cost']:,.2f}  (Delta: +${mkt_curr['hold_cost'] - base['hold_cost']:,.2f})")

    print("\n2) If Resources Are EXPANDED to Capture All Profitable +50% Demand:")
    print(f"   Net Profit     : ${mkt_unlim['obj']:,.2f}  (Delta vs Base: +${mkt_unlim['obj'] - base['obj']:,.2f})")
    print(f"   Total Revenue  : ${mkt_unlim['revenue']:,.2f}  (Delta: +${mkt_unlim['revenue'] - base['revenue']:,.2f})")
    print(f"   Prod+Asm Cost  : ${mkt_unlim['prod_asm_cost']:,.2f}  (Delta: +${mkt_unlim['prod_asm_cost'] - base['prod_asm_cost']:,.2f})")
    print(f"   Ad Expense     : ${mkt_unlim['ad_expense']:,.2f}  (Delta: +${mkt_unlim['ad_expense'] - base['ad_expense']:,.2f})")
    print(f"   Holding Cost   : ${mkt_unlim['hold_cost']:,.2f}  (Delta: +${mkt_unlim['hold_cost'] - base['hold_cost']:,.2f})")

    mkt_res_rows = []
    for cname, (b0, unit, hr_mult) in BASE_RESOURCES.items():
        req = mkt_unlim["usage"][cname]
        shortfall = max(0.0, req - b0)
        mkt_res_rows.append({
            "Resource": cname,
            "Unit": unit,
            "Current_Cap": b0,
            "Required_Unlim": round(req, 2),
            "Extra_Needed": round(shortfall, 2),
            "Extra_Needed_Hr": round(shortfall / hr_mult, 2) if unit == "min" else round(shortfall, 2),
        })
    df_mkt_res = pd.DataFrame(mkt_res_rows)
    print("\n   Additional Resources Required to Fully Meet Profitable +50% Demand:")
    print(df_mkt_res[df_mkt_res["Extra_Needed"] > 0.01].to_string(index=False))

    print("\n" + "=" * 80)
    print("INTEGER PROGRAMMING (BRANCH-AND-BOUND) VERIFICATION")
    print("=" * 80)
    ip_res = solve_golf_sport(integer=True)
    gap_dollar = base["obj"] - ip_res["obj"]
    gap_pct = (gap_dollar / base["obj"]) * 100.0
    print(f"LP Relaxation Profit (Z_LP) : ${base['obj']:,.4f}")
    print(f"Pure IP Optimal Profit(Z_IP): ${ip_res['obj']:,.4f}")
    print(f"Integrality Gap             : ${gap_dollar:,.4f} ({gap_pct:.6f}%)")

    try:
        with pd.ExcelWriter("outputs/golf_sport_outputs.xlsx") as writer:
            inc_df.to_excel(writer, sheet_name="Inc_Assembly_Cost")
            df_comp.to_excel(writer, sheet_name="Optimal_Components", index=False)
            df_sets.to_excel(writer, sheet_name="Optimal_Sets", index=False)
            df_sens.to_excel(writer, sheet_name="Sensitivity_Summary", index=False)
            df_tiers.to_excel(writer, sheet_name="Parametric_Tiers", index=False)
            df_mkt_res.to_excel(writer, sheet_name="Marketing_50pct_Res", index=False)
        print("\n[SAVED] outputs/golf_sport_outputs.xlsx & outputs/golf_sport_base.lp")
    except ImportError:
        df_comp.to_csv("outputs/optimal_components.csv", index=False)
        df_sets.to_csv("outputs/optimal_sets.csv", index=False)
        df_sens.to_csv("outputs/sensitivity_summary.csv", index=False)
        df_tiers.to_csv("outputs/parametric_tiers.csv", index=False)
        df_mkt_res.to_csv("outputs/marketing_50pct_res.csv", index=False)
        print("\n[SAVED] CSV tables in outputs/ & outputs/golf_sport_base.lp")


if __name__ == "__main__":
    main()