# Golf-Sport: Managing Operations (OR-I Assignment)

**Department of Industrial & Systems Engineering, IIT Kharagpur**  
**Team:** Aishwary Raj (25IM10023) | Karan Prasad (25IM10028) | Bhukya Poojitha (25IM10006)

## Repository Contents

| File | Description |
| :--- | :--- |
| [`golf_sport_optimization.py`](golf_sport_optimization.py) | **Final consolidated script** reproducing all report tables (Tables 3–10), Revised Simplex checks, Pure IP verification, Excel workbook export, and Section 5 sensitivity charts |
| [`outputs/Golf_Sport_Solver_Ready.xlsx`](outputs/Golf_Sport_Solver_Ready.xlsx) | **Microsoft Excel Solver cross-verification workbook** (135 variables, 76 functional constraints, verified Simplex LP optimum = **$221,659.88**) |
| [`golf_sport_master.py`](golf_sport_master.py) | Initial LP/IP formulation and multi-tier parametric sensitivity script |
| [`golf_sport_deepdive.py`](golf_sport_deepdive.py) | Deep-dive bottleneck deployment, IP comparison, and steady-state +50% demand script |
| [`outputs/golf_sport_base.lp`](outputs/golf_sport_base.lp) | Standard LP format export of the exact 135-variable, 76-constraint formulation |
| [`outputs/deepdive_log.txt`](outputs/deepdive_log.txt) | Full solver verification log (HiGHS 1.16.0) |

## Quick Reproducibility
```bash
pip install numpy pandas matplotlib openpyxl "pulp[highs]"
python golf_sport_optimization.py