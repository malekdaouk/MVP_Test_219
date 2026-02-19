from data import prepare_data
from math_engine import run_calculations
from ppt import build_ppt

# -------------------------------------------------

# PIPELINE ENTRY (used by Streamlit)

# -------------------------------------------------

def run_pipeline(master_file, sector_file):

```
# STEP 1 — Load + clean
df, err = prepare_data(master_file, sector_file)

# STEP 2 — Calculations
results = run_calculations(df, err)

# STEP 3 — Build report (returns bytes)
ppt_bytes = build_ppt(results)

return ppt_bytes
```
