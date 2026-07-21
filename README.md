# Industrial TIMS

Countywide **Tenants in the Market** tracker for industrial brokerage.

| File | Role |
|------|------|
| `copy of Tenants in the Market - MASTER.xlsx` | Current production workbook (rank helpers + INDEX/MATCH views) |
| `Industrial-TIMS-Redesign.xlsx` | Cleaner redesign (Parameters + Dashboard + Table + `FILTER` views) |
| `docs/industrial-tims-architecture.md` | How tabs populate from parameters + redesign notes |
| `scripts/build_tims_redesign.py` | Rebuilds the redesign from extracted Master data |

## Quick start (redesign)

1. Open `Industrial-TIMS-Redesign.xlsx` in **Microsoft 365 / Excel 2021+** (needs dynamic arrays).
2. Enter deals only on **03 Master** (table `TIMS`).
3. Use **02 Dashboard** for pipeline counts; use market / IOS / Buyer / Archive sheets for client cuts.
4. Adjust dropdown lists and the Under-20k threshold on **01 Parameters**.

To regenerate after refreshing extract data:

```bash
python3 scripts/build_tims_redesign.py
```
