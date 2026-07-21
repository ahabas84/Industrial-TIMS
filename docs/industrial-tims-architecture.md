# Industrial TIMS — Current Architecture & Redesign

## What this workbook is

**Tenants in the Market (TIMS)** is a countywide industrial deal tracker. Brokers enter every active tenant/buyer/IOS requirement once on **Master**. Market and specialty tabs are **read-only views** used for client reports (Journey / Excel).

Source file reviewed: `copy of Tenants in the Market - MASTER.xlsx`

---

## Current sheet map

| Sheet | Role | Editable? |
|-------|------|-----------|
| Read Me | Instructions + client reporting matrix | Yes |
| Master | Single source of truth (data entry) | Yes |
| Otay Mesa | Filtered view | Intended locked |
| IOS | Filtered view | Locked |
| North County | Filtered view | Locked |
| Central County | Filtered view | Locked |
| South County | Filtered view | Locked |
| Under 20,000 SF | Filtered view | Locked |
| Buyer | Filtered view | Not locked (inconsistent) |
| Archive | Filtered view | Locked |

---

## Parameters that drive routing

Entry is controlled by dropdowns on **Master**:

| Column | Parameter | Allowed values |
|--------|-----------|----------------|
| **C — Market** | Submarket | `Otay Mesa`, `South County`, `North County`, `Central County` |
| **L — Deal Type** | Product / intent | `Industrial`, `IOS`, `Buyer` |
| **M — Deal Stage** | Pipeline / archive | `Inquiry`, `Touring`, `Proposal`, `Leases`, `On Hold`, `Archive` |
| **E — Smallest Size (SF)** | Size gate for small-bay view | Numeric; `< 20,000` routes to Under 20k |
| **Q — Building** | (secondary) | `Yes`, `No`, `TBD` — does **not** drive tab routing |

### Routing rules (how a Master row appears on a tab)

```
Master row
   │
   ├─ Deal Stage = Archive ──────────────────────────────► Archive
   │     (and drops off every other view)
   │
   ├─ Deal Type = IOS ───────────────────────────────────► IOS
   │     (excluded from market + Under 20k tabs)
   │
   ├─ Deal Type = Buyer ─────────────────────────────────► Buyer
   │     (still also appears on matching market tab)
   │
   ├─ Market = Otay Mesa ────────────────────────────────► Otay Mesa
   │     (+ also South County — see below)
   │
   ├─ Market = North County ─────────────────────────────► North County
   ├─ Market = Central County ───────────────────────────► Central County
   ├─ Market = South County ─────────────────────────────► South County
   │
   └─ Smallest Size (SF) < 20,000 AND Deal Type ≠ IOS ───► Under 20,000 SF
         (can stack with a market tab)
```

**South County special case:** includes `Market = South County` **or** `Market = Otay Mesa` (Otay rows appear on both Otay Mesa and South County).

**Stacking:** One Master row can appear on multiple tabs (e.g. Otay Mesa + South County + Under 20k + Buyer).

---

## How formulas populate tabs today

### Step 1 — Hidden rank helpers on Master (`T:AA`)

For each view, Master computes a sequential rank when the row matches that view’s rule; otherwise blank.

| Helper col | View | Match logic |
|------------|------|-------------|
| T | Otay Mesa | Market=Otay Mesa, Stage≠Archive, Type≠IOS |
| U | North County | Market=North County, Stage≠Archive, Type≠IOS |
| V | Central County | Market=Central County, Stage≠Archive, Type≠IOS |
| W | South County | Market∈{South County, Otay Mesa}, Stage≠Archive, Type≠IOS |
| X | Under 20,000 SF | Size\<20k, Stage≠Archive, Type≠IOS |
| Y | Buyer | Type=Buyer, Stage≠Archive |
| Z | IOS | Type=IOS, Stage≠Archive |
| AA | Archive | Stage=Archive |

Pattern (Otay example):

```excel
=IF((C3="Otay Mesa")*(M3<>"Archive")*(L3<>"IOS"),
    SUMPRODUCT(($C$3:C3="Otay Mesa")*($M$3:M3<>"Archive")*($L$3:L3<>"IOS")),
    "")
```

### Step 2 — View sheets INDEX/MATCH off the rank

Column **S** on each view finds the Master row number for that view’s nth match:

```excel
=IFERROR(MATCH(ROW()-2, Master!$T:$T, 0), "")   ' Otay Mesa uses T
```

Columns **A:R** pull fields:

```excel
=IF($S3="","",IF(INDEX(Master!A:A,$S3)="","",INDEX(Master!A:A,$S3)))
```

This is pre-copied down ~1,000 rows per view (~8,000 × 18 formula cells).

---

## Pain points in the current design

1. **Fragile ceiling** — ranks/views stop around row 961/1001; growth requires formula copy.
2. **Heavy formula surface** — ~1000 rows × 8 helpers + 8 views × 19 cols of INDEX is slow and hard to edit.
3. **A1 merged to XFD** on Master — classic Excel smell; breaks navigation/select-all.
4. **Orphan date rows** (≈50+) with Initial Contact but no Tenant — leftover migration noise.
5. **Validation gaps** — Market/Stage dropdowns skip rows 87–107.
6. **Locking inconsistent** — Otay Mesa & Buyer not protected like other views.
7. **Client reporting buried** in Read Me — operational matrix mixed with instructions.
8. **No dashboard** — no at-a-glance counts by market / stage / type for the team.
9. **Unused columns** — Target Market, Current Geography, Building, IOS acres all empty in live data.
10. **Hard-coded lists** — parameters live only inside data-validation strings, not a Parameters sheet.

---

## Redesign (shipped in this PR)

New file: `Industrial-TIMS-Redesign.xlsx`

| Sheet | Purpose |
|-------|---------|
| **00 Guide** | How to use; routing rules at a glance |
| **01 Parameters** | Single place for Markets, Deal Types, Stages, Size threshold, View definitions |
| **02 Dashboard** | Live counts (active deals, by market, by stage, by type) + stale-update hint |
| **03 Master** | Excel **Table** `TIMS` — only place to type; no helper rank columns |
| **Views** (Otay / North / Central / South / Under 20k / Buyer / IOS / Archive) | One `FILTER()` spill formula each — auto-grows with Master |
| **09 Client Reporting** | Property → which TIMS report / Journey vs Excel / sender |

### Why FILTER + Table

- Add a row to the `TIMS` table → every matching view updates with no formula extension.
- Routing rules live in one formula per sheet (or on Parameters) instead of 8 helper columns.
- Requires **Microsoft 365 / Excel 2021+** (dynamic arrays). Fallback note is in the Guide if the team is on older Excel.

### Recommended operating model

1. Enter/edit only on **03 Master**.
2. Use **02 Dashboard** for weekly pipeline standup.
3. Export or copy the relevant **View** tab for client TIMS sends (still aligned to the Client Reporting matrix).
4. Archive by setting **Deal Stage = Archive** — never delete Master rows needed for history.
