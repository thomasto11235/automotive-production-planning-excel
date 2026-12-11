# Automotive Manufacturing Planning Model (Excel & VBA)

Production planning and material scheduling model built in Microsoft Excel for a four-line vehicle assembly plant in Vinh Phuc, Vietnam (based on the LogiChain 2025 Round 2B case). The project links four planning stages in sequence: Aggregate Production Planning (APP), Master Production Scheduling (MPS), Rough-Cut Capacity Planning (RCCP), and Material Requirements Planning (MRP).

## Scope and Case Parameters

| Parameter | Value |
|---|---|
| Product families & SKUs | 2 families, 4 SKUs (`SEDAN_001`, `SEDAN_LUXURY_001`, `SUV_001`, `SUV_LUXURY_001`) |
| Planning horizon | 12 months (January to December) |
| Annual forecast demand | 14,640 Sedans (60% Standard / 40% Luxury); 14,559 SUVs (60% Standard / 40% Luxury) |
| Assembly lines | 4 dedicated lines: 750 units/mo (Standard), 500 units/mo (Luxury), 6 process steps each |
| Operating schedule | 26 working days/month, two 8-hour shifts (416 hours/month per line) |
| Bill of Materials | 3 levels: 4 vehicles -> 20 Level-1 sub-assemblies -> 40 Level-2 purchased parts (64 items total) |
| Supply base | Japan (`LSC Automobile JP`, 12-day ocean transit) and Vietnam (`LSC Trans VN`, `VN Interiors Ltd`, 2-day local transit) |

## Repository Structure

```text
.
├── data/
│   └── raw-case-inputs.xlsx                # 7 raw input tabs (forecast, factory, capacity, BOM, inventory, suppliers)
├── models/
│   ├── 01-aggregate-planning.xlsx          # Demand/capacity aggregation, LP strategy comparison, disaggregation
│   ├── 02-master-production-schedule.xlsx  # SKU-level MPS, projected on-hand, ATP, and time fences
│   ├── 03-rough-cut-capacity-planning.xlsx # Overall Factors (OF) load analysis across 6 work centers per line
│   └── 04-material-requirements-planning.xlsm # 64-item BOM explosion MRP grid with VBA helpers
├── vba/
│   ├── Module1.bas                         # Copies Gross Req, PAB, Net Req, PORec, and PORel formulas across 64 items
│   ├── Module2.bas                         # Copies Lot Size, Safety Stock, and Lead Time lookup formulas
│   ├── Module3.bas                         # Copies Month 0 On-hand lookup formulas
│   └── Module4.bas                         # Copies Scheduled Receipts row formulas
└── images/                                 # Planning flow diagram (HTML + PNG) and workbook previews
```

All workbooks in `models/` are self-contained (zero external file links or `#REF!` errors) and follow one tab color convention: Navy for primary outputs/summaries, Steel Blue for intermediate calculations, and Slate Gray for reference inputs.

## Model Flow and Key Results

![Automotive Manufacturing Planning Data Flow](images/planning-data-flow.png)

### 1. Aggregate Production Planning (`models/01-aggregate-planning.xlsx`)

Compares Chase, Level, and Flexibility linear programming (LP) formulations for the Sedan family under regular labor (\$32.50/unit), overtime (\$56.16–\$57.85/unit), hiring (\$866.67/worker), layoff (\$3,250.02/worker), holding (20% annual rate on vehicle value), subcontracting, and backlog penalties:

| Strategy | Variant | Annual Cost (USD) |
|---|---|---:|
| **Flexibility LP** | Overtime + minor pre-build (selected) | **\$515,034.91** |
| Chase LP | Backlog allowed (stockouts) | \$715,608.25 |
| Chase LP | Compounded backlogs | \$810,134.44 |
| Chase LP | Subcontracting allowed | \$1,705,208.69 |
| Level LP | Backlog / Subcontracting | \$6,907,702.40 |

**Why Flexibility LP wins:** Finished vehicle holding costs (\$667–\$1,667/unit/month) and subcontracting penalties are orders of magnitude higher than overtime labor. Holding a steady crew of 76 workers per family and absorbing demand peaks (Jun–Aug, Nov–Dec) with overtime plus a small November pre-build (17.5 Sedans, 43.5 SUVs) avoids both stockouts and heavy inventory buildup.

![Sedan Flexibility LP Plan](images/01-app-flexibility-plan.png)

### 2. Master Production Schedule (`models/02-master-production-schedule.xlsx`)

Disaggregates the Flexibility LP output for both Sedan and SUV families using the 60% Standard / 40% Luxury unit volume mix, checks line and labor feasibility (70%–99% utilization across all 12 months), and builds SKU-level MPS schedules using a Lot-for-Lot policy and 1-month assembly lead time. November pre-builds carry 11 `SEDAN_001`, 7 `SEDAN_LUXURY_001`, 26 `SUV_001`, and 17 `SUV_LUXURY_001` units into December to stay within the 25% overtime cap.

![Sedan Master Production Schedule](images/02-mps-sedan.png)

### 3. Rough-Cut Capacity Planning (`models/03-rough-cut-capacity-planning.xlsx`)

Applies the Overall Factors (OF) method to break monthly MPS volumes into required machine hours across all six assembly stations (Stamping, Body/Welding, Paint Shop, Powertrain Sub-assembly, Trim & Final Assembly, QA/Testing) and flags exact bottlenecks:

| Assembly Line | Bottleneck Work Center | Max Capacity (units/mo) | Peak Months Needing OT | Peak OT Days (Dec) |
|---|---|---:|---|---:|
| `SEDAN_001` | Paint Shop | 750 | Jun, Jul, Aug, Nov, Dec | 6 |
| `SEDAN_LUXURY_001` | QA/Testing & Rework Buffer | 499 | Jun, Jul, Aug, Nov, Dec | 6 |
| `SUV_001` | Trim & Final Assembly | 740 | Jun, Jul, Aug, Nov, Dec | 6 |
| `SUV_LUXURY_001` | Body/Welding | 492 | Jun, Jul, Aug, Nov, Dec | 6 |

![Sedan Standard RCCP Overall Factors](images/03-rccp-sedan-standard.png)

### 4. Material Requirements Planning (`models/04-material-requirements-planning.xlsm`)

Explodes monthly MPS quantities across the 3-level BOM (`BOM Expls.` -> `TblBom`) into time-phased Gross Requirements, Projected Available Balance (PAB), Net Requirements, Planned Order Receipts, and Planned Order Releases for all 64 items (`MRP Auto`).

- **Level-1 sub-assemblies:** Lot-for-Lot with 1-month lead time.
- **Level-2 purchased parts:** MOQ lot sizing via `CEILING`, item-specific safety stock policies, and 1–2 month lead times from supplier records.
- **VBA automation:** Because the grid spans 384 calculation rows across 48 period columns (6,700+ dynamic array formulas), four VBA modules in [`vba/`](vba/) replicate template formulas down every 6-row item block cleanly.

![MRP Auto Grid Sample](images/04-mrp-auto-sample.png)

## Assumptions and Limitations

- **Continuous LP relaxation:** The Solver LP in APP allows fractional units in November and December (`1,325.5` and `1,562.5`) to hit the exact 25% overtime cap (`312.5` units). Integer rounding is applied during disaggregation into the MPS.
- **Monthly MRP time buckets:** Supplier lead times (originally given in days/weeks) are rounded up to integer months (`>= 1` month) to match the monthly MPS horizon. Moving to weekly buckets would give tighter timing for 12-day local Vietnamese suppliers and eliminate Month-1 lead-time deficits that would normally be released in Q4 of the prior year.
- **Deterministic inputs:** Demand is treated as deterministic with zero booked customer orders (`ATP = MPS Qty`), and sea-freight transit variability is not modeled as stochastic lead times.
- **RCCP scope and FX rate:** RCCP is implemented using the Overall Factors method (`OF-Sedan-Std`, `OF-Sedan-Lux`, `OF-SUV-Std`, `OF-SUV-Lux`); Capacity Bills and Resource Profiles are left as next extensions. Labor cost assumptions in `01-aggregate-planning.xlsx` use `24,000 VND/USD` (case planning rate is `26,000 VND/USD`).

## How to Open

1. Clone or download this repository.
2. Open any workbook in `models/` with Microsoft Excel 365 (dynamic array functions `XLOOKUP`, `FILTER`, `UNIQUE`, `SEQUENCE`, `CHOOSECOLS`, and `TEXTSPLIT` are used throughout).
3. Enable macros when opening `models/04-material-requirements-planning.xlsm` only if you want to re-run the formula-fill utilities (`FillAllRows` through `FillAllRows4`).
