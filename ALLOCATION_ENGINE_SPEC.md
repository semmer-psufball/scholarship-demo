# Allocation Engine Spec — Reverse-Engineered from 2025-2026 Baseball Budget

This document describes the full scholarship allocation calculation logic as implemented in the Excel workbook. Use this to refine the demo's mock data engine and build an accurate interactive calculator.

---

## 1. Core Architecture

The system has **three layers**:

1. **Athletes** — master roster with per-athlete metadata (sport, program type, housing, roster status, part-time flags)
2. **Roster 2025-2026** — the calculation engine, one row per athlete, ~110 columns, split into Fall and Spring semesters
3. **Dashboard / Compensation** — aggregation views that SUMIFS across the Roster sheet

Each athlete gets **separate Fall and Spring calculations** with their own:
- Program Type (can differ between semesters)
- Dollar amount / Element package / Percentage input
- Housing location (affects room cost)
- Part-time status and PT program type

---

## 2. Scholarship Input Types (Three Modes)

Each athlete's scholarship is defined by ONE of three modes, per semester:

### Dollar Mode
- User enters a flat dollar amount (e.g., $15,000)
- `Dollar/Percentage Amount = entered dollar value`

### Percentage Mode
- User enters a percentage (e.g., 0.65 = 65%)
- `Dollar/Percentage Amount = percentage × Max NCAA Award for that program type`

### Elements Mode
- User selects a package name from this list:
  - `Tuition`
  - `Tuition + Fees` (shortened: `T+Fees`)
  - `Tuition + Fees + Room` (shortened: `T+F+Room`)
  - `Tuition + Fees + Room + Full Meals`
  - `Tuition + Fees + Room + Full Meals + Books`
  - `Tuition + Fees + Room + Full Meals + Books + COA`
  - `Books`
  - `Tuition + Fees + Books`
  - `Greenberg Meals`
  - `Full Meals`
- The dollar value is looked up from the **Element Costs** table by matching the athlete's Program Type and the selected package

Element detection in the Roster sheet uses `ISNUMBER(SEARCH("keyword", element_string))` to determine which cost components are included. For example:
- If element string contains "Tuition" → include tuition cost
- If element string contains "Fees" → include fees cost
- If element string contains "Room" → include room cost
- If element string contains "Meals" → include Greenberg meals AND Full Meals
- If element string contains "Books" → include books cost
- If element string contains "COA" → include COA stipend

---

## 3. Program Costs Reference Table

Each program type maps to these cost components (per semester):

| Component | Description |
|---|---|
| Tuition | Varies by residency, credit level, major |
| Fees | Usually $315 (or $1,116 for international) |
| Room | Default from program type OR overridden by Housing Location |
| Greenberg Meals | $1,440 flat |
| Full Meals | $1,730 flat |
| Books | $400 flat |
| COA | Cost of Attendance stipend, $2,662 for returning, $0 for NEW students |
| Total Max Award (PSU) | Sum of above components (with PSU-specific room) |
| Total Max NCAA Award | Sum of above components (may differ from PSU max) |

**NEW students** get $0 COA and may have different room costs (e.g., Martin Hall at $4,638 vs Off-Campus at $5,968).

Program types include:
- PA <60 credits / PA 60+ credits
- NEW PA <60 / NEW PA 60+
- PA Sci/IST/EMS, PA Bus/Eng, PA Graduate
- Non-PA <60 / Non-PA 60+ / Non-PA Sci/IST/EMS / Non-PA Bus/Eng / Non-PA Graduate
- International variants of the above
- Graduate Cert / NEW Graduate Cert
- PA MBA / Non-PA MBA
- Part-time variants (e.g., "WC Part Time Grad Cert - 3")
- Parent Tuition Discount variants

---

## 4. Housing Cost Override

Room cost defaults to the Program Costs table value, but can be overridden:

```
IF housing_location is empty:
    room_cost = Program_Costs[Room] for that program type
ELSE:
    room_cost = Housing_Costs[Price] for that location
```

Housing locations and per-semester prices:
- Off-Campus: $5,968
- Curtin: $4,638
- Hamilton: $4,039
- Martin: $4,638
- Nittany Apt - Garden: $5,499
- Nittany Apt - Townhomes: $5,715
- Simmons: $4,039
- Single: $6,029
- White Course Apartments: $5,751
- Beaver: $4,039

---

## 5. Max Award Calculation

```
Max NCAA Award = Program_Costs[Total Max NCAA Award]
    + IF(housing_override > 0, housing_override - Program_Costs[Room], 0)

Max PSU Award = Program_Costs[Total Max Award]  
    + IF(housing_override > 0, housing_override - Program_Costs[Room], 0)
```

If the athlete is part-time, the PT program type is used instead for the lookup.

---

## 6. The Waterfall Cascade

This is the core allocation logic. When an athlete gets a Dollar or Percentage scholarship, the system allocates the total dollar amount across cost categories in priority order. **Each category gets filled up to its max cost, then remaining dollars cascade to the next.**

The cascade order is:
1. **Tuition** → up to program's tuition cost
2. **Fees** → up to program's fees cost  
3. **Room** → up to housing cost (overridden or default)
4. **Greenberg Meals** → up to program's Greenberg amount ($1,440)
5. **Full Meals** → up to program's Full Meals amount ($1,730)
6. **Books** → up to program's Books amount ($400)
7. **COA** → up to program's COA amount ($2,662 or $0)

### Cascade Formula (per step):

```
Tuition_cascade = MIN(
    MAX(Program_Tuition - Element_Tuition_already_covered, 0),
    remaining_dollars
)

Fees_cascade = MIN(
    MAX(Program_Fees - Element_Fees_already_covered, 0),
    MAX(remaining_dollars - Tuition_cascade, 0)
)

Room_cascade = MIN(
    MAX(Housing_Cost - Element_Room_already_covered, 0),
    MAX(remaining_dollars - Tuition_cascade - Fees_cascade, 0)
)

// ... and so on for Greenberg, Full Meals, Books, COA
```

The `Element_X_already_covered` values come from the Elements mode — if the athlete is on Elements that include Tuition, then `Element_Tuition = Program_Tuition`, otherwise 0. The cascade then fills in the gaps.

For Dollar/Percentage mode, no elements are pre-covered, so the cascade allocates from scratch.

---

## 7. Greenberg 25% Rule

Special auto-top-up for Greenberg Meals:

```
IF (NCAA_Equiv >= 0.25) AND (Greenberg_amount < Program_Greenberg_cost):
    Greenberg_topup = Program_Greenberg_cost - Greenberg_amount
ELSE:
    Greenberg_topup = 0
```

This ensures any athlete on at least 25% scholarship gets full Greenberg meal plan coverage.

---

## 8. Per-Athlete Totals

For each semester (Fall/Spring separately):

```
Total_Amount = Sum of all element/cascade amounts + Alston + Greenberg_topup
NCAA_Equiv_Amount = Total_Amount - Alston
PSU_Equiv_Amount = Sum of Tuition through Books (no COA, no Alston)
NCAA_Equiv = NCAA_Equiv_Amount / Max_NCAA_Award
PSU_Equiv = PSU_Equiv_Amount / Max_PSU_Award
```

Annual totals combine both semesters:
```
Annual_Scholarship = Fall_Total + Spring_Total
Annual_NCAA_Equiv = Annual_NCAA_Equiv_Amount / (Fall_Max_NCAA + Spring_Max_NCAA)
```

---

## 9. Dashboard Aggregation

The Dashboard computes:

```
Scholarship_Actual = SUM of all athletes' Fall_Total + Spring_Total amounts
    (minus Excellence Fund Greenberg and Full Meals amounts, minus Books amounts)
Rev_Share_Actual = from RevShare sheet monthly totals
Alston_Actual = SUM of all athletes' Alston amounts
NIL_Count = count of athletes with NIL > 0 and on active roster with DSA flag
Excellence_Fund_Total = SUM of Excellence Fund amounts
    Split by: Greenberg flag, Full Meals flag, Other
```

Roster counts:
- Fall Active = COUNTIF roster status = "Y"
- On-Aid = COUNTIF scholarship > 0 AND (status = "Y" OR "DSA" OR "DSA-Post")
- DSA Count = COUNTIF status = "DSA" or "DSA-Post"
- Medical Exempt = COUNTIF exempt = "Y"

---

## 10. Roster Status Values

- `Y` = Active
- `E` = Exhausted eligibility (spring only typically)
- `DSA` = Developmental Student-Athlete (counts toward on-aid)
- `DSA-Post` = DSA post-enrollment (counts toward on-aid)
- Medical exemptions tracked separately via `Exempt` column

---

## 11. NCAA $2.5M Cap Tracking

The Dashboard tracks total NCAA cost per sport against the $2.5M cap:
```
Per-athlete NCAA contribution = NCAA_Equiv × (some flag for counting toward cap)
Total toward cap = SUM of per-athlete contributions
Cap remaining = $2,500,000 - Total toward cap
```

---

## 12. RevShare Sheet

Monthly tracker (July through June) per athlete:
- Manual entry of monthly disbursement amounts
- `Total Rev Share = SUM(July:June)`
- Dashboard pulls total from this sheet

---

## 13. Excellence Fund

Separate from scholarship:
- Per-athlete amount
- Flagged as Greenberg, Full Meals, or Other
- Dashboard sums by flag type

---

## 14. Meals Tracker

Per-athlete view showing:
- Greenberg $ (from Roster calculation)
- Full Meals $ (from Roster calculation)  
- Fall/Spring Housing locations
- Notes column with meal plan rules:
  - "SAs will receive GB and the 'full meals' category amount as a payout"
  - "On-Campus Walk On - Do SAs want to opt in to buying GBMP and MP4?"
  - "On-Campus - Will have full meal plan paid for by Athletics"
  - "Off-Campus but not on 25% - Do SAs want to purchase a GBMP?"
  - "Off-Campus - Will get Greenberg but no meals payout"
  - "Mid Year Enrollment"

---

## 15. Books Tracker

Simple view pulling Fall Books and Spring Books amounts per athlete from the Roster sheet.
