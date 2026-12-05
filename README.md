# Telecom QA Test Coverage Gap Analysis (Excel & Power Query)

A QA coverage analytics project built to map test automation across **12 features** and **6 Technology x Band groups** (`5G NR`, `LTE`, `NB-IoT`), separate active 90-day coverage from stale tests, filter out invalid technology/band combinations, and prioritize the **Top 5 coverage gaps** using customer ticket and usage evidence.

## 1. Business Problem & Objective

- **The Problem:** As a wireless test suite grows over time without a coverage map, engineers often add dozens of tests in easy-to-automate areas while leaving critical customer-facing features untested—or relying on "stale" tests that haven't executed in months.
- **The Objective:**
  1. Enforce a strict **90-day active coverage rule** (`last_run_date >= 2026-09-05`), flagging older tests as `Stale`.
  2. Build a visual **Coverage Heatmap** (`0` = Red, `1–2` = Orange, `3+` = Green, invalid combinations = Grey `N/A`) so gaps are visible within 10 seconds.
  3. Score every weak or empty cell using an evidence-based **Priority Score (0–9)**: `Customer Usage (0–3) + Ticket Score (0–3) + Business Risk (0–3)` to schedule the Top 5 gaps for next quarter.

## 2. Repository Structure

```text
telecom-test-coverage-gap-analysis/
├── README.md
├── data/
│   ├── test_catalog.csv                  <- 176 test cases with feature, tech, band group, last_run_date
│   ├── ticket_data.csv                   <- 21 customer ticket records by feature, tech, and band group
│   └── customer_usage.csv                <- Sales/support usage (0-3), risk (0-3), and field evidence
├── reports/
│   └── test_coverage_gap_analysis.xlsx   <- Multi-tab Excel workbook (Heatmap, Top-5 Scoring, Catalog)
└── assets/
    ├── coverage_heatmap.png              <- Screenshot of the 12x6 color-coded coverage matrix
    └── top5_gap_scoring.png              <- Screenshot of the ranked Top-5 gaps and priority bar chart
```

## 3. Data Quality & Coverage Audit

- **Active vs. Stale Separation:** Out of `176` total tests in `test_catalog.csv`, `165` ran within the last 90 days (`Active`) and `11` are `Stale` (`> 90` days old).
- **Tagging Completeness:** `163` of `165` active tests are tagged (`98.8%`), exceeding the `>= 95%` acceptance threshold (with `2` `Untagged` tests surfaced for cleanup).
- **Phantom Coverage Caught:** `NB-IoT PSM / eDRX` has `3` historical tests in the catalog, but all `3` are `> 100` days stale—correctly surfacing **`0` active tests (Red)** on the heatmap.
- **Invalid Combinations Excluded:** `14` unsupported combinations (such as `VoLTE / VoNR` or `Carrier Aggregation` on `NB-IoT`, and `Network Slicing` on `LTE`) are marked `N/A` in grey rather than counted as false gaps.

## 4. Formulas & Analytical Implementation (Excel & Power Query)

### Step 1: Test Catalog & Tagging Quality (`Test_Catalog`)
- **90-Day Active vs. Stale Flag (`F2`):**
  ```excel
  =IF(E2>=DATE(2026,9,5), "Active", "Stale")
  ```
- **Total Active Tests:**
  ```excel
  =COUNTIF(F2:F177, "Active")
  ```
- **Tagged Active Tests:**
  ```excel
  =COUNTIFS(F2:F177, "Active", B2:B177, "<>Untagged")
  ```
- **Active Tagged Rate (%):**
  ```excel
  =COUNTIFS(F2:F177, "Active", B2:B177, "<>Untagged") / COUNTIF(F2:F177, "Active")
  ```

### Step 2: Dynamic Coverage Matrix (`Coverage_Heatmap`)
- **Active Test Count per Feature x Tech x Band Group (`B3:G14`):**
  ```excel
  =COUNTIFS(Test_Catalog!$B$2:$B$177, $A3, Test_Catalog!$C$2:$C$177, B$1, Test_Catalog!$D$2:$D$177, B$2, Test_Catalog!$F$2:$F$177, "Active")
  ```
- **Total Active Tests per Feature (`H3`):**
  ```excel
  =SUM(B3:G3)
  ```
- **Stale Tests (>90 Days) per Feature (`I3`):**
  ```excel
  =COUNTIFS(Test_Catalog!$B$2:$B$177, $A3, Test_Catalog!$F$2:$F$177, "Stale")
  ```
- **Matrix Summary (`72` total cells):** `7` Red (`0` active tests), `14` Orange (`1–2` active tests), `37` Green (`3+` active tests), and `14` Grey (`N/A` invalid combinations).

### Step 3: Automated Gap Extraction & Priority Scoring (`Gap_Scoring_Top5`)
- **Active Tests Count (`E2`):**
  ```excel
  =COUNTIFS(Test_Catalog!$B$2:$B$177, B2, Test_Catalog!$C$2:$C$177, C2, Test_Catalog!$D$2:$D$177, D2, Test_Catalog!$F$2:$F$177, "Active")
  ```
- **Customer Usage Score `0–3` (`F2`):**
  ```excel
  =IF(COUNTIFS(Tickets_And_Usage!$G$2:$G$22, B2, Tickets_And_Usage!$H$2:$H$22, C2, Tickets_And_Usage!$I$2:$I$22, D2)=0, 1, SUMIFS(Tickets_And_Usage!$J$2:$J$22, Tickets_And_Usage!$G$2:$G$22, B2, Tickets_And_Usage!$H$2:$H$22, C2, Tickets_And_Usage!$I$2:$I$22, D2))
  ```
- **Ticket Score `0–3` (`G2` — `7+` tickets = `3`, `3–6` = `2`, `1–2` = `1`, `0` = `0`):**
  ```excel
  =IF(SUMIFS(Tickets_And_Usage!$E$2:$E$22, Tickets_And_Usage!$A$2:$A$22, B2, Tickets_And_Usage!$B$2:$B$22, C2, Tickets_And_Usage!$C$2:$C$22, D2)>=7, 3, IF(SUMIFS(Tickets_And_Usage!$E$2:$E$22, Tickets_And_Usage!$A$2:$A$22, B2, Tickets_And_Usage!$B$2:$B$22, C2, Tickets_And_Usage!$C$2:$C$22, D2)>=3, 2, IF(SUMIFS(Tickets_And_Usage!$E$2:$E$22, Tickets_And_Usage!$A$2:$A$22, B2, Tickets_And_Usage!$B$2:$B$22, C2, Tickets_And_Usage!$C$2:$C$22, D2)>=1, 1, 0)))
  ```
- **Business Risk Score `0–3` (`H2`):**
  ```excel
  =IF(COUNTIFS(Tickets_And_Usage!$G$2:$G$22, B2, Tickets_And_Usage!$H$2:$H$22, C2, Tickets_And_Usage!$I$2:$I$22, D2)=0, 1, SUMIFS(Tickets_And_Usage!$K$2:$K$22, Tickets_And_Usage!$G$2:$G$22, B2, Tickets_And_Usage!$H$2:$H$22, C2, Tickets_And_Usage!$I$2:$I$22, D2))
  ```
- **Total Priority Score `0–9` (`I2`):**
  ```excel
  =SUM(F2:H2)
  ```
- **Evidence Lookup (`J2`):**
  ```excel
  =XLOOKUP(B2&C2&D2, Tickets_And_Usage!$G$2:$G$22 & Tickets_And_Usage!$H$2:$H$22 & Tickets_And_Usage!$I$2:$I$22, Tickets_And_Usage!$L$2:$L$22, "Low/moderate customer usage")
  ```

## 5. Top 5 Recommended Coverage Gaps for Q1

| Rank | Feature | Technology | Band Group | Active Tests | Usage (0-3) | Ticket Score (0-3) | Risk (0-3) | Total Score (0-9) | Evidence |
| :---: | :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :--- |
| **1** | **NB-IoT PSM / eDRX** | NB-IoT | Low-Band (B8/B20) | 0 | 3 | 3 | 3 | **9** | 12 tickets (`SmartMeter Corp`); 80% meter usage; 3 tests >100d stale |
| **2** | **Emergency Call (eCall/911)** | 5G NR | Sub-6 FDD (n71/n28) | 0 | 3 | 3 | 3 | **9** | 14 carrier tickets (`Verizon / AT&T`); mandatory FCC/E911 compliance |
| **3** | **NTN (Non-Terrestrial)** | 5G NR | Sub-6 FDD (n71/n28) | 0 | 2 | 3 | 3 | **8** | 9 field tickets (`GlobalSat Tier-1`); Q1 satellite launch blocker |
| **4** | **Handover (Intra/Inter-RAT)** | 5G NR | mmWave (n258/n260) | 1 | 2 | 3 | 3 | **8** | 7 tickets (`Docomo / KDDI`); dense urban mobility drops |
| **5** | **VoLTE / VoNR** | 5G NR | Sub-6 FDD (n71/n28) | 2 | 3 | 3 | 2 | **8** | 8 tickets (`T-Mobile US`); high daily low-band voice traffic |

<img width="1172" height="627" alt="image" src="https://github.com/user-attachments/assets/44a63838-fb90-4327-afca-b730bad6a6f4" />
