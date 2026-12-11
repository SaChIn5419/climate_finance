# GCF Annex 11 Economic & Financial Analysis: Decentralized Solar Cold-Chain Network (India)

**Workbook:** [`GCF_Solar_Cold_Storage_EFA.xlsx`](GCF_Solar_Cold_Storage_EFA.xlsx)  
**Scale:** 50 × 10 MT solar-powered cold storage hubs (500 MT total capacity), 15-year economic lifetime  
**Total CAPEX:** $5,000,000 ($100,000/unit) + $400,000 Year-8 battery/thermal replacement

---

## Executive Memo (GCF Investment Justification)

### 1. Investment Thesis & Financial Additionality
Rural decentralized solar cold storage in India faces a classic climate-finance viability gap: high upfront capital expenditure ($5.00M across 50 hubs) combined with a $400,000 Year-8 battery/thermal storage overhaul yields an **Unblended Project FIRR of 5.07%** and an **Unblended FNPV of -$1,307,502** at a 10.0% commercial hurdle rate (WACC). Even with steady-state rental revenues of $760,000/yr ($15,200/unit/yr at 75% utilization) and $250,000/yr in O&M, standalone cash flows cannot recover commercial debt and equity costs within a 15-year horizon. Consequently, commercial banks and private agri-infra investors will not finance the network on market terms without concessional climate intervention.

### 2. Blended Finance Justification (Minimum Concessionality)
Deploying a blended structure of **25% GCF Grant ($1,250,000)** and **45% GCF Concessional Debt ($2,250,000 at 3.0% p.a., 10-year amortizing tenor)** is the minimum concessionality needed to crowd in **30% local private/FPO equity ($1,500,000)**. Annual GCF debt service of **$263,769/yr** against **$510,000/yr** in EBITDA maintains a **Minimum DSCR of 1.93x** across Years 1–10—comfortably above the standard 1.25x lender covenant—while lifting the **Blended Equity IRR to 15.33%** and **Blended Equity NPV to +$571,753** (at the 10.0% hurdle rate), clearing the commercial return threshold without creating windfall private profits.

### 3. Economic & Climate Impact
While commercially unbankable on a standalone financial basis (**-$1.31M FNPV**), the project delivers strong societal value with an **Economic NPV (ENPV) of +$2,952,375** at the 6.0% Social Discount Rate, an **Economic IRR (EIRR) of 14.14%**, and a **Benefit-Cost Ratio (BCR) of 1.38x**. These returns are driven by **$250,000/yr in avoided post-harvest horticultural spoilage** (ICAR-CIPHET / NABCONS benchmarks) and **1,250 tCO₂e/yr** (**18,750 tCO₂e** over 15 years) in displaced off-grid diesel generation—valued using the World Bank Shadow Price of Carbon ($60/tCO₂e in Year 1, escalating 2.0%/yr)—at a **GCF grant abatement cost of $66.67/tCO₂e**.

### 4. Key Risks & Mitigation
Two-way sensitivity testing confirms that **utilization/revenue shortfall** is the primary financial downside risk: a **-15% revenue drop** at base CAPEX compresses the **Blended Equity IRR from 15.33% to 7.17%** (below the 10.0% hurdle rate), and simultaneous +10% CAPEX overrun with -10% revenue pushes Equity IRR to **7.24%**. Conversely, economic viability remains robust across all tested shocks (**EIRR 10.9%–16.7%** even at $40/tCO₂e carbon pricing and $150k/yr avoided loss). To mitigate utilization risk, the executing entity should lock in **multi-year anchor off-take and storage agreements with Farmer Producer Organizations (FPOs)** and state horticulture cooperatives, paired with multi-commodity crop rotation (tomatoes, mangoes, dairy) to sustain ≥75% year-round occupancy.

---

## Workbook Structure & Data Sources

| Tab | Contents |
| --- | --- |
| `Inputs_Assumptions` | Blue hardcoded project parameters, `Source / Justification` citations, and live World Bank API India macro benchmarks (`PA.NUS.FCRF`, `FR.INR.LEND`, `FP.CPI.TOTL.ZG`), SBI 1-Yr MCLR, and CEA v20.0 Grid EF |
| `Financial_Model` | Years 0–15 Unblended Project cash flows (Block A: FIRR, FNPV) and GCF Debt Schedule + Blended Equity cash flows (Block B: `PMT`/`IPMT`/`PPMT`, DSCR, Equity IRR, Equity NPV) |
| `Economic_Model` | Unblended resource flows + avoided post-harvest food loss + escalating World Bank shadow carbon benefits (EIRR, ENPV @ 6% SDR, BCR, lifetime tCO₂e, grant $/tCO₂e) |
| `Sensitivity_Dashboard` | 8-KPI executive summary table + live-formula 2-way sensitivity matrices (Equity IRR: CAPEX vs. Revenue; EIRR: Shadow Carbon Price vs. Avoided Loss) |

### Authoritative Public Sources Cited
- **World Bank Open Data API (`IND`)**: Official FX (`87.16 INR/USD`, 2025), Lending Rate (`8.57%`, 2022), CPI Inflation (`2.40%`, 2025)
- **RBI / SBI & ADB EFA Guidelines (2017)**: SBI 1-Yr MCLR (`8.85%`), 10.0% commercial hurdle rate, 6.0% Social Discount Rate
- **NHB / MIDH Cost Norms & Efficiency for Access**: 10 MT solar cold-storage unit CAPEX and 5.0% annual O&M norms
- **NABARD & ICAR-CIPHET / NABCONS (2015 / 2022)**: 75% cold-chain utilization, storage tariffs, and 10%–16% post-harvest F&V spoilage benchmarks
- **IPCC (2006) & CEA India v20.0 (2024)**: `2.68 kg CO₂/L` diesel EF and `0.727 tCO₂/MWh` grid EF reference
- **World Bank Guidance Note**: Shadow Price of Carbon (`$60/tCO₂e` Yr 1, escalating `2.0%/yr`)

### Repository Contents
- `GCF_Solar_Cold_Storage_EFA.xlsx` — 4-tab GCF Annex 11 EFA workbook (`Inputs_Assumptions`, `Financial_Model`, `Economic_Model`, `Sensitivity_Dashboard`)
- `wb_macro_cache.json` — World Bank Open Data API (`IND`) snapshot and cited public benchmark metadata
- `README.md` — 1-page executive memo and methodology summary
