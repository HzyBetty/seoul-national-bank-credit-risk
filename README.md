# 🏦 Seoul National Bank — Credit Risk & Loan Portfolio Optimization

> **Excel-based financial analysis project** | Risk modelling · Portfolio optimization · Decision analysis  
> *Master's-level case study rebuilt as a standalone analytics showcase*

---

## 📌 Project Overview

Small businesses rarely get rated by Moody's or S&P — yet banks must still decide who gets a loan, at what rate, and what to do when things go wrong. This project builds a **complete credit evaluation and portfolio optimization system entirely in Excel**, applied to 168 real loan applicants at a fictional Korean bank.

The analysis moves through four connected problems: scoring borrowers without external ratings, deciding how to handle defaults, stress-testing a single loan's risk profile, and finally optimizing the full $70M portfolio under realistic risk constraints.

---

## 📊 How the Analysis Flows

```mermaid
flowchart LR
    A([168 Loan\nApplications]) --> B[Score every\nborrower\nset interest rate]
    B --> C[Determine best\ndefault recovery\nstrategy per loan]
    C --> D[Deep-dive\none loan's full\nrisk profile]
    D --> E[Optimize the\n$70M portfolio\nunder risk limits]
    E --> F([Executive\nRecommendation])

    style A fill:#f0f4ff,stroke:#4a6fa5
    style F fill:#f0fff4,stroke:#3a8a5a
```

---

## 💡 Key Insights

### 1 · A scoring model can reliably proxy a missing credit rating
Because small businesses lack formal ratings, each borrower is evaluated on two axes: **industry-based business risk** and a **ratio-based financial risk score**. Three financial ratios — interest coverage, debt-to-assets (weighted 2×), and operating margin — are ranked against industry quartile benchmarks and aggregated into a score from 4 to 16, which maps to an implied bond rating (AAA through B) and a corresponding interest rate.

Across the 168 applicants, the average default probability is **17.79%** — but individual loans range from 0.60% (AAA) to 53.72% (B), illustrating how much the rating pipeline matters for pricing risk correctly.

> Debt-to-assets is weighted twice because it is the single strongest predictor of default — a heavily leveraged company has little buffer to absorb a bad quarter.

### 2 · The best default recovery strategy depends on the individual borrower
Three strategies are available when a loan defaults. Critically, the probability of eventual recovery is **not fixed** — it scales linearly with each borrower's financial risk score (4–16), meaning the optimal strategy shifts across the portfolio:

| Strategy | Mechanics | Recovery probability range |
|---|---|---|
| Liquidate | Collect 70% of total loan value immediately — certain | Fixed, certain |
| Partial Settlement | Collect 50% now; pursue remainder | 30%–50% on remainder (scales with financial score) |
| Wait and See | Wait for full repayment or lose everything | 55%–95% (scales with financial score) |

To illustrate: **Loan #24** (manufacturing, AA-rated, $748K requested) has a financial risk score of 14 — placing it in the top quartile. The optimal strategy is **Wait and See**, with a 88.33% recovery probability if default occurs. The result is an expected profit of **$32.69K** with a standard deviation of **$4.06K**, putting the 95% confidence interval at [$24.57K, $40.81K] — a low-risk, reliably profitable loan.

### 3 · Expected value optimization alone understates real-world risk
Using Excel Solver to maximize expected profit across all 168 applicants under the $70M budget yields a maximum expected profit of **$2,624.96K**, allocating across 16 low-to-medium risk groups and excluding the 6 highest-risk groups entirely.

However, running 1,000 Monte Carlo simulations (@Risk) against this "optimal" portfolio reveals a critical flaw: while the mean outcome matches the Solver result, **the actual total amount in default exceeds the 10% threshold in 22.1% of simulations** — far above the intended risk tolerance. Expected values smooth over the tail risk that matters most to a bank.

Switching to a **probability-constrained optimizer** (95% VaR) produces a much safer portfolio — defaults exceed the threshold in only 5% of scenarios — but at a cost: the optimal grant amount drops from $70M to **$888K above the risk-adjusted floor**, with many previously approved loan groups cut entirely. This trade-off between expected profit and risk coverage is the central tension in the final recommendation.

> The key takeaway for portfolio management: the choice of risk percentile is ultimately a business decision. A higher percentile means tighter risk control but lower expected returns — and the model can be re-run at any chosen threshold.

---

## 🔍 Visual Walkthrough

### Building the borrower scoring pipeline

Each of the 168 applications flows through the same automated pipeline, built with `VLOOKUP`, `MATCH`, and `OFFSET` against the reference tables — no manual lookups needed.

```mermaid
flowchart TD
    A([Loan Application]) --> B & C

    B[Business Risk\nLook up industry code]
    B --> B1["Low / Medium / High\ne.g. Agriculture = Low\nMining = High"]

    C[Financial Risk Score]
    C --> C1["Interest Coverage → score 1–4"]
    C --> C2["Debt-to-Assets → score 1–4, then ×2 ⬆"]
    C --> C3["Operating Margin → score 1–4"]
    C1 & C2 & C3 --> C4["Aggregate score 4–16\nTop 28% = Low risk\nBottom 28% = High risk"]

    B1 & C4 --> D{Bond Rating Matrix}
    D --> E["AAA / AA / A / BBB / BB / B"]
    E --> F["Interest rate\ne.g. BBB → 5.28%"]
    E --> G["Default probability ± uncertainty\ne.g. BBB → 10.3% ± 2.0%"]

    style A fill:#f0f4ff,stroke:#4a6fa5
    style D fill:#fff8e1,stroke:#f0a500
```

---

### Choosing the best default recovery strategy

Recovery probabilities scale linearly with each borrower's financial risk score (4–16), so the comparison is recalculated individually for every loan.

```mermaid
flowchart TD
    ROOT([💥 Borrower defaults\nTotal due = Principal + Interest]) --> L & P & W

    L["🔒 Liquidate\nCollect 70% of total due\nImmediate and certain"]

    P["🤝 Partial Settlement\nCollect 50% now\nPursue remainder"]
    P --> P2{"Remainder collected?"}
    P2 -->|"30–50% chance\n scales with financial score"| P3["Full recovery"]
    P2 -->|"50–70% chance"| P4["Partial loss"]

    W["⏳ Wait and See\nWait for full repayment"]
    W --> W2{"Full recovery?"}
    W2 -->|"55–95% chance\nscales with financial score"| W3["100% collected"]
    W2 -->|"5–45% chance"| W4["Total loss"]

    style ROOT fill:#fff0f0,stroke:#cc4444
    style P2 fill:#fff8e1,stroke:#f0a500
    style W2 fill:#fff8e1,stroke:#f0a500
    style P3 fill:#f0fff4,stroke:#3a8a5a
    style W3 fill:#f0fff4,stroke:#3a8a5a
    style W4 fill:#fff0f0,stroke:#cc4444
    style P4 fill:#fff5ee,stroke:#e07040
```

---

### Stress-testing a single loan's risk profile

Rather than treating default rate as a fixed number, this section models it as a **normal distribution** based on S&P historical data — producing a range of outcomes rather than a single point estimate.

```mermaid
flowchart LR
    A["Single loan\namount, rating,\nfinancial score"] --> B & C

    B["No default\nBank collects\nfull amount + interest"]

    C["Default occurs\nRate drawn from\nnormal distribution"]
    C --> C1["Apply optimal\nrecovery strategy"]
    C1 --> C2["Expected recovery\nadjusted for this\nborrower's financial score"]

    B & C2 --> D["Expected profit"]
    D --> E["Sensitivity analysis\nHow does profit shift as\ndefault rate varies?"]

    style A fill:#f0f4ff,stroke:#4a6fa5
    style E fill:#f0fff4,stroke:#3a8a5a
```

---

### Optimizing the full portfolio

With 168 applicants and a $70M budget, the bank cannot approve everyone. Solver finds the optimal approve/reject decision for each loan under three simultaneous constraints.

```mermaid
flowchart TD
    A["168 applicants\nEach with amount, expected\npayout, and default rate"] --> B

    B["🎯 Maximize total\nexpected payout\nacross approved loans"]
    B --> C{Three constraints}

    C --> C1["① Total approved ≤ $70M"]
    C --> C2["② Expected defaults\n≤ 10% of portfolio"]
    C --> C3["③ Uncollected losses\n≤ 20% of portfolio"]

    C1 & C2 & C3 --> D["Excel Solver\nGRG Nonlinear\nBinary decisions per loan"]
    D --> E["Optimal approved portfolio"]
    E --> F["Vary budget $50M → $90M\nto trace efficient frontier"]

    style B fill:#fff8e1,stroke:#f0a500
    style D fill:#f0f4ff,stroke:#4a6fa5
    style F fill:#f0fff4,stroke:#3a8a5a
```

---

## 📂 Repository Structure

```
seoul-national-bank-credit-risk/
│
├── README.md                              ← You are here
│
└── data/
    ├── SNB_Credit_Analysis.xlsx          ← Full Excel workbook (all tabs)
    └── SNB_Case_Description.pdf          ← Original Ivey case background
```

> 📝 Each analytical tab in the workbook contains an embedded write-up explaining the methodology, key findings, and business implications — the analysis and the model live side by side.

---

## 📊 Workbook Tab Guide

For full business context, see `SNB_Case_Description.pdf` in the `data/` folder. The Excel workbook tabs follow this structure:

| Tab | Purpose |
|-----|---------|
| `00_Loan_Data` | Raw data for all 168 loan requests — amounts, industry codes, financial ratios |
| `01_Reference_Tables` | Quartile cut-off tables, bond rating matrix, interest rate spreads, S&P default rates |
| `02_Borrower_Scoring` | Automated scoring pipeline — outputs bond rating, default rate, and interest rate for all 168 loans |
| `03_Default_Recovery_Strategy` | Expected recovery calculations for all three strategies; optimal strategy identified per loan |
| `04_Single_Loan_Risk_Profile` | Full profit and risk analysis for one selected loan under default uncertainty |
| `05_Single_Loan_Calculations` | Supporting scenario tables and distribution workings |
| `06_Portfolio_Optimizer` | Solver setup — decision variables, objective, and all three constraints |
| `07_Risk_Group_Segments` | Loans grouped by bond rating and financial risk score to reduce optimization complexity |
| `08_Optimization_Results` | Efficient frontier data, interpretation of Solver outputs, and executive summary |
| `09_Optimizer_Unconstrained` | Baseline Solver run — maximize return with no risk limits |
| `10_Optimizer_Risk_Constrained` | Solver run with 10% default and 20% loss constraints enforced |
| `11_Optimizer_Portfolio_Sizing` | Iterative optimization across budget sizes; produces efficient frontier |

---

## 🛠️ Technical Skills Demonstrated

- **Excel Solver** — binary and nonlinear optimization with multi-constraint portfolio allocation
- **Lookup formulas** — `VLOOKUP`, `MATCH`, `OFFSET` for a fully automated scoring pipeline
- **Statistical modelling** — normal distribution for default uncertainty; expected value with conditional probabilities
- **Decision analysis** — probability-weighted payoff comparison with borrower-specific adjustments
- **Pivot tables** — risk tier segmentation to simplify the optimization problem
- **Data visualization** — efficient frontier chart; scenario comparison tables

---

## 🚀 How to Use This File

1. **Download** `SNB_Credit_Analysis.xlsx` from the `data/` folder — open `SNB_Case_Description.pdf` alongside it for business context
2. Open in **Microsoft Excel** (Solver required — enable via *File → Options → Add-ins → Solver Add-in*)
3. Start with `00_Loan_Data` and `01_Reference_Tables` to understand the inputs
4. Work through tabs `02` → `03` → `04/05` → `06` through `11` in order — each analytical tab includes an embedded write-up with findings and methodology
5. To re-run the constrained optimization: open `10_Optimizer_Risk_Constrained` → *Data → Solver → Solve*

> ⚠️ Solver results may vary slightly across Excel versions. `10_Optimizer_Risk_Constrained` documents the expected output for reference.

---

## 👤 About

Completed as part of **RSM8414: Tools for Probabilistic Models and Prescriptive Analytics** at the **University of Toronto, Rotman School of Management**. Adapted here as a portfolio demonstration of applied Excel analytics in financial decision-making.

**Connect:** [LinkedIn](https://www.linkedin.com/in/zhongyihu/) · [GitHub Profile](https://hzybetty.github.io/)

---

*Case source: "Seoul National Bank: The Chief Credit Officer's Tough Decisions," Ivey Publishing (9B11E013). Used for educational purposes.*
