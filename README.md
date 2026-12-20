# Material Price Variance Analysis — Smurfit Westrock

Applying **Standard costing** to a real company: how much did changes in raw-material and energy prices in 2025 help or hurt **Smurfit Westrock**, the Dublin-headquartered paper-packaging group, compared with a 2024 standard?

Built in **Excel + VBA**, using free public price data from **FRED**, with an optional switch to **Bloomberg** data.

---


## Key result

| Input | Price variance (2025 vs FY2024 standard) |
|---|---|
| Recovered fibre (OCC) | **+418M USD** favourable |
| European natural gas | **−39M USD** adverse |
| **Total** | **≈ +379M USD favourable** |

Cheaper recovered fibre more than made up for higher gas prices. The net benefit is equivalent to about **7.7% of FY2025 Adjusted EBITDA** (USD 4,939M).

![Material price variances by quarter, 2025 vs FY2024 standard](variance_chart.png)

---

## Method

**Standard price:** average FY2024 market price for each input.
**Actual price:** average market price for each quarter of 2025.

Material price variance:

```
MPV = (Standard price − Actual price) × Actual quantity
```

A positive result is **favourable** (the input cost less than standard) and a negative result is **adverse**.

Actual quantity is estimated as quarterly production × input consumption per tonne (see Assumptions).

### Data sources

| Input | Series | Source |
|---|---|---|
| Recovered fibre / OCC | `WPU0912` (PPI, recovered paper) | FRED, St. Louis Fed |
| European natural gas | `PNGASEUUSDM` | FRED / IMF |

Prices are downloaded from FRED's public CSV endpoint, so no API key is needed.

---

## Validation against management commentary

The `Validation` sheet compares the model with what Smurfit Westrock management said about input costs in its **Q3 2025** results.

- The **direction** matches: lower fibre costs helped and energy costs hurt.
- The modelled **OCC benefit is about 3× management's figure**. The likely causes are:
  - the production volume assumption (below)
  - the PPI index tracking US prices, while a large share of the group's fibre is bought in Europe
  - hedging, contracts and timing lags that market averages don't show

The gap is the most useful part of the project: it shows where a simple standard-costing model stops matching reality and what a management accountant would need to look into next.

---

## Assumptions and limitations

- **FY2024 OCC price of USD 95/t** converts the PPI index into USD per tonne. The OCC variance scales directly with it: at USD 80/t, the benefit falls from about +418M to about +350M.
- **Production volume of 5.5 Mt per quarter** is the weakest input. It is a top-down estimate, and refining it from segment disclosures is the next step.
- Market index prices stand in for the prices the company actually paid.
- The model covers price variance only. Usage, mix and yield variances would need plant-level data, which isn't public.
- The VBA loader uses `MSXML2` and `Scripting.Dictionary`, so it runs on **Windows Excel only**.
- Bloomberg tickers are left blank and the Bloomberg mode hasn't been tested on a Terminal yet.

---

## Repository structure

```
├── SmurfitWestrock_P1_Price_Variances.xlsx   # main workbook
├── variance_chart.png                        # chart used in this README
├── vba/
│   └── PriceLoader.bas                       # data loader (FRED / Bloomberg switch)
└── README.md
```

## How to use

1. Download `SmurfitWestrock_P1_Price_Variances.xlsx` and open it in Excel for Windows.
2. Import the macro: Alt+F11 → File → Import File → `vba/PriceLoader.bas`. Then save the workbook as `.xlsm` and enable macros.
3. On the `Config` sheet, choose the data source in B3 and set each driver's Bloomberg ticker and FRED series. Any driver without a Bloomberg ticker falls back to FRED automatically.
4. Press **Alt+F8** and run `LoadPrices`. Monthly prices load into the `Prices` sheet, and the variance and validation sheets recalculate.

To view the code without opening Excel, see [`vba/PriceLoader.bas`](vba/PriceLoader.bas).

---
## Skills demonstrated

- CIMA P1: standard costing, variance analysis, interpreting favourable and adverse results
- Turning public market data into a cost-performance view of a real company
- Excel modelling and VBA automation (HTTP requests, CSV parsing)
- Checking a model against management disclosures and explaining the gaps

---

*Independent educational project based on public data only. Not affiliated with or endorsed by Smurfit Westrock. Figures are estimates and are not investment advice.*

**Author:** Vicente Nieto Giménez — Financial Analyst, CIMA (part-qualified), Dublin
