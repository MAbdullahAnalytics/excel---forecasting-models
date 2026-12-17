# Demand Forecasting Models in Excel

How much should we plan to sell next month? This workbook answers that question with four forecasting models, starting with a simple moving average and ending with a regression on price and promotions. Every forecast is a live formula, so changing an input updates the results.

**Download:** [forecasting-models.xlsx](forecasting-models.xlsx)

**Tools:** Excel (`AVERAGE`, `INDEX`, `MATCH`, `LINEST`, `RSQ`, dropdowns, charts)

## The models

| Tab | Forecasts demand from | Data |
|---|---|---|
| Moving Average | Recent demand | 10 SKUs, 12 months |
| Linear Regression | Price | 4 SKUs, 6 months |
| Linear Regression 2 Drivers | Price only, with promotion data shown beside it and R² added | 4 SKUs, 6 months |
| Multiple Regression Model | Price and promotion together | Same data as the tab above |

## 1. Moving average

![Moving average tab](images/moving-average.png)

Each SKU has its own **MA Range**, the number of recent months to average. The formula reads that cell, so the window can be changed without rewriting anything:

```excel
=AVERAGE(INDEX($B3:M3,COLUMNS($B3:M3)-$AA3+1):M3)
```

After the first forecast month, the average includes earlier forecasts as well as actual demand.

**What it shows**

- **The window matters when demand shifts.** SKU_003 sold 100 units a month, then 160, 170 and 180. A 3-month window forecasts 170 for January. A 12-month window would forecast about 118.
- **One-off spikes distort the average.** SKU_007 normally sells 20 units, but two months at 100 push its January forecast to 33. Those months should be checked, and possibly cleaned, before forecasting.

## 2. Linear regression

![Linear regression tab](images/linear-regression.png)

`LINEST` finds the slope and baseline for each SKU, and the planned price gives the forecast:

```excel
=LINEST(D3:I3,D8:I8)      slope and baseline
=$R3+$Q3*J8               forecast = baseline + slope × price
```

**What it shows:** demand falls as price rises for all four SKUs. For SKU_002, each 1.0 increase in price goes with about 81 fewer units a month.

## 3. Checking whether price is enough

![Linear regression with R squared](images/linear-regression-2-drivers.png)

This tab uses a second dataset that also records promotions. The forecast still uses price only, and `RSQ` measures how much of the change in demand price explains.

**What it shows:** price explains 95% of the variation for SKU_001, but only 7% for SKU_002. SKU_002 needs another driver.

## 4. Multiple regression

![Multiple regression tab](images/multiple-regression.png)

Promotion is added as a second driver (1 = active, 0 = not active):

```excel
=LINEST(D3:I3,CHOOSE({1;2},D8:I8,D13:I13))      promotion slope, price slope, baseline
=$S3+($Q3*J13)+($R3*J8)                         forecast
```

`CHOOSE({1;2},…)` stacks the price and promotion rows so `LINEST` can read both. In Excel 365 and Google Sheets, `VSTACK(D8:I8,D13:I13)` does the same job.

| SKU | R² with price only | R² with price and promotion |
|---|---|---|
| SKU_001 | 0.95 | 0.95 |
| SKU_002 | 0.07 | 1.00 (0.997) |
| SKU_003 | 0.38 | 0.89 |
| SKU_004 | 0.02 | 0.02 |

**What it shows**

- **SKU_002 is driven by promotions.** A promotion adds about 207 units a month at the same price.
- **SKU_001 is driven by price.** Adding promotion changes almost nothing.
- **Neither driver explains SKU_004.** Its regression forecast should not be used for planning.

## Limits

- The data is sample data for learning, not real company sales.
- The regressions use only six months of history. With two drivers and six points, a high R² can be partly luck.
- R² shows how well a model fits the past. The forecasts have not been tested against later actual demand.
- Planned 2026 prices for SKU_003 in the second dataset (16.4 to 17.4) are far above its past prices (9.0 to 11.0), so that forecast is unreliable.
- The tabs use different sample datasets, so the moving average and regression results can't be compared directly.

## How to use it

1. Download and open `forecasting-models.xlsx`.
2. On **Moving Average**, change a value in **MA Range** (1 to 12) and watch the forecast update.
3. Pick a SKU from the dropdown in `O15` on **Moving Average** or `S14` on **Linear Regression** to update the chart.
4. On the regression tabs, change the 2026 prices or promotions to test a plan.

## Credit

I built this while learning demand forecasting from a video tutorial. The models and sample data follow that tutorial.

## Author

**Muhammad Ismail Abdullah**, Supply Chain Management graduate, University of Houston

[LinkedIn](https://www.linkedin.com/in/muhammadismailabdullah/) · [GitHub](https://github.com/MAbdullahAnalytics)
