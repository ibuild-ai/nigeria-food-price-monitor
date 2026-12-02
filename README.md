# Nigeria Food Price Monitor (Excel)

**An interactive Excel dashboard that tracks retail prices for 26 staple foods in North-East Nigeria from January 2019 to November 2026. It shows what happened to household food costs before and after the petrol subsidy was removed in May 2023.**

![Dashboard](images/excel-dashboard.png)

🗣️ **[Findings briefing (PDF)](deck/Food_Price_Briefing.pdf)** · [PowerPoint](deck/Food_Price_Briefing.pptx) · 📥 **[Download the workbook](Nigeria_Food_Price_Monitor.xlsx)** · 📄 [Dashboard as PDF](images/excel-dashboard.pdf)

## Key findings

| | |
|---|---|
| **Food basket cost rose more than 5×** | An 8-item basket (rice, beans, yam, palm oil, tomatoes, onions, maize flour, eggs) averaged **₦3,717 in 2019** and **₦20,063 in 2025** |
| **2024 was the shock year** | Most staples rose **80–200% in one year**: white beans +187%, sugar +267%, yam +146% |
| **Removing the subsidy changed the trend** | Local rice is up **61% since May 2023** and **315% since 2019**, about 20% a year |
| **2026 is mixed** | Grains are easing (local rice −17%, sorghum −20%, maize flour −15% year to date), but protein and sugar are still rising (fish +77%, sugar +96%) |
| **Fish rose the most since May 2023** | **+559%**, followed by onions (+289%) and yam (+263%) |

## What's in the workbook

| Sheet | What it does |
|---|---|
| **Dashboard** | Drop-downs for commodity and state. KPI cards (latest price, 12-month change, change since May 2023, change since 2019 with the annual rate), a trend chart against the regional average, a top-10 ranking of price rises and a basket chart |
| **Commodity Summary** | Before and after prices for every commodity, % changes with colour scales, ranking, filters |
| **YoY Heatmap** | Year-on-year change by commodity and year, comparing the same months each year (diverging colour scale) |
| **Food Basket** | Edit the quantities to model a household's own basket; cost and index (2019 = 100) by year |
| **Data** | 5,055 rows in a structured Excel Table (`tblPrices`) |
| **About** | Source, method and notes |

**Excel skills shown:** structured tables and references, `AVERAGEIFS` / `COUNTIFS` with date windows, `INDEX`/`MATCH`, `EDATE`, `RANK` with tie-breaks, named ranges, data validation drop-downs, conditional formatting (colour scales), dynamic charts, and dashboard layout and design.

## Data and method

- **Source:** [WFP VAM food prices for Nigeria](https://data.humdata.org/dataset/wfp-food-prices-for-nigeria), via the Humanitarian Data Exchange (CC BY-IGO)
- **Scope:** retail prices only. A state's monthly price is the median across its reporting markets.
- **Why the North-East:** WFP covered 13 states until January 2023 but only **Borno and Yobe** continuously since then. Averaging across a changing set of states would mix price changes with coverage changes, so the regional figure uses Borno and Yobe only. Adamawa is included for comparison.
- **Units:** prices are compared over time, not across commodities, because units differ by item (for example, rice per 2.7 kg measure).

## Rebuild

```bash
python scripts/build_workbook.py path/to/wfp_food_prices_nga.csv
```

Python only reshapes the raw file into the `Data` table. Every figure on the other sheets is a live Excel formula. `scripts/render_excel.ps1` recalculates the workbook in Excel and exports the images.

---
Abduljaleel AbdulSamad · [Portfolio](https://ibuild-ai.github.io/data-portfolio/) · [LinkedIn](https://www.linkedin.com/in/ibuild-ai)
