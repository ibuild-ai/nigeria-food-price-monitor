"""Build the Nigeria Food Price Monitor workbook from the WFP/HDX price file.

Python only reshapes the raw file into a tidy monthly table. Every number on the
dashboard, summary and heatmap sheets is an Excel formula, so the workbook stays
live: pick a commodity and a state and everything recalculates.

Usage: python scripts/build_workbook.py <path-to-wfp_food_prices_nga.csv>
"""

from __future__ import annotations

import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "Nigeria_Food_Price_Monitor.xlsx"

START = "2019-01-01"
SUBSIDY_MONTH = "2023-05-01"  # petrol subsidy removal announced 29 May 2023
CORE = ["Borno", "Yobe"]  # the only states WFP reports continuously from 2019 to today
STATES = ["Adamawa", "Borno", "Yobe"]
BASKET = ["Rice (local)", "Beans (white)", "Yam", "Oil (palm)", "Tomatoes", "Onions", "Maize flour", "Eggs"]

NAVY, INK, MUTED = "0F2A44", "1F2933", "6B7785"
ACCENT, ACCENT_SOFT, LINE = "E07A1F", "FCEBDC", "D9DEE5"
WHITE, PANEL = "FFFFFF", "F5F7FA"

thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def tidy(raw_csv: Path) -> pd.DataFrame:
    df = pd.read_csv(raw_csv)
    df = df[~df["date"].astype(str).str.startswith("#")]
    df["date"] = pd.to_datetime(df["date"])
    df = df[(df["pricetype"] == "Retail") & (df["date"] >= START)]
    # keep commodities that are tracked through to the latest month
    last = df.groupby("commodity")["date"].max()
    first = df.groupby("commodity")["date"].min()
    keep = last[(last == df["date"].max()) & (first <= pd.Timestamp("2019-03-01"))].index
    df = df[df["commodity"].isin(keep)]
    df = df[df["admin1"].isin(STATES)]
    df["month"] = df["date"].dt.to_period("M").dt.to_timestamp()
    out = (
        df.groupby(["month", "admin1", "commodity", "category", "unit"], as_index=False)
        .agg(price=("price", "median"), markets=("market", "nunique"))
        .rename(columns={"admin1": "state"})
    )
    out["price"] = out["price"].round(2)
    out["category"] = out["category"].str.title()
    out["panel"] = out["state"].map(lambda s: "Core" if s in CORE else "Partial")
    return out.sort_values(["commodity", "state", "month"]).reset_index(drop=True)


def style_header(ws, row, col_from, col_to, fill=NAVY):
    for c in range(col_from, col_to + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX


def build(data: pd.DataFrame) -> Workbook:
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    summ = wb.create_sheet("Commodity Summary")
    heat = wb.create_sheet("YoY Heatmap")
    basket = wb.create_sheet("Food Basket")
    calc = wb.create_sheet("Calc")
    raw = wb.create_sheet("Data")
    lists = wb.create_sheet("Lists")
    about = wb.create_sheet("About")

    commodities = sorted(data["commodity"].unique())
    states = sorted(data["state"].unique())
    months = pd.date_range(data["month"].min(), data["month"].max(), freq="MS")
    latest = months[-1]
    units = data.groupby("commodity")["unit"].first()
    cats = data.groupby("commodity")["category"].first()

    # ---------------- Data (Excel table) ----------------
    headers = ["Month", "Year", "State", "Commodity", "Category", "Unit", "Price_NGN", "Markets", "Panel"]
    raw.append(headers)
    for r in data.itertuples(index=False):
        raw.append([r.month.to_pydatetime(), r.month.year, r.state, r.commodity, r.category, r.unit, r.price, r.markets, r.panel])
    n = len(data) + 1
    tbl = Table(displayName="tblPrices", ref=f"A1:I{n}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    raw.add_table(tbl)
    for row in raw.iter_rows(min_row=2, max_row=n, min_col=1, max_col=1):
        row[0].number_format = "mmm yyyy"
    for row in raw.iter_rows(min_row=2, max_row=n, min_col=7, max_col=7):
        row[0].number_format = "#,##0.00"
    for i, w in enumerate([11, 7, 14, 22, 20, 9, 12, 9, 9], 1):
        raw.column_dimensions[get_column_letter(i)].width = w
    raw.freeze_panes = "A2"

    # ---------------- Lists ----------------
    lists["A1"], lists["B1"], lists["C1"] = "Commodity", "State", "Month"
    style_header(lists, 1, 1, 3)
    for i, c in enumerate(commodities, 2):
        lists.cell(row=i, column=1, value=c)
    lists.cell(row=2, column=2, value="North-East")
    for i, s in enumerate(states, 3):
        lists.cell(row=i, column=2, value=s)
    for i, m in enumerate(months, 2):
        lists.cell(row=i, column=3, value=m.to_pydatetime()).number_format = "mmm yyyy"
    lists.column_dimensions["A"].width = 24
    lists.column_dimensions["B"].width = 16
    lists.column_dimensions["C"].width = 12
    wb.defined_names["CommodityList"] = DefinedName("CommodityList", attr_text=f"Lists!$A$2:$A${len(commodities) + 1}")
    wb.defined_names["StateList"] = DefinedName("StateList", attr_text=f"Lists!$B$2:$B${len(states) + 2}")
    wb.defined_names["MonthList"] = DefinedName("MonthList", attr_text=f"Lists!$C$2:$C${len(months) + 1}")

    def avg_price(commodity_ref: str, month_ref: str, state_ref: str | None = None) -> str:
        base = f"tblPrices[Price_NGN],tblPrices[Commodity],{commodity_ref},tblPrices[Month],{month_ref}"
        if state_ref is None:
            return f'IFERROR(AVERAGEIFS({base},tblPrices[Panel],"Core"),NA())'
        return (
            f'IFERROR(IF({state_ref}="North-East",AVERAGEIFS({base},tblPrices[Panel],"Core"),'
            f"AVERAGEIFS({base},tblPrices[State],{state_ref})),NA())"
        )

    # ---------------- Dashboard ----------------
    dash.sheet_view.showGridLines = False
    for col, w in {"A": 2, "B": 18, "C": 18, "D": 18, "E": 18, "F": 18, "G": 2, "H": 26, "I": 12, "J": 14, "K": 14, "L": 2}.items():
        dash.column_dimensions[col].width = w
    dash.merge_cells("B1:K1")
    dash["B1"] = "Nigeria Food Price Monitor: North-East markets"
    dash["B1"].font = Font(size=22, bold=True, color=NAVY)
    dash.merge_cells("B2:K2")
    dash["B2"] = (
        f"Retail prices for {len(commodities)} staples in {len(states)} North-East states, "
        f"Jan 2019 to {latest:%b %Y}. North-East = Borno + Yobe average. Source: WFP VAM via HDX."
    )
    dash["B2"].font = Font(size=11, color=MUTED)
    dash.row_dimensions[1].height = 34

    dash["B4"], dash["B5"] = "Commodity", "State"
    for ref in ("B4", "B5"):
        dash[ref].font = Font(bold=True, color=INK)
    dash["C4"], dash["C5"] = "Rice (local)", "North-East"
    for ref in ("C4", "C5"):
        dash[ref].fill = PatternFill("solid", fgColor=ACCENT_SOFT)
        dash[ref].font = Font(bold=True, color=NAVY, size=12)
        dash[ref].border = BOX
    dash.merge_cells("C4:D4")
    dash.merge_cells("C5:D5")
    dv1 = DataValidation(type="list", formula1="=CommodityList", allow_blank=False)
    dv2 = DataValidation(type="list", formula1="=StateList", allow_blank=False)
    dash.add_data_validation(dv1)
    dash.add_data_validation(dv2)
    dv1.add("C4")
    dv2.add("C5")
    dash["E4"] = "◀ pick a commodity and a state"
    dash["E4"].font = Font(italic=True, color=MUTED)
    dash["E5"] = '="Unit: "&IFERROR(INDEX(tblPrices[Unit],MATCH($C$4,tblPrices[Commodity],0)),"")'
    dash["E5"].font = Font(color=MUTED)

    # KPI cards: label row 7, value row 8, note row 9
    latest_ref = "Calc!$B$1"
    kpis = [
        ("Latest price (₦)", f"=INDEX(Calc!$B:$B,MATCH({latest_ref},Calc!$A:$A,0))", "#,##0", '="as of "&TEXT(Calc!$B$1,"mmm yyyy")'),
        ("12-month change", "=IFERROR(B8/INDEX(Calc!$B:$B,MATCH(EDATE(Calc!$B$1,-12),Calc!$A:$A,0))-1,NA())", "+0%;-0%;0%", '="vs "&TEXT(EDATE(Calc!$B$1,-12),"mmm yyyy")'),
        ("Since May 2023", "=IFERROR(B8/INDEX(Calc!$B:$B,MATCH(DATE(2023,5,1),Calc!$A:$A,0))-1,NA())", "+0%;-0%;0%", '="vs May 2023"'),
        ("Since Jan 2019", "=IFERROR(B8/INDEX(Calc!$B:$B,MATCH(DATE(2019,1,1),Calc!$A:$A,0))-1,NA())", "+0%;-0%;0%", '="about "&TEXT(IFERROR((1+E8)^(1/((Calc!$B$1-DATE(2019,1,1))/365.25))-1,0),"0%")&" a year"'),
    ]
    for i, (label, formula, fmt, note) in enumerate(kpis):
        col = 2 + i
        c_label = dash.cell(row=7, column=col, value=label)
        c_val = dash.cell(row=8, column=col, value=formula)
        c_note = dash.cell(row=9, column=col, value=note)
        for c in (c_label, c_val, c_note):
            c.fill = PatternFill("solid", fgColor=PANEL)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_label.font = Font(color=MUTED, size=10)
        c_val.font = Font(bold=True, size=20, color=NAVY if i == 0 else ACCENT)
        c_val.number_format = fmt
        c_note.font = Font(color=MUTED, size=9)
    dash.row_dimensions[8].height = 32

    # Ranking table (from Commodity Summary)
    dash["B10"] = "Monthly retail price (₦): selected state vs North-East average"
    dash["B10"].font = Font(bold=True, color=NAVY, size=12)
    dash["H4"] = "Biggest rises since May 2023 (North-East)"
    dash["H4"].font = Font(bold=True, color=NAVY, size=12)
    for c, h in zip("HIJK", ["Commodity", "Unit", "Price now (₦)", "Change"]):
        dash[f"{c}5"] = h
    style_header(dash, 5, 8, 11)
    for k in range(1, 11):
        r = 5 + k
        m = f"MATCH({k},'Commodity Summary'!$L:$L,0)"
        dash[f"H{r}"] = f"=INDEX('Commodity Summary'!$A:$A,{m})"
        dash[f"I{r}"] = f"=INDEX('Commodity Summary'!$C:$C,{m})"
        dash[f"J{r}"] = f"=INDEX('Commodity Summary'!$G:$G,{m})"
        dash[f"K{r}"] = f"=INDEX('Commodity Summary'!$J:$J,{m})"
        dash[f"J{r}"].number_format = "#,##0"
        dash[f"K{r}"].number_format = "+0%;-0%"
        for c in "HIJK":
            dash[f"{c}{r}"].border = BOX
            dash[f"{c}{r}"].alignment = Alignment(vertical="center")
    dash.conditional_formatting.add(
        "K6:K15", ColorScaleRule(start_type="min", start_color="FFF4E8", end_type="max", end_color="E07A1F")
    )

    # ---------------- Calc (chart feed) ----------------
    calc["A1"], calc["B1"] = "Latest month", "=MAX(tblPrices[Month])"
    calc["B1"].number_format = "mmm yyyy"
    calc["A3"], calc["B3"], calc["C3"] = "Month", "Selected", "North-East"
    style_header(calc, 3, 1, 3)
    for i, m in enumerate(months, 4):
        calc.cell(row=i, column=1, value=m.to_pydatetime()).number_format = "mmm yyyy"
        calc.cell(row=i, column=2, value="=" + avg_price("Dashboard!$C$4", f"$A{i}", "Dashboard!$C$5")).number_format = "#,##0"
        calc.cell(row=i, column=3, value="=" + avg_price("Dashboard!$C$4", f"$A{i}")).number_format = "#,##0"
    last_calc = 3 + len(months)
    calc.column_dimensions["A"].width = 14
    calc.column_dimensions["B"].width = 12
    calc.column_dimensions["C"].width = 12

    line = LineChart()
    line.title = None
    line.height, line.width = 9.5, 17.5
    line.y_axis.numFmt = "#,##0"
    line.x_axis.number_format = "mmm yy"
    line.x_axis.majorTimeUnit = "months"
    line.add_data(Reference(calc, min_col=2, max_col=3, min_row=3, max_row=last_calc), titles_from_data=True)
    line.set_categories(Reference(calc, min_col=1, min_row=4, max_row=last_calc))
    line.series[0].graphicalProperties.line.solidFill = ACCENT
    line.series[0].graphicalProperties.line.width = 28000
    line.series[1].graphicalProperties.line.solidFill = "9AA5B1"
    line.series[1].graphicalProperties.line.dashStyle = "dash"
    line.series[0].smooth = False
    line.series[1].smooth = False
    line.legend.position = "t"
    line.x_axis.delete = False
    line.y_axis.delete = False
    dash.add_chart(line, "B11")

    # ---------------- Commodity Summary ----------------
    hdr = ["Commodity", "Category", "Unit", "Jan 2019 (₦)", "May 2023 (₦)", "12 months ago (₦)", "Latest (₦)",
           "Change since 2019", "Change, 12 months", "Change since May 2023", "Core states reporting", "Rank (since May 2023)"]
    summ.append(hdr)
    style_header(summ, 1, 1, len(hdr))
    summ.row_dimensions[1].height = 32
    for i, c in enumerate(commodities, 2):
        summ.cell(row=i, column=1, value=c)
        summ.cell(row=i, column=2, value=cats[c])
        summ.cell(row=i, column=3, value=units[c])
        summ.cell(row=i, column=4, value="=" + avg_price(f"$A{i}", "DATE(2019,1,1)"))
        summ.cell(row=i, column=5, value="=" + avg_price(f"$A{i}", "DATE(2023,5,1)"))
        summ.cell(row=i, column=6, value="=" + avg_price(f"$A{i}", "EDATE(Calc!$B$1,-12)"))
        summ.cell(row=i, column=7, value="=" + avg_price(f"$A{i}", "Calc!$B$1"))
        summ.cell(row=i, column=8, value=f'=IFERROR(G{i}/D{i}-1,"")')
        summ.cell(row=i, column=9, value=f'=IFERROR(G{i}/F{i}-1,"")')
        summ.cell(row=i, column=10, value=f'=IFERROR(G{i}/E{i}-1,"")')
        summ.cell(row=i, column=11, value=f'=COUNTIFS(tblPrices[Commodity],$A{i},tblPrices[Month],Calc!$B$1,tblPrices[Panel],"Core")')
        last = len(commodities) + 1
        summ.cell(row=i, column=12, value=f'=IF(ISNUMBER(J{i}),RANK(J{i},$J$2:$J${last},0)+COUNTIF($J$2:J{i},J{i})-1,"")')
        for col in range(4, 8):
            summ.cell(row=i, column=col).number_format = "#,##0"
        for col in range(8, 11):
            summ.cell(row=i, column=col).number_format = "+0%;-0%"
        for col in range(1, 13):
            summ.cell(row=i, column=col).border = BOX
    last = len(commodities) + 1
    for col in "HIJ":
        summ.conditional_formatting.add(
            f"{col}2:{col}{last}",
            ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="E07A1F"),
        )
    for i, w in enumerate([24, 20, 9, 13, 13, 15, 12, 14, 13, 15, 10, 12], 1):
        summ.column_dimensions[get_column_letter(i)].width = w
    summ.freeze_panes = "B2"
    summ.auto_filter.ref = f"A1:L{last}"

    # ---------------- Year-on-year heatmap (commodity x year) ----------------
    years = list(range(2020, latest.year + 1))
    heat["A1"] = "Year-on-year price change by commodity (North-East)"
    heat["A1"].font = Font(size=14, bold=True, color=NAVY)
    heat["A2"] = '="Average price Jan to "&TEXT(Calc!$B$1,"mmm")&" each year vs the same months a year earlier. Borno + Yobe."'
    heat["A2"].font = Font(color=MUTED)
    heat.cell(row=4, column=1, value="Commodity")
    for j, y in enumerate(years, 2):
        heat.cell(row=4, column=j, value=y)
    style_header(heat, 4, 1, len(years) + 1)

    def window(i, year_ref):
        return (f'AVERAGEIFS(tblPrices[Price_NGN],tblPrices[Commodity],$A{i},tblPrices[Panel],"Core",'
                f'tblPrices[Month],">="&DATE({year_ref},1,1),tblPrices[Month],"<="&DATE({year_ref},MONTH(Calc!$B$1),1))')

    for i, c in enumerate(commodities, 5):
        heat.cell(row=i, column=1, value=c).font = Font(bold=True)
        for j, _ in enumerate(years, 2):
            col = get_column_letter(j)
            cell = heat.cell(row=i, column=j, value=f'=IFERROR({window(i, col + "$4")}/{window(i, col + "$4-1")}-1,"")')
            cell.number_format = "+0%;-0%"
            cell.alignment = Alignment(horizontal="center")
            cell.border = BOX
    last_row = 4 + len(commodities)
    last_col = get_column_letter(len(years) + 1)
    heat.conditional_formatting.add(
        f"B5:{last_col}{last_row}",
        ColorScaleRule(start_type="num", start_value=-0.3, start_color="2B7BB9",
                       mid_type="num", mid_value=0, mid_color="FFFFFF",
                       end_type="num", end_value=1.0, end_color="D7301F"),
    )
    heat.column_dimensions["A"].width = 24
    for j in range(2, len(years) + 2):
        heat.column_dimensions[get_column_letter(j)].width = 10
    heat.freeze_panes = "B5"

    # ---------------- Food Basket ----------------
    basket["A1"] = "Cost of a simple food basket (North-East average)"
    basket["A1"].font = Font(size=14, bold=True, color=NAVY)
    basket["A2"] = "One unit of each item as WFP quotes it. Edit the Qty column to model a household's own basket."
    basket["A2"].font = Font(color=MUTED)
    basket["A4"], basket["B4"], basket["C4"] = "Item", "Unit", "Qty"
    style_header(basket, 4, 1, 3)
    for i, item in enumerate(BASKET, 5):
        basket.cell(row=i, column=1, value=item).border = BOX
        basket.cell(row=i, column=2, value=units.get(item, "")).border = BOX
        q = basket.cell(row=i, column=3, value=1)
        q.fill = PatternFill("solid", fgColor=ACCENT_SOFT)
        q.border = BOX
    b_last = 4 + len(BASKET)
    basket["E4"], basket["F4"], basket["G4"] = "Year (Jan to latest month)", "Basket cost (₦)", "Index (2019 = 100)"
    style_header(basket, 4, 5, 7)
    yearly = list(range(2019, latest.year + 1))
    for i, y in enumerate(yearly, 5):
        basket.cell(row=i, column=4, value=y).font = Font(color=WHITE)
        basket.cell(row=i, column=5, value=str(y))
        parts = "+".join(
            f"$C${r}*IFERROR(AVERAGEIFS(tblPrices[Price_NGN],tblPrices[Commodity],$A${r},tblPrices[Panel],\"Core\","
            f"tblPrices[Month],\">=\"&DATE($D{i},1,1),tblPrices[Month],\"<=\"&DATE($D{i},MONTH(Calc!$B$1),1)),0)"
            for r in range(5, b_last + 1)
        )
        basket.cell(row=i, column=6, value=f"={parts}").number_format = "#,##0"
        basket.cell(row=i, column=7, value=f"=F{i}/$F$5*100").number_format = "0"
        for col in (5, 6, 7):
            basket.cell(row=i, column=col).border = BOX
    y_last = 4 + len(yearly)
    bar = BarChart()
    bar.type = "col"
    bar.title = "Food basket cost (₦), average Jan to latest month each year"
    bar.height, bar.width = 8, 18
    bar.add_data(Reference(basket, min_col=6, min_row=4, max_row=y_last), titles_from_data=True)
    bar.set_categories(Reference(basket, min_col=5, min_row=5, max_row=y_last))
    bar.series[0].graphicalProperties.solidFill = NAVY
    bar.legend = None
    bar.y_axis.numFmt = "#,##0"
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    basket.add_chart(bar, "I4")
    for col, w in {"A": 18, "B": 9, "C": 6, "D": 2, "E": 11, "F": 15, "G": 14}.items():
        basket.column_dimensions[col].width = w

    # Dashboard: basket chart copy for the overview
    bar2 = BarChart()
    bar2.type = "col"
    bar2.title = "8-item food basket (₦), yearly average"
    bar2.height, bar2.width = 8.5, 12.5
    bar2.add_data(Reference(basket, min_col=6, min_row=4, max_row=y_last), titles_from_data=True)
    bar2.set_categories(Reference(basket, min_col=5, min_row=5, max_row=y_last))
    bar2.series[0].graphicalProperties.solidFill = NAVY
    bar2.legend = None
    bar2.y_axis.numFmt = "#,##0"
    bar2.x_axis.delete = False
    bar2.y_axis.delete = False
    dash.add_chart(bar2, "H17")

    # ---------------- About ----------------
    about.sheet_view.showGridLines = False
    about.column_dimensions["A"].width = 110
    notes = [
        ("Nigeria Food Price Monitor", Font(size=16, bold=True, color=NAVY)),
        ("Source: World Food Programme (WFP VAM) market monitoring, published on the Humanitarian Data Exchange (HDX), licence CC BY-IGO.", None),
        ("Scope: retail prices from Jan 2019, for commodities still reported in the latest month, in Adamawa, Borno and Yobe.", None),
        ("Method: a state's monthly price is the median across its reporting markets. 'North-East' is the average of Borno and Yobe, the two states WFP reports every month since 2019. Adamawa is included for comparison but has gaps. Other states stop in early 2023, so they are left out to keep trends like-for-like.", None),
        ("Units follow WFP's quotes (for example, rice per 2.7 kg measure). Compare changes over time rather than prices across commodities.", None),
        ("Subsidy reference point: the petrol subsidy was removed on 29 May 2023, so May 2023 is the 'before' month.", None),
        ("How to use: pick a commodity and a state on the Dashboard; the KPIs and the trend chart update. Edit quantities on Food Basket.", None),
        ("Python (scripts/build_workbook.py) only reshapes the raw file into the Data table. All analysis is Excel formulas.", None),
    ]
    for i, (t, f) in enumerate(notes, 1):
        c = about.cell(row=i, column=1, value=t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if f:
            c.font = f
        about.row_dimensions[i].height = 30 if i > 1 else 26

    calc.sheet_state = "visible"
    lists.sheet_state = "hidden"
    wb.active = 0
    return wb


def main() -> None:
    raw_csv = Path(sys.argv[1])
    data = tidy(raw_csv)
    data.to_csv(ROOT / "data" / "food_prices_monthly_by_state.csv", index=False)
    wb = build(data)
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print(f"rows={len(data)} commodities={data.commodity.nunique()} states={data.state.nunique()} "
          f"months={data.month.nunique()} -> {OUT}")


if __name__ == "__main__":
    main()
