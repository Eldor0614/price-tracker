import json
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = Path(__file__).parent
HISTORY_CSV = BASE_DIR / "data" / "prices.csv"
DOCS_DIR = BASE_DIR / "docs"
EXCEL_FILE = DOCS_DIR / "prices.xlsx"
JSON_FILE = DOCS_DIR / "data.json"

COLUMNS = [
    "fetched_at_utc",
    "name",
    "currency",
    "price",
    "change",
    "change_pct",
    "market_state",
    "market_time",
]

TASHKENT_OFFSET = timedelta(hours=5)
STALE_AFTER_DAYS = 5
HISTORY_LIMIT = 200

GREEN_DARK = "1E5631"
GREEN_LIGHT = "C6EFCE"
RED_DARK = "9C0006"
RED_LIGHT = "FFC7CE"
AMBER_DARK = "9C5700"
AMBER_LIGHT = "FFEB9C"

HEADER_FONT = Font(bold=True, color=GREEN_DARK)
HEADER_FILL = PatternFill("solid", fgColor=GREEN_LIGHT)

EXCEL_HEADERS = {
    "fetched_at": "Fetched at (Tashkent)",
    "name": "Material",
    "currency": "Currency",
    "price": "Price",
    "change": "Change",
    "change_pct": "Change %",
    "market_state": "Market state",
    "market_time": "Last trade",
    "status": "Data status",
}

DASHBOARD_COLUMNS = [
    "name",
    "currency",
    "price",
    "change",
    "change_pct",
    "market_state",
    "market_time",
    "status",
    "fetched_at",
]
HISTORY_COLUMNS = [
    "fetched_at",
    "name",
    "currency",
    "price",
    "change",
    "change_pct",
    "market_state",
    "market_time",
]

NUMBER_FORMATS = {
    "Fetched at (Tashkent)": "yyyy-mm-dd hh:mm",
    "Price": "#,##0.00",
    "Change": "+#,##0.00;-#,##0.00;0.00",
    "Change %": '"▲ "0.00"%";"▼ "0.00"%";0.00"%"',
}

TREND_COLUMNS = {"Change", "Change %"}


# ---------- History (CSV) ----------


def append_history(rows):
    HISTORY_CSV.parent.mkdir(parents=True, exist_ok=True)
    new_rows = pd.DataFrame(rows, columns=COLUMNS)
    write_header = not HISTORY_CSV.exists()
    new_rows.to_csv(HISTORY_CSV, mode="a", header=write_header, index=False)


def load_history():
    return pd.read_csv(HISTORY_CSV)


def latest_rows(history):
    latest = history.sort_values("fetched_at_utc").groupby("name").tail(1)
    return latest.sort_values("name")


# ---------- Data quality ----------


def market_date(market_time, fetched_at):
    if not isinstance(market_time, str) or "/" not in market_time:
        return fetched_at.date()
    day, month = (int(part) for part in market_time.split("/"))
    year = fetched_at.year if month <= fetched_at.month else fetched_at.year - 1
    return date(year, month, day)


def add_status(latest):
    latest = latest.copy()
    fetched = pd.to_datetime(latest["fetched_at_utc"])
    latest["stale_days"] = [
        (fetched_at.date() - market_date(market_time, fetched_at)).days
        for market_time, fetched_at in zip(latest["market_time"], fetched)
    ]
    latest["status"] = [
        "Stale" if days > STALE_AFTER_DAYS else "OK" for days in latest["stale_days"]
    ]
    return latest


def add_local_time(frame):
    frame = frame.copy()
    frame["fetched_at"] = pd.to_datetime(frame["fetched_at_utc"]) + TASHKENT_OFFSET
    return frame


# ---------- Excel styling ----------


def solid(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def add_color_rule(sheet, cell_range, operator, formula, font_color, fill_color):
    sheet.conditional_formatting.add(
        cell_range,
        CellIsRule(
            operator=operator,
            formula=[formula],
            font=Font(color=font_color, bold=True),
            fill=solid(fill_color),
        ),
    )


def style_table(sheet, frame, header_row):
    first_row = header_row + 1
    last_row = header_row + len(frame)
    for index, column in enumerate(frame.columns, start=1):
        letter = get_column_letter(index)

        header = sheet.cell(row=header_row, column=index)
        header.font = HEADER_FONT
        header.fill = HEADER_FILL
        header.alignment = Alignment(horizontal="center", vertical="center")

        number_format = NUMBER_FORMATS.get(column)
        if number_format:
            for row in range(first_row, last_row + 1):
                sheet.cell(row=row, column=index).number_format = number_format

        cell_range = f"{letter}{first_row}:{letter}{last_row}"
        if column in TREND_COLUMNS:
            add_color_rule(
                sheet, cell_range, "greaterThan", "0", GREEN_DARK, GREEN_LIGHT
            )
            add_color_rule(sheet, cell_range, "lessThan", "0", RED_DARK, RED_LIGHT)
        if column == "Data status":
            add_color_rule(sheet, cell_range, "equal", '"OK"', GREEN_DARK, GREEN_LIGHT)
            add_color_rule(
                sheet, cell_range, "equal", '"Stale"', AMBER_DARK, AMBER_LIGHT
            )

        values = [str(column)] + [str(value) for value in frame[column]]
        sheet.column_dimensions[letter].width = min(
            max(len(value) for value in values) + 4, 40
        )


# ---------- Excel sheets ----------


def write_dashboard(writer, latest, generated_at):
    frame = latest[DASHBOARD_COLUMNS].rename(columns=EXCEL_HEADERS)
    frame.to_excel(writer, sheet_name="Dashboard", index=False, startrow=3)
    sheet = writer.sheets["Dashboard"]

    sheet["A1"] = "Material Price Tracker"
    sheet["A1"].font = Font(size=18, bold=True, color=GREEN_DARK)
    sheet["A2"] = (
        f"Last fetched: {generated_at:%Y-%m-%d %H:%M} (Tashkent) · Source: Investing.com"
    )
    sheet["A2"].font = Font(italic=True, color="6B7280")

    style_table(sheet, frame, header_row=4)
    sheet.sheet_view.showGridLines = False
    return sheet


def write_history(writer, history_local):
    ordered = history_local.sort_values("fetched_at", ascending=False)
    frame = ordered[HISTORY_COLUMNS].rename(columns=EXCEL_HEADERS)
    frame.to_excel(writer, sheet_name="History", index=False)
    sheet = writer.sheets["History"]

    style_table(sheet, frame, header_row=1)
    sheet.freeze_panes = "A2"

    last_column = get_column_letter(len(frame.columns))
    table = Table(displayName="PriceHistory", ref=f"A1:{last_column}{len(frame) + 1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight7", showRowStripes=True)
    sheet.add_table(table)


def write_chart_data(writer, history_local):
    sheet_name = "Chart data"
    blocks = []
    start_col = 0
    for name, group in history_local.sort_values("fetched_at").groupby("name"):
        block = group[["fetched_at", "price"]].rename(
            columns={"fetched_at": "Fetched at (Tashkent)", "price": name}
        )
        block.to_excel(writer, sheet_name=sheet_name, index=False, startcol=start_col)
        blocks.append(
            {
                "name": name,
                "currency": group["currency"].iloc[-1],
                "time_col": start_col + 1,
                "rows": len(block),
                "low": group["price"].min(),
                "high": group["price"].max(),
            }
        )
        start_col += 3

    sheet = writer.sheets[sheet_name]
    for block in blocks:
        sheet.column_dimensions[get_column_letter(block["time_col"])].width = 22
        sheet.column_dimensions[get_column_letter(block["time_col"] + 1)].width = 16
        for row in range(2, block["rows"] + 2):
            sheet.cell(
                row=row, column=block["time_col"]
            ).number_format = "yyyy-mm-dd hh:mm"
    return sheet, blocks


def add_price_charts(dashboard, data_sheet, blocks, first_row):
    for index, block in enumerate(blocks):
        chart = LineChart()
        chart.title = f"{block['name']}: price, {block['currency']}"
        chart.height = 7.5
        chart.width = 18
        chart.legend = None
        chart.y_axis.number_format = "#,##0"
        chart.x_axis.delete = False
        chart.y_axis.delete = False

        padding = max((block["high"] - block["low"]) * 0.1, block["high"] * 0.01)
        chart.y_axis.scaling.min = round(block["low"] - padding)
        chart.y_axis.scaling.max = round(block["high"] + padding)

        values = Reference(
            data_sheet,
            min_col=block["time_col"] + 1,
            min_row=1,
            max_row=block["rows"] + 1,
        )
        times = Reference(
            data_sheet, min_col=block["time_col"], min_row=2, max_row=block["rows"] + 1
        )
        chart.add_data(values, titles_from_data=True)
        chart.set_categories(times)

        line = chart.series[0].graphicalProperties.line
        line.solidFill = GREEN_DARK
        line.width = 28575

        dashboard.add_chart(chart, f"A{first_row + index * 17}")


def export_excel(history):
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    history_local = add_local_time(history)
    latest = add_status(latest_rows(history_local))
    generated_at = history_local["fetched_at"].max()

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        dashboard = write_dashboard(writer, latest, generated_at)
        write_history(writer, history_local)
        data_sheet, blocks = write_chart_data(writer, history_local)
        add_price_charts(dashboard, data_sheet, blocks, first_row=len(latest) + 7)


# ---------- Web page data (JSON) ----------


def export_json(history):
    DOCS_DIR.mkdir(parents=True, exist_ok=True)
    latest = add_status(latest_rows(history))
    recent = history.sort_values("fetched_at_utc", ascending=False).head(HISTORY_LIMIT)

    payload = {
        "generated_at_utc": history["fetched_at_utc"].max(),
        "latest": json.loads(latest.to_json(orient="records")),
        "history": json.loads(recent.to_json(orient="records")),
    }
    JSON_FILE.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
