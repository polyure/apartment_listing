"""Build the apartment report without Excel or the original XLSX template."""

from bisect import bisect_left, bisect_right
from datetime import date, datetime
import json
import math
from pathlib import Path
import re

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name


ASSETS = Path(__file__).resolve().parent / "workbook_assets"
RAW_FIELDS = (
    "url", "rooms", "roomConfiguration", "price", "published", "size",
    "address", "district", "city", "buildYear", "latitude", "longitude",
)
SHEETS = (
    "Asemat", "Myyntiaika", "Data",
    "Ilmansuunnat", "Koko–hinta", "Osoitteet", "CSV",
)

def number(value):
    """Accept API numbers and Finnish prices such as '1 250,50 €/kk'."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, str):
        value = re.sub(r"\s", "", value)
        match = re.search(r"-?\d+(?:[.,]\d+)?", value)
        if not match:
            return None
        value = match[0].replace(",", ".")
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def _published(value):
    if not value:
        return None
    try:
        return datetime.fromisoformat(str(value).replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        return None


def _distance(lat, lon, target_lat, target_lon):
    """Great-circle distance in kilometres, stable even at coincident points."""
    p1, p2 = math.radians(lat), math.radians(target_lat)
    h = (math.sin((p2 - p1) / 2) ** 2
         + math.cos(p1) * math.cos(p2)
         * math.sin(math.radians(target_lon - lon) / 2) ** 2)
    return 6371 * 2 * math.asin(math.sqrt(min(1, max(0, h))))


def _clean(value):
    if value is None:
        return None
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if isinstance(value, (str, int, float, bool, datetime, date)):
        return value
    return str(value)


def create_workbook(records, output_path="generated_files/asunnot.xlsx", *, today=None):
    """Write listing dictionaries as a styled report; return its output path.

    Layout/reference assets were extracted once from the supplied template.
    No template is opened at runtime. Derived formulas include cached values so
    charts and calculations are visible before a spreadsheet app recalculates.
    """
    records = list(records)
    if len(records) > 1_048_575:
        raise ValueError("Too many listings for an Excel worksheet")
    today = today or date.today()
    layout = json.loads((ASSETS / "layout.json").read_text(encoding="utf-8"))
    headers = {col: (value, style) for col, value, style in layout["headers"]}
    stations = {name: (lat, lon) for name, lat, lon in layout["stations"]}
    station_cols = list(range(34, 344, 2))
    compass_edges, compass_names = zip(*layout["compass"])
    prices = [number(r.get("price")) for r in records]
    sizes = [number(r.get("size")) for r in records]
    rents = [math.floor(p / s + 0.5) if p is not None and p > 0 and s and s > 0
             else None for p, s in zip(prices, sizes)]
    sorted_rents = sorted(r for r in rents if r is not None)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with xlsxwriter.Workbook(output_path, {
        "strings_to_formulas": False, "strings_to_urls": False,
        "default_date_format": "d.m.yyyy",
    }) as book:
        formats = [book.add_format(f) for f in layout["formats"]]
        sheets = {
            name: (book.add_chartsheet(name) if name in
                   ("Myyntiaika", "Koko–hinta")
                   else book.add_worksheet(name))
            for name in SHEETS
        }
        data, raw = sheets["Data"], sheets["CSV"]
        data.activate()
        data.freeze_panes(1, 0)
        data.set_row(0, 30)
        data.set_default_row(15)
        data.autofilter(0, 0, len(records), 343)
        for first, last, width in layout["widths"]:
            if first < 344:
                data.set_column(first, min(last, 343), max(1, width - 0.71))
        for col, (text, style) in headers.items():
            data.write(0, col, text, formats[style])
        for merged in layout["merges"]:
            first = merged.split(":")[0]
            col = 0
            for letter in first.rstrip("1"):
                col = col * 26 + ord(letter) - ord("A") + 1
            text, style = headers.get(col - 1, ("", 39))
            data.merge_range(merged, text, formats[style])

        raw.set_column(0, 0, 51)
        raw.set_column(1, 11, 18)
        raw.set_column(2, 2, 33)
        raw.set_column(6, 8, 27)
        addresses = sheets["Osoitteet"]
        addresses.write_row(0, 0, ["Sijainti", "Leveysaste", "Pituusaste"], formats[14])
        addresses.set_column(0, 0, 35)
        addresses.set_column(1, 2, 13)
        addresses.freeze_panes(1, 0)
        for i, record in enumerate(records, 1):
            for col, key in enumerate(RAW_FIELDS):
                raw.write(i - 1, col, _clean(record.get(key)))
            lat, lon = number(record.get("latitude")), number(record.get("longitude"))
            if lat is None or lon is None or not (-90 <= lat <= 90 and -180 <= lon <= 180):
                lat = lon = None
            published = _published(record.get("published"))
            location = ", ".join(str(record[k]) for k in ("address", "city") if record.get(k))
            rent = rents[i - 1]
            decile = (min(10, int(bisect_left(sorted_rents, rent)
                                  / max(1, len(sorted_rents) - 1) * 10) + 1)
                      if rent is not None else None)
            values = [record.get("url"), record.get("rooms"), record.get("roomConfiguration"),
                      record.get("address"), record.get("district"), record.get("city"),
                      number(record.get("buildYear")), sizes[i - 1], prices[i - 1],
                      published.date() if published else None,
                      ((published.hour * 3600 + published.minute * 60 + published.second) / 86400)
                      if published else None,
                      (today - published.date()).days if published else None,
                      location, lat, lon, rent, decile]
            values += [lat if decile == d else None for d in range(1, 11)] + [rent]
            distances = {}
            for col in station_cols:
                name = headers[col][0]
                target = stations.get(name)
                if lat is not None and target:
                    distance = _distance(lat, lon, *target)
                    angle = round(math.degrees(math.atan2(lat - target[0], lon - target[1])), 1)
                    direction = (compass_names[bisect_right(compass_edges, angle) - 1]
                                 if (lat, lon) != target else None)
                    distances[col] = (distance, direction)
            for group in (range(34, 50, 2), range(50, 60, 2), range(60, 344, 2)):
                nearest = min((c for c in group if c in distances),
                              key=lambda c: distances[c][0], default=None)
                values += [headers[nearest][0], distances[nearest][0]] if nearest is not None else [None, None]
            for col in station_cols:
                values.extend(distances.get(col, (None, None)))
            for col, value in enumerate(values):
                fmt = formats[layout["row_styles"].get(str(col), 5)]
                if col == 0 and isinstance(value, str) and value.startswith(("https://", "http://")):
                    data.write_url(i, col, value, fmt)
                else:
                    data.write(i, col, _clean(value), fmt)
            # Replace derived cells with ordinary formulas and usable caches.
            row = i + 1
            def formula(col, expression, cached):
                fmt = formats[layout["row_styles"].get(str(col), 5)]
                data.write_formula(i, col, expression, fmt, "" if cached is None else cached)
            formula(11, f'=IF(ISNUMBER(J{row}),TODAY()-J{row},"")', values[11])
            formula(15, f'=IFERROR(IF(AND(H{row}>0,I{row}>0),ROUND(I{row}/H{row},0),""),"")', rent)
            formula(16, f'=IF(ISNUMBER(P{row}),IFERROR(MIN(10,INT(PERCENTRANK($P$2:$P${len(records)+1},P{row})*10)+1),1),"")', decile)
            for d in range(1, 11):
                formula(16 + d, f'=IF($Q{row}={d},$N{row},"")', values[16 + d])
            formula(27, f'=IF(ISNUMBER(P{row}),P{row},"")', rent)
            for col in station_cols:
                target = stations.get(headers[col][0])
                if target:
                    a, b = target
                    expression = (f'=IF(COUNT(N{row}:O{row})=2,6371*2*ASIN(SQRT(MIN(1,'
                                  f'SIN(RADIANS(N{row}-{a})/2)^2+'
                                  f'COS(RADIANS(N{row}))*COS(RADIANS({a}))*'
                                  f'SIN(RADIANS(O{row}-{b})/2)^2))),"")')
                    formula(col, expression, values[col])
                    formula(col + 1, f'=IF(OR(COUNT(N{row}:O{row})<>2,AND(N{row}={a},O{row}={b})),"",IFERROR(LOOKUP(ROUND(DEGREES(ATAN2(O{row}-{b},N{row}-{a})),1),Ilmansuunnat!$A$2:$A$3602,Ilmansuunnat!$B$2:$B$3602),""))', values[col + 1])
            for name_col, group in ((28, range(34, 50, 2)), (30, range(50, 60, 2)), (32, range(60, 344, 2))):
                refs = ",".join(f"{xl_col_to_name(c)}{row}" for c in group)
                distance_ref = f"{xl_col_to_name(name_col+1)}{row}"
                start, end = xl_col_to_name(group.start), xl_col_to_name(group.stop - 1)
                formula(name_col + 1, f'=IF(COUNT({refs})>0,MIN({refs}),"")', values[name_col + 1])
                formula(name_col, f'=IF(ISNUMBER({distance_ref}),INDEX(${start}$1:${end}$1,1,MATCH({distance_ref},{start}{row}:{end}{row},0)),"")', values[name_col])
            addresses.write(i, 0, location, formats[5])
            addresses.write(i, 1, lat, formats[9])
            addresses.write(i, 2, lon, formats[8])

        station_sheet = sheets["Asemat"]
        station_sheet.set_column(0, 1, 13)
        station_sheet.set_column(2, 2, 26)
        for i, (name, lat, lon) in enumerate(layout["stations"]):
            for col, val, style in ((0, lat, 9), (1, lon, 8), (2, name, 5), (3, lat, 9), (4, lon, 8)):
                station_sheet.write(i, col, val, formats[style])
        compass_sheet = sheets["Ilmansuunnat"]
        compass_sheet.write_row(0, 0, ["Kulma", "Ilmansuunta"], formats[14])
        compass_sheet.set_column(0, 1, 12)
        for i in range(3601):
            angle = round(-180 + i / 10, 1)
            compass_sheet.write(i + 1, 0, angle, formats[26])
            compass_sheet.write(i + 1, 1, compass_names[bisect_right(compass_edges, angle) - 1], formats[27])
        _charts(book, sheets, len(records))
    return output_path


def _charts(book, sheets, count):
    """Create native, editable scatter charts using only the populated rows."""
    last = max(1, count)

    def series(x, y, color, name):
        return {"name": name, "categories": ["Data", 1, x, last, x],
                "values": ["Data", 1, y, last, y], "line": {"none": True},
                "marker": {"type": "circle", "size": 5,
                           "border": {"none": True}, "fill": {"color": color}}}

    for name, x, y, xlabel, ylabel in (
        ("Myyntiaika", 11, 15, "Julkaisusta kulunut aika (päivää)", "Neliöhinta (€/m²)"),
        ("Koko–hinta", 7, 8, "Pinta-ala (m²)", "Hinta (€/kk)"),
    ):
        chart = book.add_chart({"type": "scatter"})
        chart.add_series(series(x, y, "#002060", "Asunnot"))
        chart.set_title({"name": name, "name_font": {"name": "Arial", "size": 12}})
        chart.set_x_axis({"name": xlabel, "num_font": {"name": "Arial", "size": 9}})
        chart.set_y_axis({"name": ylabel, "num_font": {"name": "Arial", "size": 9}})
        chart.set_legend({"none": True})
        sheets[name].set_chart(chart)
