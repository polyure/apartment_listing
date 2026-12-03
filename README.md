# Apartment listings

Fetch rental listings from Oikotie and generate:

- `generated_files/asunnot.html`: an interactive apartment and public transport map.
- `generated_files/asunnot.xlsx`: a formatted Excel report built from scratch with
  XlsxWriter. No Excel installation, Windows automation, or template loading is required.

![Apartment listings and public transport stops in Helsinki](docs/images/apartment-map.png)

House markers open listing links, rents and floor areas. Marker colours show
relative rent per square metre; transit stops are green (tram), orange (metro)
and purple (train). The screenshot is an example, not a live listing feed.

## Setup and run

Use Python 3.10 or newer. From the project directory:

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python asunnot.py
```

On Windows, use `python` instead of `python3`, and activate with
`.venv\Scripts\activate`.

To refresh apartments later, activate the environment and run `python asunnot.py`
again from the project directory. This fetches current listings and overwrites
both outputs. Reload the HTML map or reopen the workbook afterward.
Generated reports and the virtual environment are excluded from Git.

## Search filters

Edit `PARAMS` in [asunnot.py](asunnot.py) to change the search. Current settings:

| Filter | Value |
| --- | --- |
| Listing type | Rentals |
| Rooms | 3 or 4 |
| Monthly rent | €800–1,900 |
| Floor area | 55–250 m² |
| Construction year | Up to 2026 |
| Ordering | Most recently published first |

The script requests up to 1,000 listings in a single request; it does not
paginate larger result sets. Area selections are configured separately below.

## Choose areas

Edit [locations.py](locations.py). It contains Oikotie's postal-code IDs for
Helsinki, Espoo, Vantaa and Kauniainen, grouped by city and sorted by postcode.
The original 18 areas remain enabled; the additional entries start commented out.

Add `#` before an entry to exclude it, or remove `#` to include it:

```python
    [14694, 5, "00100, Helsinki"],    # included
    # [14702, 5, "00200, Helsinki"],  # excluded
```

Keep the trailing commas and enable at least one entry. If every entry is
commented out, the script stops before fetching listings. Run `python asunnot.py`
after changing the selection to update both the map and workbook.

The IDs were retrieved on 2026-12-03 from
[Oikotie's location lookup](https://asunnot.oikotie.fi/api/3.0/location), the same
service used by its location search. All 529 returned postal-code entries are
included. The 174 codes in the usual local ranges ending in zero appear first;
other codes (including special and organisation codes) are at the bottom for
completeness. These are Oikotie's labels, not a current postal-service directory.
The list is stored locally and does not need a location lookup on each run.

## Open the HTML map

Open [generated_files/asunnot.html](generated_files/asunnot.html) directly in
Firefox or Chrome. No local server or API key is needed. Internet access is
required for the map tiles and JavaScript libraries, and WebGL must be enabled.

The background uses [OpenFreeMap](https://openfreemap.org/) through MapLibre's
Leaflet integration. This replaces the OpenStreetMap standard raster tile
service, which can reject requests from local files without an HTTP referrer.
Apartment markers, popups, and transit stops remain on the map.

## Workbook

[workbook_export.py](workbook_export.py) recreates the Finnish headings, Arial
fonts, number formats, column widths, merged coloured transit headers, filter,
and frozen header row of the original workbook.
It generates seven tabs: Asemat, Myyntiaika, Data, Ilmansuunnat, Koko–hinta,
Osoitteet, and CSV. Myyntiaika and Koko–hinta contain editable scatter charts.
Only current listings are written, rather than thousands of empty formula rows.

Rent per square metre, price deciles, listing age, station distances, and compass
directions have ordinary Excel formulas with cached results. They are immediately
readable without Excel, and recalculate when opened in a spreadsheet application.
Prices accept Finnish decimal commas. Missing or invalid values are left blank;
the highest price decile is capped at 10.
The CSV tab is a snapshot of the input; rerun the script to refresh listings.

[workbook_assets/layout.json](workbook_assets/layout.json) contains the formatting
and station reference values extracted once from the original template.
This layout asset is required; the original `.xlsx` template is no longer needed.
The station list retains the original template's geographic
coverage and age. Distances are straight-line distances, not walking routes.

The two chart tabs are native chart sheets and scale to the current data.
The workbook omits Kartta and Lähin raitiovaunupysäkki; transit-distance
calculations remain in Data. The separate HTML map is still generated.

To generate just the workbook from existing data:

```python
from workbook_export import create_workbook

create_workbook(df.to_dict(orient="records"), "generated_files/asunnot.xlsx")
```

## Tests

The exporter tests generate workbooks offline and read them back with openpyxl
(used only for testing):

```sh
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```
