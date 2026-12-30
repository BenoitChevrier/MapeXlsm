# MapeXlsm

A Microsoft Excel add-in for **thematic mapping**: it draws maps right inside the workbook,
colors them from the workbook's data, places a chart on each territory, and lays the result
out for printing. Everything - data, map, settings - stays in Excel, offline.

> **Status:** beta · **Platform:** Excel 2016 or later, on Windows (see *Platform support*)

## Features

- **Choropleth maps** colored from your data, with six classification methods (quantiles,
  equal intervals, fixed intervals, standard deviation, manual breaks, categories) and
  sequential, diverging or qualitative color schemes.
- **A chart per sector** - bars, circles, pie charts, doughnuts or labels, in 2D or 3D -
  with as many variables as needed.
- **Deterministic matching** by identifier, never by label recognition: data, map sources
  and groups meet through declared code spaces (ISO 3166, NUTS, INSEE...).
- **A shipped library of map sources**: world maps in several projections (Natural Earth),
  Europe by NUTS 2024 region, Austria and Switzerland (EuroGlobalMap), metropolitan France
  by region, department and commune (IGN ADMIN EXPRESS), Italy by province (ISTAT), and more.
- **Custom map sources**: any territorial division can become a source, imported from an
  SVG produced with [mapshaper](https://mapshaper.org) from public GIS data.
- **Groups** of sectors, drawn from reusable groups lists, with computed values, colors and
  legends.
- **Geocoded points** placed from latitude / longitude, on eight supported projections.
- **Legends** generated with the map, drawn at the exact scale of its charts.
- **Two languages per map**: the interface language and the map language are independent.
  The interface and the level titles exist in eighteen languages, English in both its
  American and British spellings.
- **Self-contained maps**: each map keeps its own backup in its sheet, reloads without its
  library, and travels with the workbook.
- **Offline by design**: no account, no API key, no network request.
- **Built-in user documentation** (ribbon button), in French and English.

## Requirements

- Microsoft Excel **2016 or later**, on **Windows**.
- Macros enabled: the add-in is written in VBA.
- Excel for the web is not supported: VBA does not run there.

## Installation

1. Download `MapeXlsm_vX.XXX.zip` from the [Releases](../../releases) page - the zip, never a
   loose `.xlam`: the add-in checks at startup that its two libraries come from the same build.
2. **Unblock the zip**: right-click > *Properties* > tick *Unblock* > OK.
   Otherwise Excel refuses to run the add-in.
3. Close Excel. **Double-click the zip to open it**: it holds `INSTALL.txt`, which guides you through
   the next steps, and a `MapeXlsm` folder. Copy that folder.
4. In File Explorer, paste `%AppData%\Microsoft\AddIns` into the address bar, press Enter, and paste
   the folder there. Do not use *Extract All*: Windows would create a folder somewhere else.
5. In Excel, open a **new blank workbook**, then *File ▸ Options ▸ Add-ins ▸ Manage: Excel Add-ins ▸
   Go… ▸ Browse…*, pick `MapeXlsm.xlam` in that folder and check that it is ticked. The
   **MapeXlsm** ribbon tab appears.

The sources and lists you create, your settings and your license are kept apart, in
`%AppData%\MapeXlsm`: neither an update nor the removal of the add-in touches them.

The zip carries `INSTALL.txt`, the full procedure in French and English, with updating,
troubleshooting and uninstalling.

## Usage

Open the **MapeXlsm** tab and click **Documentation** for the built-in user guide
(overview, specifications, how-to).

## Platform support

MapeXlsm runs on **Excel for Windows**. The code carries macOS branches (`#If Mac`), but the
port is not finished: a license cannot be installed on macOS yet, and the shape events behind
the protected shapes and the credits box do not exist there. The add-in can only be **built
on Windows** (building drives the VBA IDE, absent on macOS).

## Building from source

The source of truth is this repository; the `.xlam` is a build artifact. See
**[BUILDING.md](BUILDING.md)** for the full round-trip (Windows only).

## Rebuilding the map sources

The map sources of the shipped library are rebuilt from public data (Natural Earth, EuroGlobalMap,
Eurostat, IGN, ISTAT) by the scripts of `scripts/geodata/`, except two world maps converted by hand
from Wikimedia Commons : download and checksum the raw data, run the
preparation chains, then import each source with the developer add-in. The steps, the prerequisites
(Python, mapshaper 0.7.51, 7-Zip) and the folder contract are in
**[scripts/geodata/README.md](scripts/geodata/README.md)** ; where each source comes from, and whether it
rebuilds automatically, is in **[scripts/geodata/LINEAGE.md](scripts/geodata/LINEAGE.md)**.

## License

MapeXlsm is distributed under the **MapeXlsm License 1.1** (SPDX: `LicenseRef-MapeXlsm-1.1`),
a text derived from the PolyForm Noncommercial License 1.0.0 but distinct from it — see
[LICENSE](LICENSE) and <https://mapexlsm.fr/licence>.

- **Personal use** is free: a natural person, acting in their own name, for study,
  independent research, learning, testing or recreation.
- **Institutional use** — associations, educational institutions, public research bodies,
  public administrations, local authorities — requires an institutional license, issued
  on quote.
- **Commercial use**, a company's internal use included, requires a commercial license at
  the published price: <https://mapexlsm.fr/tarifs>.
- **Trial use** is free: an organization or a professional may evaluate the software for 30 days
  from its first installation, without a code. The author may extend that period on request.

Paid licenses are counted in seats and are perpetual. Each covers the releases published
up to the date it states; a later release still runs in full, but maps drawn with it carry
the product mention again. Maps produced with MapeXlsm can be shared freely, subject to the
rights attached to third-party map data (see [NOTICE](NOTICE)).

## Third-party components

See [NOTICE](NOTICE) — includes [VBA-Dictionary](https://github.com/VBA-tools/VBA-Dictionary)
by Tim Hall (MIT), and the provider, license and required credit of the map data shipped
with the add-in (Natural Earth, EuroGlobalMap, IGN ADMIN EXPRESS, ISTAT, Wikimedia Commons).

## Trademarks & disclaimer

MapeXlsm is an independent project. It is **not affiliated with, endorsed by, or sponsored
by Microsoft Corporation**.

Microsoft and Excel are trademarks of Microsoft Corporation. The `.xlsm` extension denotes
Microsoft's Excel Macro-Enabled Workbook format. These names are used here only to describe
compatibility and interoperability (nominative use); no affiliation or endorsement is implied.
All other product names, logos, and brands are the property of their respective owners.