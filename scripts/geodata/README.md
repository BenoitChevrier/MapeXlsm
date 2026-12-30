# Map sources : how they are rebuilt

Every map source of the product library (`dist/libraries/MapeXlsm_Sources.xlsx`, sheets `S_...`) is rebuilt from public
data by the scripts of this folder, then imported by the add-in's dev tooling. This folder holds the recipes
only : the data themselves live outside the repository, in a geodata root.

`LINEAGE.md` lists every source, the chains and raw datasets it comes from, and whether it rebuilds
automatically, needs a manual download, or is frozen.

## Prerequisites

- Windows, Excel, and the dev add-in built from `dist/addin` (see `dist/BUILDING.md`).
- Python 3 with `dist/scripts/requirements.txt`.
- Node.js and mapshaper **0.7.51** : `npm install -g mapshaper@0.7.51`. Another version may simplify or clip
  differently, so the scripts refuse it. The `MAPSHAPER_JS` environment variable may point to another
  mapshaper script.
- 7-Zip, for the IGN archive.

## Rebuilding

1. **Fetch the raw data** : `python fetch.py`. It downloads what it can, checks the SHA-256 of every file
   against `sources.tsv`, and extracts the archives. Two downloads are manual (EuroGlobalMap, behind a
   licence form, and a Eurostat table) : `fetch.py` names the page and the file to drop into the zips
   folder, then a second run checks and extracts them.
2. **Run the chains** : `python run_all.py`, or `python run_all.py <chain> ...` for some chains and the
   chains they read. Each chain writes its GeoJSON into its own folder of the prepared folder.
3. **Import a source**, in Excel with the dev add-in (see `dist/BUILDING.md`, it runs from `_workbench\`) :
   - open `MapeXlsm_SourcesBuild.xlsx`, tick `Build?` on one row, and run
     `xdevImportSVG.BuildSourcesFromArgSheet`. It builds the source sheet inside this workbook, checks it
     and draws a test map ; the paths of the sheet start from the geodata root ;
   - run `xdevImportSVG.SetTargetLibraryToProduct` (once per Excel session), then the ribbon's `Import`
     button, which moves the sheet into the product library ;
   - close `MapeXlsm_SourcesBuild.xlsx` without saving : the built sheets do not belong in it.
4. **Regenerate the lineage** after any change : `python lineage.py`. It also writes
   `MapeXlsm_SourcesBuild.tsv`, the arg sheet as text, for diffs.

## The geodata root

The root is the `MAPEXLSM_GEODATA` environment variable when it is set ; otherwise the first folder holding
`2. Raw geodata sources`, or a `_geodata` folder holding it, above this folder ; on a fresh disk, the
`_geodata` folder beside the repository, which `fetch.py` creates.

```
<root>/
  1. Geodata Zips/          the downloaded archives, and the manual downloads
  2. Raw geodata sources/   one folder per raw dataset
  3. Prepared geojsons/     one folder per chain, named after its folder here
```

These names are a contract : `_common/paths.py` declares them for Python, and `xdevImportSVG.GeodataRoot`
repeats `MAPEXLSM_GEODATA` and `2. Raw geodata sources` for VBA. A rename is made in both places.

## Layout of this folder

| Item | Role |
|---|---|
| `<provider>_<territory>/prep_<chain>.py` | one preparation chain : raw files in, GeoJSON out |
| `_common/` | shared modules : `paths.py` (folders), `mapshaper.py` (the only way to call mapshaper), the logic shared by several chains, `translit.py` (Greek and Bulgarian in Latin letters) |
| `sources.tsv` | every raw file or archive : source, access, SHA-256, version, licence |
| `MapeXlsm_SourcesBuild.xlsx` | one row per source : the import parameters (sheet `arg`) |
| `fetch.py`, `run_all.py`, `lineage.py` | the three commands above |
| `LINEAGE.md`, `MapeXlsm_SourcesBuild.tsv` | generated, never edited by hand |

## Rules

- **Names follow one grammar.** A source sheet is `S_<PROVIDER>_<CONTENT>_<TERRITORY>_<PROJECTION>`, its
  translation matrix `T_` plus the same stem ; a chain is `<provider>_<territory>` in lower case. The
  provider and content tokens come from the reference library (`Maps_Providers`, and the `Level Token` of
  `Maps_CodeSpaces`) ; the importer checks the sheet name against them.
- **No manual retouch after import.** A fix goes into the chain or the arg row, and the source is rebuilt.
  Translated texts (matrices, descriptions) are content : they live in the library, not here.
- **Several scales of one territory : the finest level plus a groups list.** When codes do not nest by
  prefix (French regions and departments share codes), a source carries the finest level and a groups list
  gives the coarser one. Levels inside one source are kept for prefix-nested codes (NUTS, ISO 3166-2).
- **Adding a chain** : a folder `<provider>_<territory>` with its `prep_<chain>.py`, its entries in
  `run_all.py` (`DEPENDS`, `RAW_INPUTS`), its raw files in `sources.tsv`, its rows in
  `MapeXlsm_SourcesBuild.xlsx`, then `lineage.py`. A missing declaration raises.
