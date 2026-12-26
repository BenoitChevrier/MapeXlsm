# Building MapeXlsm

MapeXlsm is an Excel VBA add-in.
Its **source of truth is this repository** (`addin/` - code, workbook module, ribbon, build seed - and
`scripts/`).
The runnable `.xlam` is a build artifact, produced from the seed.

> **Windows only.** Building drives the VBA IDE object model (import modules, set
> references, toggle add-in mode), which **does not exist on Excel for Mac**. The
> *built* `.xlam` runs on both Windows and Mac — but it can only be **built on Windows**.

---

## The round-trip

```
working .xlam --[ MakeXlsmSeed ]--> MapeXlsmSeed_vX.XX.xlsm --[ BuildAddin ]--> build\MapeXlsm_vX.XX[_dev].xlam
             (regenerate the seed)        (the committed base)       (User / Dev add-in)
```

- **Seed** (`MapeXlsmSeed_vX.XX.xlsm`) — the committed, data-bearing base. It carries the
  worksheets/data, the workbook References, the `ThisWorkbook` code (commented out), and the
  build module `xdevBuildAddin`. It has **no VBA code modules** (those come from `addin/vba/` at
  build time) and **no ribbon** (injected into the built `.xlam`).
- **BuildAddin** — turns the seed into a runnable `.xlam` by importing `addin/vba/`, uncommenting
  `ThisWorkbook`, adding the ribbon, and switching on add-in mode.

---

## Prerequisites

1. **Windows** with **Microsoft Excel** (2016+ recommended).
2. **Trust access to the VBA project object model** — *File > Options > Trust Center >
   Trust Center Settings > Macro Settings > tick "Trust access to the VBA project object
   model"*, then restart Excel.
3. **Windows PowerShell 5.1** (`powershell.exe`, shipped with Windows) — used by the ribbon
   tools. No install needed.

---

## Repository layout

This repository is the `dist/` folder. Everything here is published:

```
dist/                            (= this git repository)
├── addin/                       what builds the add-in
│   ├── vba/                     VBA source (.bas / .cls / .frm / .frx), imported by the build
│   ├── workbook/                ThisWorkbook.cls : a document module, copied by the build, never imported
│   ├── ribbon/customUI14.xml    the ribbon customUI
│   └── MapeXlsmSeed_vX.XX.xlsm  the build seed
├── libraries/                   the two shipped libraries : MapeXlsm_Sources.xlsx (map sources) and
│                                MapeXlsm_References.xlsx (taxonomy, code spaces, code lists)
├── scripts/
│   ├── build/                   the PowerShell tools the build calls (ribbon, hash, zip)
│   ├── dev/                     lint, i18n checks, licence issuing (Python)
│   ├── geodata/                 the preparation chains of the map sources (Python)
│   └── requirements.txt         the Python dependencies of scripts/
├── VERSION                      canonical version string (single source of truth)
├── README.md / BUILDING.md / LICENSE / NOTICE
└── .gitignore / .gitattributes
```

### Where the add-in finds the libraries

An installed add-in finds its libraries beside itself : the release zip puts them there. The working
add-in of a developer lives in `_workbench/`, beside the repository and outside it, with its staging
folder `_tmp_src/`. The dev build searches the repository's `libraries/` by itself, besides its own folder, and its
startup check reports a shipped library found anywhere else. Keep a single copy of each shipped
library : a second one in any searched folder stops the discovery with an error.

```
<project>/
  dist/          this repository
  _workbench/    the working add-in, MapeXlsm_MySources.xlsx, _tmp_src/ : never committed
  _archives_dev/ source snapshots, replaced add-ins, library versions, lint reports
  build/         build outputs and release zips
```

The **build outputs** (`build\`) and the archives (`_archives_dev\`) are written to `dist/`'s
**parent** (the working area) and are **not** part of the repository. Built add-ins are
distributed via **GitHub Releases**, not committed.

The repository folder may carry any name (`dist`, `MapeXlsm`, `MapeXlsm-main`...) : the dev tooling
finds it as the one folder beside `_workbench\` that holds `addin\` and `libraries\`. Keep a single
such folder there ; two of them stop the tooling with an error.

---

## Build the add-in (from a clone)

1. Open **`MapeXlsmSeed_vX.XX.xlsm`** in Excel (enable macros).
2. Make sure trust access is enabled (see Prerequisites).
3. In the VBA editor's Immediate window (`Ctrl+G`), or via *Developer > Macros*, run:
   - **`BuildAddinUser`** -> `..\build\MapeXlsm_vX.XX.xlam` — the distributable add-in
     (no developer tooling, Mac-compatible).
   - **`BuildAddinDev`** -> `..\build\MapeXlsm_vX.XX_dev.xlam` — the developer add-in
     (includes the `xdev*` tooling: documentation, export, build).

The version is read from the seed filename (see *Versioning & releasing*). After building, a
**smoke test** opens the produced `.xlam`, verifies it loads and compiles, and reports the
result in the completion dialog.

### User build vs Dev build

| | User (`BuildAddinUser`) | Dev (`BuildAddinDev`) |
|---|---|---|
| `xdev*` modules (build / export / doc tooling) | excluded | included |
| Developer-documentation window & ribbon button | absent / hidden | present |
| Output | `MapeXlsm_vX.XX.xlam` | `MapeXlsm_vX.XX_dev.xlam` |

Develop against the **Dev** build; ship the **User** build.

Copy the Dev build into **`_workbench\`**, beside `dist\`, and work from there : `ExportSrc`, the
builds and the reimport find the repository from that folder, and raise anywhere else. The add-in
then reads its two libraries in `dist\libraries\`.

To rebuild the **map sources** of the library from public data, continue with
**[scripts/geodata/README.md](scripts/geodata/README.md)**.

---

## Versioning & releasing

The version string has a single source of truth: **`dist/VERSION`** (one line, e.g. `1.00`).

- `MakeXlsmSeed` reads `VERSION` (as the prompt default) and writes back the confirmed
  value, then names the seed `MapeXlsmSeed_v<version>.xlsm`.
- `BuildAddin` derives the version from the seed filename, names the output
  `MapeXlsm_v<version>[_dev].xlam`, and **stamps it inside the add-in** as the
  `MapeXlsmVersion` custom document property — readable at runtime via the
  `MapeXlsmVersion()` function and visible in the file's properties.

**Release flow:**

1. Bump `dist/VERSION`.
2. Regenerate the seed (`MakeXlsmSeed`) and build the User add-in (`BuildAddinUser`). The build
   stamps the version into both shipped libraries of `libraries/` (`MxLibTech`, row 4) and their SHA-256 into the
   add-in, then writes `build\MapeXlsm_v<version>.zip`. The zip holds `INSTALL.txt` (read me and
   installation) and one folder, `MapeXlsm`, which the user copies as it is into `AddIns` :
   `MapeXlsm.xlam` (unversioned name, so an update overwrites it in place), `MapeXlsm_Sources.xlsx`,
   `MapeXlsm_References.xlsx`, `INSTALL.txt` again, `LICENSE`, `NOTICE` - never
   `MapeXlsm_MySources.xlsx`, which an installed add-in creates in `%APPDATA%\MapeXlsm`.
   `README.md` is the repository page only : it does not ship in the zip.
   The `mxDEBUG` compilation argument needs no action : the seed is made from a new workbook, so a built add-in
   never carries it.
   The seed, the two libraries and the add-in are cleaned on the way (`scripts/build/clean-package.ps1`) :
   Excel writes an author, the folder of the last save and a printer name into every file it saves. Close
   both libraries before a build, and never commit a library saved after the last one.
3. Commit, then tag the repository `v<version>`.
4. Create a GitHub **Release** for that tag and attach the **zip**, never a loose `.xlam` : the
   add-in checks at startup that its two libraries come from the same build. Attach `INSTALL.txt` too,
   and copy its installation steps into the release notes : users need them before they open the zip.

Keep the version consistent across `VERSION`, the seed / add-in filenames, the stamped
property, the git tag, and the Release.

---

## Regenerate the seed

Do this when the **non-code assets** change — worksheets/data, `ThisWorkbook` code,
References, or the ribbon. (Pure code changes only need a re-export into `addin/vba/` - `ExportSrc`,
which also exports `ThisWorkbook` to `addin/workbook/` - and `MakeXlsmSeed` does both.)

1. Open your **working `.xlam`** (the dev add-in you edit in) in Excel.
2. Run **`MakeXlsmSeed`**. It will:
   - prompt for the version (default from `dist\VERSION`) and write it back;
   - back up `dist\addin\vba\` to `..\_archives_dev\_xlam_src_archives\`, then re-export every module to `dist\addin\vba\`
     and `ThisWorkbook` to `dist\addin\workbook\`;
   - extract the ribbon to `dist\addin\ribbon\customUI14.xml`;
   - build a fresh seed workbook (References by GUID, `ThisWorkbook` commented, all sheets
     with their codenames forced, `xdevBuildAddin` added);
   - save it as `dist\addin\MapeXlsmSeed_vX.XX.xlsm`.
3. When prompted, **close the current working `.xlam`** — unless you deliberately want to
   fork it from the new seed.
4. Optional: run **`xdevCheckSeedFresh`** from the working `.xlam` any time to check the
   committed seed is still in sync (ThisWorkbook code / worksheet set / references).

Commit the regenerated seed (and the refreshed `addin/`).

---

## The ribbon (PowerShell tools)

VBA cannot read or write a workbook's ribbon XML (it lives in the OOXML package, not the
object model). Two scripts handle it, invoked automatically:

- `scripts/build/extract-ribbon_xml.ps1` — called by `MakeXlsmSeed` to capture the ribbon into
  `addin/ribbon/customUI14.xml`.
- `scripts/build/inject-ribbon_xml.ps1` — called by `BuildAddin` to inject the ribbon into the
  built `.xlam`.

The seed itself carries no ribbon (it has no callbacks, so a ribbon there would raise
errors on open).

---

## Encoding: cp1252 + CRLF (important)

The VBA source files (`.bas` / `.cls` / `.frm`) are **Windows-1252 with CRLF** line endings.
Some functional string literals rely on cp1252 bytes. **Never let an editor or tool re-save
them as UTF-8** — it silently corrupts those bytes and breaks the build. `.gitattributes`
pins CRLF; keep your editor in Windows-1252 for these files.

---

## Troubleshooting (build failure modes)

| Symptom | Cause / fix |
|---|---|
| *"Programmatic access to Visual Basic Project is not trusted"* | Enable trust access (see Prerequisites), restart Excel. |
| Ribbon extract/inject fails (non-zero PowerShell exit) | Check the `.ps1` exist in `scripts/build/`; Windows PowerShell 5.1 (`WindowsBase` assembly) is required. |
| PowerShell *"cannot be loaded because running scripts is disabled"* | The macros pass `-ExecutionPolicy Bypass`; if a group policy still blocks it, adjust the machine policy. |
| Antivirus blocks Excel launching PowerShell | Allow the action, or run the `.ps1` manually and re-run the macro. |
| *"Codename not applied for sheet …"* / sheet copy fails | Excel-version quirk when copying sheets from an add-in; try again, or toggle the working workbook's `IsAddin` off during `MakeXlsmSeed`. |
| Missing references prompt at build | Accept to add them, or add them manually (the 5 GUIDs) and re-run. |
| Build succeeds but the smoke test reports a compile error | A compile error in `addin/vba/`: open the add-in, *Debug > Compile VBAProject*, fix the source, rebuild. |
| Non-ASCII paths (accented user name) break a PowerShell call | Paths are quoted; the temp folder is expanded to its long form. If it still fails, move the repo to an ASCII path. |
| Built add-in opens but the ribbon/tab is missing | Ribbon injection issue: check `addin/ribbon/customUI14.xml` exists and re-run the build. |

---

## Verify the layout

Run **`xdevCheckRepoLayout`** (from the seed or the dev add-in). It reports which expected
folders and files are present or missing under `dist/`, and where `build/` is.

---

## First-time setup (bootstrap)

1. Create `dist/scripts/build/` and place the five `.ps1` of this repository in it, then create
   `dist/addin/`.
2. Run `MakeXlsmSeed` from your working `.xlam` (it creates `dist/addin/vba`, `dist/addin/workbook`,
   `dist/addin/ribbon` and the seed).
3. `git init` inside `dist/`.

## ⚠️ The seed is the ONLY backup of the add-in's DATA sheets

`Localized_Strings` and `User_Documentation` live nowhere but inside the `.xlam` - which is never
saved in normal operation and is **replaced** at every version. Paid on 2026-09-20 : a save left
`Localized_Strings` with 27 rows, exactly the height of the A:H legend block, the I:P data gone.

The recovery point was the seed `MapeXlsmSeed_v0.970.xlsm` (802 keys), **not** a `.xlam` archive : those
are too far apart to help - between the seed of 19/09 and the build of 12/09 the delta was 86 keys.

**Therefore : rebuild the seed after any session that touches those sheets, not only before a
build.** It costs one command and it is the only thing standing between an unlucky save and a day
of reconstruction.
