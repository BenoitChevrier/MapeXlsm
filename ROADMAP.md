# Roadmap

Where MapeXlsm is heading. The current release works on Excel for Windows; the items below are planned.
They are not in order of delivery within a section, and no date is promised.

## Next

- **Excel for Mac**: test the add-in on a real Mac, let a license be installed there, and settle what
  can and cannot be supported. The code already carries its macOS branches, but they are not validated yet.
  Some interactive feedback on shapes relies on Windows-only events and will not exist on a Mac.

## Interactivity

- **Maps that follow the workbook**: refresh a map when a control cell changes, and link a sector and its
  data row in both directions.
- **Legend as a filter**: click a class of the legend to dim the sectors outside it.
- **Drill-down**: click a country to redraw the map at the level of its regions.
- **Export of the drawn map**: PNG first, then SVG.

## Charts and layout

- **Line and radar charts**: two more chart families per sector.
- **Resizing a drawn map**: refit a map to another paper format, fonts and label offsets included.
- **Rivers**: draw them as open lines with a style of their own; today they are drawn closed, like the lakes.

## Map sources and reference data

- **Your own code spaces**: declare house codes in your personal library, next to the shipped reference data.
- **Swiss districts and municipalities**: two more map sources, to be built from the swisstopo open data.
- **New editions of the nomenclatures**: NUTS 2027 and the other territorial codes that change under the
  shipped maps. A new edition is always a new code space: existing maps keep working.

## Performance

- **Faster drawing of large maps**: a map of several thousand shapes takes more than a minute to draw today.

## Out of scope

- **Building on macOS**: the build drives the VBA IDE object model, which does not exist on Excel for Mac.
  Build on Windows (see [BUILDING.md](BUILDING.md)).
