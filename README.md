# AutoCAD Asset Tagger

AutoLISP tools for creating P&ID asset bubbles and storing asset metadata directly in the DWG.

## Current development version: v2.0.1

**v2.0.1 is the new DWG-first branch.** The DWG is the source of truth. Asset properties are stored as block attributes on each bubble, edited with AutoCAD's native Properties palette, and exported to Excel through AutoCAD Data Extraction. Excel is not needed during normal tagging or editing.

### v2.0.1 commands

- `TAG` — create a circular asset bubble. Prompts only for the asset code and insertion point; assigns the lowest unused positive number for that code in the current DWG and reuses deleted gaps.
- `TAGEDIT` — displays the native Properties-palette editing instructions; AutoCAD's `EATTEDIT` is also available.
- `TAGUPGRADE` — convert selected legacy V3 bubbles to V4, preserving code/number and optionally importing the seven descriptive values from a CSV copy of the legacy register by block handle.
- `TAGRENUMBER` — after using AutoCAD `COPY`, select only the copied V4 bubbles to assign fresh per-code numbers while retaining all other metadata.
- `TAGSCALE` — set and verify the drawing-wide default bubble scale for future `TAG` inserts; it does not resize existing bubbles.
- `TAGRESCALE` — resize selected V3 or V4 bubbles relative to their current size.
- `TAGCHECK` — report legacy bubbles, duplicate tags and missing descriptive fields.
- `TAGSELECT` — select V3/V4 asset bubbles by any stored attribute, with multiple exact-match filters combined using AND.
- `TAGEXPORTSETUP` — associate a saved AutoCAD Data Extraction template with the current DWG.
- `TAGEXPORT` — run the saved Data Extraction template and export an XLSX asset register.
- `TAGCODESETUP` — associate an editable `Code,Description` CSV library with the current DWG.
- `TAGSYNC` — explicitly update Description on selected V4 bubbles from the current code library.

### v2.0.1 block and data structure

- Block: `LT_ASSET_BUBBLE_V4`; layer: `ASSET-TAGS`.
- Visible attributes: `ASSETCODE` and `ASSETNO`.
- Invisible, editable attributes: `ASSETTAG` (the full `LT-CODE-NNN` identifier), `DESCRIPTION`, `LOCATION`, `MANUFACTURER`, `MODEL`, `DNSIZE`, `PNRATING`, and `COMMISSIONING`.
- The seven descriptive attributes are block-reference values. Different bubble instances can hold different data.
- The data is stored in the DWG and is retained when the drawing is saved and reopened.
- Excel is used only as an export target through AutoCAD's Data Extraction command.

### Copying a repeated substation or equipment group

Use AutoCAD's normal `COPY` command to duplicate the complete geometry and tags. Then run `TAGRENUMBER` and select only the copied V4 asset bubbles. The command first verifies duplicate code/number pairs in the DWG. Confirmed duplicates are previewed and assigned the lowest available numbers for their asset codes. Selected unique tags are left unchanged, and only `ASSETNO` and `ASSETTAG` are changed on confirmed duplicates. It sorts copied items by their previous number within each code. Original bubbles and all descriptive metadata remain unchanged. Deleted gaps can be reused; selected tags that are already unique are retained as-is.

### Filter and select asset bubbles

Run `TAGSELECT` to select matching block references in the active layout. You can filter by any stored attribute:

- Asset Code (`ASSETCODE`)
- Asset Number (`ASSETNO`)
- Full Asset Tag (`ASSETTAG`)
- Description, Location / PHX Skid, Manufacturer, Model
- DN Size, PN Rating, Commissioning

Add more than one filter to narrow the results; all filters must match (AND logic). Matching is exact and case-insensitive. Press Enter at a value prompt to search for blank values. When you finish adding filters, press Enter or choose Done at the next field prompt. Matching V3/V4 block references remain selected so you can immediately run another AutoCAD command. The command only searches the current layout; metadata fields absent from legacy V3 blocks are treated as blank.

### Asset code description library

The optional [AssetCodeLibrary.csv](templates/AssetCodeLibrary.csv) contains code-to-description defaults. Run `TAGCODESETUP` once per DWG to select the CSV. `TAG` reads the current CSV each time and pre-populates DESCRIPTION for a matching code. The file can be edited in Excel or a text editor; changes are picked up on the next `TAG` without reloading the LISP. Unknown codes still create a bubble with a blank Description, which can be entered in Properties. Existing bubbles are never silently overwritten; run `TAGSYNC`, select bubbles, and confirm to update only their DESCRIPTION attributes from the library.

### Excel export

Create a reusable Data Extraction DXE/DXEX template once with the current drawing and select the V4 block attributes. Configure the template to output to an external file. Then use `TAGEXPORTSETUP` to save its path in the DWG and `TAGEXPORT` to generate an XLSX file. See [v2.0.1 installation and export instructions](docs/V2.0.1_INSTALLATION.md).

### Legacy V3 migration note

The v0.9.5 block (`LT_ASSET_BUBBLE_V3`) contains only `ASSETCODE` and `ASSETNO` in the DWG; descriptive fields were stored in its Excel register. `TAGUPGRADE` transfers the two identity values to a V4 block and can optionally import the seven descriptive values from a CSV copy of the legacy workbook, matching the original handle in column L to descriptive values in columns D:J. It runs on the current layout with World UCS and a uniform positive XY-plane scale. The original Excel workbook is not modified. The upgrade command skips non-world-plane or non-uniformly scaled legacy blocks.

## v0.9.5 legacy version

The previous Excel-connected workflow is retained in [src/AssetTagger.lsp](src/AssetTagger.lsp). It uses the original V3 block, DCL form and live Excel register. Do not use v0.9.5 and v2.0.1 together as the active workflow in the same drawing session.

## Files

- [v2.0.1 AutoLISP source](src/AssetTagger_2.0.1.lsp)
- [v2.0.1 installation and export guide](docs/V2.0.1_INSTALLATION.md)
- [v2.0.1 test plan](docs/V2.0.1_TEST_PLAN.md)
- [Asset code description library CSV](templates/AssetCodeLibrary.csv)
- [v0.9.5 legacy AutoLISP source](src/AssetTagger.lsp)
- [v0.9.5 installation guide](docs/INSTALLATION.md)
- [Test log](docs/TEST_LOG.md)

## Development status

**v2.0.1 source has been statically checked for balanced parentheses and terminated strings. The user has confirmed that V4 hidden attributes are visible in Properties and persist after closing/reopening the DWG, and that code-description lookup works. TAGSELECT, lowest-free numbering, TAGRENUMBER and the LISP-driven export sequence still require runtime testing in AutoCAD.** Follow the test plan on a copy of a drawing before using it on production P&IDs.
