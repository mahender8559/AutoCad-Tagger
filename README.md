# AutoCAD Asset Tagger

AutoLISP tools for creating P&ID asset bubbles and storing asset metadata directly in the DWG.

## Current development version: v2.0.1

**v2.0.1 is the new DWG-first branch.** The DWG is the source of truth. Asset properties are stored as block attributes on each bubble, edited with AutoCAD's native Properties palette, and exported to Excel through AutoCAD Data Extraction. Excel is not needed during normal tagging or editing.

### v2.0.1 commands

- `TAG` — create a circular asset bubble. Prompts only for the asset code and insertion point; assigns the lowest unused positive number for that code in the current DWG and reuses deleted gaps.
- `TAGEDIT` — displays the native Properties-palette editing instructions; AutoCAD's `EATTEDIT` is also available.
- `TAGCOPYDATA` — copy Description, Location, Manufacturer, Model, DN Size, PN Rating and Commissioning from one V4/V5 bubble to multiple selected V4/V5 bubbles, preserving each destination's identity fields.
- `TAGUPGRADE` — convert selected V3/V4 bubbles to the new V5 layout. V4 metadata is carried forward; V3 metadata can be imported from the legacy CSV by block handle. All migrated bubbles are normalized to 30 drawing units diameter at 1:1.
- `TAGRENUMBER` — after using AutoCAD `COPY`, select only the copied V4/V5 bubbles to assign fresh per-code numbers while retaining all other metadata.
- `TAGSCALE` — set and verify the drawing-wide default bubble scale for future `TAG` inserts; it does not resize existing bubbles.
- `TAGRESCALE` — resize selected V3, V4 or V5 bubbles relative to their current size.
- `TAGLINEWEIGHT` — set the explicit 0.13 mm lineweight on V3/V4/V5 block definitions, their references and attached attributes throughout the DWG.
- `TAGFORMAT` — apply ACISOTS (`isocp.shx`) text style, 6 mm height, 10 mm row spacing and 0.13 mm lineweight to the V5 definition, then synchronize existing V5 attributes.
- `TAGCHECK` — report V3 legacy bubbles, V4 previous-layout bubbles, duplicate tags and missing descriptive fields.
- `TAGSELECT` — select V3/V4/V5 asset bubbles by any stored attribute, with multiple exact-match filters combined using AND.
- `TAGEXPORTSETUP` — associate a saved AutoCAD Data Extraction template with the current DWG.
- `TAGEXPORT` — run the saved Data Extraction template and export an XLSX asset register.
- `TAGIMPORT` — import edited CSV register values back into existing V4/V5 bubbles by unique `ASSETTAG`, with preview, duplicate checks, confirmation and rollback.
- `TAGCODESETUP` — associate an editable `Code,Description` CSV library with the current DWG.
- `TAGSYNC` — explicitly update Description on selected V4/V5 bubbles from the current code library.

### First use in a new drawing

The first `TAG` in a drawing creates the V5 block definition. The current source pre-creates the `ACISOTS` text style before starting the BLOCK/ENDBLK `entmake` sequence and supplies all six arguments required by the attribute-definition helper. This protects the clean-drawing path; an older drawing with V5 already defined does not exercise that creation path.

If an earlier source version stopped with `too few arguments` followed by `Cannot nest Block Definitions`, press Esc until AutoCAD returns to `Command:`, then enter `(entmake)` once to cancel the unfinished complex-entity definition before reloading the corrected source. Autodesk documents this no-argument call as the way to cancel an incomplete `entmake` complex entity. <Cite refs={["turn327770search1","turn327770search6"]}/>

### v2.0.1 block and data structure

- Current block: `LT_ASSET_BUBBLE_V5`; layer: `ASSET-TAGS`.
- Visible bubble layout: fixed `LT` prefix on the top row, editable `ASSETCODE` in the middle, and editable `ASSETNO` on the bottom row, all centered inside the circle.
- V5 outside diameter is 30 drawing units at 1:1 (30 mm when the DWG uses millimetres).
- All visible V5 geometry and visible/hidden attribute entities use explicit 0.13 mm lineweight (DXF group 370 = 13), rather than ByLayer/default.
- Visible V5 text uses `ACISOTS` / `isocp.shx`, 6 mm entity height, centered alignment, and row baselines at +10, 0 and -10 drawing units.
- Invisible, editable attributes: `ASSETTAG` (the full `LT-CODE-NNN` identifier), `DESCRIPTION`, `LOCATION`, `MANUFACTURER`, `MODEL`, `DNSIZE`, `PNRATING`, and `COMMISSIONING`.
- The seven descriptive attributes are block-reference values. Different bubble instances can hold different data.
- The data is stored in the DWG and is retained when the drawing is saved and reopened.
- V3 and V4 definitions are left intact until selected references are migrated with `TAGUPGRADE`.
- Excel is used only as an export target through AutoCAD's Data Extraction command.

### Import edited asset data from Excel

After exporting a register with `TAGEXPORT` or AutoCAD Data Extraction, edit the workbook in Excel and save a separate copy as **CSV UTF-8**. Run `TAGIMPORT` and select that CSV. It matches rows to existing V4/V5 references using `ASSETTAG`, scans model space and layouts, and previews changes before confirmation.

The importer updates only metadata columns present in the CSV: `DESCRIPTION`, `LOCATION`, `MANUFACTURER`, `MODEL`, `DNSIZE`, `PNRATING`, and `COMMISSIONING`. Include only the metadata columns you intend to update, plus the `ASSETTAG` key column. A blank cell in a present column intentionally clears that attribute; an absent column is left unchanged. `ASSETCODE`, `ASSETNO`, and `ASSETTAG` are never modified.

Rows with blank tags, duplicate ASSETTAG values in the CSV, duplicate ASSETTAG values in the drawing, or no matching block are reported and skipped. The importer verifies attribute values and destination identity after writing and attempts to roll back if a write fails. V3 bubbles must first be upgraded to V5 because V3 does not store the seven descriptive attributes.

### Copying a repeated substation or equipment group

Use AutoCAD's normal `COPY` command to duplicate the complete geometry and tags. Then run `TAGRENUMBER` and select only the copied V4/V5 asset bubbles. The command first verifies duplicate code/number pairs in the DWG. Confirmed duplicates are previewed and assigned the lowest available numbers for their asset codes. Selected unique tags are left unchanged, and only `ASSETNO` and `ASSETTAG` are changed on confirmed duplicates. It sorts copied items by their previous number within each code. Original bubbles and all descriptive metadata remain unchanged. Deleted gaps can be reused; selected tags that are already unique are retained as-is.

### Filter and select asset bubbles

Run `TAGSELECT` to select matching block references in the active layout. You can filter by any stored attribute:

- Asset Code (`ASSETCODE`)
- Asset Number (`ASSETNO`)
- Full Asset Tag (`ASSETTAG`)
- Description, Location / PHX Skid, Manufacturer, Model
- DN Size, PN Rating, Commissioning

Add more than one filter to narrow the results; all filters must match (AND logic). Matching is exact and case-insensitive. Press Enter at a value prompt to search for blank values. When you finish adding filters, press Enter or choose Done at the next field prompt. Matching V3/V4/V5 block references remain selected so you can immediately run another AutoCAD command. The command only searches the current layout; metadata fields absent from legacy V3 blocks are treated as blank.

### Lineweight

The asset bubble uses explicit 0.13 mm lineweight for the circle, fixed LT text, attribute definitions, block references and attached attribute references. After loading the updated LISP in an existing drawing, run `TAGLINEWEIGHT` once to normalize existing V3/V4/V5 bubbles across model space and layouts. New V5 definitions and new tags receive the same value automatically. The command does not change the layer's global lineweight or other drawing objects.

### Copy descriptive attributes between bubbles

Run `TAGCOPYDATA` to reuse metadata from an existing asset bubble. The command works across asset codes (for example, an IV source can copy its descriptive data to a different asset category).

1. Select one source V4/V5 bubble.
2. Select one or more destination V4/V5 bubbles.
3. Review the source values and the destination count.
4. Confirm **Yes** to copy, or choose **No** to cancel.

Only these seven fields are copied: `DESCRIPTION`, `LOCATION`, `MANUFACTURER`, `MODEL`, `DNSIZE`, `PNRATING`, and `COMMISSIONING`. Blank source values are copied too, so they intentionally clear those fields on destinations. Each destination keeps its own `ASSETCODE`, `ASSETNO`, and `ASSETTAG`. The source is excluded if it is included in the destination selection. The command validates all selected destinations before writing, reads values back after changes, and attempts to restore all destination metadata if any update fails. V3 blocks are not eligible because they do not store the seven metadata fields.

### V5 layout and migrating existing bubbles

V5 uses the requested three-row layout: `LT` at the top, the asset code in the middle, and the three-digit asset number at the bottom. The `LT` prefix is fixed block text; the code and number remain editable attributes. The full `ASSETTAG` and all seven descriptive attributes remain stored as hidden, editable block attributes.

Run `TAGUPGRADE` to replace selected V3/V4 references with V5 references on the current layout. V4's seven descriptive values are copied directly. V3 values can be imported from the legacy CSV by handle. Migration requires World UCS and a positive, uniform source scale; replacements are normalized to 1:1 so their diameter is 30 drawing units (30 mm in a millimetre drawing). Work on a backup before confirming the replacement.

### Asset code description library

The optional [AssetCodeLibrary.csv](templates/AssetCodeLibrary.csv) contains code-to-description defaults. Run `TAGCODESETUP` once per DWG to select the CSV. `TAG` reads the current CSV each time and pre-populates DESCRIPTION for a matching code. The file can be edited in Excel or a text editor; changes are picked up on the next `TAG` without reloading the LISP. Unknown codes still create a bubble with a blank Description, which can be entered in Properties. Existing bubbles are never silently overwritten; run `TAGSYNC`, select bubbles, and confirm to update only their DESCRIPTION attributes from the library.

### Excel export

Create a reusable Data Extraction DXE/DXEX template once with the current drawing and select the V5 block attributes. Configure the template to output to an external file. Then use `TAGEXPORTSETUP` to save its path in the DWG and `TAGEXPORT` to generate an XLSX file. See [v2.0.1 installation and export instructions](docs/V2.0.1_INSTALLATION.md).

### Legacy V3 migration note

The v0.9.5 block (`LT_ASSET_BUBBLE_V3`) contains only `ASSETCODE` and `ASSETNO` in the DWG; descriptive fields were stored in its Excel register. `TAGUPGRADE` transfers the two identity values to a V5 block and can optionally import the seven descriptive values from a CSV copy of the legacy workbook, matching the original handle in column L to descriptive values in columns D:J. It runs on the current layout with World UCS and a uniform positive XY-plane scale. The original Excel workbook is not modified. The upgrade command skips non-world-plane or non-uniformly scaled legacy blocks.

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

**v2.0.1 V5 source has been statically checked for balanced parentheses and terminated strings. The user previously confirmed that V4 hidden attributes are visible in Properties and persist after closing/reopening the DWG, and that code-description lookup works. V5 layout creation/migration, TAGCOPYDATA, TAGIMPORT, TAGSELECT, lowest-free numbering, TAGRENUMBER and the LISP-driven export sequence still require runtime testing in AutoCAD.** Follow the test plan on a copy of a drawing before using it on production P&IDs.
