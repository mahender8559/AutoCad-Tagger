# AutoCAD Tagger

AutoLISP utility for assigning unique asset tags in AutoCAD and maintaining a **separate Excel register for each DWG**.

## Current configuration (v0.6.0)

- AutoCAD command: `TAG`
- Register tag format: `LT-<ASSET_CODE>-<NNN>` (example: `LT-TT-001`)
- Drawing appearance: plain circle with the asset code centred in the upper half and the zero-padded number centred in the lower half (example: `TT` above `001`)
- No horizontal divider and no side connector.
- Interactive proportional bubble scale at insertion; default is 1.0 (e.g. 1.5 enlarges by 50%, 2.0 doubles the size).
- Block: `LT_ASSET_BUBBLE_V3`
- Layer: `ASSET-TAGS` (ACI 7, adapts to dark/light backgrounds)
- Workbook: `<DWGNAME>_AssetRegister.xlsx` beside the DWG
- Live Excel integration: reuses the open register workbook when it is open in the active Excel instance, matches by full path (including Path + Name fallback), saves each new row immediately, and leaves Excel/workbook open.
- Duplicate-save protection: never calls SaveAs when the target register workbook is already open; refuses ambiguous same-name conflicts rather than showing Excel's duplicate-name SaveAs dialog.
- Default size: set once per DWG using `TAGSCALE`; stored in the drawing Named Object Dictionary and retained after closing/reopening the DWG.
- Individual size: use `TAGRESCALE` to select one or more existing bubbles and scale them relative to their current size.
- Sequence: independent by asset code; next number is based on the highest matching number found in the workbook or current drawing.

The full tag including the `LT-` prefix remains in Excel. The drawing bubble displays only the instrument code and sequence number, matching the latest supplied reference image.

## Files

- [AutoLISP source](src/AssetTagger.lsp)
- [Installation and test instructions](docs/INSTALLATION.md)
- [Test log](docs/TEST_LOG.md)
- [Asset register CSV headers](templates/AssetRegister_Headers.csv)

The LISP creates the actual `.xlsx` workbook automatically on first use. The CSV file is only a header reference/template.

## Requirements

- Windows AutoCAD with Visual LISP / ActiveX support.
- Microsoft Excel desktop installed.
- A saved DWG in a writable folder.

## Current development status

**v0.3.0 – plain circular bubble with proportional insertion scale.** Enter a scale factor at each `TAG` insertion or press Enter for 1.0. The scale prompt has not yet been tested in the user's AutoCAD installation. Earlier testing successfully created the Excel workbook, wrote the headers, and recorded a first test asset row. The v0.2.1 block geometry has not yet been tested in the user's AutoCAD installation. Test only on a copy of a drawing first.

The operator chooses an asset code, then selects only the asset-register fields needed for that item (description, location, manufacturer, model, DN size, PN rating, commissioning date) and picks the insertion point. `TAG` uses the saved drawing default without asking for scale. Use `TAGSCALE` to change the default, or `TAGRESCALE` for selected existing bubbles. The utility does not automatically detect P&ID symbols.

## Iteration process

Please report the exact AutoCAD command-line output, AutoCAD version, what action was taken, and whether the bubble or register row was created. The LISP and test log will be updated from those results.
