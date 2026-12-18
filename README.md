# AutoCAD Tagger

AutoLISP utility for assigning unique asset tags in AutoCAD and maintaining a **separate Excel register for each DWG**.

## Current configuration (v0.7.0)

- AutoCAD command: `TAG` — create a new asset bubble and register row.
- AutoCAD command: `TAGEDIT` — add or revise details for an existing bubble and update its existing Excel row.
- Register tag format: `LT-<ASSET_CODE>-<NNN>` (example: `LT-TT-001`).
- Drawing appearance: plain circle with the asset code centred in the upper half and the zero-padded number centred in the lower half (example: `TT` above `001`).
- No horizontal divider and no side connector.
- Block: `LT_ASSET_BUBBLE_V3`.
- Layer: `ASSET-TAGS` (ACI 7, adapts to dark/light backgrounds).
- Workbook: `<DWGNAME>_AssetRegister.xlsx` beside the DWG.
- Live Excel integration: reuses the open register workbook when available, saves each update immediately, and leaves Excel/workbook open.
- Optional asset details: choose Description, Location, Manufacturer, Model, DN Size, PN Rating and/or Commissioning. Unselected fields remain unchanged/blank.
- Default bubble size: set per drawing with `TAGSCALE`; stored in the DWG.
- Existing bubble resizing: `TAGRESCALE` resizes selected bubbles without changing the drawing default.
- Numbering: independent by asset code; the next number is based on the highest matching number found in the workbook or current drawing.

The full tag including the `LT-` prefix remains in Excel. The drawing bubble displays only the instrument code and sequence number.

## Edit details after a tag has been placed

Use `TAGEDIT`, select one existing `LT_ASSET_BUBBLE_V3` bubble, then choose the fields to add or revise. The command locates the original Excel row using the selected block's AutoCAD handle (stored in column L) and updates only the selected columns. For example, select `DNSize` and enter `DN100`; other details stay as they were.

The command intentionally does not match copied bubbles by tag text because copied blocks can have duplicate tag numbers. A copied bubble without its own register row is reported instead of updating the wrong asset.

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

## Development status

**v0.7.0 – existing asset detail editing added; awaiting in-AutoCAD test.** The user has confirmed the bubble appearance, drawing-wide scale, individual bubble scaling, optional field selection during tag creation, and the core Excel register workflow. The new `TAGEDIT` command still needs testing in the user's AutoCAD installation.

## Iteration process

Please report the exact AutoCAD command-line output, AutoCAD version, what action was taken, and whether the correct Excel row changed. The LISP and test log will be updated from those results.
