# AutoCAD Tagger

AutoLISP utility for assigning unique asset tags in AutoCAD and maintaining a **separate Excel register for each DWG**.

## Current configuration (v0.2.0)

- AutoCAD command: `TAG`
- Register tag format: `LT-<ASSET_CODE>-<NNN>` (example: `LT-TT-001`)
- Drawing appearance: circular P&ID instrument bubble with asset code in the upper half and zero-padded number in the lower half (example: `TT` above `001`)
- Block: `LT_ASSET_BUBBLE_V2`
- Layer: `ASSET-TAGS` (ACI 7, adapts to dark/light backgrounds)
- Workbook: `<DWGNAME>_AssetRegister.xlsx` beside the DWG
- Sequence: independent by asset code; next number is based on the highest matching number found in the workbook or current drawing.

The full tag including the `LT-` prefix remains in Excel. The drawing bubble displays the instrument code and sequence number, matching the supplied P&ID symbol reference.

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

**v0.2.0 – circular instrument bubble redesign; awaiting in-AutoCAD test.** The earlier version successfully created the Excel workbook, wrote the headers, and recorded a first test asset row. The new bubble block has not yet been tested in the user's AutoCAD installation. Test only on a copy of a drawing first.

The operator chooses an asset code, supplies an optional description/location, and picks the bubble insertion point. The utility does not automatically detect P&ID symbols.

## Iteration process

Please report the exact AutoCAD command-line output, AutoCAD version, what action was taken, and whether a bubble/block or register entry was created. The LISP and test log will be updated from those results.
