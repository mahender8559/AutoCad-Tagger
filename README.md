# AutoCAD Tagger

AutoLISP utility for assigning unique asset tags in AutoCAD and maintaining a **separate Excel register for each DWG**.

## Current configuration

- AutoCAD command: `TAG`
- Format: `LT-<ASSET_CODE>-<NNN>` (example: `LT-TT-001`)
- Drawing annotation: attributed block named `LT_ASSET_TAG`
- Layer: `ASSET-TAGS`
- Workbook: `<DWGNAME>_AssetRegister.xlsx` beside the DWG
- Sequence: independent by asset code; next number is based on the highest matching number found in the workbook or current drawing.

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

**Initial implementation – awaiting in-AutoCAD testing.** The code has not been executed in the user's AutoCAD installation. Test only on a copy of a drawing first.

The operator chooses an asset code, supplies an optional description/location, and picks the insertion point. The utility does not automatically detect P&ID symbols. See the installation guide for known limitations and the exact test sequence.

## Iteration process

Please report the exact AutoCAD command-line output, AutoCAD version, what action was taken, and whether a block or register entry was created. The LISP and test log will be updated from those results.
