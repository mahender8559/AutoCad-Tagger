# AutoCAD Tagger

A small AutoLISP utility for assigning unique asset tags in AutoCAD and keeping a per-drawing Excel register.

## Current target

- Command: `TAG`
- Tag format: `LT-<ASSET_CODE>-<NNN>` (example: `LT-TT-001`)
- Insertion: attributed AutoCAD block
- Register: one Excel workbook beside each DWG, named `<DWGNAME>_AssetRegister.xlsx`
- Numbering: next number is based on the highest number found in the register and the current drawing.

## Requirements

- Windows desktop AutoCAD with Visual LISP / ActiveX support.
- Microsoft Excel desktop installed.
- Save the DWG before running `TAG`.

## Files

- `src/AssetTagger.lsp` — AutoLISP implementation.
- `templates/AssetRegister_Template.xlsx` — workbook template.
- `docs/INSTALLATION.md` — installation and test instructions.
- `docs/TEST_LOG.md` — record test results and regressions.

## Safety note

Test on a copy of a drawing first. This utility does not identify engineering symbols automatically; the operator selects the insertion point and supplies the asset code, description, and location. It is intended for one user editing a drawing/register at a time.

## Development

Use the issue tracker or report the exact AutoCAD command-line output, AutoCAD version, and a minimal reproduction drawing when a test fails.
