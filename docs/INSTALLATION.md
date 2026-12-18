# Installation and first test

## Requirements

- Windows desktop AutoCAD with Visual LISP / ActiveX support.
- Microsoft Excel desktop installed.
- Save the DWG before running the command.
- The drawing folder must be writable.
- Do not keep that drawing's asset register open in Excel while running `TAG`.

## Load the LISP

1. Download `src/AssetTagger.lsp` from the repository.
2. Open a **copy** of a DWG in a local test folder.
3. In AutoCAD, run `APPLOAD`.
4. Browse to `AssetTagger.lsp` and load it.
5. The command line should report that LT Asset Tagger loaded.
6. Run `TAG`.

## Create a tag

1. Enter an asset code, for example `TT`, `IV`, `PG`, or `HX`.
2. Enter an optional item description.
3. Enter an optional location / PHX skid.
4. Pick the insertion point.
5. The routine inserts an attributed block on layer `ASSET-TAGS`.
6. The routine creates or updates `<DWGNAME>_AssetRegister.xlsx` beside the DWG.

The workbook has the requested asset register columns A:J, plus audit columns:
- Drawing
- Block Handle
- Created At

Manufacturer, Model, DN Size, PN Rating, and Date of Commissioning are intentionally left blank for completion in Excel.

## Expected numbering test

On a fresh copy of a drawing with no prior tags or register:

| Action | Expected tag |
|---|---|
| Enter `TT` | `LT-TT-001` |
| Enter `TT` again | `LT-TT-002` |
| Enter `IV` | `LT-IV-001` |
| Enter `TT` again | `LT-TT-003` |

The next number is calculated as one more than the highest matching number found in either the current drawing or its per-drawing Excel register.

## Additional command

- `TAGCHECK` lists asset tags found in attributed blocks in the current drawing. This is a basic visible-block check, not a complete audit of every possible text style or external reference.

## Important limitations in this development build

- The operator supplies the asset code and picks the tag insertion point. The routine does not recognize P&ID symbols automatically.
- Numbering is per drawing because the register is per drawing.
- The routine is designed for one person to edit a given drawing/register at a time. It does not implement a multi-user lock.
- It scans TEXT, MTEXT and attributed blocks in the current drawing. Tags hidden in Xrefs, paperspace-specific edge cases, proxy objects, or other custom data may require additional support.
- Block display is currently a simple text attribute; the final label style, leader, rotation, and placement convention can be enhanced after the basic test passes.
- This code has not yet been run in the user's AutoCAD installation. Do not use it on production drawings until it has passed the test sequence.

## Failure report

When a test fails, report:
- AutoCAD product and exact version.
- The exact command-line output, including the first error line.
- Which test step failed.
- Whether the block remained in the drawing.
- Whether the Excel workbook was created or changed.
- Whether Excel was already open.
- A small non-confidential test DWG if possible.


## Excel save compatibility note

The initial implementation attempted to call Excel `Workbook.SaveAs` with only the path and file format. Some Excel COM automation environments require the optional SaveAs argument positions to be supplied explicitly. The current source passes the remaining arguments explicitly and closes the workbook with `SaveChanges = true`.
