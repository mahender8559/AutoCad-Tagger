# AutoCAD Tagger

AutoLISP utility for assigning unique asset tags in AutoCAD and maintaining a separate Excel register for each DWG.

## Current version: v0.9.5

### Commands

- `TAG` — create a new circular asset bubble and append its row to the drawing's Excel register.
- `TAGEDIT` — select an existing bubble and update only the chosen metadata fields in its existing Excel row.
- `TAGSCALE` — set the default bubble scale stored in the current DWG.
- `TAGRESCALE` — resize selected existing bubbles relative to their current size.
- `TAGCHECK` — list asset bubbles found in the drawing.

### Tag and drawing format

- Register tag format: `LT-<ASSET_CODE>-<NNN>`, e.g. `LT-TT-001`.
- Drawing bubble: plain circle, asset code in the upper half and zero-padded number in the lower half.
- Block: `LT_ASSET_BUBBLE_V3`; layer: `ASSET-TAGS`.
- Workbook: `<DWGNAME>_AssetRegister.xlsx` beside the DWG.
- Numbering is independent by asset code and checks both the Excel register and current drawing.

### Single-screen asset details form (v0.9.0+)

`TAG` and `TAGEDIT` use one form for Description, Location / PHX Skid, Manufacturer, Model, DN Size, PN Rating and Commissioning. Each field has an existing-value dropdown and an editable text box. In `TAGEDIT`, current values are prefilled and only fields marked **Apply** are written to Excel. New values are read from the current drawing's workbook and become available to later operations after saving.

### Autodesk DCL pattern alignment (v0.9.5)

The combined form now uses Autodesk's predefined `ok_cancel;` exit-button assembly. The standard Cancel action is no longer duplicated in both the DCL button definition and an `action_tile` callback. The Apply callback is a single `progn` expression that collects tile values before calling `done_dialog 1`. The documented `load_dialog` → checked `new_dialog` → tile/list initialisation and callback registration → `start_dialog` → `unload_dialog` sequence is retained.

### Nil existing-values guard (v0.9.4)

The new-asset form is called with `existing=nil`. The form initialisation now checks that the existing-values list is present before calling `nth` to prefill a field. This fixes the reported `bad argument type: consp nil` during dropdown/edit-field initialisation. `TAG` and `TAGEDIT` also distinguish a form initialisation error from an intentional user cancellation in their command-line messages.

### Cancel button priority (v0.9.3)

The single asset form now assigns the Cancel button's action immediately after `new_dialog`, before populating dropdowns or configuring edit fields. The DCL button also retains its native `is_cancel = true` behaviour and a direct `done_dialog 0` action, so cancellation does not depend on the later Apply/dropdown callbacks.

### DCL form responsiveness and recovery (v0.9.2)

The combined form now uses inline tile action expressions for dropdowns and edit fields, checks that each action was registered, and tracks the DCL setup stage. If any error occurs after `new_dialog` opens the modal window but before `start_dialog` begins processing input, the routine calls `term_dialog` and unloads the temporary DCL file. This prevents a half-initialised modal window from trapping AutoCAD and reports the exact setup stage that failed.

### Single-screen asset details form (v0.9.1)

The `TAG` and `TAGEDIT` commands now use one form for all seven metadata fields: Description, Location / PHX Skid, Manufacturer, Model, DN Size, PN Rating and Commissioning. Each row has an existing-value dropdown and an editable text field. Typing into a value field or choosing an existing value marks that field for application. In `TAGEDIT`, current values are prefilled and only fields marked **Apply** are changed. The **Cancel** button cancels the new tag/edit operation. If the combined form cannot be loaded, the command stops with a clear error instead of starting the previous command-line selector behind a modal dialog.

### Visible value picker dialog (v0.8.7)

Choosing a metadata field opens a DCL dialog with a visible, scrollable list of existing unique values. Select a value and click **Use selected**, double-click a list item, enter a new value in the text box and click **Use new text**, or click **Skip field**. The list-box double-click callback uses Autodesk's documented DCL reason code 4; the default action is assigned to the Use selected button. If DCL is unavailable, the routine falls back to the command-line picker.

### Excel register row scan and picker input (v0.8.5)

The last-data-row lookup now scans the worksheet's `UsedRange` rows in column A instead of calling `Range.End(xlUp)`, which produced an ActiveX Type mismatch in the user's Excel setup. The COM variant unwrapping helper now leaves VLA objects intact. The value picker also accepts free text directly as a new value, in addition to the `N` option.

### Excel attach fallback (v0.8.4)

`vlax-get-object` returns nil when Excel is not running. The connection logic now falls back to `vlax-get-or-create-object` for both a caught error and a nil result, and keeps the returned Application VLA-object directly rather than passing it through the variant-unwrapper.

### AutoLISP COM-object type compatibility (v0.8.3)

Replaced the unavailable `VLAX-OBJECTP` function with a small helper based on AutoLISP's core `TYPE` function, which identifies VLA objects as `VLA-OBJECT`. This preserves the explicit COM-object validation without calling an undefined function in the user's AutoCAD environment.

### Excel COM connection diagnostics (v0.8.2)

The Excel attach/open routine now validates the Application, Workbooks, Workbook, Worksheets and Worksheet COM objects individually. Unexpected failures are caught and reported with the exact stage (for example, connecting to Excel, accessing Workbooks, checking open workbooks, or retrieving worksheet 1), rather than only returning a generic VLA-object nil error.

### Excel last-row scan stability (v0.8.1)

The register scan now finds the last populated asset row using Excel's `End(xlUp)` in column A instead of relying on `UsedRange`. The same row lookup is used by the unique-value picker and `TAGEDIT`. If Excel cannot provide the row, `TAG` stops before inserting a bubble rather than risking duplicate numbering.

### Editing an existing asset

Use `TAGEDIT`, select an existing bubble, then choose the fields to change. The command finds the original row by the block handle stored in Excel column L and updates only selected columns. Other fields remain unchanged. This avoids accidentally editing a different row when copied bubbles have duplicate visible tag text.

### Scale

- `TAGSCALE` sets the default scale for new tags in the current DWG and persists in that drawing.
- `TAGRESCALE` resizes selected existing bubbles with a relative multiplier; it does not change the default.

### Files

- [AutoLISP source](src/AssetTagger.lsp)
- [Installation and test instructions](docs/INSTALLATION.md)
- [Test log](docs/TEST_LOG.md)
- [Asset register CSV headers](templates/AssetRegister_Headers.csv)

## Requirements

- Windows AutoCAD with Visual LISP / ActiveX support.
- Microsoft Excel desktop.
- A saved DWG in a writable folder.

## Development status

**v0.9.5 – aligned form exit controls and Apply callback with Autodesk's documented DCL patterns.** The user confirmed the combined form was working in v0.9.4; the v0.9.5 DCL changes now need a quick in-AutoCAD regression test. The Excel register schema, tag format, numbering and metadata mapping are unchanged.

## Iteration

Report the exact AutoCAD command-line output, AutoCAD version, action taken, and whether the correct Excel row was added/updated. The LISP and test log can then be revised from the result.
