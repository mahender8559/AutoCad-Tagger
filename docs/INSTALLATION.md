# Installation and first test

## Requirements

- Windows desktop AutoCAD with Visual LISP / ActiveX support.
- Microsoft Excel desktop installed.
- Save the DWG before running the command.
- The drawing folder must be writable.
- The drawing's asset register may remain open in Excel while running `TAG` or `TAGEDIT`; both commands reuse the matching workbook and save updates. Keep it writable and leave Excel out of cell-edit mode.

## Load the LISP

1. Download `src/AssetTagger.lsp` from the repository.
2. Open a **copy** of a DWG in a local test folder.
3. In AutoCAD, run `APPLOAD`.
4. Browse to `AssetTagger.lsp` and load it.
5. The command line should report that LT Asset Tagger loaded.
6. Run `TAG`.

## Create a tag

1. Run `TAG` and enter an asset code, for example `TT`, `IV`, `PG`, or `HX`.
2. The single-screen asset details form opens with Description, Location / PHX Skid, Manufacturer, Model, DN Size, PN Rating and Commissioning.
3. For an existing value, select it from the field's dropdown. The corresponding text box is populated.
4. To enter a new value, type directly into the text box.
5. Mark **Apply** for every field to be written to the register. A field is marked automatically when its value is changed or selected.
6. Click **OK** to accept the details, or **Cancel** to abort without creating a tag.
7. Pick the insertion point for the generated asset tag.
8. The routine inserts the attributed block on layer `ASSET-TAGS` and appends the record to `<DWGNAME>_AssetRegister.xlsx` beside the DWG.

The workbook has asset fields A:J plus audit fields: Drawing, Block Handle and Created At. The Excel workbook remains open after the operation.

## Edit an existing tag

1. Run `TAGEDIT` and select an existing asset bubble.
2. The same single-screen form opens with the current Excel values prefilled.
3. Change a text value or select a different dropdown value. The corresponding **Apply** checkbox is selected.
4. Click **OK** to save checked fields, or **Cancel** to leave the Excel row unchanged.
5. Only checked fields are updated; all other values remain unchanged.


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

The initial implementation attempted to call Excel `Workbook.SaveAs` with only the path and file format. Some Excel COM automation environments require the optional SaveAs argument positions to be supplied explicitly. The current source passes the remaining arguments explicitly. The workbook is saved but deliberately remains open so the operator can inspect changes.


## Circular P&ID bubble appearance (v0.2.0)

The latest source creates a new attributed block named `LT_ASSET_BUBBLE_V2`:
- Circle outline.
- Horizontal divider through the middle, with a short extension to the right.
- `ASSETCODE` attribute centered in the upper half (example: `TT`).
- `ASSETNO` attribute centered in the lower half (example: `001`).
- The complete `LT-TT-001` string remains in the Excel register.

The existing `LT_ASSET_TAG` block from v0.1.x is not overwritten. The new block name is intentional so that old block definitions do not retain the previous single-line appearance. Existing old tags remain in the drawing and are considered when finding the next sequence number.

The asset layer color is changed to ACI 7 (black on a light background / white on a dark background). Existing records are preserved; the handle column is now written as text to avoid Excel converting hexadecimal handles to scientific notation. The creation timestamp uses separate month (`MO`) and minute (`MM`) format tokens.

### v0.2.0 visual test

Use a clean copy of a drawing for the visual test, or continue from the existing test drawing knowing the next TT number may be `002` because the earlier `LT-TT-001` test is already registered.

Expected bubble:
- Upper half: `TT`
- Lower half: `002` (or `001` in a clean drawing)
- Circle and center divider visible
- Dark linework on a light background

If the bubble is too large or too small relative to the P&ID symbols, report the approximate desired diameter or upload a zoomed-out screenshot showing the tag beside a typical instrument symbol. The current initial diameter is 10 drawing units.


## Plain circular bubble (v0.2.1)

The current block definition is `LT_ASSET_BUBBLE_V3` and intentionally contains:
- One circle outline.
- `ASSETCODE` centred in the upper part of the circle (example: `TT`).
- `ASSETNO` centred in the lower part of the circle (example: `001`).
- **No horizontal divider and no connector line.**

The full `LT-TT-001` tag remains in the Excel register. The drawing shows only the two-line bubble contents, as in the latest reference image.

The block name was changed from V2 to V3 so reloading the LISP creates a new definition rather than reusing an older divider/connector block already stored in the DWG. Old tags are retained and are still included in sequence detection.

### Visual verification

1. Reload the latest `src/AssetTagger.lsp` using `APPLOAD`.
2. Run `TAG` and enter `TT`.
3. Insert the tag near an instrument symbol.
4. Check that the circle has no middle line or side connector, with `TT` above `001`.
5. In the existing test drawing, the next TT number should normally be `002` because the earlier `TT/001` has already been created.


## Bubble scale option (v0.3.0)

After entering the asset code, description, and location, the `TAG` command prompts:

```
Bubble scale factor <1.0>:
```

- Press **Enter** to use the standard size (1.0).
- Enter **1.5** to make the entire bubble 50% larger.
- Enter **2** to double the circle and both attribute texts.
- Enter **0.75** to make the entire bubble 25% smaller.
- The scale must be greater than zero.

The X and Y insertion scales are set to the same value, so the circle and the two text attributes remain proportional. The scale applies to that inserted asset only; the default remains 1.0 for the next tag.

### Scale test

On a test drawing, insert three tags using scale factors 1.0, 1.5, and 2.0. Confirm the circle diameter and both text sizes grow proportionally, and verify that tag sequence numbers still increment normally.


## Drawing-wide default bubble scale (v0.4.0)

Use `TAGSCALE` to set the default size for new bubbles in the current drawing.

Example:
```
Command: TAGSCALE
Current default bubble scale for this drawing: 1.000
New default bubble scale <Enter keeps current>: 1.5
Default bubble scale saved in this DWG: 1.500.
```

- The scale is stored in the DWG Named Object Dictionary, not only in a temporary LISP variable.
- It remains set after saving, closing, and reopening the drawing.
- Future `TAG` insertions use the saved scale automatically and no longer prompt for a scale.
- Press Enter at the `TAGSCALE` prompt to retain the current setting.
- The initial default in drawings with no saved setting is 1.0.
- The setting is per drawing; another DWG has its own default.

## Resize selected existing bubbles

Use `TAGRESCALE` to change one or more already-inserted bubbles without changing the drawing default.

1. Run `TAGRESCALE`.
2. Select one or more asset bubble blocks.
3. Enter a relative scale multiplier.

Examples:
- `1.25` makes the selected bubbles 25% larger.
- `1.5` makes them 50% larger.
- `0.8` makes them 20% smaller.
- `0.5` halves their size.

The operation is relative to the current size of each selected bubble. It does not alter the default used by future `TAG` insertions.

## Scale workflow test

1. Run `TAGSCALE`, set 1.5, and insert a TT bubble using `TAG`. Confirm it is larger than the previous standard bubble.
2. Save and close the DWG, reopen it, and run `TAG` again. Confirm the new bubble still uses 1.5.
3. Run `TAGRESCALE`, select only one bubble, and enter 0.5. Confirm only that selected bubble shrinks.
4. Run `TAG` again. Confirm its size still follows the unchanged drawing default (1.5).
5. Run `TAGSCALE`, press Enter at the new value prompt, and confirm the setting stays unchanged.


## Keep Excel open while tagging (v0.5.0)

The `TAG` command now attempts to attach to the already-running Excel application first.

1. Open the drawing-specific `<DWGNAME>_AssetRegister.xlsx` workbook in Excel.
2. Leave the workbook open. It is fine to switch back to AutoCAD.
3. Run `TAG` and insert the next bubble.
4. The routine searches the active Excel instance's Workbooks collection for the matching workbook path.
5. If found, it writes the new asset row into that same workbook, saves it immediately, and leaves both Excel and the workbook open.
6. If the workbook is not already open, the routine opens it (or creates it on first use), then leaves it open after saving.

### Notes and limitations

- This reuses the workbook when it is open in the Excel instance that AutoCAD attaches to. Avoid opening the same register in multiple separate Excel processes.
- The workbook must be writable, not in Protected View, and not opened read-only.
- Do not leave Excel in cell-edit mode while running `TAG`; press Enter or Escape first.
- Each successful tag is saved immediately, so the row should appear in Excel without closing the workbook.
- AutoCAD no longer closes the workbook or quits Excel after tagging. You can inspect the row while continuing to work.
- If you see a sharing/permission error, check that the register is not open in another Excel process and that the folder/file is writable.


## Duplicate-name / already-open workbook handling (v0.5.1)

The workbook lookup now:
1. Searches the active Excel instance for an open workbook whose `FullName` matches the drawing register path.
2. If that property differs, checks the workbook's `Path` and `Name` together.
3. Reuses the matching open workbook and does not call `SaveAs`.
4. If the file exists but is not found open, attempts to open the existing file. It never creates a replacement workbook for an existing register.
5. Before creating a genuinely new register, checks for another open workbook with the same filename. If found, it stops with a clear error rather than invoking a duplicate-name `SaveAs`.

This is intended to prevent the Excel warning about a workbook with the same name already being open.

### Test this case

1. Close any duplicate Excel processes, leaving one Excel application.
2. Open the exact drawing register file, for example `TestDrawing_AssetRegister.xlsx`.
3. Leave it open and switch to AutoCAD.
4. Run `TAG` and insert a bubble.
5. Verify that the row is added to that already-open workbook and the workbook remains open.
6. Run `TAG` again and verify that the next number is used.

If the register is open in a separate Excel process that AutoCAD cannot attach to, the routine should now report a connection error rather than create/save another workbook with the same name. For the test, use a single Excel process.


## AutoLISP filename compatibility (v0.5.2)

The workbook lookup no longer depends on `VL-FILENAME-NONDIRECTORY`. A local `LT:filename-only` helper extracts the last filename portion using path separators, improving compatibility with AutoCAD installations where that Visual LISP function is unavailable.


## Controlled connection errors (v0.5.3)

The Excel connection routine no longer calls an undefined AutoLISP `ERROR` function when:
- An existing register cannot be opened.
- A workbook with the same target filename is already open but does not match the expected path.

Instead, `LT:excel-open` records a diagnostic in `*LT_LAST_ERROR*` and returns nil. The `TAG` command displays that diagnostic without crashing through an undefined function call.


## Already-open register matching update (v0.5.5)

The current workbook lookup order is:
1. Exact workbook `FullName` path.
2. Workbook `Path` + `Name`.
3. A unique open workbook with the same filename, used when Windows/Excel path forms differ (for example, mapped-drive vs UNC path).

If more than one workbook has the same filename and no exact path match can be confirmed, the routine refuses to choose the wrong one. Close the duplicate workbook windows and leave the drawing-specific register open.

After successful tagging, AutoCAD prints an `Excel mode:` diagnostic:
- `reused open workbook by exact full path`
- `reused open workbook by folder and filename`
- `reused the only open workbook with the register filename`
- `opened existing register workbook from AutoCAD`
- `created a new register workbook`

The command also now checks same-name conflicts before creating a new workbook and only runs `Workbooks.Add` when no conflict exists.


## Select which asset details to enter (v0.6.0)

The `TAG` command no longer automatically asks for item description and location. After entering the asset code, it displays a field selector:

```
Select field [Description/Location/Manufacturer/Model/DNSize/PNRating/Commissioning/Done] <Done>:
```

Select any fields needed for the current component. After each value is entered, the selector appears again so you can choose another field. Choose `Done` or press Enter when finished.

| Selection | Excel column |
|---|---|
| Description | D – Item Description |
| Location | E – Location/PHX Skid |
| Manufacturer | F – Manufacturer |
| Model | G – Model |
| DNSize | H – DN Size |
| PNRating | I – PN Rating |
| Commissioning | J – Date of Commissioning |

Fields not selected remain blank in the new row. The user may select a field again to revise its value before finishing. The tag code, number, applied tag, drawing name, block handle and creation timestamp continue to be recorded as before.

### Test the optional field selector

1. Run `TAG` and enter `TT`.
2. At the field selector, choose `Description` and enter `Temperature transmitter`.
3. At the next selector, choose `DNSize` and enter `DN50`.
4. Choose `Done` (or press Enter).
5. Insert the bubble.
6. Verify Excel contains Description and DN Size, while Location, Manufacturer, Model, PN Rating and Commissioning remain blank.
7. Run another `TAG` and press Enter immediately at the selector. Verify the new row is created with those optional fields blank.


## Edit details for an existing tag (v0.7.0)

Use `TAGEDIT` when an asset bubble has already been inserted but some of its Excel details were omitted or need correction.

### Example: add DN size to an existing isolation valve

1. Make sure the current drawing is saved.
2. Run `TAGEDIT`.
3. Select the existing `IV` bubble (for example, `IV / 001`).
4. The command prints the complete asset tag, for example `LT-IV-001`.
5. At the field selector, choose `DNSize`.
6. Enter the value, for example `DN100`.
7. Press Enter or choose `Done`.
8. The command finds the original Excel register row using the selected block's handle in column L.
9. It updates column H (DN Size), saves the workbook, and leaves Excel open.

### Fields supported by TAGEDIT

| Selector | Excel column | What it changes |
|---|---|---|
| Description | D | Item Description |
| Location | E | Location/PHX Skid |
| Manufacturer | F | Manufacturer |
| Model | G | Model |
| DNSize | H | DN Size |
| PNRating | I | PN Rating |
| Commissioning | J | Date of Commissioning |

Only explicitly selected fields are updated. Every unselected cell remains unchanged. You can select multiple fields and can select the same field again before finishing to revise its value. Enter at the field selector or choose `Done` to finish.

### Matching and safety

- `TAGEDIT` accepts a block named `LT_ASSET_BUBBLE_V3` and reads its `ASSETCODE` and `ASSETNO` attributes.
- It matches the Excel record by the block handle saved in column L. It does not search by visible tag text alone, because duplicated/copied bubbles could otherwise cause the wrong row to be modified.
- If no matching handle is found, it reports that no row was changed. This can happen if the bubble was copied after creation, the row was deleted, or the register does not contain the block handle.
- The command updates the existing row; it does not add a duplicate asset row or change the bubble's tag number.
- The workbook is saved after a successful edit and remains open.

### TAGEDIT test

1. Create a new `IV` bubble using `TAG` and leave its optional fields blank.
2. Run `TAGEDIT` and select that exact bubble.
3. Select `DNSize`, enter `DN100`, and finish.
4. Verify the original `LT-IV-001` row has `DN100` in column H.
5. Verify the row count has not increased and the original tag number has not changed.
6. Run `TAGEDIT` again; select `Manufacturer` and enter a value. Verify DN Size remains `DN100` and Manufacturer is added in column F.
7. Select a different bubble and verify only its corresponding row is changed.


## Single-screen asset details form (v0.9.5)

The `TAG` and `TAGEDIT` commands now show one form for all seven metadata fields instead of opening a separate picker for each field.

Each row contains:
- An **Apply** checkbox.
- A dropdown containing distinct existing values from the corresponding Excel column.
- A text box where a new value can be typed or the selected dropdown value is displayed.

### Creating a new asset with TAG

1. Run `TAG` and enter the asset code.
2. The single form opens with all metadata fields.
3. For an existing value, select it from that field's dropdown. The text box fills automatically and **Apply** is checked.
4. To enter a new value, type it directly into the text box. **Apply** is checked automatically.
5. Leave optional fields blank when they do not apply.
6. Click **Apply details**. The form closes and AutoCAD prompts for the tag insertion point.

Click **Cancel** to abort without inserting or registering a tag.

### Editing an existing asset with TAGEDIT

1. Run `TAGEDIT` and select an existing asset bubble.
2. The form opens with the existing Excel values prefilled.
3. Change a value or select a different dropdown value. The corresponding **Apply** checkbox is checked.
4. You can also check **Apply** manually to write the displayed value, including an intentionally blank value.
5. Click **Apply details**. Only checked fields are written to Excel; all other columns remain unchanged.

The v0.9.5 form uses Autodesk's standard `ok_cancel;` DCL assembly. The Apply action collects the values in one `progn` expression before closing the dialog. If a problem occurs after AutoCAD has opened the modal DCL window but before it begins processing input, the routine terminates the half-open dialog and unloads its temporary DCL file. It does not launch the old command-line selector behind the dialog.


### v0.9.5 Autodesk DCL sequence

The form follows Autodesk's documented sequence: `load_dialog`, check `new_dialog`, populate lists with `start_list` / `add_list` / `end_list`, set initial tile values, register `action_tile` callbacks, call `start_dialog`, then `unload_dialog`. The standard `ok_cancel;` assembly owns the Cancel button rather than defining a duplicate custom Cancel action.

### v0.9.4 form initialisation fix

For a new `TAG`, the current Excel values list is intentionally empty. The DCL initialisation must therefore leave each new field blank without trying to retrieve an item from a nil existing-values list. The source now guards that lookup. A form initialisation error is reported distinctly from an operator pressing Cancel.

### First test: Cancel behaviour

1. Load the latest source and confirm the command line reports v0.9.3.
2. Run `TAG` and enter an asset code.
3. As soon as the single form appears, click **Cancel** without changing any field.
4. Expected: the form closes, AutoCAD returns to `Command:`, and no block or Excel row is created.
5. Run `TAG` again and test the window's top-right close button as well. It should behave as a cancellation.

### v0.9.3 Cancel test

1. Run `TAG`, enter `IV`, and confirm one form displays all seven fields.
2. Choose an existing Location and DN Size from their dropdowns; confirm the text boxes fill and **Apply** is checked.
3. Enter a new Manufacturer directly; confirm its **Apply** checkbox is checked.
4. Click **Apply details** and complete insertion. Confirm the correct metadata is written to the new Excel row.
5. Run `TAGEDIT` on that tag. Confirm current values are prefilled and no checkboxes are selected initially.
6. Change only Location and click **Apply details**. Confirm only Location changes in the existing row.
7. Cancel a new `TAG` operation and confirm no bubble or Excel row is created.

## Reuse existing unique field values (v0.8.7)

The `TAG` and `TAGEDIT` commands show a visible AutoCAD dialog when you choose Description, Location, Manufacturer, Model, DN Size, PN Rating or Commissioning. The dialog lists the distinct values already present in the current drawing's Excel register.

### How the picker works

1. Run `TAG` or `TAGEDIT`.
2. Open/reuse the drawing's Excel register (the command does this before the field selector appears).
3. Choose a field, such as `Location`.
4. A dialog opens with a scrollable list of existing values for that field.
5. Click a value and choose **Use selected**, or double-click a value to use it immediately.
6. To enter a new value, type it in **New value** and choose **Use new text**.
7. Choose **Skip field** to return to the field selector without setting that field.
8. Choose another field or press Enter / choose `Done` to finish field selection.

The dialog shows the full value text, so you do not need to remember list numbers or rely on command-line history. If AutoCAD cannot create or load the temporary DCL dialog, the routine falls back to the command-line picker.

### Value source and behaviour

- Description reads Excel column D.
- Location reads column E.
- Manufacturer reads column F.
- Model reads column G.
- DN Size reads column H.
- PN Rating reads column I.
- Commissioning Date reads column J.
- Blank cells are ignored.
- Duplicate text is removed case-insensitively; the first spelling/capitalisation is shown.
- The list is read from the current drawing's register, not from other project drawings.
- The Excel displayed cell text is used, so formatted dates are presented as they appear in Excel.
- New values are automatically available the next time the picker is used after the register has been saved.
- If no previous value exists for a field, the list is empty; enter the first value in **New value** and choose **Use new text**.
- If a field is selected in `TAGEDIT` but **Skip field** is chosen, that Excel cell is left unchanged.

### Tests for v0.8.7

1. Run `TAG` and choose `Location`. Confirm that the dialog is visible and its list is readable.
2. Select an existing location and choose **Use selected**. Confirm it is returned to the field selector.
3. Test double-clicking an existing value. Confirm it selects the value and closes the dialog.
4. Enter a new manufacturer in **New value** and choose **Use new text**. Save the tag, then run `TAG` again and confirm the new manufacturer appears in the list.
5. Choose **Skip field** and confirm the field is not added or overwritten.
6. Run `TAGEDIT` and confirm the same dialog works without changing unselected Excel fields.

