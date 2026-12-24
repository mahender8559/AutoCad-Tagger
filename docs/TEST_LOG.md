# Test log

Only mark a test as PASS after it has been run in desktop AutoCAD. Excel is not required for v2.0.1 tests unless a test explicitly covers the legacy v0.9.5 workflow.

| Date | AutoCAD version | Test | Expected | Actual | Status | Notes |
|---|---|---|---|---|---|---|
| Not run | Not provided | Initial `TT` | `LT-TT-001` and one register row | Pending | NOT RUN | First development build |
| Pending | Not provided | v0.2.0 circular bubble | Circle with code above number below; Excel full tag retained | Not run | NOT RUN | First bubble block release |
| Pending | Not provided | v0.2.1 plain circular bubble | Circle only; TT centred above 001; no divider/connector | Not run | NOT RUN | New block name V3 avoids old V2 geometry |
| Pending | Not provided | v0.3.0 scale factor 1.0 / 1.5 / 2.0 | Proportional bubble sizes; default 1.0 | Not run | NOT RUN | Awaiting user's AutoCAD test |
| Pending | Not provided | v0.4.0 TAGSCALE persistence | Default scale retained after DWG close/reopen and used by new TAG | Not run | NOT RUN | DWG NOD/XRECORD setting |
| Pending | Not provided | v0.4.0 TAGRESCALE | Only selected bubble(s) resized by relative multiplier | Not run | NOT RUN | Uses AutoCAD SCALE command |
| Pending | Not provided | v0.5.0 open workbook test | Existing open workbook receives new row and stays open | Not run | NOT RUN | Must attach to same Excel instance |
| Pending | Not provided | v0.5.0 workbook not open test | Register opens/creates, receives row, and stays open | Not run | NOT RUN | No Excel Quit/Workbook Close |
| Pending | Not provided | v0.5.1 exact-path workbook already open | Reuses workbook; appends row; no SaveAs prompt; workbook stays open | Not run | NOT RUN | FullName then Path + Name matching |
| Pending | Not provided | v0.5.1 same-name conflict | Stops with clear error; does not show Excel SaveAs conflict | Not run | NOT RUN | Existing workbook must not be overwritten |
| Pending | Not provided | v0.5.2 filename helper | Open workbook lookup proceeds without VL-FILENAME-NONDIRECTORY error | Not run | NOT RUN | Portable basename extraction |
| Pending | Not provided | v0.5.3 connection conflict | No undefined ERROR function; clear connection diagnostic returned | Not run | NOT RUN | Tests failure path without aborting command |
| Pending | Not provided | v0.5.5 open workbook exact-path reuse | Existing open workbook reused and mode diagnostic identifies exact path | Not run | NOT RUN | Confirm with register left open before TAG |
| Pending | Not provided | v0.5.5 open workbook unique filename fallback | Unique workbook with register filename reused if path alias differs | Not run | NOT RUN | Avoid wrong workbook selection when duplicates exist |
| Pending | Not provided | v0.5.5 new register filename conflict | No Workbooks.Add/SaveAs when filename conflict is detected | Not run | NOT RUN | Fixed conditional branch |
| Pending | Not provided | v0.6.0 selective metadata fields | Selected fields written to Excel D:J; unselected fields blank | Not run | NOT RUN | Test Description + DNSize and Done |
| Pending | Not provided | v0.6.0 no optional fields | Enter at selector and create tag with blank optional cells | Not run | NOT RUN | Ensure metadata is optional |
| Pending | Not provided | v0.7.0 TAGEDIT add DN Size | Selected bubble's existing Excel row gets DN Size in column H; no new row | Not run | NOT RUN | Matches by AutoCAD block handle |
| Pending | Not provided | v0.7.0 TAGEDIT multiple fields | Only selected metadata columns updated; other existing details unchanged | Not run | NOT RUN | Repeated field selection revises value |
| Pending | Not provided | v0.7.0 TAGEDIT copied/unregistered bubble | Clear no-matching-handle message; no other row changed | Not run | NOT RUN | Avoids updating duplicate tag by text alone |
| Pending | Not provided | v0.8.0 unique values in TAG | Existing distinct register values displayed and reusable by list number | Not run | NOT RUN | Data sourced from Excel columns D:J |
| Pending | Not provided | v0.8.0 add new picker value | N option accepts new text; value appears as choice next use after save | Not run | NOT RUN | Register workbook is opened before selector |
| Pending | Not provided | v0.8.0 TAGEDIT picker | Existing values available while editing; selected field updates correct row only | Not run | NOT RUN | Match by AutoCAD block handle |
| Pending | Not provided | v0.8.0 skip field | Enter at value prompt leaves optional field unchanged/blank | Not run | NOT RUN | Skip distinct from new empty value |

| 2026-12-19 | Not provided | v0.8.0 TAG after entering a new Location value | Field selection should finish and proceed to insertion point without an Excel COM error | `Excel register connection error: bad argument type: VLA-OBJECT nil` appeared after pressing Enter at the field selector; no insertion prompt was shown | FAIL | Entered `Secondary LTHW` as a new Location value. v0.8.1 replaces the UsedRange row scan with an End(xlUp) lookup and guards against insertion if the row scan fails. |
| Pending | Not provided | v0.8.1 TAG last-row scan | After selecting or skipping details, TAG proceeds to the insertion point and creates the next sequential tag | Not run | NOT RUN | Retest the exact sequence that failed in v0.8.0. |

| 2026-12-19 | Not provided | v0.8.1 TAG immediately after asset code | Excel connection succeeds and field selector appears | `Excel register connection error: bad argument type: VLA-OBJECT nil` immediately after entering `IV`; field selector did not appear | FAIL | Confirms v0.8.1 change did not resolve the failure. v0.8.2 adds stage-specific validation/diagnostics for Excel COM objects. |
| Pending | Not provided | v0.8.2 Excel connection stage diagnostic | TAG either opens the field selector or reports the exact Excel COM stage that fails | Not run | NOT RUN | Reload the v0.8.2 source with APPLOAD, then run TAG and capture the full diagnostic line. |

| 2026-12-19 | Not provided | v0.8.2 Excel connection diagnostic | Excel COM connection should proceed to field selector or report connection stage | `Excel register connection failed while connecting to Excel application: no function definition: VLAX-OBJECTP` | FAIL | Root cause is a function missing from this AutoLISP installation. v0.8.3 replaces all VLAX-OBJECTP calls with a helper based on core TYPE returning VLA-OBJECT. |
| Pending | Not provided | v0.8.3 Excel connection | TAG should pass the Excel Application object validation and continue to Workbooks / register access | Not run | NOT RUN | Reload source with APPLOAD and capture the next full command-line result. |

| 2026-12-19 | Not provided | v0.8.3 Excel Application object validation | Excel should connect or start and proceed to Workbooks collection | `Excel.Application did not return a valid COM object.` | FAIL | Root cause traced to `vlax-get-object` returning NIL when Excel is not already running. The old code fell through without calling get-or-create. v0.8.4 now falls back for nil and caught errors and retains the returned VLA object directly. |
| Pending | Not provided | v0.8.4 Excel not-running startup | If Excel is closed, TAG starts/attaches to Excel and displays the field selector; if Excel is open, TAG reuses it | Not run | NOT RUN | Reload v0.8.4 using APPLOAD. |

| 2026-12-19 | Not provided | v0.8.4 TAG after field selection | Excel scan succeeds, next tag number is calculated and insertion point is prompted | Excel opened and unique-value picker appeared; after pressing Enter at field selector, `Excel register scan failed ... ActiveX Server returned an error: Type mismatch` | FAIL | The failing call was Range.End(xlUp). v0.8.5 replaces this with a UsedRange row scan and preserves VLA objects in the unwrap helper. User also typed `Secondary LTHW` directly at the picker prompt; v0.8.5 accepts direct free text as a new value as well as `N` followed by the value. |
| Pending | Not provided | v0.8.5 register scan and free-text picker | TAG accepts the value, scans register, calculates next sequential number and prompts for insertion point | Not run | NOT RUN | Reload v0.8.5 using APPLOAD. |

| Pending | Not provided | v0.8.6 visible DCL value picker | Selecting a metadata field opens a visible scrollable dialog with current unique Excel values; selected value is returned to TAG/TAGEDIT | Not run | NOT RUN | Reload v0.8.6, choose Location and verify values appear in the dialog rather than command-line history. Test Use selected, Use new text and Skip field. |
| Pending | Not provided | v0.8.6 DCL fallback | If DCL cannot load, command-line picker remains available and tagging can continue | Not run | NOT RUN | Confirm fallback diagnostic is clear if dialog creation fails. |

| Pending | Not provided | v0.8.7 DCL attribute compatibility | Dialog loads with a scrollable list; Use selected is the default action; list double-click commits the chosen value | Not run | NOT RUN | Corrected the DCL definition so `is_default` is used only on the button tile (not the list_box). The list_box uses `allow_accept` and callback reason code 4 for double-click selection. |

| Pending | Not provided | v0.9.0 single-screen TAG form | One form displays all seven fields with existing-value dropdowns and editable text boxes; apply writes checked fields; Cancel inserts nothing | Not run | NOT RUN | Replaces repeated field selection and individual picker dialogs. |
| Pending | Not provided | v0.9.0 TAGEDIT prefilled form | Existing metadata is prefilled; only changed/checked fields are updated in the original row | Not run | NOT RUN | Verify untouched Excel columns remain unchanged. |
| Pending | Not provided | v0.9.0 form fallback | If combined DCL form cannot load, previous field-by-field command-line workflow remains usable | Not run | NOT RUN | Fallback now calls command-line picker directly, independent of old DCL picker. |

| 2026-12-19 | Not provided | v0.9.0 single-form usability | One dialog accepts keyboard and dropdown input and can close by Apply details or Cancel; no old command prompt remains active underneath | Screenshot shows the form displayed but apparently unresponsive; text boxes/dropdowns empty and command line still displays the old `Select field [...] <Done>:` prompt | FAIL | v0.9.1 removes command-line fallback from the combined-form wrapper and resets all Apply toggles immediately before start_dialog. If DCL setup fails, it now stops with a form error instead of starting the old selector. |
| Pending | Not provided | v0.9.1 single-form modal test | Dialog is interactive; each dropdown opens; edit boxes accept text; Apply details and Cancel close the dialog; no `Select field` prompt is active beneath it | Not run | NOT RUN | Reload the v0.9.1 source from the updated link and confirm the loaded version line. |

| 2026-12-19 | Not provided | v0.9.1 single-form interactivity | Text boxes, dropdowns, Apply details and Cancel all respond; form opens without previous selector prompt | User reports the single form remains unresponsive: unable to edit text, open dropdowns, close/cancel | FAIL | Likely failure between `new_dialog` and `start_dialog`: Autodesk documents that Windows takes control when `new_dialog` executes, so an exception during tile setup can leave a modal dialog visible without its input loop. v0.9.2 adds `term_dialog` cleanup on setup errors, inline dropdown/edit callbacks and action_tile return checks. |
| Pending | Not provided | v0.9.2 DCL setup diagnostic | Form is interactive; if setup fails, the modal window closes and AutoCAD reports the exact failing stage | Not run | NOT RUN | Reload v0.9.2 and send the complete command-line message if the form does not open or becomes unresponsive. |

| Pending | Not provided | v0.9.3 Cancel button first | Cancel button closes the form before any data is entered; AutoCAD returns to Command; no block or Excel row is created | Not run | NOT RUN | Cancel action is now attached immediately after new_dialog, before any dropdown or edit-field setup. DCL button also uses is_cancel=true with a direct done_dialog 0 action. |
| Pending | Not provided | v0.9.3 title-bar close | Clicking the dialog X closes it as cancellation | Not run | NOT RUN | Test independently from the Cancel button. |

| 2026-12-19 | Not provided | v0.9.3 new TAG form initialisation | Form should remain open for user input; Cancel should only occur when the user chooses it | Form automatically closed with `Single asset form error: Form failed while initialising dropdowns and edit fields: bad argument type: consp nil`; user did not click Cancel | FAIL | Root cause: new TAG passed `existing=nil`, while form initialisation called `(nth index existing)`. v0.9.4 guards the lookup and reports form failure separately from user cancellation. |
| Pending | Not provided | v0.9.4 TAG form and Cancel | Form opens without automatic error; user can click Cancel and return to Command without creating an asset | Not run | NOT RUN | Reload v0.9.4, run TAG, enter IV, and test Cancel first. |

| 2026-12-19 | User confirmed form working in v0.9.4 | Autodesk DCL code review / v0.9.5 | Preserve the working single-screen form while matching Autodesk's documented exit-button and callback patterns | Source updated; no AutoCAD runtime test yet | PENDING | Replaced custom OK/Cancel button pair with the predefined `ok_cancel;` assembly, removed duplicate Cancel `action_tile` registration and DCL action attribute, and wrapped the Apply callback in `progn`. Existing value lists, seven fields, TAGEDIT prefill and Excel logic remain unchanged. |
| Pending | Not provided | v0.9.5 form regression | Form opens; dropdowns populate; edit boxes accept text; OK applies marked fields; Cancel closes without writing | Not run | NOT RUN | Test the same simple TAG and TAGEDIT sequence in AutoCAD. |


| 2026-12-19 | Not provided | v2.0.1 DWG-first source/static review | New V4 block with two visible identity attributes, hidden ASSETTAG and seven hidden descriptive attributes; Properties-palette editing, drawing-only numbering, CSV-assisted V3 migration, TAGCHECK and Data Extraction XLSX export added; template picker accepts DXE and DXEX files | Not run in AutoCAD | PENDING | Source created as src/AssetTagger_2.0.1.lsp. Static syntax structure check: balanced parentheses, no unterminated strings. Runtime behavior, Properties visibility, ATTDISP behavior, TAGUPGRADE transforms and -DATAEXTRACTION argument sequence still require AutoCAD testing. |


| 2026-12-20 | Not provided | v2.0.1 asset code description library | Added AssetCodeLibrary.csv, TAGCODESETUP, automatic TAG description lookup, and TAGSYNC for selected V4 blocks | Source updated; not run in AutoCAD | PENDING | Uses the two-column Code,Description CSV, path stored in DWG Named Object Dictionary, re-reads file on every TAG/TAGSYNC. TAGSYNC updates DESCRIPTION only after explicit user confirmation. |


| 2026-12-20 | Not provided | v2.0.1 copied-tag renumbering | Added TAGRENUMBER with selection filtering, per-code next numbering, original-number ordering, preview/confirmation, identity validation and rollback attempt | Source updated; not run in AutoCAD | PENDING | Changes only ASSETNO and ASSETTAG on explicitly selected V4/V5 blocks. Requires user to select only the copied blocks after normal COPY. |


| 2026-12-21 | Not provided | TAGRENUMBER duplicate-source guard | Added drawing-wide duplicate detection by ASSETCODE + ASSETNO; unique/source tags are rejected before preview or modification | Source updated; not run in AutoCAD | PENDING | Selecting both source and copy still makes both eligible because AutoCAD does not identify which reference was created by COPY; user must select only copied references. |


| 2026-12-21 | Not provided | Lowest-free-number sequence | Replaced highest+1 numbering with per-code used-number scan across attributed blocks and compatible text; lowest deleted gaps can be reused by TAG and TAGRENUMBER | Source updated; not run in AutoCAD | PENDING | TAGRENUMBER excludes confirmed selected duplicates from the reserved-number pool, preserves numbers used by unselected assets and selected unique tags, and leaves selected non-duplicates unchanged. |

| 2026-12-23 | Not provided | v2.0.1 TAGSELECT multi-attribute selection | Select V3/V4/V5 asset blocks by any of the ten stored attributes, optionally combining multiple exact, case-insensitive filters; selection remains active on the current layout | Source updated and statically checked; not run in AutoCAD | PENDING | Filters use AND logic. Press Enter at a value prompt to match blank values. Runtime verification is required for selection highlighting and subsequent command interoperability. |

| 2026-12-23 | Not provided | TAGSCALE existing-record update and read-back | Changing the drawing default from 1.5 to 2 must persist across repeated TAGSCALE calls and DWG reopen; new TAG bubbles use scale 2 | Source updated with XRecord replacement through dictremove/dictadd and read-back verification; not run in AutoCAD | PENDING | If the record cannot be replaced or the read-back does not match, TAGSCALE reports failure instead of claiming the value was saved. Existing tags are not resized by TAGSCALE; use TAGRESCALE for those. |

| 2026-12-24 | Not provided | v2.0.1 V5 three-line bubble layout and V3/V4 migration | New V5 bubble displays LT / ASSETCODE / ASSETNO as three centered rows inside a 30-unit diameter circle; V4 metadata is preserved, V3 can import CSV data, and migration normalizes selected references to 1:1 | Source updated and statically checked; not run in AutoCAD | PENDING | Uses a new LT_ASSET_BUBBLE_V5 definition so existing V3/V4 block definitions are not reshaped. New TAG inserts use a separate BUBBLE_SCALE_V5 setting defaulting to 1.0. Data Extraction templates must be updated to select V5. Verify on a backup drawing before migrating production assets. |
