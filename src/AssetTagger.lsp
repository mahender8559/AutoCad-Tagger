;; LT Asset Tagger - development version 0.9.4
;; Command: TAG
;; Format: LT-<CODE>-<NNN>
;; Per-DWG workbook: <DWGNAME>_AssetRegister.xlsx
;; Requires Windows AutoCAD (Visual LISP/ActiveX) and desktop Excel.

(vl-load-com)

(setq *LT_PREFIX* "LT")
(setq *LT_BLOCK* "LT_ASSET_BUBBLE_V3")
(setq *LT_LAYER* "ASSET-TAGS")
(setq *LT_BUBBLE_RADIUS* 5.0)
(setq *LT_TEXT_HEIGHT* 2.3)
(setq *LT_BUBBLE_EXTENSION* 2.5)

(defun LT:cell (ws row col / cells cell)
  (setq cells (LT:unwrap (vlax-get-property ws 'Cells)))
  (setq cell (LT:unwrap (vlax-get-property cells 'Item row col)))
  cell
)

(defun LT:unwrap (v / result)
  ;; Keep COM objects intact. Calling vlax-variant-value on a VLA object
  ;; can produce an unusable value in some AutoCAD/Excel COM combinations.
  (cond
    ((null v) nil)
    ((= (type v) 'VLA-OBJECT) v)
    (T
      (setq result (vl-catch-all-apply 'vlax-variant-value (list v)))
      (if (vl-catch-all-error-p result)
        v
        (if (eq result v) v (LT:unwrap result))
      )
    )
  )
)

(defun LT:vla-object-p (obj)
  ;; TYPE is a core AutoLISP function and reports VLA-OBJECT for COM objects.
  ;; Avoid VLAX-OBJECTP: it is not defined in some supported AutoLISP installs.
  (and obj (= (type obj) 'VLA-OBJECT))
)

(defun LT:getcell (ws row col)
  (LT:unwrap (vlax-get-property (LT:cell ws row col) 'Value2))
)

(defun LT:setcell (ws row col val)
  (vlax-put-property (LT:cell ws row col) 'Value2 val)
)

(defun LT:ensure-layer (/ rec data)
  ;; ACI 7 adapts to dark/light AutoCAD backgrounds.
  (if (not (tblsearch "LAYER" *LT_LAYER*))
    (entmake
      (list '(0 . "LAYER")
            '(100 . "AcDbSymbolTableRecord")
            '(100 . "AcDbLayerTableRecord")
            (cons 2 *LT_LAYER*)
            '(70 . 0)
            '(62 . 7)
            '(6 . "Continuous"))
    )
    (progn
      (setq rec (tblobjname "LAYER" *LT_LAYER*)
            data (entget rec))
      (if (assoc 62 data)
        (entmod (subst '(62 . 7) (assoc 62 data) data))
        (entmod (append data '((62 . 7))))
      )
    )
  )
)

(defun LT:make-attdef (attname prompt default x y /)
  (entmake
    (list
      '(0 . "ATTDEF")
      '(100 . "AcDbEntity")
      '(8 . "0")
      '(100 . "AcDbText")
      (list 10 x y 0.0)
      (cons 40 *LT_TEXT_HEIGHT*)
      (cons 1 default)
      '(50 . 0.0)
      '(41 . 1.0)
      '(51 . 0.0)
      '(7 . "Standard")
      '(71 . 0)
      '(72 . 1)
      (list 11 x y 0.0)
      '(210 0.0 0.0 1.0)
      '(100 . "AcDbAttributeDefinition")
      '(280 . 0)
      (cons 3 prompt)
      (cons 2 attname)
      '(70 . 0)
      '(73 . 0)
      '(74 . 2)
    )
  )
)

(defun LT:ensure-block (/ r)
  (if (not (tblsearch "BLOCK" *LT_BLOCK*))
    (progn
      (setq r *LT_BUBBLE_RADIUS*)
      (if
        (not
          (entmake
            (list '(0 . "BLOCK")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  '(100 . "AcDbBlockBegin")
                  (cons 2 *LT_BLOCK*)
                  '(70 . 2)
                  '(10 0.0 0.0 0.0)
                  (cons 3 *LT_BLOCK*)
                  '(1 . ""))
          )
        )
        (setq *LT_LAST_ERROR* "Could not create instrument bubble block.")
      )
      ;; Instrument bubble outline.
      (if
        (not
          (entmake
            (list '(0 . "CIRCLE")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  '(100 . "AcDbCircle")
                  '(10 0.0 0.0 0.0)
                  (cons 40 r)
                  '(210 0.0 0.0 1.0))
          )
        )
        (setq *LT_LAST_ERROR* "Could not create instrument bubble circle.")
      )
      ;; Plain circular instrument bubble: no divider and no connector.
      ;; Upper half: instrument function, centred in the upper field (e.g. TT).
      (if (not (LT:make-attdef "ASSETCODE" "Asset code" "TT" 0.0 (* r 0.48)))
        (setq *LT_LAST_ERROR* "Could not create instrument code attribute.")
      )
      ;; Lower half: sequential number, centred in the lower field (e.g. 001).
      (if (not (LT:make-attdef "ASSETNO" "Asset number" "001" 0.0 (* r -0.48)))
        (setq *LT_LAST_ERROR* "Could not create instrument number attribute.")
      )
      (if
        (not
          (entmake
            (list '(0 . "ENDBLK")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  '(100 . "AcDbBlockEnd"))
          )
        )
        (setq *LT_LAST_ERROR* "Could not finish instrument bubble block.")
      )
    )
  )
)

(defun LT:tag-number (txt code / prefix suffix)
  (setq prefix (strcat *LT_PREFIX* "-" (strcase code) "-"))
  (if
    (and
      (= (type txt) 'STR)
      (> (strlen txt) (strlen prefix))
      (= (strcase (substr txt 1 (strlen prefix))) prefix)
    )
    (progn
      (setq suffix (substr txt (1+ (strlen prefix))))
      (if
        (and
          (> (strlen suffix) 0)
          (not (wcmatch suffix "*[~0-9]*"))
        )
        (atoi suffix)
        0
      )
    )
    0
  )
)

(defun LT:max-in-drawing (code / ss i en ed val mx nxt ad acode anum atag)
  (setq mx 0)
  ;; Keep compatibility with any old full-tag TEXT/MTEXT labels.
  (if (setq ss (ssget "_X" '((0 . "TEXT,MTEXT"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              ed (entget en)
              val (cdr (assoc 1 ed)))
        (setq mx (max mx (LT:tag-number val code)))
        (setq i (1+ i))
      )
    )
  )
  ;; Read both legacy ASSETTAG values and the new split ASSETCODE/ASSETNO attributes.
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              nxt (entnext en)
              acode nil
              anum nil)
        (while (and nxt (= "ATTRIB" (cdr (assoc 0 (entget nxt)))))
          (setq ad (entget nxt)
                atag (strcase (if (assoc 2 ad) (cdr (assoc 2 ad)) ""))
                val (cdr (assoc 1 ad)))
          (cond
            ((= atag "ASSETTAG")
              (setq mx (max mx (LT:tag-number val code))))
            ((= atag "ASSETCODE")
              (setq acode (strcase val)))
            ((= atag "ASSETNO")
              (setq anum (atoi val)))
          )
          (setq nxt (entnext nxt))
        )
        (if (and acode anum (= acode (strcase code)))
          (setq mx (max mx anum))
        )
        (setq i (1+ i))
      )
    )
  )
  mx
)

(defun LT:register-path ()
  (if (or (= (getvar "DWGPREFIX") "")
          (= (getvar "DWGNAME") ""))
    nil
    (strcat
      (getvar "DWGPREFIX")
      (vl-filename-base (getvar "DWGNAME"))
      "_AssetRegister.xlsx")
  )
)

;; Drawing-persistent settings are stored in the DWG Named Object Dictionary.
(defun LT:settings-dict (/ nod entry dict)
  (setq nod (namedobjdict))
  (setq entry (dictsearch nod "LT_ASSET_TAGGER"))
  (if entry
    (setq dict (cdr (assoc -1 entry)))
    (progn
      (setq dict
        (entmakex
          (list
            '(0 . "DICTIONARY")
            '(100 . "AcDbDictionary")
            '(280 . 0)
            '(281 . 1)
          )
        )
      )
      (if dict (dictadd nod "LT_ASSET_TAGGER" dict))
    )
  )
  dict
)

(defun LT:get-default-scale (/ dict entry xrec data value)
  (setq dict (LT:settings-dict))
  (if dict
    (progn
      (setq entry (dictsearch dict "BUBBLE_SCALE"))
      (if entry
        (progn
          (setq xrec (cdr (assoc -1 entry))
                data (entget xrec)
                value (cdr (assoc 40 data)))
          (if (and (numberp value) (> value 0.0))
            value
            1.0
          )
        )
        1.0
      )
    )
    1.0
  )
)

(defun LT:set-default-scale (scale / dict entry xrec data newdata)
  (setq dict (LT:settings-dict))
  (if (not dict)
    nil
    (progn
      (setq entry (dictsearch dict "BUBBLE_SCALE"))
      (if entry
        (progn
          (setq xrec (cdr (assoc -1 entry))
                data (entget xrec))
          (if (assoc 40 data)
            (setq newdata (subst (cons 40 scale) (assoc 40 data) data))
            (setq newdata (append data (list (cons 40 scale))))
          )
          (if (entmod newdata) T nil)
        )
        (progn
          (setq xrec
            (entmakex
              (list
                '(0 . "XRECORD")
                '(100 . "AcDbXrecord")
                '(280 . 1)
                (cons 40 scale)
              )
            )
          )
          (if (and xrec (dictadd dict "BUBBLE_SCALE" xrec))
            T
            nil
          )
        )
      )
    )
  )
)

(defun c:TAGSCALE (/ current requested saved)
  (setq current (LT:get-default-scale))
  (princ
    (strcat
      "\nCurrent default bubble scale for this drawing: "
      (rtos current 2 3)
    )
  )
  (setq requested (getreal "\nNew default bubble scale <Enter keeps current>: "))
  (cond
    ((null requested)
      (princ
        (strcat
          "\nDefault bubble scale unchanged at "
          (rtos current 2 3)
        )
      )
    )
    ((<= requested 0.0)
      (princ "\nScale must be greater than zero. Run TAGSCALE again.")
    )
    (T
      (setq saved (LT:set-default-scale requested))
      (if saved
        (princ
          (strcat
            "\nDefault bubble scale saved in this DWG: "
            (rtos requested 2 3)
            ". Future TAG insertions will use this scale."
          )
        )
        (princ "\nCould not save the setting in this DWG.")
      )
    )
  )
  (princ)
)

(defun c:TAGRESCALE (/ ss factor i en data base count)
  (princ "\nSelect one or more LT asset bubbles to resize: ")
  (setq ss (ssget '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V3"))))
  (if ss
    (progn
      (setq factor (getreal "\nRelative scale multiplier (e.g. 1.25 larger, 0.8 smaller): "))
      (cond
        ((null factor)
          (princ "\nResize cancelled.")
        )
        ((<= factor 0.0)
          (princ "\nScale multiplier must be greater than zero. Run TAGRESCALE again.")
        )
        (T
          (setq i 0 count 0)
          (while (< i (sslength ss))
            (setq en (ssname ss i)
                  data (entget en)
                  base (cdr (assoc 10 data)))
            (if (and base (entget en))
              (progn
                ;; Use AutoCAD SCALE so the block geometry and its attributes scale together.
                (command "_.SCALE" en "" (trans base en 1) factor)
                (setq count (1+ count))
              )
            )
            (setq i (1+ i))
          )
          (princ
            (strcat
              "\nResized "
              (itoa count)
              " selected bubble(s) by factor "
              (rtos factor 2 3)
              "."
            )
          )
        )
      )
    )
    (princ "\nNo asset bubbles selected.")
  )
  (princ)
)

(defun LT:filename-only (path / pos next start)
  ;; Portable basename extraction; avoids VL-FILENAME-NONDIRECTORY,
  ;; which is not available in some AutoLISP environments.
  (setq start 1
        pos 0)
  (while (setq next (vl-string-search "\\" path pos))
    (setq start (+ next 2)
          pos (+ next 1))
  )
  (setq pos 0)
  (while (setq next (vl-string-search "/" path pos))
    (setq start (+ next 2)
          pos (+ next 1))
  )
  (substr path start)
)

(defun LT:path-key (path)
  (strcase (vl-string-translate "/" "\\" path))
)

(defun LT:find-open-workbook (books path / found book fullpath wbpath wbname target targetname targetdir result namecandidate namecount)
  ;; Match by exact path first, then Path + Name. If those do not match,
  ;; accept a unique workbook filename match (for mapped-drive/short-path aliases).
  (setq found nil
        namecandidate nil
        namecount 0
        target (LT:path-key path)
        targetname (strcase (LT:filename-only path))
        targetdir (LT:path-key (vl-filename-directory path)))
  (vlax-for book books
    (setq result (vl-catch-all-apply 'vlax-get-property (list book 'FullName)))
    (setq fullpath (if (vl-catch-all-error-p result) nil (LT:unwrap result)))

    (setq result (vl-catch-all-apply 'vlax-get-property (list book 'Name)))
    (setq wbname (if (vl-catch-all-error-p result) nil (LT:unwrap result)))

    (setq result (vl-catch-all-apply 'vlax-get-property (list book 'Path)))
    (setq wbpath (if (vl-catch-all-error-p result) nil (LT:unwrap result)))

    (if (and (= (type fullpath) 'STR)
             (= (LT:path-key fullpath) target))
      (progn
        (setq found book)
        (setq *LT_EXCEL_MODE* "reused open workbook by exact full path")
      )
      (if
        (and
          (= (type wbname) 'STR)
          (= (strcase wbname) targetname)
          (= (type wbpath) 'STR)
          (= (LT:path-key wbpath) targetdir)
        )
        (progn
          (setq found book)
          (setq *LT_EXCEL_MODE* "reused open workbook by folder and filename")
        )
        (if (and (= (type wbname) 'STR)
                 (= (strcase wbname) targetname))
          (progn
            (setq namecandidate book)
            (setq namecount (1+ namecount))
          )
        )
      )
    )
  )

  ;; A unique filename match is a safe fallback when Windows/Excel reports
  ;; a different path form (mapped drive, UNC path, 8.3 path, case difference).
  (if (and (not found) (= namecount 1))
    (progn
      (setq found namecandidate)
      (setq *LT_EXCEL_MODE* "reused the only open workbook with the register filename")
    )
  )

  ;; If more than one workbook has the same filename, do not choose the wrong one.
  (if (and (not found) (> namecount 1))
    (setq *LT_LAST_ERROR*
      (strcat
        "More than one open Excel workbook is named "
        targetname
        ". Close the duplicate workbook windows, leaving the drawing register open, then run TAG again."
      )
    )
  )
  found
)

(defun LT:find-open-name-conflict (books path / conflict book wbname result targetname)
  ;; Return T if another open workbook already has the target filename.
  ;; This avoids invoking SaveAs and triggering Excel's duplicate-name dialog.
  (setq conflict nil
        targetname (strcase (LT:filename-only path)))
  (vlax-for book books
    (if (not conflict)
      (progn
        (setq result (vl-catch-all-apply 'vlax-get-property (list book 'Name)))
        (setq wbname (if (vl-catch-all-error-p result) nil (LT:unwrap result)))
        (if (and (= (type wbname) 'STR)
                 (= (strcase wbname) targetname))
          (setq conflict T)
        )
      )
    )
  )
  conflict
)

(defun LT:excel-open-core (path / app books wb sheets ws newfile result openerror stage)
  (setq *LT_LAST_ERROR* nil
        *LT_EXCEL_MODE* nil
        *LT_EXCEL_STAGE* "checking the register path"
        newfile (not (findfile path))
        openerror nil)

  ;; First attach to an existing Excel instance. If none is available, create one.
  (setq *LT_EXCEL_STAGE* "connecting to the Excel application")
  (setq result
    (vl-catch-all-apply 'vlax-get-object (list "Excel.Application")))

  ;; vlax-get-object returns NIL, not an error, when Excel is not running.
  ;; In either case, fall back to get-or-create so Excel is started if needed.
  (if (or (vl-catch-all-error-p result) (null result))
    (progn
      (setq *LT_EXCEL_STAGE* "starting or attaching to desktop Excel")
      (setq result
        (vl-catch-all-apply
          'vlax-get-or-create-object (list "Excel.Application")))
    )
  )

  (if (vl-catch-all-error-p result)
    (setq openerror
      (strcat "Cannot connect to desktop Excel: "
              (vl-catch-all-error-message result)))
    ;; Both ActiveX functions return a VLA-object directly; do not unwrap it.
    (setq app result)
  )
  (if (and (not openerror) (not (LT:vla-object-p app)))
    (setq openerror "Excel.Application did not return a valid COM object.")
  )

  ;; Preserve the prior behaviour of showing the desktop Excel instance.
  (if (not openerror)
    (progn
      (setq *LT_EXCEL_STAGE* "making the Excel application visible")
      (setq result
        (vl-catch-all-apply
          'vlax-put-property (list app 'Visible :vlax-true)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Cannot make Excel visible: "
                  (vl-catch-all-error-message result)))
      )
    )
  )

  ;; Get the Workbooks collection separately so a nil object is diagnosed here.
  (if (not openerror)
    (progn
      (setq *LT_EXCEL_STAGE* "getting Excel's Workbooks collection")
      (setq result
        (vl-catch-all-apply 'vlax-get-property (list app 'Workbooks)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Cannot access Excel Workbooks: "
                  (vl-catch-all-error-message result)))
        (setq books (LT:unwrap result))
      )
      (if (and (not openerror) (not (LT:vla-object-p books)))
        (setq openerror "Excel returned an empty Workbooks collection.")
      )
    )
  )

  ;; Reuse the current drawing's workbook when it is already open.
  (if (not openerror)
    (progn
      (setq *LT_EXCEL_STAGE* "checking already-open workbooks")
      (setq result
        (vl-catch-all-apply 'LT:find-open-workbook (list books path)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Cannot inspect open Excel workbooks: "
                  (vl-catch-all-error-message result)))
        (setq wb result)
      )
    )
  )

  (if (not openerror)
    (cond
      (wb
        (setq *LT_EXCEL_STAGE* "activating the drawing register")
        (setq result
          (vl-catch-all-apply 'vlax-invoke-method (list wb 'Activate)))
        (if (vl-catch-all-error-p result)
          (setq openerror
            (strcat "Cannot activate the drawing register: "
                    (vl-catch-all-error-message result)))
          (setq newfile nil)
        )
      )
      ((not newfile)
        (setq *LT_EXCEL_STAGE* "checking for a same-name open workbook")
        (setq result
          (vl-catch-all-apply 'LT:find-open-name-conflict (list books path)))
        (if (vl-catch-all-error-p result)
          (setq openerror
            (strcat "Cannot check for duplicate workbook names: "
                    (vl-catch-all-error-message result)))
          (if result
            (setq openerror
              (if *LT_LAST_ERROR*
                *LT_LAST_ERROR*
                (strcat "A workbook named " (LT:filename-only path)
                        " is already open but its path could not be confirmed. "
                        "Close duplicate Excel windows and leave only the drawing register open, then run TAG again."))
            )
            (progn
              (setq *LT_EXCEL_STAGE* "opening the existing drawing register")
              (setq result
                (vl-catch-all-apply
                  'vlax-invoke-method (list books 'Open path)))
              (if (vl-catch-all-error-p result)
                (setq openerror
                  (strcat "Excel could not open the existing register: "
                          (vl-catch-all-error-message result)
                          " | " path))
                (progn
                  (setq wb (LT:unwrap result)
                        *LT_EXCEL_MODE* "opened existing register workbook from AutoCAD")
                  (if (not (LT:vla-object-p wb))
                    (setq openerror "Excel opened the file but returned no workbook object.")
                  )
                )
              )
            )
          )
        )
      )
      (T
        (setq *LT_EXCEL_STAGE* "checking for a same-name workbook before creating a register")
        (setq result
          (vl-catch-all-apply 'LT:find-open-name-conflict (list books path)))
        (if (vl-catch-all-error-p result)
          (setq openerror
            (strcat "Cannot check for duplicate workbook names: "
                    (vl-catch-all-error-message result)))
          (if result
            (setq openerror
              (strcat "Another open workbook already has the name "
                      (LT:filename-only path)
                      ". Close or rename that workbook, then run TAG again."))
            (progn
              (setq *LT_EXCEL_STAGE* "creating a new workbook")
              (setq result
                (vl-catch-all-apply 'vlax-invoke-method (list books 'Add)))
              (if (vl-catch-all-error-p result)
                (setq openerror
                  (strcat "Excel could not create a workbook: "
                          (vl-catch-all-error-message result)))
                (progn
                  (setq wb (LT:unwrap result)
                        *LT_EXCEL_MODE* "created a new register workbook")
                  (if (not (LT:vla-object-p wb))
                    (setq openerror "Excel Add returned no workbook object.")
                  )
                )
              )
            )
          )
        )
      )
    )
  )

  ;; Confirm that the workbook exposes a real worksheet collection and worksheet.
  (if (and (not openerror) (not (LT:vla-object-p wb)))
    (setq openerror "Excel did not provide a valid workbook object.")
  )
  (if (not openerror)
    (progn
      (setq *LT_EXCEL_STAGE* "getting the workbook's Worksheets collection")
      (setq result
        (vl-catch-all-apply 'vlax-get-property (list wb 'Worksheets)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Cannot access workbook Worksheets: "
                  (vl-catch-all-error-message result)))
        (setq sheets (LT:unwrap result))
      )
      (if (and (not openerror) (not (LT:vla-object-p sheets)))
        (setq openerror "Excel returned an empty Worksheets collection.")
      )
    )
  )
  (if (not openerror)
    (progn
      (setq *LT_EXCEL_STAGE* "getting worksheet 1")
      (setq result
        (vl-catch-all-apply 'vlax-get-property (list sheets 'Item 1)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Cannot access worksheet 1: "
                  (vl-catch-all-error-message result)))
        (setq ws (LT:unwrap result))
      )
      (if (and (not openerror) (not (LT:vla-object-p ws)))
        (setq openerror "Excel returned an empty first worksheet.")
      )
    )
  )

  ;; Initialise a new register only. An existing workbook is never overwritten.
  (if (and (not openerror) newfile)
    (progn
      (setq *LT_EXCEL_STAGE* "initialising the new asset register")
      (vlax-put-property ws 'Name "Assets")
      (LT:setcell ws 1 1 "Primary Asset Code")
      (LT:setcell ws 1 2 "Primary Asset Number")
      (LT:setcell ws 1 3 "Applied Asset Tag")
      (LT:setcell ws 1 4 "Item Description")
      (LT:setcell ws 1 5 "Location/PHX Skid")
      (LT:setcell ws 1 6 "Manufacturer")
      (LT:setcell ws 1 7 "Model")
      (LT:setcell ws 1 8 "DN Size")
      (LT:setcell ws 1 9 "PN Rating")
      (LT:setcell ws 1 10 "Date of Commissioning")
      (LT:setcell ws 1 11 "Drawing")
      (LT:setcell ws 1 12 "Block Handle")
      (LT:setcell ws 1 13 "Created At")
      (setq *LT_EXCEL_STAGE* "saving the new asset register")
      (setq result
        (vl-catch-all-apply
          'vlax-invoke-method
          (list wb 'SaveAs path 51 "" "" :vlax-false :vlax-false 1 2 :vlax-false nil nil)))
      (if (vl-catch-all-error-p result)
        (setq openerror
          (strcat "Excel could not save the new register: "
                  (vl-catch-all-error-message result)))
      )
    )
  )

  (if openerror
    (progn
      (setq *LT_LAST_ERROR* openerror)
      nil
    )
    (list app wb ws)
  )
)

(defun LT:excel-open (path / result)
  ;; Convert any unexpected COM error into a stage-specific diagnostic.
  (setq *LT_EXCEL_STAGE* "starting Excel connection")
  (setq result
    (vl-catch-all-apply 'LT:excel-open-core (list path)))
  (if (vl-catch-all-error-p result)
    (progn
      (setq *LT_LAST_ERROR*
        (strcat "Excel connection failed while "
                (if *LT_EXCEL_STAGE* *LT_EXCEL_STAGE* "opening the register")
                ": "
                (vl-catch-all-error-message result)))
      nil
    )
    result
  )
)

(defun LT:excel-last-data-row-core (ws / used rows rowcount firstrow lastused row cellvalue result lastdata)
  ;; Scan the register's UsedRange rows in column A rather than calling
  ;; Range.End(xlUp), which can return a COM Type mismatch on some installs.
  (setq used (LT:unwrap (vlax-get-property ws 'UsedRange)))
  (setq rows (LT:unwrap (vlax-get-property used 'Rows)))
  (setq rowcount (LT:unwrap (vlax-get-property rows 'Count)))
  (setq firstrow (LT:unwrap (vlax-get-property used 'Row)))
  (if (and (numberp rowcount) (numberp firstrow))
    (progn
      (setq lastused (+ firstrow rowcount -1)
            row (max 2 firstrow)
            lastdata 1)
      (while (<= row lastused)
        (setq result
          (vl-catch-all-apply 'LT:getcell (list ws row 1)))
        (if
          (and
            (not (vl-catch-all-error-p result))
            result
            (/= (vl-string-trim " " (vl-princ-to-string result)) "")
          )
          (setq lastdata row)
        )
        (setq row (1+ row))
      )
      lastdata
    )
    nil
  )
)

(defun LT:excel-last-data-row (ws / result)
  (setq result (vl-catch-all-apply 'LT:excel-last-data-row-core (list ws)))
  (if (vl-catch-all-error-p result)
    (progn
      (setq *LT_LAST_ERROR*
        (strcat "Could not determine the last asset row in Excel: "
                (vl-catch-all-error-message result)))
      nil
    )
    result
  )
)

(defun LT:excel-max-and-next-row (ws code / lastdata r c mx numval)
  (setq lastdata (LT:excel-last-data-row ws))
  (if (null lastdata)
    nil
    (progn
      (setq r 2 mx 0)
      (while (<= r lastdata)
        (setq c (vl-catch-all-apply 'LT:getcell (list ws r 1)))
        (if
          (and
            (not (vl-catch-all-error-p c))
            c
            (/= (vl-string-trim " " (vl-princ-to-string c)) "")
          )
          (if (= (strcase (vl-princ-to-string c)) (strcase code))
            (progn
              (setq numval (LT:getcell ws r 2))
              (if numval
                (setq mx (max mx (atoi (vl-princ-to-string numval))))
              )
            )
          )
        )
        (setq r (1+ r))
      )
      (list mx (1+ lastdata))
    )
  )
)

(defun LT:excel-unique-values (ws col / lastdata row cell raw value key keys values)
  ;; Read displayed cell text so dates and formatted values match Excel.
  ;; Column A is the register's required Primary Asset Code field.
  (setq lastdata (LT:excel-last-data-row ws)
        row 2
        keys nil
        values nil)
  (if lastdata
    (progn
      (while (<= row lastdata)
        (setq cell (LT:cell ws row col))
        (setq raw (vl-catch-all-apply 'vlax-get-property (list cell 'Text)))
        (if (not (vl-catch-all-error-p raw))
          (progn
            (setq value (LT:unwrap raw))
            (if (and (= (type value) 'STR)
                     (/= (vl-string-trim " " value) ""))
              (progn
                (setq key (strcase (vl-string-trim " " value)))
                (if (not (member key keys))
                  (progn
                    (setq keys (cons key keys))
                    (setq values (cons (vl-string-trim " " value) values))
                  )
                )
              )
            )
          )
        )
        (setq row (1+ row))
      )
    )
  )
  (reverse values)
)

(defun LT:choose-detail-value-commandline (values fieldlabel / i choice idx value result done)
  ;; Fallback for AutoCAD installations where a DCL dialog cannot be loaded.
  (setq i 1 result nil done nil)
  (princ (strcat "\nExisting " fieldlabel " values in this register:"))
  (if values
    (foreach value values
      (princ (strcat "\n  " (itoa i) ") " value))
      (setq i (1+ i))
    )
    (princ "\n  (No previous values)")
  )
  (while (not done)
    (setq choice
      (getstring T
        "\nEnter list number, N then a new value, type a new value directly, or Enter to skip: "
      )
    )
    (cond
      ((= choice "")
        (setq done T))
      ((member (strcase choice) '("N" "NEW"))
        (setq value (getstring T (strcat "\nEnter " fieldlabel ": "))
              result (list T value)
              done T))
      ((and (= choice (itoa (atoi choice))) (> (atoi choice) 0))
        (setq idx (atoi choice))
        (if (and values (<= idx (length values)))
          (setq value (nth (1- idx) values)
                result (list T value)
                done T)
          (princ "\nInvalid list number.")
        )
      )
      ((= choice (itoa (atoi choice)))
        (princ "\nInvalid list number.")
      )
      (T
        (setq result (list T choice)
              done T))
    )
  )
  result
)

(defun LT:choose-detail-value-dialog (values fieldlabel / dclfile fp dcl-id lines line dialog-ok dialog-result result)
  ;; Present values in a visible DCL list box instead of command-line history.
  (setq *LT_PICKER_VALUES* values
        *LT_PICKER_INDEX* nil
        *LT_PICKER_RESULT* nil
        *LT_PICKER_DIALOG_ERROR* nil
        dclfile nil
        fp nil
        dcl-id nil
        dialog-ok nil
        result nil)

  (setq dclfile
    (vl-catch-all-apply 'vl-filename-mktemp (list "LTAssetPicker" nil ".dcl")))
  (if (vl-catch-all-error-p dclfile)
    (setq *LT_PICKER_DIALOG_ERROR*
      (strcat "Could not create temporary DCL file: "
              (vl-catch-all-error-message dclfile)))
  )

  (if (not *LT_PICKER_DIALOG_ERROR*)
    (progn
      (setq fp (open dclfile "w"))
      (if (not fp)
        (setq *LT_PICKER_DIALOG_ERROR* "Could not write the temporary DCL dialog file.")
        (progn
          (setq lines
            '(
              "lt_asset_value_picker : dialog {"
              "  label = \"Asset detail value picker\";"
              "  : column {"
              "    : text { key = \"field_name\"; label = \"Choose a value\"; }"
              "    : text { key = \"hint\"; label = \"Select a value from the list, or enter a new value below.\"; }"
              "    : list_box { key = \"choices\"; width = 64; height = 14; fixed_width = true; fixed_height = true; allow_accept = true; }"
              "    : edit_box { key = \"newval\"; label = \"New value:\"; edit_width = 58; }"
              "    spacer;"
              "    : row {"
              "      : button { key = \"use\"; label = \"Use selected\"; width = 18; is_default = true; }"
              "      : button { key = \"new\"; label = \"Use new text\"; width = 18; }"
              "      : button { key = \"skip\"; label = \"Skip field\"; width = 14; is_cancel = true; }"
              "    }"
              "  }"
              "}"
            )
          )
          (foreach line lines (write-line line fp))
          (close fp)
          (setq fp nil)
        )
      )
    )
  )

  (if (not *LT_PICKER_DIALOG_ERROR*)
    (progn
      (setq dcl-id (load_dialog dclfile))
      (if (or (not (numberp dcl-id)) (< dcl-id 0))
        (setq *LT_PICKER_DIALOG_ERROR* "AutoCAD could not load the temporary DCL dialog.")
        (progn
          (setq dialog-ok (new_dialog "lt_asset_value_picker" dcl-id))
          (if (not dialog-ok)
            (setq *LT_PICKER_DIALOG_ERROR* "AutoCAD could not initialise the asset value dialog.")
            (progn
              (set_tile "field_name"
                (strcat "Field: " fieldlabel " - select an existing value or enter a new one."))
              (if values
                (set_tile "hint"
                  "Tip: double-click a value, or select it and click Use selected.")
                (set_tile "hint"
                  "No existing values yet. Enter a new value below, or Skip field.")
              )

              (start_list "choices" 3)
              (foreach value values (add_list value))
              (end_list)

              (if values
                (progn
                  (setq *LT_PICKER_INDEX* 0)
                  (set_tile "choices" "0")
                )
                (mode_tile "use" 1)
              )

              (action_tile "choices"
                "(setq *LT_PICKER_INDEX* (atoi $value)) (if (= $reason 4) (progn (setq *LT_PICKER_RESULT* (list T (nth *LT_PICKER_INDEX* *LT_PICKER_VALUES*))) (done_dialog 1)))")
              (action_tile "use"
                "(if (and (numberp *LT_PICKER_INDEX*) (>= *LT_PICKER_INDEX* 0) (< *LT_PICKER_INDEX* (length *LT_PICKER_VALUES*))) (progn (setq *LT_PICKER_RESULT* (list T (nth *LT_PICKER_INDEX* *LT_PICKER_VALUES*))) (done_dialog 1)))")
              (action_tile "new"
                "(setq *LT_PICKER_RESULT* (list T (get_tile \"newval\"))) (done_dialog 2)")
              (action_tile "skip"
                "(setq *LT_PICKER_RESULT* nil) (done_dialog 0)")

              (setq dialog-result (start_dialog))
              (if (member dialog-result '(1 2))
                (setq result *LT_PICKER_RESULT*)
              )
            )
          )
        )
      )
    )
  )

  (if (and (numberp dcl-id) (>= dcl-id 0))
    (unload_dialog dcl-id)
  )
  (if fp (close fp))
  (if (and dclfile (findfile dclfile))
    (vl-catch-all-apply 'vl-file-delete (list dclfile))
  )
  result
)

(defun LT:choose-detail-value (ws col fieldlabel / values result)
  ;; Read the current Excel column and show a visible selection dialog.
  (setq values (LT:excel-unique-values ws col))
  (setq result
    (vl-catch-all-apply
      'LT:choose-detail-value-dialog
      (list values fieldlabel)
    )
  )
  (if (or (vl-catch-all-error-p result) *LT_PICKER_DIALOG_ERROR*)
    (progn
      (princ
        (strcat
          "\nValue picker dialog unavailable"
          (if *LT_PICKER_DIALOG_ERROR*
            (strcat ": " *LT_PICKER_DIALOG_ERROR*)
            (strcat ": " (vl-catch-all-error-message result))
          )
          ". Using command-line picker."
        )
      )
      (LT:choose-detail-value-commandline values fieldlabel)
    )
    result
  )
)

(defun LT:collect-details-commandline (ws / choice done desc loc manufacturer model dn pn commissioning selected picked)
  ;; Return seven values plus the explicitly selected fields.
  (setq desc ""
        loc ""
        manufacturer ""
        model ""
        dn ""
        pn ""
        commissioning ""
        selected nil
        done nil)
  (princ "\nChoose the asset details to enter. Existing unique Excel values are offered for reuse.")
  (while (not done)
    (initget "Description Location Manufacturer Model DNSize PNRating Commissioning Done")
    (setq choice
      (getkword
        "\nSelect field [Description/Location/Manufacturer/Model/DNSize/PNRating/Commissioning/Done] <Done>: "
      )
    )
    (cond
      ((or (null choice) (= (strcase choice) "DONE"))
        (setq done T))
      ((= (strcase choice) "DESCRIPTION")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 4) "item description"))
        (if picked
          (progn
            (setq desc (cadr picked))
            (if (not (member "DESCRIPTION" selected)) (setq selected (cons "DESCRIPTION" selected)))
          )
        )
      )
      ((= (strcase choice) "LOCATION")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 5) "location / PHX skid"))
        (if picked
          (progn
            (setq loc (cadr picked))
            (if (not (member "LOCATION" selected)) (setq selected (cons "LOCATION" selected)))
          )
        )
      )
      ((= (strcase choice) "MANUFACTURER")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 6) "manufacturer"))
        (if picked
          (progn
            (setq manufacturer (cadr picked))
            (if (not (member "MANUFACTURER" selected)) (setq selected (cons "MANUFACTURER" selected)))
          )
        )
      )
      ((= (strcase choice) "MODEL")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 7) "model"))
        (if picked
          (progn
            (setq model (cadr picked))
            (if (not (member "MODEL" selected)) (setq selected (cons "MODEL" selected)))
          )
        )
      )
      ((= (strcase choice) "DNSIZE")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 8) "DN size"))
        (if picked
          (progn
            (setq dn (cadr picked))
            (if (not (member "DNSIZE" selected)) (setq selected (cons "DNSIZE" selected)))
          )
        )
      )
      ((= (strcase choice) "PNRATING")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 9) "PN rating"))
        (if picked
          (progn
            (setq pn (cadr picked))
            (if (not (member "PNRATING" selected)) (setq selected (cons "PNRATING" selected)))
          )
        )
      )
      ((= (strcase choice) "COMMISSIONING")
        (setq picked (LT:choose-detail-value-commandline (LT:excel-unique-values ws 10) "commissioning date"))
        (if picked
          (progn
            (setq commissioning (cadr picked))
            (if (not (member "COMMISSIONING" selected)) (setq selected (cons "COMMISSIONING" selected)))
          )
        )
      )
    )
  )
  (list desc loc manufacturer model dn pn commissioning selected)
)


(defun LT:excel-read-details (ws row / values col cell result value)
  ;; Return displayed Excel metadata D:J so dates and formatted values stay readable.
  (setq values nil col 4)
  (while (<= col 10)
    (setq cell (LT:cell ws row col))
    (setq result (vl-catch-all-apply 'vlax-get-property (list cell 'Text)))
    (if (vl-catch-all-error-p result)
      (setq value (LT:getcell ws row col))
      (setq value (LT:unwrap result))
    )
    (setq values
      (append values
        (list (if value (vl-princ-to-string value) ""))))
    (setq col (1+ col))
  )
  values
)

(defun LT:form-mark (field / item key)
  ;; Mark a field as selected when the operator types into its edit box.
  (setq item (assoc field *LT_FORM_FIELDS*))
  (if item
    (set_tile (strcat "use_" (cadr item)) "1")
  )
  (princ)
)

(defun LT:form-pick (field index / item key values idx value)
  ;; Selecting an existing dropdown item copies it into that field's edit box.
  (setq item (assoc field *LT_FORM_FIELDS*)
        idx (atoi index))
  (if (and item (> idx 0))
    (progn
      (setq key (cadr item)
            values (cdr (assoc field *LT_FORM_VALUES*))
            value (nth (1- idx) values))
      (if value
        (progn
          (set_tile (strcat "val_" key) value)
          (set_tile (strcat "use_" key) "1")
        )
      )
    )
  )
  (princ)
)

(defun LT:form-accept (/ values selected item key fieldname textval)
  ;; Collect all seven inputs plus exactly the fields the user marked Apply.
  (setq values nil selected nil)
  (foreach item *LT_FORM_FIELDS*
    (setq fieldname (car item)
          key (cadr item)
          textval (get_tile (strcat "val_" key)))
    (setq values (append values (list textval)))
    (if (= (get_tile (strcat "use_" key)) "1")
      (setq selected (cons fieldname selected))
    )
  )
  (setq *LT_FORM_RESULT*
    (append values (list (reverse selected))))
  (princ)
)

(defun LT:form-cleanup (/)
  ;; Emergency cleanup for an exception after new_dialog but before start_dialog.
  (if *LT_FORM_DIALOG_ACTIVE*
    (vl-catch-all-apply 'term_dialog '())
  )
  (setq *LT_FORM_DIALOG_ACTIVE* nil)
  (if (and (numberp *LT_FORM_DCL_ID*) (>= *LT_FORM_DCL_ID* 0))
    (vl-catch-all-apply 'unload_dialog (list *LT_FORM_DCL_ID*))
  )
  (setq *LT_FORM_DCL_ID* nil)
  (if (and *LT_FORM_DCL_FILE* (findfile *LT_FORM_DCL_FILE*))
    (vl-catch-all-apply 'vl-file-delete (list *LT_FORM_DCL_FILE*))
  )
  (setq *LT_FORM_DCL_FILE* nil)
  (princ)
)

(defun LT:collect-details-form (ws mode existing / dclfile fp dcl-id result lines line item fieldname key label col values oldvalue index action-result)
  ;; Build one form with all metadata fields and their existing Excel choices.
  (setq *LT_FORM_FIELDS*
    '(
      ("DESCRIPTION" "desc" "Description" 4)
      ("LOCATION" "loc" "Location / PHX Skid" 5)
      ("MANUFACTURER" "manufacturer" "Manufacturer" 6)
      ("MODEL" "model" "Model" 7)
      ("DNSIZE" "dn" "DN Size" 8)
      ("PNRATING" "pn" "PN Rating" 9)
      ("COMMISSIONING" "commissioning" "Commissioning" 10)
    )
  )
  (setq *LT_FORM_VALUES* nil
        *LT_FORM_RESULT* nil
        *LT_FORM_DIALOG_ACTIVE* nil
        *LT_FORM_DCL_ID* nil
        *LT_FORM_DCL_FILE* nil
        *LT_FORM_STAGE* "reading Excel values"
        *LT_PICKER_DIALOG_ERROR* nil
        dclfile nil
        fp nil
        dcl-id nil
        result nil)

  ;; Read each field's distinct values before opening the form.
  (foreach item *LT_FORM_FIELDS*
    (setq fieldname (car item)
          col (nth 3 item)
          values (LT:excel-unique-values ws col))
    (setq *LT_FORM_VALUES*
      (append *LT_FORM_VALUES* (list (cons fieldname values))))
  )

  (setq *LT_FORM_STAGE* "creating the temporary DCL file")
  (setq dclfile
    (vl-catch-all-apply 'vl-filename-mktemp (list "LTAssetDetails" nil ".dcl")))
  (if (vl-catch-all-error-p dclfile)
    (setq *LT_PICKER_DIALOG_ERROR*
      (strcat "Cannot create asset details dialog: "
              (vl-catch-all-error-message dclfile)))
    (setq *LT_FORM_DCL_FILE* dclfile)
  )

  (if (not *LT_PICKER_DIALOG_ERROR*)
    (progn
      (setq *LT_FORM_STAGE* "writing the temporary DCL file")
      (setq fp (open dclfile "w"))
      (if (not fp)
        (setq *LT_PICKER_DIALOG_ERROR* "Cannot write the temporary asset details dialog.")
        (progn
          (setq lines
            (list
              "lt_asset_details_form : dialog {"
              (strcat "  label = \"" (if (= mode "EDIT") "Edit asset details" "New asset details") "\";")
              "  : column {"
              "    : text { label = \"Choose existing values from dropdowns or type new values directly.\"; }"
              "    : text { label = \"Apply is checked automatically when you change a value.\"; }"
              "    : boxed_column {"
              "      label = \"Asset information\";"
            )
          )
          (foreach item *LT_FORM_FIELDS*
            (setq fieldname (car item)
                  key (cadr item)
                  label (caddr item))
            (setq line
              (strcat
                "      : row {"
                " : toggle { key = \"use_" key "\"; label = \"Apply\"; width = 8; }"
                " : text { label = \"" label "\"; width = 19; }"
                " : popup_list { key = \"list_" key "\"; width = 25; }"
                " : edit_box { key = \"val_" key "\"; edit_width = 34; }"
                " }"
              )
            )
            (setq lines (append lines (list line)))
          )
          (setq lines
            (append lines
              '(
                "    }"
                "    spacer;"
                "    : row {"
                "      : button { key = \"accept\"; label = \"Apply details\"; width = 20; is_default = true; }"
                "      : button { key = \"cancel\"; label = \"Cancel\"; width = 14; is_cancel = true; action = \"(done_dialog 0)\"; }"
                "    }"
                "  }"
                "}"
              )
            )
          )
          (foreach line lines (write-line line fp))
          (close fp)
          (setq fp nil)
        )
      )
    )
  )

  (if (not *LT_PICKER_DIALOG_ERROR*)
    (progn
      (setq *LT_FORM_STAGE* "loading the DCL file")
      (setq dcl-id (load_dialog dclfile))
      (if (or (not (numberp dcl-id)) (< dcl-id 0))
        (setq *LT_PICKER_DIALOG_ERROR* "AutoCAD could not load the asset details dialog.")
        (progn
          (setq *LT_FORM_DCL_ID* dcl-id)
          (setq *LT_FORM_STAGE* "creating the asset details dialog")
          (if (not (new_dialog "lt_asset_details_form" dcl-id))
            (setq *LT_PICKER_DIALOG_ERROR* "AutoCAD could not initialise the asset details dialog.")
            (progn
              ;; Bind Cancel first, before setting up any dropdown or edit tile.
              ;; The DCL is_cancel/action attributes provide a second native path.
              (setq *LT_FORM_DIALOG_ACTIVE* T
                    *LT_FORM_STAGE* "registering the Cancel action")
              (setq action-result (action_tile "cancel" "(done_dialog 0)"))
              (if (not action-result)
                (setq *LT_PICKER_DIALOG_ERROR* "Could not register the Cancel button action.")
              )
              (setq *LT_FORM_STAGE* "initialising dropdowns and edit fields"
                    index 0)
              (foreach item *LT_FORM_FIELDS*
                (setq fieldname (car item)
                      key (cadr item)
                      values (cdr (assoc fieldname *LT_FORM_VALUES*))
                      ;; NEW TAG passes existing=nil; do not call NTH on a nil list.
                      oldvalue (if existing (nth index existing) nil))

                (start_list (strcat "list_" key) 3)
                (add_list "(select existing value)")
                (foreach value values (add_list value))
                (end_list)

                (set_tile (strcat "list_" key) "0")
                (set_tile (strcat "use_" key) "0")
                (set_tile
                  (strcat "val_" key)
                  (if oldvalue (vl-princ-to-string oldvalue) "")
                )

                ;; Inline callbacks avoid depending on helper-function resolution
                ;; while AutoCAD is processing modal DCL events.
                (setq *LT_FORM_STAGE* (strcat "registering dropdown callback for " label))
                (setq action-result
                  (action_tile
                    (strcat "list_" key)
                    (strcat
                      "(if (> (atoi $value) 0) "
                      "(progn "
                      "(set_tile \"val_" key "\" "
                      "(nth (1- (atoi $value)) "
                      "(cdr (assoc \"" fieldname "\" *LT_FORM_VALUES*)))) "
                      "(set_tile \"use_" key "\" \"1\")))"
                    )
                  )
                )
                (if (not action-result)
                  (setq *LT_PICKER_DIALOG_ERROR*
                    (strcat "Could not attach dropdown callback for " label "."))
                )

                (if (not *LT_PICKER_DIALOG_ERROR*)
                  (progn
                    (setq *LT_FORM_STAGE* (strcat "registering text callback for " label))
                    (setq action-result
                      (action_tile
                        (strcat "val_" key)
                        (strcat "(set_tile \"use_" key "\" \"1\")")
                      )
                    )
                    (if (not action-result)
                      (setq *LT_PICKER_DIALOG_ERROR*
                        (strcat "Could not attach text-field callback for " label "."))
                    )
                  )
                )
                (setq index (1+ index))
              )

              (if (not *LT_PICKER_DIALOG_ERROR*)
                (progn
                  (setq *LT_FORM_STAGE* "registering Apply and Cancel buttons")
                  (setq action-result
                    (action_tile "accept" "(LT:form-accept) (done_dialog 1)"))
                  (if (not action-result)
                    (setq *LT_PICKER_DIALOG_ERROR* "Could not attach Apply details button callback.")
                  )
                  ;; Cancel was registered immediately after new_dialog.
                )
              )

              (if (not *LT_PICKER_DIALOG_ERROR*)
                (progn
                  (setq *LT_FORM_STAGE* "opening the asset details form")
                  (setq result (start_dialog))
                  (setq *LT_FORM_DIALOG_ACTIVE* nil)
                  (if (= result 1)
                    (setq result *LT_FORM_RESULT*)
                    (setq result nil)
                  )
                )
              )
            )
          )
        )
      )
    )
  )

  (if *LT_PICKER_DIALOG_ERROR*
    (progn
      (setq *LT_LAST_ERROR* *LT_PICKER_DIALOG_ERROR*)
      (LT:form-cleanup)
      nil
    )
    (progn
      (if (and (numberp dcl-id) (>= dcl-id 0))
        (unload_dialog dcl-id)
      )
      (setq *LT_FORM_DCL_ID* nil
            *LT_FORM_DCL_FILE* nil)
      (if fp (close fp))
      (if (and dclfile (findfile dclfile))
        (vl-catch-all-apply 'vl-file-delete (list dclfile))
      )
      result
    )
  )
)

(defun LT:collect-details (ws mode existing / result)
  ;; One-screen form only. On any error, terminate a half-initialised DCL
  ;; before returning control to AutoCAD, and report the exact failing stage.
  (setq *LT_PICKER_DIALOG_ERROR* nil
        *LT_LAST_ERROR* nil
        *LT_FORM_STAGE* "starting the asset details form")
  (setq result
    (vl-catch-all-apply
      'LT:collect-details-form
      (list ws mode existing)
    )
  )
  (cond
    ((vl-catch-all-error-p result)
      (LT:form-cleanup)
      (setq *LT_LAST_ERROR*
        (strcat
          "Form failed while "
          (if *LT_FORM_STAGE* *LT_FORM_STAGE* "initialising the dialog")
          ": "
          (vl-catch-all-error-message result)
        )
      )
      (princ (strcat "\nSingle asset form error: " *LT_LAST_ERROR*))
      nil
    )
    (*LT_PICKER_DIALOG_ERROR*
      (LT:form-cleanup)
      (setq *LT_LAST_ERROR*
        (strcat
          "Form failed while "
          (if *LT_FORM_STAGE* *LT_FORM_STAGE* "initialising the dialog")
          ": "
          *LT_PICKER_DIALOG_ERROR*
        )
      )
      (princ (strcat "\nSingle asset form unavailable: " *LT_LAST_ERROR*))
      nil
    )
    (T result)
  )
)

(defun LT:excel-append (ws row code num tag desc loc manufacturer model dn pn commissioning handle / hcell)
  ;; Asset register fields A:J.
  (LT:setcell ws row 1 code)
  (LT:setcell ws row 2 num)
  (LT:setcell ws row 3 tag)
  (LT:setcell ws row 4 desc)
  (LT:setcell ws row 5 loc)
  (LT:setcell ws row 6 manufacturer)
  (LT:setcell ws row 7 model)
  (LT:setcell ws row 8 dn)
  (LT:setcell ws row 9 pn)
  (LT:setcell ws row 10 commissioning)
  ;; Audit fields K:M.
  (LT:setcell ws row 11 (getvar "DWGNAME"))
  ;; Handles are hexadecimal strings. Force Excel text format to avoid
  ;; converting long handles into scientific notation or corrupt numbers.
  (setq hcell (LT:cell ws row 12))
  (vlax-put-property hcell 'NumberFormat "@")
  (LT:setcell ws row 12 handle)
  ;; EDTIME uses MO for month and MM for minutes.
  (LT:setcell ws row 13
    (menucmd "M=$(edtime,$(getvar,date),YYYY-MO-DD HH:MM:SS)"))
)


(defun LT:get-bubble-attributes (ins / nxt ad code number tagname value)
  (setq nxt (entnext ins)
        code nil
        number nil
        tagname nil)
  (while (and nxt (= "ATTRIB" (cdr (assoc 0 (entget nxt)))))
    (setq ad (entget nxt)
          tagname (strcase (if (assoc 2 ad) (cdr (assoc 2 ad)) ""))
          value (cdr (assoc 1 ad)))
    (cond
      ((= tagname "ASSETCODE") (setq code (strcase value)))
      ((= tagname "ASSETNO") (setq number (atoi value)))
    )
    (setq nxt (entnext nxt))
  )
  (if (and code number (> number 0))
    (list code number)
    nil
  )
)

(defun LT:excel-find-row-by-handle (ws handle / lastdata row value found)
  ;; Find the exact asset record using the block handle in column L.
  (setq lastdata (LT:excel-last-data-row ws)
        row 2
        found nil)
  (while (and lastdata (<= row lastdata) (not found))
    (setq value (LT:getcell ws row 12))
    (if
      (and
        value
        (= (strcase (vl-princ-to-string value)) (strcase handle))
      )
      (setq found row)
    )
    (setq row (1+ row))
  )
  found
)

(defun LT:excel-update-details (ws row details selected /)
  ;; Update only the columns explicitly selected in the field selector.
  ;; All unselected cells remain exactly as they were.
  (if (member "DESCRIPTION" selected)
    (LT:setcell ws row 4 (nth 0 details)))
  (if (member "LOCATION" selected)
    (LT:setcell ws row 5 (nth 1 details)))
  (if (member "MANUFACTURER" selected)
    (LT:setcell ws row 6 (nth 2 details)))
  (if (member "MODEL" selected)
    (LT:setcell ws row 7 (nth 3 details)))
  (if (member "DNSIZE" selected)
    (LT:setcell ws row 8 (nth 4 details)))
  (if (member "PNRATING" selected)
    (LT:setcell ws row 9 (nth 5 details)))
  (if (member "COMMISSIONING" selected)
    (LT:setcell ws row 10 (nth 6 details)))
  T
)

(defun c:TAGEDIT (/ *error* olderr pick ins ed blockname handle attrs code number tag
                    details selected path result app wb ws row updateResult)
  (setq olderr *error*)
  (defun *error* (msg)
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nTAGEDIT error: " msg))
    )
    (princ)
  )

  (setq pick (entsel "\nSelect the existing LT asset bubble to edit: "))
  (cond
    ((null pick)
      (princ "\nNo bubble selected. No changes made.")
    )
    (T
      (setq ins (car pick)
            ed (entget ins)
            blockname (if (assoc 2 ed) (cdr (assoc 2 ed)) ""))
      (cond
        ((/= (cdr (assoc 0 ed)) "INSERT")
          (princ "\nSelected object is not a block reference. Select an LT asset bubble."))
        ((/= (strcase blockname) (strcase *LT_BLOCK*))
          (princ "\nSelected block is not an LT Asset Tagger V3 bubble."))
        (T
          (setq attrs (LT:get-bubble-attributes ins))
          (if (null attrs)
            (princ "\nCould not read ASSETCODE and ASSETNO attributes from the selected bubble.")
            (progn
              (setq code (car attrs)
                    number (cadr attrs)
                    tag (LT:make-tag code number)
                    handle (cdr (assoc 5 ed)))
              (princ (strcat "\nEditing asset: " tag))
              (if (not (LT:register-path))
                (princ "\nSave the DWG first. The register is stored beside the drawing.")
                (progn
                  (setq path (LT:register-path))
                  ;; Open/reuse Excel before displaying field choices, so choices come from the live register.
                  (setq result (vl-catch-all-apply 'LT:excel-open (list path)))
                  (cond
                    ((vl-catch-all-error-p result)
                      (princ (strcat "\nExcel register connection error: " (vl-catch-all-error-message result))))
                    ((null result)
                      (princ (strcat "\nExcel register connection error: " (if *LT_LAST_ERROR* *LT_LAST_ERROR* "Unknown Excel connection failure."))))
                    (T
                      (setq app (car result)
                            wb (cadr result)
                            ws (caddr result))
                      (setq row (vl-catch-all-apply 'LT:excel-find-row-by-handle (list ws handle)))
                      (cond
                        ((vl-catch-all-error-p row)
                          (princ (strcat "\nCould not search the Excel register: " (vl-catch-all-error-message row))))
                        ((null row)
                          (princ (strcat "\nNo Excel record matches block handle " handle ". The selected bubble may have been copied, or its register row may have been removed. No row was changed.")))
                        (T
                          ;; The selector lists existing unique values from the current workbook columns D:J.
                          (setq details
                                  (LT:collect-details ws "EDIT" (LT:excel-read-details ws row))
                                selected (if details (nth 7 details) nil))
                          (if (null details)
                            (if *LT_LAST_ERROR*
                              (princ (strcat "\nAsset edit form failed. No Excel details were changed: " *LT_LAST_ERROR*))
                              (princ "\nAsset edit cancelled. No Excel details were changed.")
                            )
                            (if (null selected)
                              (princ "\nNo fields selected. Existing Excel details were left unchanged.")
                              (progn
                              (setq updateResult
                                (vl-catch-all-apply
                                  'LT:excel-update-details
                                  (list ws row details selected)))
                              (if (vl-catch-all-error-p updateResult)
                                (princ (strcat "\nExcel detail update failed: " (vl-catch-all-error-message updateResult)))
                                (progn
                                  (LT:excel-save-keep-open app wb)
                                  (setq app nil wb nil)
                                  (princ (strcat "\nUpdated details for " tag "."))
                                  (princ (strcat "\nExcel row: " (itoa row)))
                                  (princ (strcat "\nRegister: " path))
                                  (if *LT_EXCEL_MODE* (princ (strcat "\nExcel mode: " *LT_EXCEL_MODE*)))
                                )
                              )
                            )
                            )
                          )
                        )
                      )
                      ;; If no edits were made, leave the workbook open without closing it.
                      (if (and app wb)
                        (progn
                          (if (not (null selected)) (LT:excel-save-keep-open app wb))
                          (setq app nil wb nil)
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
      )
    )
  )
  (if olderr (setq *error* olderr))
  (princ)
)
(defun LT:excel-save-keep-open (app wb)
  ;; Save the live workbook but deliberately leave Excel and the workbook open.
  (vlax-invoke-method wb 'Save)
  (vlax-invoke-method wb 'Activate)
  (vlax-put-property app 'Visible :vlax-true)
)

(defun LT:format-number (number)
  (strcat
    (cond
      ((< number 10) "00")
      ((< number 100) "0")
      (T ""))
    (itoa number))
)

(defun LT:make-tag (code number)
  (strcat *LT_PREFIX* "-" code "-" (LT:format-number number))
)

(defun c:TAG (/ *error* olderr code desc loc manufacturer model dn pn commissioning
                details path xldata app wb ws vals
                excelmax nextrow dwgmax nextnum tag numtxt pt ins ed handle
                result ok oldlayer oldattreq oldattdia bubblescale)
  (setq olderr *error*)
  (defun *error* (msg)
    ;; Keep Excel and its workbook open for inspection, even after an AutoCAD-side error.
    (if oldlayer (setvar "CLAYER" oldlayer))
    (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
    (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nAsset Tagger error: " msg))
    )
    (princ)
  )

  (if (not (LT:register-path))
    (princ "\nSave the DWG first. The register is stored beside the drawing.")
    (progn
      (setq code (strcase (vl-string-trim " " (getstring T "\nEnter asset code (e.g. TT, IV, PG, HX): "))))
      (if (= code "")
        (princ "\nNo asset code entered.")
        (progn
          (setq bubblescale (LT:get-default-scale)
                path (LT:register-path))
          ;; Open/reuse the register before collecting details so its unique values can be listed.
          (setq result (vl-catch-all-apply 'LT:excel-open (list path)))
          (cond
            ((vl-catch-all-error-p result)
              (princ (strcat "\nExcel register connection error: " (vl-catch-all-error-message result))))
            ((null result)
              (princ (strcat "\nExcel register connection error: " (if *LT_LAST_ERROR* *LT_LAST_ERROR* "Unknown Excel connection failure."))))
            (T
              (setq xldata result
                    app (car result)
                    wb (cadr result)
                    ws (caddr result))
              ;; Show the complete asset details form once before inserting the tag.
              (setq details (LT:collect-details ws "NEW" nil))
              (if (null details)
                (if *LT_LAST_ERROR*
                  (princ (strcat "\nAsset form failed. No tag was inserted or registered: " *LT_LAST_ERROR*))
                  (princ "\nAsset creation cancelled. No tag was inserted or registered.")
                )
                (progn
                  (setq desc (nth 0 details)
                        loc (nth 1 details)
                        manufacturer (nth 2 details)
                        model (nth 3 details)
                        dn (nth 4 details)
                        pn (nth 5 details)
                        commissioning (nth 6 details))
(setq vals (LT:excel-max-and-next-row ws code))
              (if (null vals)
                (princ
                  (strcat
                    "\nExcel register scan failed. No tag was inserted to avoid duplicate numbering. "
                    (if *LT_LAST_ERROR* *LT_LAST_ERROR* "The worksheet row lookup returned no result.")
                  )
                )
                (progn
                  (setq excelmax (car vals)
                        nextrow (cadr vals))
                  (setq dwgmax (LT:max-in-drawing code)
                        nextnum (1+ (max excelmax dwgmax)))
                  (setq tag (LT:make-tag code nextnum)
                        numtxt (LT:format-number nextnum))
                  (LT:ensure-layer)
                  (LT:ensure-block)
                  (setq pt (getpoint (strcat "\nInsertion point for " tag ": ")))
                  (if pt
                    (progn
                      (setq oldlayer (getvar "CLAYER")
                            oldattreq (getvar "ATTREQ")
                            oldattdia (getvar "ATTDIA"))
                      (setvar "ATTREQ" 1)
                      (setvar "ATTDIA" 0)
                      (setvar "CLAYER" *LT_LAYER*)
                      (command "_.-INSERT" *LT_BLOCK* pt bubblescale bubblescale "0" code numtxt)
                      (setvar "CLAYER" oldlayer)
                      (setvar "ATTREQ" oldattreq)
                      (setvar "ATTDIA" oldattdia)
                      (setq oldlayer nil oldattreq nil oldattdia nil)
                      (setq ins (entlast)
                            ed (if ins (entget ins) nil))
                      (if (not (and ed (= (cdr (assoc 0 ed)) "INSERT")))
                        (princ "\nBlock insertion was not completed; no Excel row was added.")
                        (progn
                          (setq handle (cdr (assoc 5 ed)))
                          (setq ok
                            (vl-catch-all-apply
                              'LT:excel-append
                              (list ws nextrow code nextnum tag desc loc manufacturer model dn pn commissioning handle)))
                          (if (vl-catch-all-error-p ok)
                            (progn
                              (entdel ins)
                              (princ (strcat "\nExcel write failed; inserted block was rolled back: " (vl-catch-all-error-message ok)))
                            )
                            (progn
                              (LT:excel-save-keep-open app wb)
                              (setq app nil wb nil)
                              (princ (strcat "\nCreated and registered: " tag))
                              (princ (strcat "\nRegister: " path))
                              (if *LT_EXCEL_MODE* (princ (strcat "\nExcel mode: " *LT_EXCEL_MODE*)))
                            )
                          )
                        )
                      )
                    )
                    (princ "\nInsertion cancelled. No tag was created.")
                  )
                )
              )
              
                )
              )
              ;; Leave the existing Excel register open in all cases.
              (if (and app wb)
                (progn
                  (LT:excel-save-keep-open app wb)
                  (setq app nil wb nil)
                )
              )
            )
          )
        )
      )
    )
  )
  (if olderr (setq *error* olderr))
  (princ)
)
(defun c:TAGCHECK (/ ss i en nxt ad val cnt acode anum atag)
  (setq cnt 0)
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              nxt (entnext en)
              acode nil
              anum nil
              atag nil)
        (while (and nxt (= "ATTRIB" (cdr (assoc 0 (entget nxt)))))
          (setq ad (entget nxt)
                val (cdr (assoc 1 ad)))
          (cond
            ((= (strcase (if (assoc 2 ad) (cdr (assoc 2 ad)) "")) "ASSETTAG")
              (setq atag val))
            ((= (strcase (if (assoc 2 ad) (cdr (assoc 2 ad)) "")) "ASSETCODE")
              (setq acode val))
            ((= (strcase (if (assoc 2 ad) (cdr (assoc 2 ad)) "")) "ASSETNO")
              (setq anum val))
          )
          (setq nxt (entnext nxt))
        )
        (cond
          (atag
            (setq cnt (1+ cnt))
            (princ (strcat "\n" atag)))
          ((and acode anum)
            (setq cnt (1+ cnt))
            (princ (strcat "\n" (LT:make-tag (strcase acode) (atoi anum)))))
        )
        (setq i (1+ i))
      )
    )
  )
  (princ (strcat "\nAsset tags found in attributed blocks: " (itoa cnt)))
  (princ)
)
(princ "\nLT Asset Tagger 0.9.4 loaded. Commands: TAG, TAGEDIT, TAGSCALE, TAGRESCALE, TAGCHECK.")
(princ)
