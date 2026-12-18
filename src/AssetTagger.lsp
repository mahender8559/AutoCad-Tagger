;; LT Asset Tagger - development version 0.1.4
;; Command: TAG
;; Format: LT-<CODE>-<NNN>
;; Per-DWG workbook: <DWGNAME>_AssetRegister.xlsx
;; Requires Windows AutoCAD (Visual LISP/ActiveX) and desktop Excel.

(vl-load-com)

(setq *LT_PREFIX* "LT")
(setq *LT_BLOCK* "LT_ASSET_TAG")
(setq *LT_LAYER* "ASSET-TAGS")
(setq *LT_TEXT_HEIGHT* 2.5)

(defun LT:cell (ws row col / cells cell)
  (setq cells (LT:unwrap (vlax-get-property ws 'Cells)))
  (setq cell (LT:unwrap (vlax-get-property cells 'Item row col)))
  cell
)

(defun LT:unwrap (v / result)
  ;; COM properties can return VT_DISPATCH variants. Do not rely on
  ;; VLAX-VARIANT-P or TYPE naming: safely attempt variant-value.
  (setq result (vl-catch-all-apply 'vlax-variant-value (list v)))
  (if (vl-catch-all-error-p result)
    v
    (if (eq result v) v (LT:unwrap result))
  )
)

(defun LT:getcell (ws row col)
  (LT:unwrap (vlax-get-property (LT:cell ws row col) 'Value2))
)

(defun LT:setcell (ws row col val)
  (vlax-put-property (LT:cell ws row col) 'Value2 val)
)

(defun LT:ensure-layer ()
  (if (not (tblsearch "LAYER" *LT_LAYER*))
    (entmake
      (list '(0 . "LAYER")
            '(100 . "AcDbSymbolTableRecord")
            '(100 . "AcDbLayerTableRecord")
            (cons 2 *LT_LAYER*)
            '(70 . 0)
            '(62 . 2)
            '(6 . "Continuous"))
    )
  )
)

(defun LT:ensure-block ()
  (if (not (tblsearch "BLOCK" *LT_BLOCK*))
    (progn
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
        (error "Could not create asset tag block definition.")
      )
      (if
        (not
          (entmake
            (list '(0 . "ATTDEF")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  '(100 . "AcDbText")
                  '(10 0.0 0.0 0.0)
                  (cons 40 *LT_TEXT_HEIGHT*)
                  '(1 . "LT-TT-001")
                  '(50 . 0.0)
                  '(41 . 1.0)
                  '(51 . 0.0)
                  '(7 . "Standard")
                  '(71 . 0)
                  '(72 . 0)
                  '(11 0.0 0.0 0.0)
                  '(210 0.0 0.0 1.0)
                  '(100 . "AcDbAttributeDefinition")
                  '(280 . 0)
                  '(3 . "Applied Asset Tag")
                  '(2 . "ASSETTAG")
                  '(70 . 0)
                  '(73 . 0)
                  '(74 . 0))
          )
        )
        (error "Could not create asset tag attribute definition.")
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
        (error "Could not finish asset tag block definition.")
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

(defun LT:max-in-drawing (code / ss i en ed val mx nxt ad)
  (setq mx 0)
  ;; Scan visible TEXT and MTEXT tags.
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
  ;; Scan attribute values in inserted blocks.
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              nxt (entnext en))
        (while (and nxt (= "ATTRIB" (cdr (assoc 0 (entget nxt)))))
          (setq ad (entget nxt)
                val (cdr (assoc 1 ad))
                mx (max mx (LT:tag-number val code)))
          (setq nxt (entnext nxt))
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

(defun LT:excel-open (path / app books wb sheets ws newfile)
  (setq newfile (not (findfile path)))
  (setq app (vlax-get-or-create-object "Excel.Application"))
  (vlax-put-property app 'Visible :vlax-true)
  (vlax-put-property app 'DisplayAlerts :vlax-false)
  (setq books (LT:unwrap (vlax-get-property app 'Workbooks)))
  (if newfile
    (setq wb (LT:unwrap (vlax-invoke-method books 'Add)))
    (setq wb (LT:unwrap (vlax-invoke-method books 'Open path)))
  )
  (setq sheets (LT:unwrap (vlax-get-property wb 'Worksheets)))
  (setq ws (LT:unwrap (vlax-get-property sheets 'Item 1)))
  (if newfile
    (progn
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
      (vlax-invoke-method
        wb
        'SaveAs
        path
        51
        ""
        ""
        :vlax-false
        :vlax-false
        1
        2
        :vlax-false
        nil
        nil
      )
    )
  )
  (list app wb ws)
)

(defun LT:excel-max-and-next-row (ws code / used rows usedcount r c mx lastrow numval)
  ;; UsedRange bounds the scan so an empty register does not trigger a 100000-row loop.
  (setq used (LT:unwrap (vlax-get-property ws 'UsedRange)))
  (setq rows (LT:unwrap (vlax-get-property used 'Rows)))
  (setq usedcount (LT:unwrap (vlax-get-property rows 'Count)))
  (setq r 2 mx 0 lastrow 1)
  (while (<= r usedcount)
    (setq c (vl-catch-all-apply 'LT:getcell (list ws r 1)))
    (if
      (and
        (not (vl-catch-all-error-p c))
        c
        (/= (vl-string-trim " " (vl-princ-to-string c)) "")
      )
      (progn
        (setq lastrow r)
        (if (= (strcase (vl-princ-to-string c)) (strcase code))
          (progn
            (setq numval (LT:getcell ws r 2))
            (if numval
              (setq mx (max mx (atoi (vl-princ-to-string numval))))
            )
          )
        )
      )
    )
    (setq r (1+ r))
  )
  (list mx (1+ lastrow))
)

(defun LT:excel-append (ws row code num tag desc loc handle /)
  (LT:setcell ws row 1 code)
  (LT:setcell ws row 2 num)
  (LT:setcell ws row 3 tag)
  (LT:setcell ws row 4 desc)
  (LT:setcell ws row 5 loc)
  (LT:setcell ws row 11 (getvar "DWGNAME"))
  (LT:setcell ws row 12 handle)
  (LT:setcell ws row 13
    (menucmd "M=$(edtime,$(getvar,date),YYYY-MM-DD HH:MM:SS)"))
)

(defun LT:excel-close-save (app wb)
  (vlax-invoke-method wb 'Save)
  (vlax-invoke-method wb 'Close :vlax-true)
  (vlax-invoke-method app 'Quit)
  (vlax-release-object wb)
  (vlax-release-object app)
)

(defun LT:make-tag (code number)
  (strcat
    *LT_PREFIX* "-" code "-"
    (cond
      ((< number 10) "00")
      ((< number 100) "0")
      (T ""))
    (itoa number))
)

(defun c:TAG (/ *error* olderr code desc loc path xldata app wb ws vals
                excelmax nextrow dwgmax nextnum tag pt ins ed handle
                result ok oldlayer)
  (setq olderr *error*)
  (defun *error* (msg)
    (if (and wb app)
      (progn
        (vl-catch-all-apply
          'vlax-invoke-method (list wb 'Close :vlax-false))
        (vl-catch-all-apply
          'vlax-invoke-method (list app 'Quit))
      )
    )
    (if oldlayer (setvar "CLAYER" oldlayer))
    (if olderr (setq *error* olderr))
    (if (and msg
             (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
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
          (setq desc (getstring T "\nItem description <blank>: "))
          (setq loc (getstring T "\nLocation / PHX skid <blank>: "))
          (setq path (LT:register-path))
          (setq result (vl-catch-all-apply 'LT:excel-open (list path)))
          (if (vl-catch-all-error-p result)
            (princ
              (strcat
                "\nCould not open/create the Excel register. Check that Excel desktop is installed and the workbook is not already open. "
                (vl-catch-all-error-message result)))
            (progn
              (setq xldata result
                    app (car result)
                    wb (cadr result)
                    ws (caddr result))
              (setq vals (LT:excel-max-and-next-row ws code)
                    excelmax (car vals)
                    nextrow (cadr vals))
              (setq dwgmax (LT:max-in-drawing code))
              (setq nextnum (1+ (max excelmax dwgmax)))
              (setq tag (LT:make-tag code nextnum))
              (LT:ensure-layer)
              (LT:ensure-block)
              (setq pt (getpoint (strcat "\nInsertion point for " tag ": ")))
              (if pt
                (progn
                  (setq oldlayer (getvar "CLAYER"))
                  (setvar "CLAYER" *LT_LAYER*)
                  (command "_.-INSERT" *LT_BLOCK* pt "1" "1" "0" tag)
                  (setvar "CLAYER" oldlayer)
                  (setq oldlayer nil)
                  (setq ins (entlast)
                        ed (if ins (entget ins) nil))
                  (if (not (and ed (= (cdr (assoc 0 ed)) "INSERT")))
                    (progn
                      (LT:excel-close-save app wb)
                      (setq app nil wb nil)
                      (princ "\nBlock insertion was not completed; no Excel row was added.")
                    )
                    (progn
                      (setq handle (cdr (assoc 5 ed)))
                      (setq ok
                        (vl-catch-all-apply
                          'LT:excel-append
                          (list ws nextrow code nextnum tag desc loc handle)))
                      (if (vl-catch-all-error-p ok)
                        (progn
                          (entdel ins)
                          (LT:excel-close-save app wb)
                          (setq app nil wb nil)
                          (princ "\nExcel write failed; inserted block was rolled back.")
                        )
                        (progn
                          (LT:excel-close-save app wb)
                          (setq app nil wb nil)
                          (princ (strcat "\nCreated and registered: " tag))
                          (princ (strcat "\nRegister: " path))
                        )
                      )
                    )
                  )
                )
                (progn
                  (LT:excel-close-save app wb)
                  (setq app nil wb nil)
                  (princ "\nCancelled. No tag was created.")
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

(defun c:TAGCHECK (/ ss i en nxt ad val cnt)
  (setq cnt 0)
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              nxt (entnext en))
        (while (and nxt (= "ATTRIB" (cdr (assoc 0 (entget nxt)))))
          (setq ad (entget nxt)
                val (cdr (assoc 1 ad)))
          (if (wcmatch (strcase val) "LT-*-###")
            (progn
              (setq cnt (1+ cnt))
              (princ (strcat "\n" val)))
          )
          (setq nxt (entnext nxt))
        )
        (setq i (1+ i))
      )
    )
  )
  (princ (strcat "\nAsset tags found in attributed blocks: " (itoa cnt)))
  (princ)
)

(princ "\nLT Asset Tagger 0.1.0 loaded. Type TAG to create a tag; TAGCHECK to list block tags.")
(princ)
