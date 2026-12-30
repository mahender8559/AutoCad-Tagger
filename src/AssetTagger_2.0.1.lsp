;; LT Asset Tagger - version 2.0.1
;; DWG-first asset records using native block attributes.
;; Commands: TAG, TAGEDIT, TAGCOPYDATA, TAGIMPORT, TAGUPGRADE, TAGRENUMBER, TAGSELECT,
;;           TAGSCALE, TAGRESCALE, TAGFORMAT, TAGLINEWEIGHT, TAGCHECK, TAGEXPORTSETUP, TAGEXPORT
;; Requires AutoCAD for Windows with Visual LISP / ActiveX support.
;; Excel is NOT required for tagging or editing. Data Extraction creates XLSX exports.

(vl-load-com)

(setq *LT2_PREFIX* "LT")
(setq *LT2_BLOCK* "LT_ASSET_BUBBLE_V5")
(setq *LT2_PREVIOUS_BLOCK* "LT_ASSET_BUBBLE_V4")
(setq *LT2_LEGACY_BLOCK* "LT_ASSET_BUBBLE_V3")
(setq *LT2_LAYER* "ASSET-TAGS")
(setq *LT2_BUBBLE_RADIUS* 15.0) ;; 30 drawing units diameter at 1:1 (mm drawings: 30 mm)
(setq *LT2_TEXT_HEIGHT* 6.0)
(setq *LT2_TEXT_STYLE* "ACISOTS")
(setq *LT2_TOP_TEXT_Y* 10.0)
(setq *LT2_CODE_TEXT_Y* 0.0)
(setq *LT2_NUMBER_TEXT_Y* -10.0)
(setq *LT2_FONT_FILE* "isocp.shx")
(setq *LT2_LINEWEIGHT* 13) ;; DXF 370: 0.13 mm
(setq *LT2_METADATA_FIELDS*
  '(
    ("DESCRIPTION" . "Description")
    ("LOCATION" . "Location / PHX Skid")
    ("MANUFACTURER" . "Manufacturer")
    ("MODEL" . "Model")
    ("DNSIZE" . "DN Size")
    ("PNRATING" . "PN Rating")
    ("COMMISSIONING" . "Commissioning")
  )
)

(defun LT2:ensure-layer (/ rec data result)
  (if (not (tblsearch "LAYER" *LT2_LAYER*))
    (entmake
      (list '(0 . "LAYER")
            '(100 . "AcDbSymbolTableRecord")
            '(100 . "AcDbLayerTableRecord")
            (cons 2 *LT2_LAYER*)
            '(70 . 0)
            '(62 . 7)
            '(6 . "Continuous"))
    )
    (progn
      (setq rec (tblobjname "LAYER" *LT2_LAYER*)
            data (entget rec))
      (if (assoc 62 data)
        (entmod (subst '(62 . 7) (assoc 62 data) data))
        (entmod (append data '((62 . 7))))
      )
    )
  )
  (if (tblsearch "LAYER" *LT2_LAYER*) T nil)
)

(defun LT2:ensure-text-style (/ result)
  ;; Reuse the imported ACISOTS style when available. If absent, create it
  ;; against the same SHX font filename shown in the user's source drawing.
  (if (tblsearch "STYLE" *LT2_TEXT_STYLE*)
    T
    (progn
      (setq result
        (entmake
          (list
            '(0 . "STYLE")
            '(100 . "AcDbSymbolTableRecord")
            '(100 . "AcDbTextStyleTableRecord")
            (cons 2 *LT2_TEXT_STYLE*)
            '(70 . 0)
            '(40 . 0.0)
            '(41 . 1.0)
            '(50 . 0.0)
            '(71 . 0)
            (cons 42 *LT2_TEXT_HEIGHT*)
            (cons 3 *LT2_FONT_FILE*)
            '(4 . "")
          )
        )
      )
      (if (and result (tblsearch "STYLE" *LT2_TEXT_STYLE*))
        T
        (progn
          (setq *LT2_LAST_ERROR*
            (strcat "Could not create text style " *LT2_TEXT_STYLE*
                    ". Confirm that " *LT2_FONT_FILE* " is available in AutoCAD's support paths."))
          nil)
      )
    )
  )
)

(defun LT2:make-attdef (attname prompt default x y flags)
  (LT2:ensure-text-style)
  ;; DXF group 70 bit 1 makes descriptive attributes invisible on the schematic.
  ;; They remain variable per block reference and are available as block properties.
  (entmake
    (list
      '(0 . "ATTDEF")
      '(100 . "AcDbEntity")
      '(8 . "0")
      (cons 370 *LT2_LINEWEIGHT*)
      '(100 . "AcDbText")
      (list 10 x y 0.0)
      (cons 40 *LT2_TEXT_HEIGHT*)
      (cons 1 default)
      '(50 . 0.0)
      '(41 . 1.0)
      '(51 . 0.0)
      (cons 7 *LT2_TEXT_STYLE*)
      '(71 . 0)
      '(72 . 1)
      (list 11 x y 0.0)
      '(210 0.0 0.0 1.0)
      '(100 . "AcDbAttributeDefinition")
      '(280 . 0)
      (cons 3 prompt)
      (cons 2 attname)
      (cons 70 flags)
      '(73 . 0)
      '(74 . 2)
    )
  )
)

(defun LT2:make-block-text (value x y height)
  (LT2:ensure-text-style)
  ;; Fixed, centered visible text (the LT prefix) in the V5 block definition.
  (entmake
    (list
      '(0 . "TEXT")
      '(100 . "AcDbEntity")
      '(8 . "0")
      (cons 370 *LT2_LINEWEIGHT*)
      '(100 . "AcDbText")
      (list 10 x y 0.0)
      (cons 40 height)
      (cons 1 value)
      '(50 . 0.0)
      '(41 . 1.0)
      '(51 . 0.0)
      (cons 7 *LT2_TEXT_STYLE*)
      '(71 . 0)
      '(72 . 1)
      '(73 . 2)
      (list 11 x y 0.0)
      '(210 0.0 0.0 1.0)
    )
  )
)

(defun LT2:set-entity-lineweight (en / data oldpair newdata)
  ;; DXF group 370 stores lineweight in hundredths of a millimetre.
  (setq data (entget en)
        oldpair (assoc 370 data))
  (if data
    (progn
      (setq newdata
        (if oldpair
          (subst (cons 370 *LT2_LINEWEIGHT*) oldpair data)
          (append data (list (cons 370 *LT2_LINEWEIGHT*)))))
      (if (entmod newdata)
        (progn (entupd en) T)
        nil)
    )
    nil
  )
)

(defun LT2:apply-block-definition-lineweight (blockname / btr item data failed)
  ;; Update the definition so the circle, fixed text and all ATTDEFs use 0.13 mm.
  (setq btr (tblobjname "BLOCK" blockname)
        failed nil)
  (if btr
    (progn
      (setq item (entnext btr))
      (while (and item (/= "ENDBLK" (cdr (assoc 0 (entget item)))))
        (if (not (LT2:set-entity-lineweight item))
          (setq failed T))
        (setq item (entnext item))
      )
      (entupd btr)
      (not failed)
    )
    nil
  )
)

(defun LT2:apply-insert-lineweight (ins / data item failed)
  ;; Block references and their attached ATTRIB entities each get an explicit 0.13 mm.
  (setq failed nil)
  (if (not (LT2:set-entity-lineweight ins))
    (setq failed T))
  (setq item (entnext ins))
  (while (and item (= "ATTRIB" (cdr (assoc 0 (entget item)))))
    (if (not (LT2:set-entity-lineweight item))
      (setq failed T))
    (setq item (entnext item))
  )
  (not failed)
)

(defun LT2:apply-all-asset-lineweights (/ blocknames blockname ss i ins blocks-updated refs-updated failed)
  ;; Existing V3/V4/V5 references can all be normalized without changing attributes.
  (setq blocknames '("LT_ASSET_BUBBLE_V5" "LT_ASSET_BUBBLE_V4" "LT_ASSET_BUBBLE_V3")
        blocks-updated 0
        refs-updated 0
        failed 0)
  (foreach blockname blocknames
    (if (tblsearch "BLOCK" blockname)
      (if (LT2:apply-block-definition-lineweight blockname)
        (setq blocks-updated (1+ blocks-updated))
        (setq failed (1+ failed)))
    )
  )
  (setq ss (ssget "_X" '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4,LT_ASSET_BUBBLE_V3")))
        i 0)
  (if ss
    (while (< i (sslength ss))
      (setq ins (ssname ss i))
      (if (LT2:apply-insert-lineweight ins)
        (setq refs-updated (1+ refs-updated))
        (setq failed (1+ failed)))
      (setq i (1+ i))
    )
  )
  (list blocks-updated refs-updated failed)
)

(defun LT2:set-dxf-value (data code value / pair)
  (setq pair (assoc code data))
  (if pair
    (subst (cons code value) pair data)
    (append data (list (cons code value)))
  )
)

(defun LT2:apply-v5-text-format (/ btr item data kind tag point newdata failed textvalue)
  ;; Update the V5 block definition to ACISOTS/6 mm. Text rows are centered
  ;; at +10, 0 and -10 mm, matching the spacing in the approved reference.
  (setq btr (tblobjname "BLOCK" *LT2_BLOCK*)
        failed nil)
  (if btr
    (progn
      (setq item (entnext btr))
      (while (and item (/= "ENDBLK" (cdr (assoc 0 (entget item)))))
        (setq data (entget item)
              kind (cdr (assoc 0 data))
              newdata data)
        (cond
          ((= kind "TEXT")
            (setq textvalue (if (assoc 1 data) (cdr (assoc 1 data)) ""))
            (if (= (strcase textvalue) (strcase *LT2_PREFIX*))
              (progn
                (setq point (list 0.0 *LT2_TOP_TEXT_Y* 0.0)
                      newdata (LT2:set-dxf-value newdata 7 *LT2_TEXT_STYLE*)
                      newdata (LT2:set-dxf-value newdata 40 *LT2_TEXT_HEIGHT*)
                      newdata (LT2:set-dxf-value newdata 10 point)
                      newdata (LT2:set-dxf-value newdata 11 point)
                      newdata (LT2:set-dxf-value newdata 72 1)
                      newdata (LT2:set-dxf-value newdata 73 2)
                      newdata (LT2:set-dxf-value newdata 370 *LT2_LINEWEIGHT*))
                (if (not (entmod newdata)) (setq failed T))
              )
            )
          )
          ((= kind "ATTDEF")
            (setq tag (strcase (if (assoc 2 data) (cdr (assoc 2 data)) "")))
            (setq newdata
              (LT2:set-dxf-value newdata 7 *LT2_TEXT_STYLE*))
            (setq newdata
              (LT2:set-dxf-value newdata 40 *LT2_TEXT_HEIGHT*))
            (setq newdata
              (LT2:set-dxf-value newdata 370 *LT2_LINEWEIGHT*))
            (cond
              ((= tag "ASSETCODE")
                (setq point (list 0.0 *LT2_CODE_TEXT_Y* 0.0)
                      newdata (LT2:set-dxf-value newdata 10 point)
                      newdata (LT2:set-dxf-value newdata 11 point)
                      newdata (LT2:set-dxf-value newdata 72 1)
                      newdata (LT2:set-dxf-value newdata 74 2)))
              ((= tag "ASSETNO")
                (setq point (list 0.0 *LT2_NUMBER_TEXT_Y* 0.0)
                      newdata (LT2:set-dxf-value newdata 10 point)
                      newdata (LT2:set-dxf-value newdata 11 point)
                      newdata (LT2:set-dxf-value newdata 72 1)
                      newdata (LT2:set-dxf-value newdata 74 2)))
            )
            (if (not (entmod newdata)) (setq failed T))
          )
        )
        (setq item (entnext item))
      )
      (entupd btr)
      (not failed)
    )
    nil
  )
)

(defun LT2:block-has-required-attributes (/ btr item data tags required ok tag prefix-found)
  (setq btr (tblobjname "BLOCK" *LT2_BLOCK*)
        tags nil
        required (append '("ASSETCODE" "ASSETNO" "ASSETTAG")
                         (mapcar 'car *LT2_METADATA_FIELDS*))
        ok T
        prefix-found nil)
  (if btr
    (progn
      (setq item (entnext btr))
      (while (and item (/= "ENDBLK" (cdr (assoc 0 (entget item)))))
        (setq data (entget item))
        (cond
          ((= "ATTDEF" (cdr (assoc 0 data)))
            (setq tags (cons (strcase (cdr (assoc 2 data))) tags)))
          ((and (= "TEXT" (cdr (assoc 0 data)))
                (= (strcase (if (assoc 1 data) (cdr (assoc 1 data)) ""))
                   (strcase *LT2_PREFIX*)))
            (setq prefix-found T))
        )
        (setq item (entnext item))
      )
      (foreach tag required
        (if (not (member tag tags)) (setq ok nil))
      )
    )
    (setq ok nil)
  )
  (and ok prefix-found)
)

(defun LT2:ensure-block (/ r ok field style-ready)
  ;; Ensure the text style exists BEFORE opening the entmake BLOCK/ENDBLK
  ;; sequence. entmake can construct only one complex entity at a time.
  (setq style-ready
    (if (tblsearch "BLOCK" *LT2_BLOCK*)
      T
      (LT2:ensure-text-style)))
  (if (not style-ready)
    (setq *LT2_LAST_ERROR*
      (strcat "Could not prepare text style " *LT2_TEXT_STYLE*
              " before creating the V5 block. Confirm that "
              *LT2_FONT_FILE* " is available in AutoCAD's support paths.")))
  (if (and style-ready (not (tblsearch "BLOCK" *LT2_BLOCK*)))
    (progn
      (setq r *LT2_BUBBLE_RADIUS*
            ok T)
      (if
        (not
          (entmake
            (list '(0 . "BLOCK")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  '(100 . "AcDbBlockBegin")
                  (cons 2 *LT2_BLOCK*)
                  '(70 . 2)
                  '(10 0.0 0.0 0.0)
                  (cons 3 *LT2_BLOCK*)
                  '(1 . ""))
          )
        )
        (setq ok nil)
      )
      (if
        (not
          (entmake
            (list '(0 . "CIRCLE")
                  '(100 . "AcDbEntity")
                  '(8 . "0")
                  (cons 370 *LT2_LINEWEIGHT*)
                  '(100 . "AcDbCircle")
                  '(10 0.0 0.0 0.0)
                  (cons 40 r)
                  '(210 0.0 0.0 1.0))
          )
        )
        (setq ok nil)
      )
      ;; Three centered visible rows: fixed LT prefix, asset code, asset number.
      (if (not (LT2:make-block-text *LT2_PREFIX* 0.0 *LT2_TOP_TEXT_Y* *LT2_TEXT_HEIGHT*))
        (setq ok nil)
      )
      (if (not (LT2:make-attdef "ASSETCODE" "Asset code" "TT" 0.0 *LT2_CODE_TEXT_Y* 0))
        (setq ok nil)
      )
      (if (not (LT2:make-attdef "ASSETNO" "Asset number" "001" 0.0 *LT2_NUMBER_TEXT_Y* 0))
        (setq ok nil)
      )
      ;; Full formatted identifier is retained as a hidden export-friendly field.
      (if (not (LT2:make-attdef "ASSETTAG" "Full asset tag" "" 0.0 0.0 1))
        (setq ok nil)
      )
      ;; Seven descriptive values are stored as invisible, editable attributes.
      (foreach field *LT2_METADATA_FIELDS*
        (if (not (LT2:make-attdef
                   (car field)
                   (cdr field)
                   ""
                   0.0
                   0.0
                   1))
          (setq ok nil)
        )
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
        (setq ok nil)
      )
      (if (not ok)
        (setq *LT2_LAST_ERROR* "The V5 bubble block could not be created completely.")
      )
    )
  )
  (cond
    ((not style-ready) nil)
    ((LT2:block-has-required-attributes)
      (if (and (LT2:ensure-text-style)
               (LT2:apply-v5-text-format)
               (LT2:apply-block-definition-lineweight *LT2_BLOCK*))
        T
        (progn
          (if (null *LT2_LAST_ERROR*)
            (setq *LT2_LAST_ERROR*
              "Could not apply ACISOTS text formatting and 0.13 mm lineweight to the V5 block definition."))
          nil)))
    (T
      (setq *LT2_LAST_ERROR*
        (strcat "Block " *LT2_BLOCK*
                " already exists but is missing one or more required attribute definitions. "
                "Do not insert tags with this block; restore the V2.0.1 V5 definition first."))
      nil))
)

(defun LT2:read-attributes (ins / item data tag value result)
  (setq item (entnext ins)
        result nil)
  (while (and item (= "ATTRIB" (cdr (assoc 0 (entget item)))))
    (setq data (entget item)
          tag (strcase (if (assoc 2 data) (cdr (assoc 2 data)) ""))
          value (if (assoc 1 data) (cdr (assoc 1 data)) ""))
    (setq result (cons (cons tag value) result))
    (setq item (entnext item))
  )
  (reverse result)
)

(defun LT2:set-attribute-value (ins tag value / item data current updated)
  (setq item (entnext ins)
        current (strcase tag)
        updated nil)
  (while (and item (= "ATTRIB" (cdr (assoc 0 (entget item)))))
    (setq data (entget item))
    (if (= current (strcase (if (assoc 2 data) (cdr (assoc 2 data)) "")))
      (progn
        (if (assoc 1 data)
          (setq data (subst (cons 1 value) (assoc 1 data) data))
          (setq data (append data (list (cons 1 value))))
        )
        (if (entmod data) (setq updated T))
      )
    )
    (setq item (entnext item))
  )
  (if updated (entupd ins))
  updated
)

(defun LT2:metadata-pairs-from-attrs (attrs / tags result item pair valid)
  ;; Return all seven metadata fields, including deliberate blank values.
  (setq tags '("DESCRIPTION" "LOCATION" "MANUFACTURER" "MODEL" "DNSIZE" "PNRATING" "COMMISSIONING")
        result nil
        valid T)
  (foreach item tags
    (setq pair (assoc item attrs))
    (if pair
      (setq result (append result (list (cons item (cdr pair)))))
      (setq valid nil)
    )
  )
  (if valid result nil)
)

(defun LT2:identity-pairs-from-attrs (attrs / tags result item pair valid)
  ;; Identity is captured so copy-data can verify it never changes.
  (setq tags '("ASSETCODE" "ASSETNO" "ASSETTAG")
        result nil
        valid T)
  (foreach item tags
    (setq pair (assoc item attrs))
    (if pair
      (setq result (append result (list (cons item (cdr pair)))))
      (setq valid nil)
    )
  )
  (if valid result nil)
)

(defun LT2:attribute-pairs-match-p (attrs pairs / item actual ok)
  (setq ok T)
  (foreach item pairs
    (setq actual (assoc (car item) attrs))
    (if (or (null actual) (/= (cdr actual) (cdr item)))
      (setq ok nil)
    )
  )
  ok
)

(defun LT2:write-attribute-pairs (ins pairs / item ok attrs)
  ;; Write and read back every requested attribute before reporting success.
  (setq ok T)
  (foreach item pairs
    (if ok
      (if (not (LT2:set-attribute-value ins (car item) (cdr item)))
        (setq ok nil)
      )
    )
  )
  (if ok
    (progn
      (setq attrs (LT2:read-attributes ins))
      (LT2:attribute-pairs-match-p attrs pairs)
    )
    nil
  )
)

(defun LT2:tag-number (txt code / prefix suffix)
  (setq prefix (strcat *LT2_PREFIX* "-" (strcase code) "-"))
  (if
    (and
      (= (type txt) 'STR)
      (> (strlen txt) (strlen prefix))
      (= (strcase (substr txt 1 (strlen prefix))) prefix)
    )
    (progn
      (setq suffix (substr txt (1+ (strlen prefix))))
      (if
        (and (> (strlen suffix) 0)
             (not (wcmatch suffix "*[~0-9]*")))
        (atoi suffix)
        0
      )
    )
    0
  )
)

(defun LT2:used-numbers-in-drawing (code excluded / ss i en data value used attrs acode anum oldtag n)
  ;; Return all positive numbers currently assigned to this code.
  ;; Text/MTEXT identifiers and attributed INSERTs (including legacy V3) count.
  ;; EXCLUDED is a list of block references being renumbered; their old numbers
  ;; are treated as freed while the new identifiers are calculated.
  (setq used nil)
  (if (setq ss (ssget "_X" '((0 . "TEXT,MTEXT"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              data (entget en)
              value (cdr (assoc 1 data))
              n (LT2:tag-number value code))
        (if (and (> n 0) (not (member n used)))
          (setq used (cons n used))
        )
        (setq i (1+ i))
      )
    )
  )
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i))
        (if (not (member en excluded))
          (progn
            (setq attrs (LT2:read-attributes en)
                  acode (cdr (assoc "ASSETCODE" attrs))
                  anum (cdr (assoc "ASSETNO" attrs))
                  oldtag (cdr (assoc "ASSETTAG" attrs)))
            (if oldtag
              (progn
                (setq n (LT2:tag-number oldtag code))
                (if (and (> n 0) (not (member n used)))
                  (setq used (cons n used))
                )
              )
            )
            (if
              (and
                acode
                anum
                (= (strcase acode) (strcase code))
                (/= anum "")
                (not (wcmatch anum "*[~0-9]*"))
                (> (atoi anum) 0)
                (not (member (atoi anum) used))
              )
              (setq used (cons (atoi anum) used))
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  used
)

(defun LT2:first-free-number (used / number)
  ;; Reuse the lowest available positive number for this drawing/code.
  (setq number 1)
  (while (member number used)
    (setq number (1+ number))
  )
  number
)

(defun LT2:valid-code-p (code / index char codepoint valid)
  (setq index 1
        valid T)
  (while (and valid (<= index (strlen code)))
    (setq char (substr code index 1)
          codepoint (ascii char))
    (if
      (not
        (or
          (and (>= codepoint 65) (<= codepoint 90))
          (and (>= codepoint 48) (<= codepoint 57))
          (= codepoint 95)
          (= codepoint 45)))
      (setq valid nil)
    )
    (setq index (1+ index))
  )
  valid
)

(defun LT2:format-number (number)
  (strcat
    (cond ((< number 10) "00")
          ((< number 100) "0")
          (T ""))
    (itoa number))
)

(defun LT2:make-tag (code number)
  (strcat *LT2_PREFIX* "-" code "-" (LT2:format-number number))
)

(defun LT2:insert-at (pt sx sy rotation code number description / ins data ok)
  ;; ATTREQ=0 inserts all ten attributes from their defaults without prompting.
  ;; Description is filled from the configured code library when a match exists.
  (command "_.-INSERT" *LT2_BLOCK* pt sx sy (angtos rotation 0 8))
  (setq ins (entlast)
        data (if ins (entget ins) nil))
  (if (and data
           (= "INSERT" (cdr (assoc 0 data)))
           (= (strcase *LT2_BLOCK*) (strcase (cdr (assoc 2 data)))))
    (progn
      (setq ok
        (and
          (LT2:set-attribute-value ins "ASSETCODE" code)
          (LT2:set-attribute-value ins "ASSETNO" number)
          (LT2:set-attribute-value ins "ASSETTAG"
            (strcat *LT2_PREFIX* "-" (strcase code) "-" number))
          (LT2:set-attribute-value ins "DESCRIPTION"
            (if (= (type description) 'STR) description ""))))
      (if ok
        (if (LT2:apply-insert-lineweight ins)
          ins
          (progn
            (entdel ins)
            (princ "\nCould not apply the 0.13 mm lineweight to the new asset bubble.")
            nil))
        (progn (entdel ins) nil))
    )
    nil
  )
)

(defun LT2:settings-dict (/ nod entry dict)
  (setq nod (namedobjdict)
        entry (dictsearch nod "LT_ASSET_TAGGER_V2"))
  (if entry
    (setq dict (cdr (assoc -1 entry)))
    (progn
      (setq dict
        (entmakex
          '((0 . "DICTIONARY")
            (100 . "AcDbDictionary")
            (280 . 0)
            (281 . 1))))
      (if dict (dictadd nod "LT_ASSET_TAGGER_V2" dict))
    )
  )
  dict
)

(defun LT2:get-number-setting (key default / dict entry xrec data value)
  (setq dict (LT2:settings-dict))
  (if dict
    (progn
      (setq entry (dictsearch dict key))
      (if entry
        (progn
          (setq xrec (cdr (assoc -1 entry))
                data (entget xrec)
                value (cdr (assoc 40 data)))
          (if (numberp value) value default)
        )
        default
      )
    )
    default
  )
)

(defun LT2:set-number-setting (key value / dict entry oldxrec newxrec removed added check)
  ;; Replace the dictionary-owned XRecord rather than relying on entmod to
  ;; change an existing dictionary entry. Verify the value by reading it back.
  (setq dict (LT2:settings-dict))
  (if (not dict)
    nil
    (progn
      (setq entry (dictsearch dict key)
            newxrec
              (entmakex
                (list '(0 . "XRECORD")
                      '(100 . "AcDbXrecord")
                      '(280 . 1)
                      (cons 40 (+ value 0.0)))))
      (if (not newxrec)
        nil
        (if entry
          (progn
            (setq oldxrec (cdr (assoc -1 entry))
                  removed (dictremove dict key))
            (if removed
              (progn
                (setq added (dictadd dict key newxrec))
                (if added
                  (progn
                    (setq check (LT2:get-number-setting key nil))
                    (if (and (numberp check) (equal check value 1e-8))
                      (progn
                        (entdel removed)
                        T
                      )
                      (progn
                        (dictremove dict key)
                        (dictadd dict key removed)
                        (entdel newxrec)
                        nil
                      )
                    )
                  )
                  (progn
                    ;; Restore the previous record if adding the new one fails.
                    (dictadd dict key removed)
                    (entdel newxrec)
                    nil
                  )
                )
              )
              (progn
                (entdel newxrec)
                nil
              )
            )
          )
          (progn
            (setq added (dictadd dict key newxrec))
            (if added
              (progn
                (setq check (LT2:get-number-setting key nil))
                (if (and (numberp check) (equal check value 1e-8))
                  T
                  (progn
                    (dictremove dict key)
                    (entdel newxrec)
                    nil
                  )
                )
              )
              (progn
                (entdel newxrec)
                nil
              )
            )
          )
        )
      )
    )
  )
)

(defun LT2:get-string-setting (key / dict entry xrec data)
  (setq dict (LT2:settings-dict))
  (if dict
    (progn
      (setq entry (dictsearch dict key))
      (if entry
        (progn
          (setq xrec (cdr (assoc -1 entry))
                data (entget xrec))
          (cdr (assoc 1 data))
        )
        nil
      )
    )
    nil
  )
)

(defun LT2:set-string-setting (key value / dict entry xrec data)
  (setq dict (LT2:settings-dict))
  (if (not dict)
    nil
    (progn
      (setq entry (dictsearch dict key))
      (if entry
        (progn
          (setq xrec (cdr (assoc -1 entry))
                data (entget xrec))
          (if (assoc 1 data)
            (setq data (subst (cons 1 value) (assoc 1 data) data))
            (setq data (append data (list (cons 1 value))))
          )
          (if (entmod data) T nil)
        )
        (progn
          (setq xrec
            (entmakex
              (list '(0 . "XRECORD")
                    '(100 . "AcDbXrecord")
                    '(280 . 1)
                    (cons 1 value))))
          (if (and xrec (dictadd dict key xrec)) T nil)
        )
      )
    )
  )
)

(defun c:TAGSCALE (/ current requested saved)
  (setq current (LT2:get-number-setting "BUBBLE_SCALE_V5" 1.0))
  (princ (strcat "\nCurrent default bubble scale for this drawing: " (rtos current 2 3)))
  (setq requested (getreal "\nNew default bubble scale <Enter keeps current>: "))
  (cond
    ((null requested)
      (princ (strcat "\nDefault bubble scale unchanged at " (rtos current 2 3))))
    ((<= requested 0.0)
      (princ "\nScale must be greater than zero. Run TAGSCALE again."))
    (T
      (setq saved (LT2:set-number-setting "BUBBLE_SCALE_V5" requested))
      (if saved
        (progn
          (setq current (LT2:get-number-setting "BUBBLE_SCALE_V5" 1.0))
          (princ (strcat "\nVerified default bubble scale for new tags: " (rtos current 2 3))))
        (princ "\nScale setting was not saved or failed read-back verification. The previous value was restored where possible.")))
  )
  (princ)
)

(defun c:TAGFORMAT (/ ok result)
  (setq ok
    (and
      (LT2:ensure-text-style)
      (LT2:apply-v5-text-format)
      (LT2:apply-block-definition-lineweight *LT2_BLOCK*)))
  (if ok
    (progn
      (princ "\nV5 block definition updated: ACISOTS, 6 mm text, 10 mm row spacing, 0.13 mm lineweight.")
      (princ "\nSynchronizing existing V5 attribute references...")
      (setq result
        (vl-catch-all-apply
          'vl-cmdf
          (list "_.ATTSYNC" "_Name" *LT2_BLOCK* "_Yes")))
      (if (vl-catch-all-error-p result)
        (princ (strcat
          "\nAutomatic ATTSYNC could not be completed: "
          (vl-catch-all-error-message result)
          "\nRun ATTSYNC, choose Name, and enter LT_ASSET_BUBBLE_V5 manually."))
        (princ "\nATTSYNC command completed. Check a few existing asset bubbles."))
      (command "_.REGENALL")
    )
    (princ
      (strcat "\nTAGFORMAT failed: "
              (if *LT2_LAST_ERROR* *LT2_LAST_ERROR* "Could not update the V5 block definition.")))
  )
  (princ)
)

(defun c:TAGLINEWEIGHT (/ result)
  (setq result (LT2:apply-all-asset-lineweights))
  (command "_.REGENALL")
  (princ (strcat
    "\nTAGLINEWEIGHT complete. Block definitions updated: " (itoa (car result))
    "; block references updated: " (itoa (cadr result))
    "; update failures: " (itoa (caddr result)) "."))
  (princ "\nLineweight is explicitly set to 0.13 mm (DXF group 370 = 13).")
  (princ)
)

(defun c:TAGRESCALE (/ ss factor i en data base count)
  (princ "\nSelect one or more LT asset bubbles to resize: ")
  (setq ss (ssget '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4,LT_ASSET_BUBBLE_V3"))))
  (if ss
    (progn
      (setq factor (getreal "\nRelative scale multiplier (e.g. 1.25 larger, 0.8 smaller): "))
      (cond
        ((null factor) (princ "\nResize cancelled."))
        ((<= factor 0.0) (princ "\nScale multiplier must be greater than zero."))
        (T
          (setq i 0 count 0)
          (while (< i (sslength ss))
            (setq en (ssname ss i)
                  data (entget en)
                  base (cdr (assoc 10 data)))
            (if base
              (progn
                (command "_.SCALE" en "" (trans base en 1) factor)
                (setq count (1+ count))
              )
            )
            (setq i (1+ i))
          )
          (princ (strcat "\nResized " (itoa count) " bubble(s) by factor " (rtos factor 2 3) "."))
        )
      )
    )
    (princ "\nNo LT asset bubbles selected.")
  )
  (princ)
)

(defun c:TAG (/ *error* olderr code bubblescale nextnum tag point ins description
                codepath codelibrary oldlayer oldattreq oldattdia made)
  (setq olderr *error*
        oldlayer (getvar "CLAYER")
        oldattreq (getvar "ATTREQ")
        oldattdia (getvar "ATTDIA"))
  (defun *error* (msg)
    (if oldlayer (setvar "CLAYER" oldlayer))
    (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
    (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nAsset Tagger V2 error: " msg)))
    (princ)
  )

  (setq code (strcase (vl-string-trim " " (getstring T "\nEnter asset code (e.g. TT, IV, PG, HX): "))))
  (cond
    ((= code "")
      (princ "\nNo asset code entered."))
    ((not (LT2:valid-code-p code))
      (princ "\nUse letters, numbers, underscore or hyphen only in the asset code."))
    ((not (LT2:ensure-layer))
      (princ "\nCould not create or access the ASSET-TAGS layer."))
    ((not (LT2:ensure-block))
      (princ (strcat "\n" *LT2_LAST_ERROR*)))
    (T
      (setq codepath (LT2:get-code-library-path)
            codelibrary (if (and codepath (findfile codepath))
                          (LT2:load-code-library codepath)
                          nil)
            description (if codelibrary (LT2:code-description code codelibrary) nil)
            bubblescale (LT2:get-number-setting "BUBBLE_SCALE_V5" 1.0)
            nextnum (LT2:first-free-number (LT2:used-numbers-in-drawing code nil))
            tag (LT2:make-tag code nextnum))
      (cond
        ((null codepath)
          (princ "\nAsset code library not configured. Run TAGCODESETUP to enable automatic descriptions."))
        ((not (findfile codepath))
          (princ "\nConfigured asset code library file is missing. Run TAGCODESETUP to select it again."))
        ((null codelibrary)
          (princ "\nNo valid rows found in the asset code library. Description will be blank."))
        ((null description)
          (princ (strcat "\nCode " code " is not in the library. Description will be blank.")))
        (T
          (princ (strcat "\nDescription from library: " description))))
      (setq point (getpoint (strcat "\nInsertion point for " tag ": ")))
      (if point
        (progn
          (setvar "ATTREQ" 0)
          (setvar "ATTDIA" 0)
          (setvar "CLAYER" *LT2_LAYER*)
          (setq ins (LT2:insert-at point bubblescale bubblescale 0.0 code (LT2:format-number nextnum) description))
          (if ins
            (progn
              (setq made T)
              (princ (strcat "\nCreated: " tag))
              (princ "\nSelect the bubble and enter its descriptive values in the Properties palette.")
              (princ "\nNo Excel workbook was opened or modified."))
            (princ "\nBlock insertion failed. No asset tag was created."))
        )
        (princ "\nInsertion cancelled. No tag was created."))
    )
  )
  (if oldlayer (setvar "CLAYER" oldlayer))
  (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
  (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
  (if olderr (setq *error* olderr))
  (princ)
)

(defun LT2:parse-csv-line (line / index length char field fields quoted)
  ;; Parse one RFC-style CSV record, including quoted commas and doubled quotes.
  ;; The legacy asset register stores one record per line.
  (setq index 1
        length (strlen line)
        field ""
        fields nil
        quoted nil)
  (while (<= index length)
    (setq char (substr line index 1))
    (cond
      ((= char "\"")
        (if (and quoted
                 (< index length)
                 (= (substr line (1+ index) 1) "\""))
          (progn
            (setq field (strcat field "\"")
                  index (+ index 2)))
          (progn
            (setq quoted (not quoted)
                  index (1+ index))))
      )
      ((and (= char ",") (not quoted))
        (setq fields (append fields (list field))
              field ""
              index (1+ index)))
      (T
        (setq field (strcat field char)
              index (1+ index)))
    )
  )
  (append fields (list field))
)

(defun LT2:load-register-csv (path / fp line fields handle rows)
  ;; Legacy register schema: Description..Commissioning in D:J and
  ;; the original V3 block handle in column L (12th CSV field).
  (setq fp (open path "r")
        rows nil)
  (if (not fp)
    nil
    (progn
      (read-line fp) ; header row
      (while (setq line (read-line fp))
        (setq fields (LT2:parse-csv-line line))
        (if (> (length fields) 11)
          (progn
            (setq handle (strcase (vl-string-trim " " (nth 11 fields))))
            (if (and (/= handle "") (not (assoc handle rows)))
              (setq rows
                (cons
                  (cons handle
                    (list
                      (nth 3 fields)
                      (nth 4 fields)
                      (nth 5 fields)
                      (nth 6 fields)
                      (nth 7 fields)
                      (nth 8 fields)
                      (nth 9 fields)))
                  rows))
            )
          )
        )
      )
      (close fp)
      (reverse rows)
    )
  )
)

(defun LT2:load-code-library (path / fp line fields code description rows duplicates)
  ;; Two-column CSV: Code,Description. Read fresh each time so external edits
  ;; are immediately available to the next TAG or TAGSYNC command.
  ;; Duplicate codes are ignored after the first valid occurrence.
  (setq fp
          (vl-catch-all-apply 'open (list path "r" "utf8"))
        rows nil
        duplicates 0)
  ;; AutoCAD 2021+ supports the explicit UTF-8 encoding argument. Fall back
  ;; to legacy MBCS open on older AutoLISP engines; ASCII code libraries work there.
  (if (vl-catch-all-error-p fp)
    (setq fp (open path "r"))
  )
  (if (not fp)
    nil
    (progn
      (read-line fp) ; header row
      (while (setq line (read-line fp))
        (setq fields (LT2:parse-csv-line line))
        (if (>= (length fields) 2)
          (progn
            (setq code (strcase (vl-string-trim " " (nth 0 fields)))
                  description (vl-string-trim " " (nth 1 fields)))
            (if (and (/= code "")
                     (/= description "")
                     (LT2:valid-code-p code))
              (if (assoc code rows)
                (setq duplicates (1+ duplicates))
                (setq rows (cons (cons code description) rows))
              )
            )
          )
        )
      )
      (close fp)
      (setq *LT2_CODE_LIBRARY_DUPLICATES* duplicates)
      (reverse rows)
    )
  )
)

(defun LT2:get-code-library-path ()
  (LT2:get-string-setting "CODE_LIBRARY_CSV")
)

(defun LT2:code-description (code rows)
  (cdr (assoc (strcase code) rows))
)

(defun c:TAGCODESETUP (/ current path entries saved)
  (setq current (LT2:get-code-library-path))
  (setq path
    (getfiled
      "Select Asset Code Library CSV"
      (if current current "AssetCodeLibrary.csv")
      "csv"
      0))
  (cond
    ((null path)
      (princ "\nAsset code library selection cancelled."))
    ((not (findfile path))
      (princ "\nThe selected asset code library file does not exist."))
    (T
      (setq entries (LT2:load-code-library path))
      (if (null entries)
        (princ "\nNo valid code/description rows were found. Expected columns: Code,Description.")
        (progn
          (setq saved (LT2:set-string-setting "CODE_LIBRARY_CSV" path))
          (if saved
            (progn
              (princ (strcat "\nAsset code library saved in this DWG: " path))
              (princ (strcat "\nValid code descriptions loaded: " (itoa (length entries))))
              (if (> *LT2_CODE_LIBRARY_DUPLICATES* 0)
                (princ (strcat "\nDuplicate codes ignored (first row used): "
                               (itoa *LT2_CODE_LIBRARY_DUPLICATES*))))
            )
            (princ "\nCould not save the asset code library path in this DWG.")
          )
        )
      )
    )
  )
  (princ)
)

(defun c:TAGSYNC (/ path rows ss answer i en attrs code description updated missing failed)
  ;; Explicitly refresh DESCRIPTION on selected V4/V5 bubbles only.
  ;; No other attributes are changed, and the user confirms before writing.
  (setq path (LT2:get-code-library-path))
  (cond
    ((or (null path) (not (findfile path)))
      (princ "\nNo valid code library is configured. Run TAGCODESETUP first."))
    ((null (setq rows (LT2:load-code-library path)))
      (princ "\nThe configured code library has no valid rows. Check its Code,Description columns."))
    ((not (setq ss (ssget '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4")))))
      (princ "\nNo V4/V5 asset bubbles selected."))
    (T
      (princ "\nTAGSYNC will overwrite DESCRIPTION only for selected bubbles whose code is in the CSV.")
      (initget "Yes No")
      (setq answer (getkword "\nContinue? [Yes/No] <No>: "))
      (if (= answer "Yes")
        (progn
          (setq i 0 updated 0 missing 0 failed 0)
          (while (< i (sslength ss))
            (setq en (ssname ss i)
                  attrs (LT2:read-attributes en)
                  code (cdr (assoc "ASSETCODE" attrs))
                  description (if code (LT2:code-description code rows) nil))
            (cond
              ((null description)
                (setq missing (1+ missing)))
              ((LT2:set-attribute-value en "DESCRIPTION" description)
                (setq updated (1+ updated)))
              (T
                (setq failed (1+ failed)))
            )
            (setq i (1+ i))
          )
          (princ (strcat "\nDescriptions updated: " (itoa updated)))
          (princ (strcat "\nCodes missing from library: " (itoa missing)))
          (princ (strcat "\nAttribute update failures: " (itoa failed)))
        )
        (princ "\nTAGSYNC cancelled. No attributes were changed.")
      )
    )
  )
  (princ)
)

(defun LT2:world-ucs-p ()
  ;; TAGUPGRADE inserts replacement blocks using the active UCS. Require WCS
  ;; so stored WCS/OCS coordinates and rotations are not silently reinterpreted.
  (and
    (equal (getvar "UCSORG") '(0.0 0.0 0.0) 1e-8)
    (equal (getvar "UCSXDIR") '(1.0 0.0 0.0) 1e-8)
    (equal (getvar "UCSYDIR") '(0.0 1.0 0.0) 1e-8)
  )
)

(defun LT2:get-insert-point-wcs (ins / obj result raw value)
  ;; ActiveX BlockReference.InsertionPoint returns a three-element WCS point.
  (setq obj (vlax-ename->vla-object ins)
        result (vl-catch-all-apply 'vla-get-InsertionPoint (list obj)))
  (if (vl-catch-all-error-p result)
    nil
    (progn
      (setq raw (vl-catch-all-apply 'vlax-variant-value (list result)))
      (if (vl-catch-all-error-p raw)
        nil
        (progn
          (setq value
            (if (= (type raw) 'SAFEARRAY)
              (vl-catch-all-apply 'vlax-safearray->list (list raw))
              raw))
          (if (and (not (vl-catch-all-error-p value))
                   (listp value)
                   (= (length value) 3)
                   (numberp (car value))
                   (numberp (cadr value))
                   (numberp (caddr value)))
            value
            nil)
        )
      )
    )
  )
)

(defun LT2:set-insert-point-wcs (ins target-wcs / obj set-result actual-wcs)
  ;; InsertionPoint is a writable WCS property on an ActiveX BlockReference.
  ;; This avoids the interactive MOVE command and its UCS point-picking path.
  (setq obj (vlax-ename->vla-object ins)
        set-result
          (vl-catch-all-apply
            'vla-put-InsertionPoint
            (list obj (vlax-3d-point target-wcs))))
  (if (vl-catch-all-error-p set-result)
    (progn
      (princ (strcat "\nCould not set replacement WCS insertion point: "
                     (vl-catch-all-error-message set-result)))
      nil)
    (progn
      (setq actual-wcs (LT2:get-insert-point-wcs ins))
      (if (and actual-wcs (< (distance target-wcs actual-wcs) 1e-6))
        T
        (progn
          (princ
            (strcat "\nWCS insertion-point verification failed. Residual distance: "
                    (if actual-wcs
                      (strcat (rtos (distance target-wcs actual-wcs) 2 6) " drawing units.")
                      "could not read the replacement point.")))
          nil)
      )
    )
  )
)

(defun LT2:upgrade-one (ins csvrows / data attrs code number point point-wcs sx sy sz rot normal newins handle details tags idx details-ok blockname from-v4 position-ok position-failed)
  (setq data (entget ins)
        attrs (LT2:read-attributes ins)
        blockname (strcase (cdr (assoc 2 data)))
        from-v4 (= blockname "LT_ASSET_BUBBLE_V4")
        code (cdr (assoc "ASSETCODE" attrs))
        number (cdr (assoc "ASSETNO" attrs))
        handle (strcase (if (assoc 5 data) (cdr (assoc 5 data)) ""))
        ;; Read the original reference insertion point directly in WCS.
        point-wcs (LT2:get-insert-point-wcs ins)
        point (if point-wcs (trans point-wcs 0 1) nil)
        sx (if (assoc 41 data) (cdr (assoc 41 data)) 1.0)
        sy (if (assoc 42 data) (cdr (assoc 42 data)) 1.0)
        sz (if (assoc 43 data) (cdr (assoc 43 data)) 1.0)
        rot (if (assoc 50 data) (cdr (assoc 50 data)) 0.0)
        normal (if (assoc 210 data) (cdr (assoc 210 data)) '(0.0 0.0 1.0))
        details
          (if from-v4
            (list
              (cdr (assoc "DESCRIPTION" attrs))
              (cdr (assoc "LOCATION" attrs))
              (cdr (assoc "MANUFACTURER" attrs))
              (cdr (assoc "MODEL" attrs))
              (cdr (assoc "DNSIZE" attrs))
              (cdr (assoc "PNRATING" attrs))
              (cdr (assoc "COMMISSIONING" attrs)))
            (if csvrows (cdr (assoc handle csvrows)) nil)))
  (cond
    ((or (null code) (null number) (= code "") (= number ""))
      (princ "\nSkipped a legacy bubble because ASSETCODE or ASSETNO is missing.")
      nil)
    ((null point-wcs)
      (princ "\nSkipped a bubble because its WCS insertion point could not be read.")
      nil)
    ((not (LT2:world-ucs-p))
      (princ "\nSkipped a bubble because the current UCS is not World. Set UCS to World and run TAGUPGRADE again.")
      nil)
    ((or (not (equal normal '(0.0 0.0 1.0) 1e-8))
         (<= sx 0.0)
         (<= sy 0.0)
         (<= sz 0.0)
         (not (equal sx sy 1e-8))
         (not (equal sx sz 1e-8)))
      (princ "\nSkipped a bubble with a non-world normal, non-positive scale or non-uniform scale.")
      nil)
    (T
      ;; Use 1:1 so the V5 base radius yields a 30-unit diameter.
      (setq newins
        (LT2:insert-at point 1.0 1.0 rot (strcase code) number nil))
      (if newins
        (progn
          ;; Set/read back the new block's WCS InsertionPoint directly.
          (setq position-ok (LT2:set-insert-point-wcs newins point-wcs))
          (if (not position-ok)
            (progn
              (entdel newins)
              (setq newins nil
                    position-failed T)
              (princ "\nReplacement discarded; original bubble retained.")
            )
          )
        )
      )
      (if newins
        (progn
          (setq details-ok T)
          (if details
            (progn
              (setq tags '("DESCRIPTION" "LOCATION" "MANUFACTURER" "MODEL" "DNSIZE" "PNRATING" "COMMISSIONING")
                    idx 0)
              (while (< idx 7)
                (if (not (LT2:set-attribute-value
                           newins
                           (nth idx tags)
                           (if (nth idx details) (nth idx details) "")))
                  (setq details-ok nil))
                (setq idx (1+ idx))
              )
            )
          )
          (if details-ok
            (progn
              (cond
                (from-v4
                  (setq *LT2_UPGRADE_PRESERVED* (1+ *LT2_UPGRADE_PRESERVED*)))
                (details
                  (setq *LT2_UPGRADE_IMPORTED* (1+ *LT2_UPGRADE_IMPORTED*)))
                ((and csvrows (not from-v4))
                  (setq *LT2_UPGRADE_NO_MATCH* (1+ *LT2_UPGRADE_NO_MATCH*)))
              )
              (entdel ins)
              T)
            (progn
              (entdel newins)
              (princ "\nCould not populate the V5 properties; original bubble retained.")
              nil)))
        (progn
          (if (not position-failed)
            (princ "\nCould not create the replacement V5 bubble; original retained."))
          nil)))
  )
)

(defun c:TAGCOPYDATA (/ *error* olderr filter source-ss source source-attrs source-meta source-id source-tag
                       dest-ss i en attrs old-meta old-id targets invalid source-skipped item answer
                       touched updated failed rollback-failed rollback-result write-result new-attrs)
  ;; Copy only descriptive metadata. Never copy ASSETCODE, ASSETNO or ASSETTAG.
  (setq olderr *error*
        filter '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4"))
        touched nil)
  (defun *error* (msg)
    (if touched
      (progn
        (setq rollback-failed 0)
        (foreach item touched
          (setq rollback-result
            (vl-catch-all-apply
              'LT2:write-attribute-pairs
              (list (car item) (cadr item))))
          (if (or (vl-catch-all-error-p rollback-result)
                  (not rollback-result))
            (setq rollback-failed (1+ rollback-failed))
          )
        )
        (if (> rollback-failed 0)
          (princ (strcat "\nTAGCOPYDATA error recovery: rollback failures = "
                         (itoa rollback-failed) ". Inspect the affected bubbles."))
          (princ "\nTAGCOPYDATA error recovery: original destination metadata restored.")
        )
      )
    )
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nTAGCOPYDATA error: " msg))
    )
    (princ)
  )

  (princ "\nSelect ONE source V4/V5 asset bubble: ")
  (setq source-ss (ssget "_:S" filter))
  (cond
    ((null source-ss)
      (princ "\nNo source asset bubble selected. Nothing changed.")
    )
    (T
      (setq source (ssname source-ss 0)
            source-attrs (LT2:read-attributes source)
            source-meta (LT2:metadata-pairs-from-attrs source-attrs)
            source-id (LT2:identity-pairs-from-attrs source-attrs)
            source-tag (cdr (assoc "ASSETTAG" source-attrs)))
      (cond
        ((or (null source-meta) (null source-id))
          (princ "\nThe source bubble is missing one or more required attributes. Nothing changed.")
        )
        (T
          (princ
            (strcat "\nSource: "
                    (if (and source-tag (/= source-tag "")) source-tag
                      (strcat (cdr (assoc "ASSETCODE" source-attrs)) "-"
                              (cdr (assoc "ASSETNO" source-attrs))))))
          (princ "\nMetadata to copy:")
          (foreach item source-meta
            (princ (strcat "\n  " (car item) " = "
                           (if (= (cdr item) "") "<blank>" (cdr item))))
          )
          (princ "\nSelect one or more destination V4/V5 bubbles: ")
          (setq dest-ss (ssget filter)
                i 0
                targets nil
                invalid nil
                source-skipped 0)
          (if (null dest-ss)
            (princ "\nNo destination bubbles selected. Nothing changed.")
            (progn
              (while (< i (sslength dest-ss))
                (setq en (ssname dest-ss i))
                (if (eq en source)
                  (setq source-skipped (1+ source-skipped))
                  (progn
                    (setq attrs (LT2:read-attributes en)
                          old-meta (LT2:metadata-pairs-from-attrs attrs)
                          old-id (LT2:identity-pairs-from-attrs attrs))
                    (if (and old-meta old-id)
                      (setq targets
                        (append targets (list (list en old-meta old-id))))
                      (setq invalid (cons en invalid))
                    )
                  )
                )
                (setq i (1+ i))
              )
              (cond
                (invalid
                  (princ (strcat "\n" (itoa (length invalid))
                                 " destination bubble(s) are missing required attributes."))
                  (princ "\nNo changes were made. Select only valid V4/V5 asset bubbles.")
                )
                ((null targets)
                  (princ "\nNo valid destination bubbles remain after excluding the source. Nothing changed.")
                )
                (T
                  (princ (strcat "\nDestination bubbles: " (itoa (length targets))))
                  (if (> source-skipped 0)
                    (princ "\nThe source bubble was excluded from the destination list.")
                  )
                  (princ "\nOnly the seven descriptive fields will be overwritten.")
                  (princ "\nEach destination keeps its own ASSETCODE, ASSETNO and ASSETTAG.")
                  (initget "Yes No")
                  (setq answer
                    (getkword "\nCopy source metadata to all destinations? [Yes/No] <No>: "))
                  (if (= answer "Yes")
                    (progn
                      (setq touched nil
                            updated 0
                            failed nil)
                      (foreach item targets
                        (if (not failed)
                          (progn
                            ;; Record originals before the first write so rollback
                            ;; includes a destination partially changed on failure.
                            (setq touched
                              (cons (list (car item) (cadr item)) touched))
                            (setq write-result
                              (vl-catch-all-apply
                                'LT2:write-attribute-pairs
                                (list (car item) source-meta)))
                            (setq new-attrs (LT2:read-attributes (car item)))
                            (if (or (vl-catch-all-error-p write-result)
                                    (not write-result)
                                    (not (LT2:attribute-pairs-match-p new-attrs source-meta))
                                    (not (LT2:attribute-pairs-match-p new-attrs (caddr item))))
                              (setq failed T)
                              (setq updated (1+ updated))
                            )
                          )
                        )
                      )
                      (if failed
                        (progn
                          (setq rollback-failed 0)
                          (foreach item touched
                            (setq rollback-result
                              (vl-catch-all-apply
                                'LT2:write-attribute-pairs
                                (list (car item) (cadr item))))
                            (if (or (vl-catch-all-error-p rollback-result)
                                    (not rollback-result))
                              (setq rollback-failed (1+ rollback-failed))
                            )
                          )
                          (setq touched nil)
                          (princ "\nA metadata update or verification failed. Rollback was attempted for every destination.")
                          (if (= rollback-failed 0)
                            (princ "\nAll destination metadata values were restored.")
                            (princ (strcat "\nRollback failures: " (itoa rollback-failed)
                                           ". Inspect the drawing before continuing."))
                          )
                        )
                        (progn
                          (setq touched nil)
                          (princ (strcat "\nSuccessfully copied metadata to "
                                         (itoa updated) " destination bubble(s)."))
                          (princ "\nASSETCODE, ASSETNO and ASSETTAG were preserved on every destination.")
                          (princ "\nRun TAGCHECK if you want to inspect the drawing.")
                        )
                      )
                    )
                    (princ "\nCopy cancelled. No attributes were changed.")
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

(defun LT2:normalize-import-header (value / textValue index char code result)
  ;; Ignore spaces, punctuation and a UTF-8 BOM when identifying column names.
  (setq textValue (strcase (vl-string-trim " " value))
        index 1
        result "")
  (while (<= index (strlen textValue))
    (setq char (substr textValue index 1)
          code (ascii char))
    (if (or (and (>= code 48) (<= code 57))
            (and (>= code 65) (<= code 90)))
      (setq result (strcat result char))
    )
    (setq index (1+ index))
  )
  result
)

(defun LT2:import-header-match-p (header aliases / normalized alias aliasLength matched)
  (setq normalized (LT2:normalize-import-header header)
        matched nil)
  (foreach alias aliases
    (setq aliasLength (strlen alias))
    (if (and (>= (strlen normalized) aliasLength)
             (= (substr normalized
                        (1+ (- (strlen normalized) aliasLength))
                        aliasLength)
                alias))
      (setq matched T)
    )
  )
  matched
)

(defun LT2:find-import-header-index (headers aliases / index found)
  (setq index 0
        found nil)
  (while (and (< index (length headers)) (null found))
    (if (LT2:import-header-match-p (nth index headers) aliases)
      (setq found index)
    )
    (setq index (1+ index))
  )
  found
)

(defun LT2:load-tag-import-csv (path / fp openResult line headers tagIndex fieldSpecs fieldMap
                                    maxIndex fields tagValue tagKey seen rows duplicates
                                    invalid total rowNumber pairs item colIndex)
  ;; Imports one CSV record per physical line. Quoted commas/quotes use the shared parser.
  ;; A present metadata column is authoritative: an empty cell intentionally clears that field.
  (setq *LT2_IMPORT_ERROR* nil
        openResult (vl-catch-all-apply 'open (list path "r" "utf8")))
  (if (vl-catch-all-error-p openResult)
    (setq fp (open path "r"))
    (setq fp openResult)
  )
  (if (not fp)
    (progn
      (setq *LT2_IMPORT_ERROR* "Could not open the selected CSV file.")
      nil
    )
    (progn
      (setq line (read-line fp)
            headers (if line (LT2:parse-csv-line line) nil)
            tagIndex (if headers
                       (LT2:find-import-header-index
                         headers
                         '("ASSETTAG" "FULLASSETTAG" "FULLTAG" "ASSETIDENTIFIER" "ASSETID" "TAG"))
                       nil)
            fieldSpecs
              '(
                ("DESCRIPTION" "DESCRIPTION")
                ("LOCATION" "LOCATION" "LOCATIONPHXSKID" "PHXSKID")
                ("MANUFACTURER" "MANUFACTURER" "MFR")
                ("MODEL" "MODEL")
                ("DNSIZE" "DNSIZE" "NOMINALSIZE" "DIAMETRALNOMINALSIZE")
                ("PNRATING" "PNRATING" "PRESSURERATING" "PN")
                ("COMMISSIONING" "COMMISSIONING" "COMMISSIONINGDATE"
                                 "DATEOFCOMMISSIONING" "DATECOMMISSIONED")
               )
            fieldMap nil
            rows nil
            duplicates nil
            seen nil
            invalid 0
            total 0
            rowNumber 1
            maxIndex (if tagIndex tagIndex -1))
      (foreach item fieldSpecs
        (setq colIndex
          (LT2:find-import-header-index
            headers
            (cdr item)))
        (if colIndex
          (progn
            (setq fieldMap (append fieldMap (list (cons (car item) colIndex))))
            (if (> colIndex maxIndex)
              (setq maxIndex colIndex)
            )
          )
        )
      )
      (cond
        ((null headers)
          (setq *LT2_IMPORT_ERROR* "The CSV file is empty or has no header row."))
        ((null tagIndex)
          (setq *LT2_IMPORT_ERROR*
            "Required ASSETTAG column not found. Include ASSETTAG or Full Asset Tag in the CSV header."))
        ((null fieldMap)
          (setq *LT2_IMPORT_ERROR*
            "No supported metadata columns found. Expected Description, Location, Manufacturer, Model, DN Size, PN Rating or Commissioning."))
        (T
          (while (setq line (read-line fp))
            (setq rowNumber (1+ rowNumber))
            (if (/= (vl-string-trim " " line) "")
              (progn
                (setq total (1+ total)
                      fields (LT2:parse-csv-line line))
                (if (<= (length fields) maxIndex)
                  (setq invalid (1+ invalid))
                  (progn
                    (setq tagValue (vl-string-trim " " (nth tagIndex fields))
                          tagKey (strcase tagValue)
                          pairs nil)
                    (if (= tagKey "")
                      (setq invalid (1+ invalid))
                      (progn
                        (foreach item fieldMap
                          (setq pairs
                            (append pairs
                              (list
                                (cons (car item)
                                  (vl-string-trim " " (nth (cdr item) fields))))))
                        )
                        (if (assoc tagKey seen)
                          (if (not (member tagKey duplicates))
                            (setq duplicates (cons tagKey duplicates))
                          )
                          (progn
                            (setq seen (cons (cons tagKey T) seen))
                            (setq rows
                              (append rows
                                (list (list tagKey tagValue pairs rowNumber))))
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
      (close fp)
      (if *LT2_IMPORT_ERROR*
        nil
        (list rows duplicates invalid total fieldMap)
      )
    )
  )
)

(defun LT2:build-import-drawing-map (/ ss index ins attrs tagValue tagKey found result)
  ;; Scan all model/layout block references in the drawing; do not silently
  ;; choose between multiple bubbles carrying the same full asset tag.
  (setq result nil
        ss (ssget "_X"
             '((0 . "INSERT")
               (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4")))
        index 0)
  (if ss
    (while (< index (sslength ss))
      (setq ins (ssname ss index)
            attrs (LT2:read-attributes ins)
            tagValue (cdr (assoc "ASSETTAG" attrs)))
      (if (and tagValue (/= (vl-string-trim " " tagValue) ""))
        (progn
          (setq tagKey (strcase (vl-string-trim " " tagValue))
                found (assoc tagKey result))
          (if found
            (setq result
              (subst (cons tagKey (append (cdr found) (list ins)))
                     found result))
            (setq result (cons (cons tagKey (list ins)) result))
          )
        )
      )
      (setq index (1+ index))
    )
  )
  result
)

(defun LT2:changed-import-pairs (oldPairs newPairs / item old result)
  (setq result nil)
  (foreach item newPairs
    (setq old (assoc (car item) oldPairs))
    (if (or (null old) (/= (cdr old) (cdr item)))
      (setq result (append result (list item)))
    )
  )
  result
)

(defun LT2:rollback-import-plans (touched / item result failures)
  (setq failures 0)
  (foreach item touched
    (setq result
      (vl-catch-all-apply
        'LT2:write-attribute-pairs
        (list (car item) (cadr item))))
    (if (or (vl-catch-all-error-p result) (not result))
      (setq failures (1+ failures))
    )
  )
  failures
)

(defun c:TAGIMPORT (/ *error* olderr path defaultPath loaded rows csvDuplicates invalidRows totalRows
                      fieldMap drawingMap item mapEntry entities en attrs oldMeta identity
                      newPairs changedPairs plans unmatched duplicateDrawing duplicateCsv
                      invalidDest unchanged previewIndex answer touched updated failed
                      rollbackFailures writeResult currentAttrs importRow previewPair previewOldValue)
  ;; Excel Data Extraction is export-only. This command imports a reviewed CSV snapshot
  ;; back into existing V4/V5 block references, keyed by ASSETTAG.
  (setq olderr *error*
        touched nil
        defaultPath
          (strcat (getvar "DWGPREFIX")
                  (vl-filename-base (getvar "DWGNAME"))
                  "_AssetRegister.csv"))
  (defun *error* (msg)
    (if touched
      (progn
        (setq rollbackFailures (LT2:rollback-import-plans touched))
        (if (= rollbackFailures 0)
          (princ "\nTAGIMPORT error recovery: original destination metadata restored.")
          (princ (strcat "\nTAGIMPORT error recovery: rollback failures = "
                         (itoa rollbackFailures) ". Inspect affected bubbles."))
        )
      )
    )
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nTAGIMPORT error: " msg))
    )
    (princ)
  )

  (setq path
    (getfiled "Select edited Asset Register CSV (CSV UTF-8)"
              defaultPath "csv" 0))
  (cond
    ((null path)
      (princ "\nTAGIMPORT cancelled. No attributes were changed."))
    (T
      (setq loaded (LT2:load-tag-import-csv path))
      (if (null loaded)
        (princ (strcat "\nTAGIMPORT: " *LT2_IMPORT_ERROR*))
        (progn
          (setq rows (nth 0 loaded)
                csvDuplicates (nth 1 loaded)
                invalidRows (nth 2 loaded)
                totalRows (nth 3 loaded)
                fieldMap (nth 4 loaded)
                drawingMap (LT2:build-import-drawing-map)
                plans nil
                unmatched 0
                duplicateDrawing 0
                duplicateCsv 0
                invalidDest 0
                unchanged 0)
          (foreach item rows
            (setq mapEntry (assoc (car item) drawingMap))
            (cond
              ((member (car item) csvDuplicates)
                (setq duplicateCsv (1+ duplicateCsv)))
              ((null mapEntry)
                (setq unmatched (1+ unmatched)))
              ((/= (length (cdr mapEntry)) 1)
                (setq duplicateDrawing (1+ duplicateDrawing)))
              (T
                (setq en (car (cdr mapEntry))
                      attrs (LT2:read-attributes en)
                      oldMeta (LT2:metadata-pairs-from-attrs attrs)
                      identity (LT2:identity-pairs-from-attrs attrs)
                      newPairs (nth 2 item))
                (if (or (null oldMeta) (null identity))
                  (setq invalidDest (1+ invalidDest))
                  (progn
                    (setq changedPairs (LT2:changed-import-pairs oldMeta newPairs))
                    (if changedPairs
                      (setq plans
                        (append plans
                          (list (list en oldMeta identity changedPairs (cadr item)))))
                      (setq unchanged (1+ unchanged))
                    )
                  )
                )
              )
            )
          )
          (princ (strcat "\nTAGIMPORT preview for: " path))
          (princ (strcat "\nCSV data rows: " (itoa totalRows)))
          (princ (strcat "\nRows to update: " (itoa (length plans))))
          (princ (strcat "\nAlready up to date: " (itoa unchanged)))
          (princ (strcat "\nASSETTAG not found in drawing: " (itoa unmatched)))
          (princ (strcat "\nDuplicate ASSETTAG rows in CSV (all skipped): " (itoa duplicateCsv)))
          (princ (strcat "\nDuplicate ASSETTAGs in drawing (ambiguous, skipped): " (itoa duplicateDrawing)))
          (princ (strcat "\nInvalid CSV rows: " (itoa invalidRows)))
          (princ (strcat "\nDestination blocks missing required attributes: " (itoa invalidDest)))
          (princ "\nOnly columns present in the CSV will be imported; blank cells in those columns will clear the matching attribute.")
          (princ "\nASSETCODE, ASSETNO and ASSETTAG will never be changed.")
          (if plans
            (progn
              (princ "\nPreview (first 10 assets, with changed values):")
              (setq previewIndex 0)
              (foreach item plans
                (if (< previewIndex 10)
                  (progn
                    (princ (strcat "\n  " (nth 4 item)))
                    (foreach previewPair (nth 3 item)
                      (setq previewOldValue (cdr (assoc (car previewPair) (cadr item))))
                      (princ
                        (strcat "\n    " (car previewPair) ": "
                                (if (= previewOldValue "") "<blank>" previewOldValue)
                                " -> "
                                (if (= (cdr previewPair) "") "<blank>" (cdr previewPair))))
                    )
                    (setq previewIndex (1+ previewIndex))
                  )
                )
              )
              (if (> (length plans) 10)
                (princ (strcat "\n  ... and " (itoa (- (length plans) 10)) " more asset(s)."))
              )
              (princ "\nSave a backup before confirming a large import.")
              (initget "Yes No")
              (setq answer
                (getkword "\nApply these CSV changes to the matching bubbles? [Yes/No] <No>: "))
              (if (= answer "Yes")
                (progn
                  (setq touched nil
                        updated 0
                        failed nil)
                  (foreach item plans
                    (if (not failed)
                      (progn
                        ;; Store all seven previous descriptive values for rollback.
                        (setq touched (cons (list (car item) (cadr item)) touched))
                        (setq writeResult
                          (vl-catch-all-apply
                            'LT2:write-attribute-pairs
                            (list (car item) (nth 3 item))))
                        (setq currentAttrs (LT2:read-attributes (car item)))
                        (if (or (vl-catch-all-error-p writeResult)
                                (not writeResult)
                                (not
                                  (LT2:attribute-pairs-match-p
                                    currentAttrs (nth 3 item)))
                                (not
                                  (LT2:attribute-pairs-match-p
                                    currentAttrs (nth 2 item))))
                          (setq failed T)
                          (setq updated (1+ updated))
                        )
                      )
                    )
                  )
                  (if failed
                    (progn
                      (setq rollbackFailures (LT2:rollback-import-plans touched)
                            touched nil)
                      (princ "\nAn attribute update or verification failed. Rollback was attempted for all touched bubbles.")
                      (if (= rollbackFailures 0)
                        (princ "\nAll original metadata values were restored.")
                        (princ (strcat "\nRollback failures: " (itoa rollbackFailures)
                                       ". Inspect the drawing before continuing."))
                      )
                    )
                    (progn
                      (setq touched nil)
                      (princ (strcat "\nTAGIMPORT completed. Bubbles updated: "
                                     (itoa updated) "."))
                      (princ "\nASSETCODE, ASSETNO and ASSETTAG were preserved.")
                      (princ "\nSave the DWG to keep the imported attributes.")
                    )
                  )
                )
                (princ "\nImport cancelled. No attributes were changed.")
              )
            )
            (princ "\nNo safe, changed records were found to import. The drawing was not modified.")
          )
        )
      )
    )
  )
  (if olderr (setq *error* olderr))
  (princ)
)

(defun c:TAGUPGRADE (/ *error* olderr ss answer oldlayer oldattreq oldattdia i en data upgraded skipped csvpath csvrows defaultcsv has-v3 scanidx preserved *LT2_UPGRADE_IMPORTED* *LT2_UPGRADE_NO_MATCH* *LT2_UPGRADE_PRESERVED*)
  (setq olderr *error*
        oldlayer (getvar "CLAYER")
        oldattreq (getvar "ATTREQ")
        oldattdia (getvar "ATTDIA"))
  (defun *error* (msg)
    (if oldlayer (setvar "CLAYER" oldlayer))
    (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
    (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nTAGUPGRADE error: " msg)))
    (princ)
  )
  (setq ss (ssget
    (list '(0 . "INSERT")
          '(2 . "LT_ASSET_BUBBLE_V4,LT_ASSET_BUBBLE_V3")
          (cons 410 (getvar "CTAB")))))
  (if (not ss)
    (princ "\nNo V3/V4 LT asset bubbles selected on the current layout.")
    (progn
      (setq has-v3 nil scanidx 0)
      (while (< scanidx (sslength ss))
        (setq en (ssname ss scanidx)
              data (entget en))
        (if (= (strcase (cdr (assoc 2 data))) "LT_ASSET_BUBBLE_V3")
          (setq has-v3 T))
        (setq scanidx (1+ scanidx))
      )
      (princ "\nThis converts selected V3/V4 bubbles to the new V5 layout: LT / CODE / NUMBER.")
      (princ "\nEvery replacement is normalized to 30 drawing units diameter at 1:1 scale (30 mm when the DWG is in millimetres).")
      (if has-v3
        (progn
          (princ "\nOptional: select a CSV copy of the legacy Excel register to import V3 metadata by block handle.")
          (setq defaultcsv
            (strcat (getvar "DWGPREFIX")
                    (vl-filename-base (getvar "DWGNAME"))
                    "_AssetRegister.csv"))
          (setq csvpath
            (getfiled "Select legacy asset register CSV (Cancel to skip V3 metadata import)" defaultcsv "csv" 0))
          (setq csvrows (if csvpath (LT2:load-register-csv csvpath) nil))
          (if (and csvpath (null csvrows))
            (princ "\nThe selected CSV could not be read or contained no rows with handles in column L; V3 metadata import will be skipped.")
          )
          (if csvrows
            (princ (strcat "\nLegacy CSV rows loaded: " (itoa (length csvrows))))
            (princ "\nNo usable legacy CSV selected; V3 descriptive properties will start blank.")
          )
        )
        (princ "\nV4 descriptive attributes will be carried forward directly; no CSV is needed.")
      )
      (initget "Yes No")
      (setq answer (getkword "\nReplace selected V3/V4 bubbles with V5 bubbles? [Yes/No] <No>: "))
      (if (= answer "Yes")
        (if (not (LT2:ensure-block))
          (princ (strcat "\n" *LT2_LAST_ERROR*))
          (progn
            (setq oldlayer (getvar "CLAYER")
                  oldattreq (getvar "ATTREQ")
                  oldattdia (getvar "ATTDIA")
                  i 0 upgraded 0 skipped 0
                  *LT2_UPGRADE_IMPORTED* 0
                  *LT2_UPGRADE_NO_MATCH* 0
                  *LT2_UPGRADE_PRESERVED* 0)
            (setvar "ATTREQ" 0)
            (setvar "ATTDIA" 0)
            (while (< i (sslength ss))
              (setq en (ssname ss i)
                    data (entget en))
              (if (and data (= "INSERT" (cdr (assoc 0 data))))
                (progn
                  (if (assoc 8 data) (setvar "CLAYER" (cdr (assoc 8 data))))
                  (if (LT2:upgrade-one en csvrows)
                    (setq upgraded (1+ upgraded))
                    (setq skipped (1+ skipped)))
                )
              )
              (setq i (1+ i))
            )
            (if oldlayer (setvar "CLAYER" oldlayer))
            (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
            (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
            (princ (strcat "\nV5 migration complete. Converted: " (itoa upgraded) "; skipped: " (itoa skipped) "."))
            (princ (strcat "\nV4 metadata preserved: " (itoa *LT2_UPGRADE_PRESERVED*)
                           "; V3 CSV rows imported: " (itoa *LT2_UPGRADE_IMPORTED*) "."))
            (if csvrows
              (princ (strcat "\nV3 blocks without matching CSV handle: " (itoa *LT2_UPGRADE_NO_MATCH*) "."))
            )
            (princ "\nOriginal legacy workbook was not modified.")
          )
        )
        (princ "\nUpgrade cancelled; no blocks changed.")
      )
    )
  )
  (if oldlayer (setvar "CLAYER" oldlayer))
  (if (numberp oldattreq) (setvar "ATTREQ" oldattreq))
  (if (numberp oldattdia) (setvar "ATTDIA" oldattdia))
  (if olderr (setq *error* olderr))
  (princ)
)

(defun LT2:count-matching-tag (target-ins code number / ss i en attrs other-code other-number matches)
  ;; A selected bubble is eligible only when another attributed block in the
  ;; DWG already has the same code and numeric asset number.
  (setq matches 0)
  (if (setq ss (ssget "_X" '((0 . "INSERT") (66 . 1))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i))
        (if (not (eq en target-ins))
          (progn
            (setq attrs (LT2:read-attributes en)
                  other-code (cdr (assoc "ASSETCODE" attrs))
                  other-number (cdr (assoc "ASSETNO" attrs)))
            (if
              (and
                other-code
                other-number
                (/= other-code "")
                (/= other-number "")
                (= (strcase other-code) (strcase code))
                (= (atoi other-number) number)
              )
              (setq matches (1+ matches))
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  matches
)

(defun LT2:renumber-record (ins / attrs code number tag expected handle duplicates)
  ;; Validate identity fields, then verify this is a duplicated tag from COPY.
  (setq attrs (LT2:read-attributes ins)
        code (cdr (assoc "ASSETCODE" attrs))
        number (cdr (assoc "ASSETNO" attrs))
        tag (cdr (assoc "ASSETTAG" attrs))
        handle (cdr (assoc 5 (entget ins))))
  (if
    (and
      code
      number
      tag
      handle
      (/= code "")
      (/= number "")
      (> (atoi number) 0)
      (not (wcmatch number "*[~0-9]*"))
      (LT2:valid-code-p code)
    )
    (progn
      (setq expected
        (strcat *LT2_PREFIX* "-" (strcase code) "-" (LT2:format-number (atoi number))))
      (if (= (strcase tag) (strcase expected))
        (progn
          (setq duplicates (LT2:count-matching-tag ins code (atoi number)))
          (list ins (strcase code) (atoi number) number tag handle duplicates)
        )
        nil
      )
    )
    nil
  )
)

(defun LT2:renumber-build-plan (records / codes rec code group indexes idx nextnum item newnum newnumstr newtag plan used selected)
  ;; Selected copies are excluded from the used-number pool because their
  ;; old identifiers are being released. Unselected originals and all other
  ;; in-drawing records remain reserved. This permits reuse of deleted gaps.
  (setq codes nil
        plan nil
        selected (mapcar 'car records))
  (foreach rec records
    (setq code (cadr rec))
    (if (not (member code codes))
      (setq codes (append codes (list code)))
    )
  )
  (foreach code codes
    (setq group nil
          used (LT2:used-numbers-in-drawing code selected))
    (foreach rec records
      (if (= (cadr rec) code)
        (setq group (append group (list rec)))
      )
    )
    (setq indexes
      (vl-sort-i
        group
        '(lambda (a b) (< (nth 2 a) (nth 2 b)))
      )
    )
    (foreach idx indexes
      (setq item (nth idx group)
            nextnum (LT2:first-free-number used)
            newnum nextnum
            newnumstr (LT2:format-number newnum)
            newtag (LT2:make-tag code newnum))
      (setq used (cons newnum used))
      (setq plan
        (append plan
          (list
            (list
              (car item)       ; block reference ename
              code
              (nth 2 item)    ; old numeric number
              (nth 3 item)    ; old number text
              (nth 4 item)    ; old full tag
              newnum
              newnumstr
              newtag
              (nth 5 item)    ; handle
            )
          )
        )
      )
    )
  )
  plan
)

(defun LT2:safe-set-attribute (ins tag value / result)
  (setq result
    (vl-catch-all-apply
      'LT2:set-attribute-value
      (list ins tag value)))
  (and (not (vl-catch-all-error-p result)) result)
)

(defun LT2:renumber-apply-plan (plan / applied item ins ok rollback-item rollback-ok failed)
  ;; If any attribute update fails, restore the current item and every
  ;; previously updated item so the selection does not remain half-renumbered.
  (setq applied nil
        failed nil)
  (while (and plan (not failed))
    (setq item (car plan)
          ins (car item)
          ok (LT2:safe-set-attribute ins "ASSETNO" (nth 6 item)))
    (if ok
      (setq ok (LT2:safe-set-attribute ins "ASSETTAG" (nth 7 item)))
    )
    (if ok
      (setq applied (cons item applied))
      (progn
        ;; Restore the current reference in case its first field changed.
        (LT2:safe-set-attribute ins "ASSETNO" (nth 3 item))
        (LT2:safe-set-attribute ins "ASSETTAG" (nth 4 item))
        ;; Roll back all previously completed references.
        (foreach rollback-item applied
          (setq rollback-ok
            (and
              (LT2:safe-set-attribute (car rollback-item) "ASSETNO" (nth 3 rollback-item))
              (LT2:safe-set-attribute (car rollback-item) "ASSETTAG" (nth 4 rollback-item))
            )
          )
        )
        (setq failed T)
      )
    )
    (setq plan (cdr plan))
  )
  (not failed)
)

(defun c:TAGRENUMBER (/ *error* olderr ss i ins record records invalid notduplicates plan answer item updated)
  (setq olderr *error*)
  (defun *error* (msg)
    (if olderr (setq *error* olderr))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*")))
      (princ (strcat "\nTAGRENUMBER error: " msg)))
    (princ)
  )

  (princ "\nSelect only copied V4/V5 asset bubbles to renumber: ")
  (setq ss (ssget '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4"))))
  (cond
    ((null ss)
      (princ "\nNo V4/V5 bubbles selected. Nothing changed."))
    (T
      (setq i 0
            records nil
            invalid nil
            notduplicates nil)
      (while (< i (sslength ss))
        (setq ins (ssname ss i)
              record (LT2:renumber-record ins))
        (cond
          ((null record)
            (setq invalid (cons ins invalid)))
          ((= (nth 6 record) 0)
            (setq notduplicates (cons record notduplicates)))
          (T
            (setq records (cons record records)))
        )
        (setq i (1+ i))
      )
      (cond
        (invalid
          (princ (strcat "\n" (itoa (length invalid))
                         " selected bubble(s) have missing or inconsistent identity attributes."))
          (princ "\nNo changes were made. Run TAGCHECK and correct the selected bubbles first."))
        ((null records)
          (princ (strcat "\nNone of the " (itoa (length notduplicates))
                         " selected bubble(s) has a duplicate code/number pair elsewhere in the drawing."))
          (princ "\nNo changes were made. Unique tags are left untouched."))
        (T
          (setq records (reverse records)
                plan (LT2:renumber-build-plan records))
          (princ (strcat "\nConfirmed duplicate V4/V5 bubbles to renumber: " (itoa (length plan))))
          (if notduplicates
            (princ (strcat "\nSelected unique tag(s) left unchanged: " (itoa (length notduplicates))))
          )
          (princ "\nProposed new tags (grouped by code, in previous-number order):")
          (foreach item plan
            (princ
              (strcat
                "\n  " *LT2_PREFIX* "-" (cadr item) "-" (nth 3 item)
                "  ->  " (nth 7 item)
              )
            )
          )
          (princ "\nEach renumbered tag was verified against at least one matching tag elsewhere in the DWG.")
          (princ "\nOnly ASSETNO and ASSETTAG will be changed on the confirmed duplicates.")
          (initget "Yes No")
          (setq answer (getkword "\nApply these new numbers? [Yes/No] <No>: "))
          (if (= answer "Yes")
            (if (LT2:renumber-apply-plan plan)
              (progn
                (setq updated (length plan))
                (princ (strcat "\nSuccessfully renumbered " (itoa updated) " copied asset bubble(s)."))
                (if notduplicates
                  (princ (strcat "\nUnique selected tags left unchanged: " (itoa (length notduplicates))))
                )
                (princ "\nAll other attributes were retained.")
                (princ "\nRun TAGCHECK to verify the drawing.")
              )
              (progn
                (princ "\nAn attribute update failed. Rollback was attempted for the entire selection.")
                (princ "\nRun TAGCHECK and inspect the selected bubbles before continuing.")
              )
            )
            (princ "\nRenumbering cancelled. No changes were made.")
          )
        )
      )
    )
  )
  (if olderr (setq *error* olderr))
  (princ)
)

(defun c:TAGEDIT ()
  (princ "\nV2 uses the native Properties palette for asset editing.")
  (princ "\nSelect an LT asset bubble and edit its Attributes values in Properties.")
  (princ "\nAlternatively, use AutoCAD's EATTEDIT command.")
  (princ)
)

(defun LT2:tagselect-match-p (attrs filters / item actual expected ok)
  ;; All supplied filters must match (logical AND). Missing attributes count as blank.
  (setq ok T)
  (foreach item filters
    (setq actual (cdr (assoc (car item) attrs))
          expected (cdr item)
          actual (if actual (vl-string-trim " " actual) ""))
    (if (/= (strcase actual) (strcase expected))
      (setq ok nil)
    )
  )
  ok
)

(defun c:TAGSELECT (/ choice done tag label value filters ss matches i en attrs count blocknames)
  ;; Build a multi-attribute filter, then select matching V3/V4/V5 block references
  ;; on the current layout. sssetfirst applies the resulting pickset to AutoCAD.
  (setq filters nil
        done nil
        count 0
        blocknames (strcat *LT2_BLOCK* "," *LT2_PREVIOUS_BLOCK* "," *LT2_LEGACY_BLOCK*))
  (princ "\nTAGSELECT - choose one or more attribute filters.")
  (princ "\nFilters are combined with AND; values are exact and case-insensitive.")
  (princ "\nPress Enter or choose Done when the filter is complete.")
  (while (not done)
    (initget "Code Number Tag Description Location Manufacturer Model DNSize PNRating Commissioning Done")
    (setq choice
      (getkword
        "\nFilter by [Code/Number/Tag/Description/Location/Manufacturer/Model/DNSize/PNRating/Commissioning/Done] <Done>: "))
    (if (or (null choice) (= (strcase choice) "DONE"))
      (setq done T)
      (progn
        (setq tag
          (cond
            ((= (strcase choice) "CODE") "ASSETCODE")
            ((= (strcase choice) "NUMBER") "ASSETNO")
            ((= (strcase choice) "TAG") "ASSETTAG")
            ((= (strcase choice) "DESCRIPTION") "DESCRIPTION")
            ((= (strcase choice) "LOCATION") "LOCATION")
            ((= (strcase choice) "MANUFACTURER") "MANUFACTURER")
            ((= (strcase choice) "MODEL") "MODEL")
            ((= (strcase choice) "DNSIZE") "DNSIZE")
            ((= (strcase choice) "PNRATING") "PNRATING")
            ((= (strcase choice) "COMMISSIONING") "COMMISSIONING")
          )
          label
          (cond
            ((= (strcase choice) "CODE") "Asset Code")
            ((= (strcase choice) "NUMBER") "Asset Number")
            ((= (strcase choice) "TAG") "Full Asset Tag")
            ((= (strcase choice) "DESCRIPTION") "Description")
            ((= (strcase choice) "LOCATION") "Location / PHX Skid")
            ((= (strcase choice) "MANUFACTURER") "Manufacturer")
            ((= (strcase choice) "MODEL") "Model")
            ((= (strcase choice) "DNSIZE") "DN Size")
            ((= (strcase choice) "PNRATING") "PN Rating")
            ((= (strcase choice) "COMMISSIONING") "Commissioning")
          )
        )
        (if (assoc tag filters)
          (princ (strcat "\n" label " is already in the filter. Choose another field or Done."))
          (progn
            (setq value
              (vl-string-trim
                " "
                (getstring T
                  (strcat "\nEnter exact " label " value (Enter searches for blank): "))))
            (setq filters (append filters (list (cons tag value))))
            (princ
              (strcat "\nAdded filter: " label " = "
                      (if (= value "") "<blank>" value)))
          )
        )
      )
    )
  )
  (if filters
    (progn
      ;; sssetfirst only selects entities from the active layout; filter 410
      ;; prevents references on other layouts from entering the pickset.
      (setq ss
        (ssget "_X"
          (list
            '(0 . "INSERT")
            (cons 2 blocknames)
            (cons 410 (getvar "CTAB"))))
        matches (ssadd)
        i 0
        count 0)
      (if ss
        (while (< i (sslength ss))
          (setq en (ssname ss i)
                attrs (LT2:read-attributes en))
          (if (LT2:tagselect-match-p attrs filters)
            (progn
              (ssadd en matches)
              (setq count (1+ count))
            )
          )
          (setq i (1+ i))
        )
      )
      (if (> count 0)
        (progn
          (sssetfirst nil matches)
          (princ (strcat "\nTAGSELECT: " (itoa count)
                         " matching asset bubble(s) selected on layout "
                         (getvar "CTAB") "."))
          (princ "\nThe matching blocks remain selected for the next AutoCAD command.")
        )
        (progn
          (sssetfirst nil nil)
          (princ "\nTAGSELECT: no matching asset bubbles found on the current layout.")
          (princ "\nThe previous selection has been cleared.")
        )
      )
    )
    (princ "\nTAGSELECT cancelled: no filter was entered.")
  )
  (princ)
)

(defun c:TAGCHECK (/ ss i en data attrs code number tag expected tagvalue seen duplicates legacy oldlayout
                     missing fields item value assets complete blockname)
  (setq ss (ssget "_X" '((0 . "INSERT") (2 . "LT_ASSET_BUBBLE_V5,LT_ASSET_BUBBLE_V4,LT_ASSET_BUBBLE_V3")))
        i 0 assets 0 complete 0 missing 0 duplicates 0 legacy 0 oldlayout 0 seen nil)
  (if ss
    (progn
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              data (entget en)
              blockname (strcase (cdr (assoc 2 data)))
              attrs (LT2:read-attributes en)
              assets (1+ assets))
        (if (= blockname (strcase *LT2_LEGACY_BLOCK*))
          (progn
            (setq legacy (1+ legacy))
            (princ (strcat "\nLEGACY V3: " (if (cdr (assoc "ASSETCODE" attrs)) (cdr (assoc "ASSETCODE" attrs)) "?")
                           " - run TAGUPGRADE to migrate to V5.")))
          (progn
            (if (= blockname (strcase *LT2_PREVIOUS_BLOCK*))
              (progn
                (setq oldlayout (1+ oldlayout))
                (princ "\nPREVIOUS V4 LAYOUT: run TAGUPGRADE to change to the LT / CODE / NUMBER layout.")
              )
            )
            (setq code (cdr (assoc "ASSETCODE" attrs))
                  number (cdr (assoc "ASSETNO" attrs))
                  expected (if (and code number (/= code "") (/= number ""))
                             (strcat "LT-" (strcase code) "-" number)
                             "<INVALID TAG>")
                  tagvalue (cdr (assoc "ASSETTAG" attrs))
                  tag expected
                  fields nil)
            (cond
              ((or (null tagvalue) (= tagvalue ""))
                (princ (strcat "\nTAG FIELD MISSING: " expected " (restore the full tag value)")))
              ((/= (strcase tagvalue) (strcase expected))
                (princ (strcat "\nTAG FIELD OUT OF SYNC: " tagvalue " (expected " expected ")")))
            )
            (if (member tag seen)
              (progn
                (setq duplicates (1+ duplicates))
                (princ (strcat "\nDUPLICATE: " tag)))
              (setq seen (cons tag seen)))
            (foreach item *LT2_METADATA_FIELDS*
              (setq value (cdr (assoc (car item) attrs)))
              (if (or (null value) (= (vl-string-trim " " value) ""))
                (setq fields (cons (cdr item) fields)))
            )
            (if fields
              (progn
                (setq missing (1+ missing))
                (princ (strcat "\nMISSING [" tag "]: " (apply 'strcat
                  (LT2:join (reverse fields) ", "))))
              )
              (setq complete (1+ complete))
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  (princ (strcat "\n\nAsset bubbles checked: " (itoa assets)))
  (princ (strcat "\nV4/V5 records complete: " (itoa complete)))
  (princ (strcat "\nV4/V5 records with missing descriptive fields: " (itoa missing)))
  (princ (strcat "\nPrevious V4 layout still present: " (itoa oldlayout)))
  (princ (strcat "\nLegacy V3 records remaining: " (itoa legacy)))
  (princ (strcat "\nDuplicate tags detected: " (itoa duplicates)))
  (princ)
)

(defun LT2:join (items separator / result)
  (setq result "")
  (while items
    (setq result (if (= result "") (car items) (strcat result separator (car items))))
    (setq items (cdr items))
  )
  (list result)
)

(defun c:TAGEXPORTSETUP (/ current defaultpath path saved ext)
  (setq current (LT2:get-string-setting "DXE_TEMPLATE"))
  (setq defaultpath
    (if current
      current
      (strcat (getvar "DWGPREFIX") "LT_AssetRegister.dxe")))
  (princ "\nSelect the saved AutoCAD Data Extraction template (.DXE or .DXEX).")
  ;; Empty extension filter shows both DXE and DXEX templates in the file dialog.
  (setq path (getfiled "Select Asset Register Data Extraction Template" defaultpath "" 0))
  (setq ext (if path (strcase (vl-filename-extension path)) ""))
  (cond
    ((null path) (princ "\nTemplate selection cancelled."))
    ((not (member ext '(".DXE" ".DXEX")))
      (princ "\nSelect a .DXE or .DXEX Data Extraction template."))
    ((not (findfile path))
      (princ "\nThe selected template file does not exist. Run DATAEXTRACTION first and save a template."))
    (T
      (setq saved (LT2:set-string-setting "DXE_TEMPLATE" path))
      (if saved
        (princ (strcat "\nData Extraction template saved in this DWG: " path))
        (princ "\nCould not store the template path in this DWG.")))
  )
  (princ)
)

(defun c:TAGEXPORT (/ template defaultout outfile answer result delete-result)
  (setq template (LT2:get-string-setting "DXE_TEMPLATE"))
  (if (or (null template) (not (findfile template)))
    (progn
      (if (and template (not (findfile template)))
        (princ "\nThe stored DXE template path is no longer valid. Select the template again.")
      )
      (c:TAGEXPORTSETUP)
      (setq template (LT2:get-string-setting "DXE_TEMPLATE"))
    )
  )
  (cond
    ((or (null template) (not (findfile template)))
      (princ "\nNo valid Data Extraction template is configured."))
    ((= (getvar "DWGNAME") "")
      (princ "\nSave the drawing before exporting its asset register."))
    (T
      (setq defaultout
        (strcat (getvar "DWGPREFIX")
                (vl-filename-base (getvar "DWGNAME"))
                "_AssetRegister.xlsx"))
      (setq outfile (getfiled "Export Asset Register to Excel" defaultout "xlsx" 33))
      (if (null outfile)
        (princ "\nExport cancelled.")
        (progn
          (if (findfile outfile)
            (progn
              (initget "Yes No")
              (setq answer (getkword "\nOutput file already exists. Replace it? [Yes/No] <No>: "))
              (if (= answer "Yes")
                (progn
                  (setq delete-result
                    (vl-catch-all-apply 'vl-file-delete (list outfile)))
                  (if (or (vl-catch-all-error-p delete-result)
                          (findfile outfile))
                    (progn
                      (princ "\nCould not replace the existing output file. Close it in Excel or check folder permissions.")
                      (setq outfile nil)
                    )
                  )
                )
                (setq outfile nil))
            )
          )
          (if outfile
            (progn
              ;; The selected DXE/DXEX template must be configured for external-file output.
              (setq result
                (vl-catch-all-apply
                  'vl-cmdf
                  (list "_.-DATAEXTRACTION" template "Xlsx" outfile)))
              (if (vl-catch-all-error-p result)
                (princ (strcat "\nData Extraction failed: " (vl-catch-all-error-message result)))
                (if (findfile outfile)
                  (princ (strcat "\nAsset register exported: " outfile))
                  (princ "\nData Extraction command completed. Check AutoCAD's command history and confirm the output file."))
              )
            )
            (princ "\nExport cancelled; existing file was not replaced.")
          )
        )
      )
    )
  )
  (princ)
)

(princ "\nLT Asset Tagger 2.0.1 loaded. Commands: TAG, TAGEDIT, TAGCOPYDATA, TAGIMPORT, TAGUPGRADE, TAGRENUMBER, TAGSELECT, TAGSCALE, TAGRESCALE, TAGFORMAT, TAGLINEWEIGHT, TAGCHECK, TAGCODESETUP, TAGSYNC, TAGEXPORTSETUP, TAGEXPORT.")
(princ)
