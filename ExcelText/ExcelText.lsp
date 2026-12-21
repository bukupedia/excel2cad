;;; ===========================================================================
;;; ExcelText.lsp
;;;
;;; Imports text from a cell range of an Excel (.xlsx / .xlsm) or .csv file
;;; into AutoCAD 2022, placing one TEXT object per cell by picking points on
;;; screen.
;;;
;;; Command : EXCELTEXT      (main command)
;;;           EXCELTEXTHELP  (short help)
;;;
;;; Helper  : ExcelText-Read.ps1 - keep it in the same folder as this file.
;;;           It is started by this program to read the spreadsheet.
;;;
;;; No build step, no .NET assembly, no Office/COM dependency.
;;; Load with APPLOAD (or drag this file into the drawing window).
;;;
;;; Version 1.0.1
;;; ===========================================================================

(vl-load-com)

(setq *et:helper* nil
      *et:undo*   nil
      *et:sys*    nil)

;;; ---------------------------------------------------------------------------
;;; small helpers
;;; ---------------------------------------------------------------------------

(defun et:msg (text)
  (princ (strcat "\nExcelText: " text)))

(defun et:trim-slash (s / n)
  (if (= (type s) 'STR)
    (progn
      (setq n (strlen s))
      (while (and (> n 0) (member (substr s n 1) '("\\" "/")))
        (setq s (substr s 1 (1- n)))
        (setq n (1- n)))
      s)
    s))

(defun et:path (dir name)
  (if (and dir (= (type dir) 'STR) (/= dir ""))
    (strcat (et:trim-slash dir) "/" name)
    nil))

(defun et:take (count items / result)
  (setq result '())
  (while (and items (> count 0))
    (setq result (cons (car items) result))
    (setq items (cdr items))
    (setq count (1- count)))
  (reverse result))

(defun et:digits-p (s / i ok)
  (setq ok (and s (= (type s) 'STR) (> (strlen s) 0)))
  (setq i 1)
  (while (and ok (<= i (strlen s)))
    (if (not (member (substr s i 1) '("0" "1" "2" "3" "4" "5" "6" "7" "8" "9")))
      (setq ok nil))
    (setq i (1+ i)))
  ok)

(defun et:nice (value / s)
  (setq s (et:rtos value 4))
  (while (and (> (strlen s) 1)
              (= (substr s (strlen s) 1) "0")
              (vl-string-search "." s))
    (setq s (substr s 1 (1- (strlen s)))))
  (if (= (substr s (strlen s) 1) ".")
    (setq s (substr s 1 (1- (strlen s)))))
  s)

;;; ---------------------------------------------------------------------------
;;; number formatting
;;; ---------------------------------------------------------------------------

(defun et:rtos (value decimals / old result)
  (setq old (getvar "DIMZIN"))
  (setvar "DIMZIN" 0)
  (setq result (rtos value 2 decimals))
  (setvar "DIMZIN" old)
  result)

(defun et:format-cell (value isnum decimals comma / s)
  (if (= isnum "1")
    (progn
      (setq s (et:rtos (atof value) decimals))
      (if (= comma "1") (setq s (vl-string-translate "." "," s)))
      s)
    value))

;;; \uXXXX escapes written by the PowerShell helper are turned back into
;;; characters here (used only for characters the ANSI code page cannot hold).
;;; AutoLISP compares only numbers with < and >, so the digits are compared
;;; through their character codes.
(defun et:hex-value (hex / n i ok code)
  (setq n 0 i 1 ok T)
  (while (and ok (<= i (strlen hex)))
    (setq code (ascii (strcase (substr hex i 1))))
    (cond ((and (>= code 48) (<= code 57)) (setq n (+ (* n 16) (- code 48))))
          ((and (>= code 65) (<= code 70)) (setq n (+ (* n 16) (- code 55))))
          (T (setq ok nil)))
    (setq i (1+ i)))
  (if ok n nil))

(defun et:unescape (text / i n out ch code)
  (setq out "" i 1 n (strlen text))
  (while (<= i n)
    (setq ch (substr text i 1))
    (if (and (= ch "\\")
             (<= (+ i 5) n)
             (= (strcase (substr text (1+ i) 1)) "U")
             (setq code (et:hex-value (substr text (+ i 2) 4)))
             (> code 0))
      (progn
        (setq out (strcat out (chr code)))
        (setq i (+ i 6)))
      (progn
        (setq out (strcat out ch))
        (setq i (1+ i)))))
  out)

;;; ---------------------------------------------------------------------------
;;; settings kept between sessions
;;; ---------------------------------------------------------------------------

(defun et:defaults ()
  (list (cons "helper"   "")
        (cons "file"     "")
        (cons "sheet"    "")
        (cons "range"    "D133:D143")
        (cons "height"   "1.5")
        (cons "decimals" "2")
        (cons "comma"    "1")
        (cons "just"     "Left")
        (cons "layer"    "")
        (cons "mode"     "Even")
        (cons "offset"   "6.0")
        (cons "rotmode"  "Auto")
        (cons "angle"    "0")
        (cons "flip"     "1")))

(defun et:cfg-file (/ base dir)
  (setq base (getenv "APPDATA"))
  (if (or (null base) (= base "")) (setq base (getvar "TEMPPREFIX")))
  (setq dir (et:path base "ExcelText"))
  (if dir
    (progn
      (if (not (vl-file-directory-p dir))
        (vl-catch-all-apply 'vl-mkdir (list dir)))
      (if (vl-file-directory-p dir)
        (strcat dir "/ExcelText.cfg")
        nil))
    nil))

(defun et:cfg-load (/ cfg file path line pos key value)
  (setq cfg (et:defaults))
  (setq path (et:cfg-file))
  (if (and path (setq file (open path "r")))
    (progn
      (while (setq line (read-line file))
        (setq pos (vl-string-search "=" line))
        (if (and pos (> pos 0))
          (progn
            (setq key (substr line 1 pos))
            (setq value (substr line (+ pos 2)))
            (if (assoc key cfg)
              (setq cfg (subst (cons key value) (assoc key cfg) cfg))))))
      (close file)))
  cfg)

(defun et:cfg-save (cfg / file path)
  (setq path (et:cfg-file))
  (if (and path (setq file (open path "w")))
    (progn
      (foreach pair cfg
        (write-line (strcat (car pair) "=" (cdr pair)) file))
      (close file)
      T)
    nil))

(defun et:cfg-get (cfg key / pair)
  (if (setq pair (assoc key cfg)) (cdr pair) ""))

(defun et:cfg-put (cfg key value / pair)
  (setq pair (assoc key cfg))
  (if pair
    (subst (cons key value) pair cfg)
    (append cfg (list (cons key value)))))

(defun et:cfg-real (cfg key) (atof (et:cfg-get cfg key)))
(defun et:cfg-int (cfg key) (atoi (et:cfg-get cfg key)))
(defun et:cfg-true (cfg key) (= (et:cfg-get cfg key) "1"))

;;; ---------------------------------------------------------------------------
;;; PowerShell bridge
;;; ---------------------------------------------------------------------------

(defun et:temp-file (ext / name)
  (setq name (strcat (vl-filename-mktemp) "." ext))
  (if (findfile name) (vl-file-delete name))
  name)

(defun et:quote-arg (arg)
  (if (and (= (type arg) 'STR) (= (substr arg 1 1) "-"))
    arg
    (strcat "\"" arg "\"")))

(defun et:run-ps (args / shell cmd arg code)
  (setq cmd (strcat "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File \""
                    *et:helper* "\""))
  (foreach arg args
    (setq cmd (strcat cmd " " (et:quote-arg arg))))
  (setq shell (vl-catch-all-apply 'vlax-create-object (list "WScript.Shell")))
  (if (vl-catch-all-error-p shell)
    (progn
      (et:msg "could not start Windows Script Host (WScript.Shell).")
      -1)
    (progn
      (setq code (vl-catch-all-apply 'vlax-invoke (list shell 'Run cmd 0 :vlax-true)))
      (vlax-release-object shell)
      (if (vl-catch-all-error-p code)
        (progn
          (et:msg (strcat "could not run PowerShell: "
                          (vl-catch-all-error-message code)))
          -1)
        code))))

(defun et:locate-helper (cfg / candidates found dir raw)
  (setq candidates (list (et:cfg-get cfg "helper")))
  (if (setq raw (findfile "ExcelText-Read.ps1"))
    (setq candidates (cons raw candidates)))
  (if (and (setq raw (findfile "ExcelText.lsp"))
           (setq dir (vl-filename-directory raw))
           (setq dir (et:path dir "ExcelText-Read.ps1")))
    (setq candidates (cons dir candidates)))
  (if (getenv "APPDATA")
    (setq candidates (cons (et:path (getenv "APPDATA") "ExcelText/ExcelText-Read.ps1") candidates)))
  (setq found
    (vl-some '(lambda (c) (if (and c (/= c "") (findfile c)) (findfile c) nil))
             candidates))
  (if (null found)
    (progn
      (princ "\nExcelText-Read.ps1 was not found next to ExcelText.lsp.")
      (princ "\nPlease select it once; the location is remembered.")
      (setq found (getfiled "Select ExcelText-Read.ps1" "" "ps1" 0))
      (if (and found (findfile found))
        (et:cfg-save (et:cfg-put cfg "helper" found))
        (setq found nil))))
  found)

(defun et:read-lines (path / file line lines)
  (setq lines '())
  (if (setq file (open path "r"))
    (progn
      (while (setq line (read-line file))
        (if (and (> (strlen line) 0) (= (substr line (strlen line) 1) "\r"))
          (setq line (substr line 1 (1- (strlen line)))))
        (setq lines (cons line lines)))
      (close file)))
  (reverse lines))

(defun et:split-cell (line / pos)
  (setq pos (vl-string-search "\t" line))
  (if pos
    (cons (substr line 1 pos) (substr line (+ pos 2)))
    (cons "0" line)))

(defun et:list-sheets (file / out code lines)
  (setq out (et:temp-file "txt"))
  (setq code (et:run-ps (list "-ListSheets" "-Path" file "-Out" out)))
  (setq lines (if (findfile out) (et:read-lines out) nil))
  (if (findfile out) (vl-file-delete out))
  (if (and lines (= (strcase (car lines)) "OK"))
    (cddr lines)
    nil))

(defun et:read-range (file sheet range / out code lines total values)
  (setq out (et:temp-file "txt"))
  (setq code (et:run-ps
               (append (list "-Path" file "-Range" range "-Out" out)
                       (if (and sheet (= (type sheet) 'STR) (/= sheet ""))
                         (list "-Sheet" sheet)
                         '()))))
  (setq lines (if (findfile out) (et:read-lines out) nil))
  (if (findfile out) (vl-file-delete out))
  (cond
    ((null lines)
     (et:msg (if (= code -1)
               "PowerShell could not be started, so the file was not read."
               "the Excel reader returned no output (run ExcelText-Read.ps1 by hand to see why)."))
     nil)
    ((= (strcase (car lines)) "ERR")
     (et:msg (strcat "reading the file failed: "
                     (if (cadr lines) (cadr lines) "unknown error")))
     nil)
    ((/= (strcase (car lines)) "OK")
     (et:msg "unexpected output from the Excel reader.")
     nil)
    (T
     (setq total (atoi (if (cadr lines) (cadr lines) "0")))
     (if (< total 1)
       (progn
         (et:msg "the selected cell range contains no cells.")
         nil)
       (progn
         (setq values (mapcar 'et:split-cell (cddr lines)))
         (setq values (et:take total values))
         (while (< (length values) total)
           (setq values (append values (list (cons "0" "")))))
         values)))))

;;; ---------------------------------------------------------------------------
;;; prompts
;;; ---------------------------------------------------------------------------

(defun et:prompt-file (default / res)
  (setq res (getfiled "Select the Excel or CSV file"
                      (if (= (type default) 'STR) default "")
                      "xlsx;xlsm;csv;txt"
                      0))
  (cond
    ((null res) nil)
    ((findfile res) res)
    (T (et:msg (strcat "file not found: " res)) nil)))

(defun et:prompt-sheet (sheets default / total i listing answer)
  (if (null sheets)
    ""                                   ; CSV files have no worksheets
    (progn
      (setq total (length sheets))
      (cond
        ((= total 1)
         (princ (strcat "\nExcelText: using worksheet \"" (car sheets) "\"."))
         (car sheets))
        (T
         (setq listing "" i 1)
         (foreach name sheets
           (setq listing (strcat listing (if (= i 1) "" ", ") (itoa i) "=" name))
           (setq i (1+ i)))
         (princ (strcat "\nExcelText: worksheets: " listing))
         (if (not (member default sheets))
           (setq default (car sheets)))
         (setq answer
           (getstring T (strcat "\nWorksheet name or number <" default ">: ")))
         (cond
           ((= answer "") default)
           ((and (et:digits-p answer)
                 (>= (atoi answer) 1)
                 (<= (atoi answer) total))
            (nth (1- (atoi answer)) sheets))
           (T answer)))))))

(defun et:prompt-range (default / res)
  (setq res (getstring T (strcat "\nCell range, e.g. D133:D143 or D133-D143 <" default ">: ")))
  (if (= res "") default res))

(defun et:prompt-real (label default / res)
  (setq res (getreal (strcat "\n" label " <" (et:nice default) ">: ")))
  (if (null res) default res))

(defun et:prompt-int (label default minimum maximum / res)
  (setq res (getint (strcat "\n" label " <" (itoa default) ">: ")))
  (cond
    ((null res) default)
    ((< res minimum)
     (et:msg (strcat label " must be at least " (itoa minimum) "; using " (itoa minimum) "."))
     minimum)
    ((> res maximum)
     (et:msg (strcat label " must be at most " (itoa maximum) "; using " (itoa maximum) "."))
     maximum)
    (T res)))

(defun et:prompt-yes-no (label default / answer)
  (initget "Yes No")
  (setq answer (getkword (strcat "\n" label " [Yes/No] <"
                                 (if default "Yes" "No") ">: ")))
  (cond ((null answer) default)
        ((= answer "Yes") T)
        (T nil)))

;;; initget takes space separated keywords, while the prompt shows them with
;;; slashes (AutoCAD style). "Even/Fixed" as a single initget string would
;;; register one keyword named "Even/Fixed", so F and E would be rejected.
(defun et:prompt-keyword (label keywords default / answer)
  (initget (vl-string-translate "/" " " keywords))
  (setq answer (getkword (strcat "\n" label " [" keywords "] <" default ">: ")))
  (if (null answer) default answer))

(defun et:prompt-layer (default / res)
  (setq res (getstring T (strcat "\nLayer <"
                                 (if (= default "") (getvar "CLAYER") default)
                                 ">: ")))
  (if (= res "") (if (= default "") (getvar "CLAYER") default) res))

;;; ---------------------------------------------------------------------------
;;; geometry and entities
;;; ---------------------------------------------------------------------------

(defun et:norm-angle (angle / result)
  (setq result (rem angle (* 2 pi)))
  (while (< result 0.0) (setq result (+ result (* 2 pi))))
  result)

(defun et:needs-flip (angle)
  (and (> angle (+ (/ pi 2) 1.0e-9))
       (< angle (- (* 1.5 pi) 1.0e-9))))

(defun et:pick-angle (/ first second)
  (setq first (getpoint "\nPick the first point for the text angle: "))
  (if first
    (progn
      (setq second (getpoint first "\nPick the second point: "))
      (if second (angle first second)))))

(defun et:positions (start finish count mode offset / direction span step result i)
  (setq direction (angle start finish))
  (setq span (distance start finish))
  (if (= mode "Even")
    (setq step (if (> count 1) (/ span (float (1- count))) 0.0))
    (setq step offset))
  (setq result '() i 0)
  (repeat count
    (setq result (cons (polar start direction (* step i)) result))
    (setq i (1+ i)))
  (reverse result))

(defun et:ensure-layer (name)
  (cond
    ((= name "") T)
    ((tblsearch "LAYER" name) T)
    ((entmake (list '(0 . "LAYER")
                    '(100 . "AcDbSymbolTableRecord")
                    '(100 . "AcDbLayerTableRecord")
                    (cons 2 name)
                    '(70 . 0)
                    '(62 . 7)
                    '(6 . "Continuous")))
     (et:msg (strcat "layer \"" name "\" created."))
     T)
    (T
     (et:msg (strcat "layer \"" name "\" could not be created; the current layer is used."))
     nil)))

(defun et:make-text (point text height rotation layer just / hjust vjust)
  (cond ((= just "Center")       (setq hjust 1 vjust 0))
        ((= just "MiddleCenter") (setq hjust 1 vjust 2))
        (T                       (setq hjust 0 vjust 0)))
  (entmake
    (append
      (list '(0 . "TEXT")
            '(100 . "AcDbEntity")
            (cons 8 layer)
            '(100 . "AcDbText")
            (cons 10 point)
            (cons 40 height)
            (cons 1 text)
            (cons 50 rotation)
            (cons 7 (getvar "TEXTSTYLE")))
      (if (= hjust 0)
        nil
        (list (cons 72 hjust) (cons 11 point) (cons 73 vjust))))))

(defun et:undo-begin ()
  (if (not *et:undo*)
    (progn
      (vl-catch-all-apply 'vla-startundomark (list (vla-get-activedocument (vlax-get-acad-object))))
      (setq *et:undo* T))))

(defun et:undo-end ()
  (if *et:undo*
    (progn
      (vl-catch-all-apply 'vla-endundomark (list (vla-get-activedocument (vlax-get-acad-object))))
      (setq *et:undo* nil))))

(defun et:sys-save ()
  (setq *et:sys* (mapcar '(lambda (name) (cons name (getvar name))) '("CMDECHO" "DIMZIN")))
  (setvar "CMDECHO" 0))

(defun et:sys-restore ()
  (if *et:sys*
    (progn
      (foreach pair *et:sys*
        (vl-catch-all-apply 'setvar (list (car pair) (cdr pair))))
      (setq *et:sys* nil))))

(defun et:place-texts (values points height rotation layer just decimals comma / made skipped)
  (setq made 0 skipped 0)
  (et:undo-begin)
  (foreach cell values
    (if (= (cdr cell) "")
      (setq skipped (1+ skipped))
      (if (et:make-text (car points)
                        (et:format-cell (et:unescape (cdr cell)) (car cell) decimals comma)
                        height rotation layer just)
        (setq made (1+ made))
        (setq skipped (1+ skipped))))
    (setq points (cdr points)))
  (et:undo-end)
  (list made skipped))

;;; ---------------------------------------------------------------------------
;;; error handling
;;; ---------------------------------------------------------------------------

(defun *error* (message)
  (et:undo-end)
  (et:sys-restore)
  (if (and message
           (= (type message) 'STR)
           (not (member (strcase message)
                        '("FUNCTION CANCELLED" "FUNCTION CANCELLED."
                          "QUIT / EXIT ABORT" "CONSOLE BREAK"))))
    (et:msg (strcat "error: " message)))
  (princ))

;;; ---------------------------------------------------------------------------
;;; main command
;;; ---------------------------------------------------------------------------

(defun et:save-settings (cfg file sheet range height decimals comma just layer mode offset
                         rotmode angle-deg flip)
  (setq cfg (et:cfg-put cfg "helper" (if *et:helper* *et:helper* "")))
  (setq cfg (et:cfg-put cfg "file" file))
  (setq cfg (et:cfg-put cfg "sheet" sheet))
  (setq cfg (et:cfg-put cfg "range" range))
  (setq cfg (et:cfg-put cfg "height" (et:rtos height 6)))
  (setq cfg (et:cfg-put cfg "decimals" (itoa decimals)))
  (setq cfg (et:cfg-put cfg "comma" (if comma "1" "0")))
  (setq cfg (et:cfg-put cfg "just" just))
  (setq cfg (et:cfg-put cfg "layer" (if (= layer (getvar "CLAYER")) "" layer)))
  (setq cfg (et:cfg-put cfg "mode" mode))
  (setq cfg (et:cfg-put cfg "offset" (et:rtos offset 6)))
  (setq cfg (et:cfg-put cfg "rotmode" rotmode))
  (setq cfg (et:cfg-put cfg "angle" (et:rtos angle-deg 6)))
  (setq cfg (et:cfg-put cfg "flip" (if flip "1" "0")))
  (et:cfg-save cfg)
  cfg)

(defun et:run (cfg file / sheets sheet range height decimals comma just layer mode offset
                          rotmode angle-deg flip values)
  (setq sheets (et:list-sheets file))
  (setq sheet (et:prompt-sheet sheets (et:cfg-get cfg "sheet")))
  (setq range (et:prompt-range (et:cfg-get cfg "range")))

  (setq height (et:prompt-real "Text height" (et:cfg-real cfg "height")))
  (if (or (null height) (<= height 0.0))
    (progn (et:msg "text height must be greater than 0; using 1.5.") (setq height 1.5)))

  (setq decimals (et:prompt-int "Decimal places" (et:cfg-int cfg "decimals") 0 8))
  (setq comma (et:prompt-yes-no "Replace decimal point with comma" (et:cfg-true cfg "comma")))
  (setq just (et:prompt-keyword "Justification" "Left/Center/MiddleCenter" (et:cfg-get cfg "just")))
  (setq layer (et:prompt-layer (et:cfg-get cfg "layer")))

  (setq mode (et:prompt-keyword "Placement" "Even/Fixed" (et:cfg-get cfg "mode")))
  (setq offset (et:cfg-real cfg "offset"))
  (if (= mode "Fixed")
    (progn
      (setq offset (et:prompt-real "Offset distance" (et:cfg-real cfg "offset")))
      (if (or (null offset) (<= offset 0.0))
        (progn (et:msg "offset must be greater than 0; using 6.0.") (setq offset 6.0)))))

  (setq rotmode (et:prompt-keyword "Rotation" "Auto/Manual/Pick" (et:cfg-get cfg "rotmode")))
  (setq angle-deg (et:cfg-real cfg "angle"))
  (if (= rotmode "Manual")
    (setq angle-deg (et:prompt-real "Rotation angle in degrees" (et:cfg-real cfg "angle"))))
  (setq flip (et:prompt-yes-no "Auto-flip text so it stays readable" (et:cfg-true cfg "flip")))

  (setq values (et:read-range file sheet range))
  (if (null values)
    nil
    (et:place cfg file sheet range values height decimals comma just layer
              mode offset rotmode angle-deg flip)))

;;; Asks for the points, then writes one TEXT per cell inside a single undo mark.
(defun et:place (cfg file sheet range values height decimals comma just layer mode offset
                 rotmode angle-deg flip / start finish rotation points placed)
  (et:msg (strcat (itoa (length values)) " cell(s) read from "
                  (vl-filename-base file) "."))
  (setq start (getpoint "\nPick the START point: "))
  (if (null start)
    nil
    (progn
      (setq finish (getpoint start (if (= mode "Even")
                                     "\nPick the END point: "
                                     "\nPick the DIRECTION point: ")))
      (if (null finish)
        nil
        (progn
          (cond ((= rotmode "Auto")   (setq rotation (angle start finish)))
                ((= rotmode "Manual") (setq rotation (* pi (/ angle-deg 180.0))))
                (T                    (setq rotation (et:pick-angle))))
          (if (null rotation)
            nil
            (progn
              (if (and flip (et:needs-flip rotation))
                (setq rotation (+ rotation pi)))
              (setq rotation (et:norm-angle rotation))

              (if (and (= mode "Even")
                       (> (length values) 1)
                       (< (distance start finish) 1.0e-9))
                (et:msg "start and end point are the same; all texts land on one point."))

              (if (not (et:ensure-layer layer))
                (setq layer (getvar "CLAYER")))

              (setq points (et:positions start finish (length values) mode offset))
              (setq placed (et:place-texts values points height rotation layer just
                                           decimals (if comma "1" "0")))
              (et:msg (strcat (itoa (car placed)) " text object(s) placed on layer \""
                              layer "\""
                              (if (> (cadr placed) 0)
                                (strcat ", " (itoa (cadr placed)) " empty cell(s) skipped")
                                "")))
              (et:save-settings cfg file sheet range height decimals comma just layer
                                mode offset rotmode angle-deg flip)
              T)))))))

(defun c:EXCELTEXT (/ cfg helper file result)
  (setq cfg (et:cfg-load))
  (et:sys-save)
  (setq helper (et:locate-helper cfg))
  (cond
    ((null helper)
     (et:msg "ExcelText-Read.ps1 is required and was not found.")
     (setq result nil))
    ((null (setq file (et:prompt-file (et:cfg-get cfg "file"))))
     (et:msg "cancelled - no file selected.")
     (setq result nil))
    (T
     (setq *et:helper* helper)
     (setq result (et:run cfg file))))
  (et:sys-restore)
  (if (not result) (princ "\nExcelText: nothing was placed."))
  (princ))

(defun c:EXCELTEXTHELP ()
  (princ "\nExcelText - import text from an Excel/CSV cell range into the drawing.")
  (princ "\n  EXCELTEXT      run the import")
  (princ "\n  EXCELTEXTHELP  this text")
  (princ "\nLoad ExcelText.lsp with APPLOAD; keep ExcelText-Read.ps1 in the same folder.")
  (princ "\nRanges: D133:D143, D133-D143, D133, A1:B10, D:D")
  (princ))

(princ "\nExcelText loaded. Type EXCELTEXT to import text, EXCELTEXTHELP for help.")
(princ)
