;;; savepts.lsp
;;; AutoCAD AutoLISP: выбор точек и запись координат X Y Z в Excel.
;;;
;;; Команды:
;;;   SAVEPTS   — кликать точки по одной; порядок кликов = номера в файле
;;;   SAVEPTSW  — выделить сразу несколько точек; порядок как у AutoCAD
;;;
;;; Загрузка: APPLOAD → выбрать этот файл → Load.
;;; Затем в командной строке: SAVEPTS
;;;
;;; Поддерживаются объекты POINT и блоки INSERT (точка вставки).
;;; Координаты берутся из чертежа в мировой системе (WCS).
;;; В Excel X, Y и Z записываются целыми числами после математического округления.
;;; Рядом добавляются те же координаты в метрах: миллиметры делятся на 1000.

(vl-load-com)

;;; ------------------------------------------------------------
;;; Служебные функции
;;; ------------------------------------------------------------

(defun pts:dxf (code ename / data)
  (setq data (entget ename))
  (if data
    (cdr (assoc code data))
  )
)

(defun pts:entity-type (ename)
  (pts:dxf 0 ename)
)

(defun pts:supported-p (ename / typ)
  (setq typ (pts:entity-type ename))
  (or (= typ "POINT") (= typ "INSERT"))
)

;; Координаты точки в WCS.
;; У POINT система объекта совпадает с WCS.
;; У INSERT код 10 хранится в системе объекта, поэтому переводим в WCS.
(defun pts:wcs-point (ename / typ pt)
  (setq typ (pts:entity-type ename))
  (setq pt (pts:dxf 10 ename))
  (cond
    ((null pt) nil)
    ((= typ "POINT") pt)
    ((= typ "INSERT") (trans pt ename 0))
    (T nil)
  )
)

(defun pts:ensure-3d (pt)
  (list
    (car pt)
    (cadr pt)
    (if (caddr pt) (caddr pt) 0.0)
  )
)

;; Математическое округление до ближайшего целого.
;; 1.4 -> 1, 1.5 -> 2, -1.5 -> -2.
;; Для отрицательных чисел 0.5 вычитается, потому что fix отбрасывает
;; дробную часть в сторону нуля.
(defun pts:round-int (n)
  (fix (+ n (if (minusp n) -0.5 0.5)))
)

;; Перевод миллиметров в метры.
(defun pts:mm-to-m (mm)
  (/ (float mm) 1000.0)
)

(defun pts:unix-path (path)
  (if path
    (vl-string-translate "\\" "/" path)
    path
  )
)

(defun pts:win-path (path)
  (if path
    (vl-string-translate "/" "\\" path)
    path
  )
)

(defun pts:default-xlsx-path (/ prefix name)
  (setq prefix (getvar "DWGPREFIX"))
  (setq name (vl-filename-base (getvar "DWGNAME")))
  (if (or (null prefix) (= prefix ""))
    (setq prefix (getvar "TEMPPREFIX"))
  )
  (strcat (pts:unix-path prefix) name "_points.xlsx")
)

(defun pts:replace-extension (path new-ext / base)
  (setq path (pts:unix-path path))
  (setq base (vl-filename-base path))
  (strcat (vl-filename-directory path) "/" base new-ext)
)

(defun pts:highlight (ename)
  (if ename (redraw ename 3))
)

(defun pts:unhighlight (ename)
  (if ename (redraw ename 4))
)

(defun pts:unhighlight-all (rows / row)
  (foreach row rows
    (pts:unhighlight (nth 4 row))
  )
)

;; rows: список вида (номер x y z ename)
(defun pts:add-row (rows ename / pt n)
  (setq pt (pts:wcs-point ename))
  (if (null pt)
    (progn
      (princ "\nНе удалось прочитать координаты выбранного объекта.")
      rows
    )
    (progn
      (setq pt (pts:ensure-3d pt))
      (setq pt
        (list
          (pts:round-int (car pt))
          (pts:round-int (cadr pt))
          (pts:round-int (caddr pt))
        )
      )
      (setq n (1+ (length rows)))
      (pts:highlight ename)
      (princ
        (strcat
          "\n  "
          (itoa n)
          ":  X=" (itoa (car pt)) " мм"
          "  Y=" (itoa (cadr pt)) " мм"
          "  Z=" (itoa (caddr pt)) " мм"
          "  |  "
          (rtos (pts:mm-to-m (car pt)) 2 3) " м  "
          (rtos (pts:mm-to-m (cadr pt)) 2 3) " м  "
          (rtos (pts:mm-to-m (caddr pt)) 2 3) " м"
        )
      )
      (append rows (list (list n (car pt) (cadr pt) (caddr pt) ename)))
    )
  )
)

;;; ------------------------------------------------------------
;;; Выбор точек
;;; ------------------------------------------------------------

;; Последовательные клики. Enter завершает выбор.
;; Промах по пустому месту не заканчивает команду: entsel в этом случае
;; тоже возвращает nil, поэтому отличаем промах от Enter через ERRNO.
;; ERRNO = 7  — клик мимо объекта
;; ERRNO = 52 — нажат Enter
(defun pts:pick-by-clicks (/ rows sel ename done old-errno)
  (setq rows '()
        done nil
        old-errno (getvar "ERRNO")
  )
  (princ "\nКликайте точки по одной. Порядок кликов станет номерами в Excel.")
  (princ "\nEnter — закончить выбор.")
  (while (not done)
    (setvar "ERRNO" 0)
    (setq sel (entsel "\nВыберите точку или Enter для завершения: "))
    (cond
      (sel
        (setq ename (car sel))
        (cond
          ((not (pts:supported-p ename))
            (princ "\nЭто не точка. Нужен объект POINT или блок INSERT.")
          )
          (T
            (setq rows (pts:add-row rows ename))
          )
        )
      )
      ((= (getvar "ERRNO") 7)
        ;; Клик мимо точки: ничего не делаем и продолжаем выбор.
      )
      (T
        (setq done T)
      )
    )
  )
  (setvar "ERRNO" old-errno)
  rows
)

;; Рамка / обычное выделение. Порядок задаёт AutoCAD, не клики.
(defun pts:pick-by-window (/ ss i ename rows)
  (setq rows '())
  (princ "\nВыделите точки рамкой или кликами, затем нажмите Enter.")
  (setq ss (ssget '((0 . "POINT,INSERT"))))
  (if ss
    (progn
      (setq i 0)
      (repeat (sslength ss)
        (setq ename (ssname ss i))
        (if (pts:supported-p ename)
          (setq rows (pts:add-row rows ename))
        )
        (setq i (1+ i))
      )
    )
  )
  rows
)

;; Превращает готовый набор выбора в список координат.
;; ssget "_I" можно вызывать только один раз за команду:
;; повторный вызов уже не увидит предварительное выделение.
(defun pts:rows-from-ss (ss / i ename rows)
  (setq rows '())
  (if ss
    (progn
      (setq i 0)
      (repeat (sslength ss)
        (setq ename (ssname ss i))
        (if (pts:supported-p ename)
          (setq rows (pts:add-row rows ename))
        )
        (setq i (1+ i))
      )
    )
  )
  rows
)

;;; ------------------------------------------------------------
;;; Запись в Excel через COM
;;; ------------------------------------------------------------

(defun pts:excel-cell (cells row col / item)
  (setq item (vlax-get-property cells 'Item row col))
  (if (= (type item) 'VARIANT)
    (vlax-variant-value item)
    item
  )
)

(defun pts:release (obj)
  (if (and obj (= (type obj) 'VLA-OBJECT))
    (vl-catch-all-apply 'vlax-release-object (list obj))
  )
)

(defun pts:write-xlsx (filename rows / xlapp books book sheets sheet cells
                               row item excel-ok version format-code write-result)
  (setq excel-ok nil)
  (setq xlapp nil
        books nil
        book nil
        sheets nil
        sheet nil
        cells nil
  )
  (setq filename (pts:unix-path filename))

  (setq xlapp
    (vl-catch-all-apply 'vlax-get-or-create-object (list "Excel.Application"))
  )
  (if (vl-catch-all-error-p xlapp)
    (setq xlapp nil)
  )

  (if xlapp
    (progn
      (setq write-result
        (vl-catch-all-apply
          '(lambda ()
             (vl-catch-all-apply 'vlax-put-property (list xlapp 'Visible :vlax-false))
             (vl-catch-all-apply 'vlax-put-property (list xlapp 'DisplayAlerts :vlax-false))
             (vl-catch-all-apply 'vlax-put-property (list xlapp 'ScreenUpdating :vlax-false))

             (setq books (vlax-get-property xlapp 'Workbooks))
             (setq book (vlax-invoke-method books 'Add))
             (setq sheets (vlax-get-property book 'Sheets))
             (setq sheet (vlax-get-property sheets 'Item 1))
             (vl-catch-all-apply 'vlax-put-property (list sheet 'Name "Points"))
             (setq cells (vlax-get-property sheet 'Cells))

             (vlax-put-property (pts:excel-cell cells 1 1) 'Value2 "N")
             (vlax-put-property (pts:excel-cell cells 1 2) 'Value2 "X, мм")
             (vlax-put-property (pts:excel-cell cells 1 3) 'Value2 "Y, мм")
             (vlax-put-property (pts:excel-cell cells 1 4) 'Value2 "Z, мм")
             (vlax-put-property (pts:excel-cell cells 1 5) 'Value2 "X, м")
             (vlax-put-property (pts:excel-cell cells 1 6) 'Value2 "Y, м")
             (vlax-put-property (pts:excel-cell cells 1 7) 'Value2 "Z, м")

             (setq row 2)
             (foreach item rows
               (vlax-put-property (pts:excel-cell cells row 1) 'Value2 (nth 0 item))
               (vlax-put-property (pts:excel-cell cells row 2) 'Value2 (nth 1 item))
               (vlax-put-property (pts:excel-cell cells row 3) 'Value2 (nth 2 item))
               (vlax-put-property (pts:excel-cell cells row 4) 'Value2 (nth 3 item))
               (vlax-put-property (pts:excel-cell cells row 5) 'Value2 (pts:mm-to-m (nth 1 item)))
               (vlax-put-property (pts:excel-cell cells row 6) 'Value2 (pts:mm-to-m (nth 2 item)))
               (vlax-put-property (pts:excel-cell cells row 7) 'Value2 (pts:mm-to-m (nth 3 item)))
               (setq row (1+ row))
             )

             (vl-catch-all-apply
               'vlax-invoke-method
               (list (vlax-get-property sheet 'Columns) 'AutoFit)
             )

             (if (findfile filename)
               (vl-file-delete filename)
             )

             (setq version
               (vl-catch-all-apply 'vlax-get-property (list xlapp 'Version))
             )
             (if (or (vl-catch-all-error-p version) (null version))
               (setq version "12.0")
             )
             (setq format-code
               (if (>= (atof (vl-princ-to-string version)) 12.0) 51 -4143)
             )

             (vlax-invoke-method
               book
               'SaveAs
               (pts:win-path filename)
               format-code
               ""
               ""
               :vlax-false
               :vlax-false
               1
               1
             )
             T
           )
        )
      )
      (setq excel-ok (and (not (vl-catch-all-error-p write-result)) write-result))
    )
  )

  (if book
    (vl-catch-all-apply 'vlax-invoke-method (list book 'Close :vlax-false))
  )
  (if xlapp
    (vl-catch-all-apply 'vlax-invoke-method (list xlapp 'Quit))
  )
  (pts:release cells)
  (pts:release sheet)
  (pts:release sheets)
  (pts:release book)
  (pts:release books)
  (pts:release xlapp)
  (gc)

  (and excel-ok (or (findfile filename) (findfile (pts:win-path filename))))
)

;;; ------------------------------------------------------------
;;; Запасной вариант: CSV, который открывается в Excel
;;; ------------------------------------------------------------

(defun pts:write-csv (filename rows / file item)
  (setq filename (pts:unix-path filename))
  (setq file (open filename "w"))
  (if (null file)
    nil
    (progn
      ;; BOM, чтобы Excel правильно открыл файл.
      (write-char 239 file)
      (write-char 187 file)
      (write-char 191 file)
      (write-line "N;X, мм;Y, мм;Z, мм;X, м;Y, м;Z, м" file)
      (foreach item rows
        (write-line
          (strcat
            (itoa (nth 0 item)) ";"
            (itoa (nth 1 item)) ";"
            (itoa (nth 2 item)) ";"
            (itoa (nth 3 item)) ";"
            (rtos (pts:mm-to-m (nth 1 item)) 2 3) ";"
            (rtos (pts:mm-to-m (nth 2 item)) 2 3) ";"
            (rtos (pts:mm-to-m (nth 3 item)) 2 3)
          )
          file
        )
      )
      (close file)
      filename
    )
  )
)

(defun pts:save-rows (rows / path saved csv-path)
  (setq path
    (getfiled
      "Сохранить координаты точек"
      (pts:default-xlsx-path)
      "xlsx"
      1
    )
  )
  (cond
    ((null path)
      (princ "\nСохранение отменено.")
      nil
    )
    (T
      (setq path (pts:unix-path path))
      (setq saved (pts:write-xlsx path rows))
      (if saved
        (progn
          (princ (strcat "\nЗаписано точек: " (itoa (length rows))))
          (princ (strcat "\nФайл Excel: " path))
          path
        )
        (progn
          (setq csv-path (pts:replace-extension path ".csv"))
          (princ "\nExcel недоступен через COM. Сохраняю CSV, его можно открыть в Excel.")
          (if (pts:write-csv csv-path rows)
            (progn
              (princ (strcat "\nЗаписано точек: " (itoa (length rows))))
              (princ (strcat "\nФайл: " csv-path))
              csv-path
            )
            (progn
              (princ "\nНе удалось записать файл.")
              nil
            )
          )
        )
      )
    )
  )
)

;;; ------------------------------------------------------------
;;; Общий запуск команды
;;; ------------------------------------------------------------

(defun pts:run (mode implied-ss / *error* rows)
  (defun *error* (msg)
    (pts:unhighlight-all rows)
    (if (and msg (/= msg "Function cancelled") (/= msg "quit / exit abort"))
      (princ (strcat "\nОшибка: " msg))
    )
    (princ)
  )

  (setq rows
    (cond
      ((= mode "IMPLIED") (pts:rows-from-ss implied-ss))
      ((= mode "WINDOW") (pts:pick-by-window))
      (T (pts:pick-by-clicks))
    )
  )

  (cond
    ((null rows)
      (princ "\nТочки не выбраны.")
    )
    ((null (pts:save-rows rows))
      (princ)
    )
  )

  (pts:unhighlight-all rows)
  (princ)
)

;;; ------------------------------------------------------------
;;; Команды AutoCAD
;;; ------------------------------------------------------------

(defun c:SAVEPTS (/ implied)
  (setq implied (ssget "_I" '((0 . "POINT,INSERT"))))
  (if implied
    (progn
      (princ
        (strcat
          "\nУже выделено объектов: "
          (itoa (sslength implied))
          ". Будет использован текущий выбор."
        )
      )
      (pts:run "IMPLIED" implied)
    )
    (pts:run "CLICKS" nil)
  )
)

(defun c:SAVEPTSW ()
  (pts:run "WINDOW" nil)
)

(princ "\nЗагружен savepts.lsp. Команды: SAVEPTS — клики по точкам, SAVEPTSW — выделение рамкой.")
(princ)
