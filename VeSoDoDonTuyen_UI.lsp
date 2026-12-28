;;; ============================================================================
;;; VeSoDoDonTuyen_UI.lsp - Ve So Do Don Tuyen Tu Dien + Giao Dien Song Song CAD
;;; Dong bo theo BANG_TINH_MAU_3.xlsm & mau SLD.dwg (AutoCAD 2025)
;;; Lenh chinh : VESLD  (hoac VESLDUI) -> Mo giao dien Electrical Design Tool
;;; Lenh phu   : VESLD_CLASSIC         -> Ve truc tiep tu Excel khong qua UI
;;; ============================================================================

(vl-load-com)

;;; Duong dan tuy chon toi file giao dien PowerShell WPF (tu tim cung thu muc neu trong)
(if (not (boundp '*sld-ui-path*))
  (setq *sld-ui-path* nil)
)

;;; ----------------------------------------------------------------------------
;;; 1. Tien ich chuyen doi Variant / SafeArray / Chuoi / So tu Excel COM
;;; ----------------------------------------------------------------------------
(defun sld:var-unwrap (v)
  (if (= (type v) 'VARIANT)
    (vlax-variant-value v)
    v
  )
)

(defun sld:var->str (v / u)
  (setq u (sld:var-unwrap v))
  (cond
    ((null u) "")
    ((= u :vlax-null) "")
    ((= (type u) 'STR) (vl-string-trim " \t\r\n" u))
    ((= (type u) 'INT) (itoa u))
    ((= (type u) 'REAL)
     (if (= u (fix u))
       (itoa (fix u))
       (rtos u 2 2)
     )
    )
    (T (vl-princ-to-string u))
  )
)

(defun sld:var->num (v / u s)
  (setq u (sld:var-unwrap v))
  (cond
    ((or (null u) (= u :vlax-null)) 0.0)
    ((or (= (type u) 'INT) (= (type u) 'REAL)) (float u))
    ((= (type u) 'STR)
     (setq s (vl-string-subst "." "," (vl-string-trim " \t\r\n" u)))
     (if (= s "") 0.0 (atof s))
    )
    (T 0.0)
  )
)

(defun sld:fmt-num (val dec)
  (if (<= (abs val) 1e-6)
    ""
    (rtos val 2 dec)
  )
)

(defun sld:safe-str (v)
  (if (or (null v) (= v "")) "" v)
)

(defun sld:is-sys-sheet (name)
  (member (strcase name)
    '("COVER" "PARAMETER TABLE" "THU_VIEN_TRA_CUU" "CAU_HINH_CAD" "THUYET_MINH" "CAD_DATA")
  )
)

(defun sld:2d-to-list (var / sa)
  (if (= (type var) 'VARIANT)
    (setq sa (vlax-variant-value var))
    (setq sa var)
  )
  (if (= (type sa) 'SAFEARRAY)
    (mapcar
      '(lambda (row)
         (if (listp row) row (list row))
       )
      (vlax-safearray->list sa)
    )
    nil
  )
)

(defun sld:default-config ()
  (list
    (cons "BLOCK_CB" "CB")
    (cons "BLOCK_RCCB" "RCCB")
    (cons "BLOCK_EARTH" "EARTHING 1 OHM")
    (cons "SCALE" 125.0)
    (cons "DX" 2700.0)
    (cons "TEXT_H" 220.0)
    (cons "LAY_EQMT" "E-E-ELECT-Eqmt")
    (cons "LAY_CABLE" "EE-Cable LV")
    (cons "LAY_BUSBAR" "EE-Busbar")
    (cons "LAY_TEXT" "TEXT")
    (cons "LAY_SCHEMA" "SCHEMA")
    (cons "LAY_TABLE" "E-TABLE")
    (cons "LAY_EARTH" "E-Earthing")
    (cons "BUS_W" 50.0)
  )
)

;;; ----------------------------------------------------------------------------
;;; 2. Khoi tao Layer, Linetype & cac Block chuan (CB, RCCB, EARTHING, INCOMING, STARTER)
;;; ----------------------------------------------------------------------------
(defun sld:ensure-linetype (ltName)
  (if (not (tblsearch "LTYPE" ltName))
    (vl-catch-all-apply 'vl-cmdf (list "_.-LINETYPE" "_L" ltName "acadiso.lin" ""))
  )
)

(defun sld:ensure-layer (layName colorIdx ltName / lt)
  (setq lt (if (and ltName (tblsearch "LTYPE" ltName)) ltName "Continuous"))
  (if (not (tblsearch "LAYER" layName))
    (entmake
      (list
        '(0 . "LAYER")
        '(100 . "AcDbSymbolTableRecord")
        '(100 . "AcDbLayerTableRecord")
        (cons 2 layName)
        '(70 . 0)
        (cons 62 (if colorIdx colorIdx 7))
        (cons 6 lt)
      )
    )
  )
  layName
)

(defun sld:make-line-ent (lay p1 p2)
  (entmake
    (list
      '(0 . "LINE")
      (cons 8 lay)
      (cons 10 p1)
      (cons 11 p2)
    )
  )
)

(defun sld:make-circle-ent (lay center r)
  (entmake
    (list
      '(0 . "CIRCLE")
      (cons 8 lay)
      (cons 10 center)
      (cons 40 r)
    )
  )
)

(defun sld:make-attdef-ent (lay pt h tag)
  (entmake
    (list
      '(0 . "ATTDEF")
      (cons 8 lay)
      (cons 10 pt)
      (cons 40 h)
      (cons 1 tag)
      (cons 3 tag)
      (cons 2 tag)
      '(70 . 0)
    )
  )
)

(defun sld:ensure-block-cb (blkName layEqmt th sc / attH)
  (setq attH (/ th sc))
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 2) '(10 0.0 0.0 0.0)))
  (sld:make-circle-ent layEqmt '(0.0 10.9644 0.0) 0.1803)
  (sld:make-circle-ent layEqmt '(0.0 -3.8522 0.0) 0.1803)
  (sld:make-line-ent layEqmt '(0.0 10.9644 0.0) '(0.0 6.2081 0.0))
  (sld:make-line-ent layEqmt '(-1.1706 7.3787 0.0) '(1.1706 5.0375 0.0))
  (sld:make-line-ent layEqmt '(1.1706 7.3787 0.0) '(-1.1706 5.0375 0.0))
  (sld:make-line-ent layEqmt '(-3.1041 6.8289 0.0) '(0.0 0.0 0.0))
  (sld:make-line-ent layEqmt '(0.0 0.0 0.0) '(0.0 -3.8522 0.0))
  (sld:make-attdef-ent layEqmt '(2.6 1.5 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 7.1 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 4.3 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 -1.3 0.0) attH "A")
  (entmake '((0 . "ENDBLK")))
)

(defun sld:ensure-block-rccb (blkName layEqmt th sc / attH)
  (setq attH (/ th sc))
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 2) '(10 0.0 0.0 0.0)))
  (sld:make-circle-ent layEqmt '(-2.5556 9.0096 0.0) 0.168)
  (sld:make-circle-ent layEqmt '(-2.5556 -5.8070 0.0) 0.168)
  (sld:make-line-ent layEqmt '(-2.5556 9.0096 0.0) '(-2.5556 5.1754 0.0))
  (sld:make-line-ent layEqmt '(-3.2502 5.1754 0.0) '(-1.8523 5.1754 0.0))
  (sld:make-circle-ent layEqmt '(-2.5556 4.7993 0.0) 0.3761)
  (sld:make-line-ent layEqmt '(-5.6229 5.1754 0.0) '(-2.5556 -0.1924 0.0))
  (sld:make-line-ent layEqmt '(-2.5556 -0.1924 0.0) '(-2.5556 -5.8070 0.0))
  (entmake
    (list
      '(0 . "ELLIPSE")
      '(100 . "AcDbEntity")
      (cons 8 layEqmt)
      '(100 . "AcDbEllipse")
      '(10 -2.5556 -2.4929 0.0)
      '(11 1.1502 0.0 0.0)
      '(210 0.0 0.0 1.0)
      '(40 . 0.4)
      '(41 . 0.0)
      (cons 42 (* 2.0 pi))
    )
  )
  (sld:make-line-ent layEqmt '(0.0 2.4929 0.0) '(0.0 -2.4929 0.0))
  (sld:make-line-ent layEqmt '(0.0 -2.4929 0.0) '(-1.4054 -2.4929 0.0))
  (sld:make-line-ent layEqmt '(-4.0629 2.4929 0.0) '(0.0 2.4929 0.0))
  (sld:make-attdef-ent layEqmt '(2.2 -1.8 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.2 3.8 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.2 1.0 0.0) attH "A")
  (entmake '((0 . "ENDBLK")))
)

(defun sld:ensure-block-rcbo (blkName layEqmt th sc / attH)
  (setq attH (/ th sc))
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 2) '(10 0.0 0.0 0.0)))
  (sld:make-circle-ent layEqmt '(0.0 10.9644 0.0) 0.1803)
  (sld:make-circle-ent layEqmt '(0.0 -3.8522 0.0) 0.1803)
  (sld:make-line-ent layEqmt '(0.0 10.9644 0.0) '(0.0 6.2081 0.0))
  (sld:make-line-ent layEqmt '(-1.1706 7.3787 0.0) '(1.1706 5.0375 0.0))
  (sld:make-line-ent layEqmt '(1.1706 7.3787 0.0) '(-1.1706 5.0375 0.0))
  (sld:make-line-ent layEqmt '(-3.1041 6.8289 0.0) '(0.0 0.0 0.0))
  (sld:make-line-ent layEqmt '(0.0 0.0 0.0) '(0.0 -3.8522 0.0))
  (entmake
    (list
      '(0 . "ELLIPSE")
      '(100 . "AcDbEntity")
      (cons 8 layEqmt)
      '(100 . "AcDbEllipse")
      '(10 0.0 -1.5 0.0)
      '(11 1.1502 0.0 0.0)
      '(210 0.0 0.0 1.0)
      '(40 . 0.4)
      '(41 . 0.0)
      (cons 42 (* 2.0 pi))
    )
  )
  (sld:make-line-ent layEqmt '(2.1 4.4 0.0) '(2.1 -1.5 0.0))
  (sld:make-line-ent layEqmt '(2.1 -1.5 0.0) '(1.1502 -1.5 0.0))
  (sld:make-line-ent layEqmt '(-1.55 4.4 0.0) '(2.1 4.4 0.0))
  (sld:make-attdef-ent layEqmt '(2.6 1.5 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 7.1 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 4.3 0.0) attH "A")
  (sld:make-attdef-ent layEqmt '(2.6 -1.3 0.0) attH "A")
  (entmake '((0 . "ENDBLK")))
)

(defun sld:ensure-block-earth (blkName layEarth th)
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 0) '(10 0.0 0.0 0.0)))
  (sld:make-circle-ent layEarth '(0.0 0.0 0.0) 43.6589)
  (sld:make-line-ent layEarth '(0.0 0.0 0.0) '(0.0 -1061.98 0.0))
  (sld:make-line-ent layEarth '(-439.65 -1061.98 0.0) '(439.65 -1061.98 0.0))
  (sld:make-line-ent layEarth '(-341.51 -1217.20 0.0) '(341.51 -1217.20 0.0))
  (sld:make-line-ent layEarth '(-243.38 -1372.42 0.0) '(243.38 -1372.42 0.0))
  (sld:make-line-ent layEarth '(-145.24 -1527.64 0.0) '(145.24 -1527.64 0.0))
  (entmake
    (list
      '(0 . "TEXT")
      (cons 8 layEarth)
      '(10 0.0 -1850.0 0.0)
      '(11 0.0 -1850.0 0.0)
      (cons 40 th)
      '(72 . 1)
      '(1 . "R < 1 Ohm")
    )
  )
  (entmake '((0 . "ENDBLK")))
)

(defun sld:make-col-line (lay col p1 p2)
  (entmake
    (list
      '(0 . "LINE")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      (cons 62 col)
      '(100 . "AcDbLine")
      (cons 10 p1)
      (cons 11 p2)
    )
  )
)

(defun sld:make-col-circle (lay col pt r)
  (entmake
    (list
      '(0 . "CIRCLE")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      (cons 62 col)
      '(100 . "AcDbCircle")
      (cons 10 pt)
      (cons 40 r)
    )
  )
)

(defun sld:make-col-arc (lay col pt r ang1 ang2)
  (entmake
    (list
      '(0 . "ARC")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      (cons 62 col)
      '(100 . "AcDbCircle")
      (cons 10 pt)
      (cons 40 r)
      '(100 . "AcDbArc")
      (cons 50 ang1)
      (cons 51 ang2)
    )
  )
)

(defun sld:make-col-text (lay col pt h alignH str)
  (if (= alignH 1)
    (entmake
      (list
        '(0 . "TEXT")
        '(100 . "AcDbEntity")
        (cons 8 lay)
        (cons 62 col)
        '(100 . "AcDbText")
        (cons 10 pt)
        (cons 11 pt)
        (cons 40 h)
        '(72 . 1)
        '(73 . 2)
        (cons 1 str)
      )
    )
    (entmake
      (list
        '(0 . "TEXT")
        '(100 . "AcDbEntity")
        (cons 8 lay)
        (cons 62 col)
        '(100 . "AcDbText")
        (cons 10 pt)
        (cons 40 h)
        (cons 1 str)
      )
    )
  )
)

(defun sld:make-fuse-3x2a (lay wireCol xTap y xF1 xF2 xEnd th lblCol)
  (sld:make-col-circle lay wireCol (list xTap y 0.0) 46.0)
  (sld:make-col-line lay 3 (list (+ xTap 46.0) y 0.0) (list xF1 y 0.0))
  (sld:make-col-line lay 5 (list xF1 y 0.0) (list xEnd y 0.0))
  (sld:make-col-line lay 5 (list xF1 (- y 75.0) 0.0) (list xF2 (- y 75.0) 0.0))
  (sld:make-col-line lay 5 (list xF2 (- y 75.0) 0.0) (list xF2 (+ y 75.0) 0.0))
  (sld:make-col-line lay 5 (list xF2 (+ y 75.0) 0.0) (list xF1 (+ y 75.0) 0.0))
  (sld:make-col-line lay 5 (list xF1 (+ y 75.0) 0.0) (list xF1 (- y 75.0) 0.0))
  (sld:make-col-text lay lblCol (list (* 0.5 (+ xF1 xF2)) (+ y 220.0) 0.0) th 1 "3x2A")
)

(defun sld:make-pilot-lamps (lay y xR xY xB th / lx lc ltxt)
  (foreach lp (list (list xR 1 "R") (list xY 2 "Y") (list xB 5 "B"))
    (setq lx (car lp) lc (cadr lp) ltxt (caddr lp))
    (sld:make-col-circle lay lc (list lx y 0.0) 137.3)
    (sld:make-col-line lay lc (list (- lx 161.8) (+ y 161.8) 0.0) (list (- lx 97.1) (+ y 97.1) 0.0))
    (sld:make-col-line lay lc (list (+ lx 97.1) (+ y 97.1) 0.0) (list (+ lx 161.8) (+ y 161.8) 0.0))
    (sld:make-col-line lay lc (list (- lx 161.8) (- y 161.8) 0.0) (list (- lx 97.1) (- y 97.1) 0.0))
    (sld:make-col-line lay lc (list (+ lx 97.1) (- y 97.1) 0.0) (list (+ lx 161.8) (- y 161.8) 0.0))
    (sld:make-col-text lay 3 (list lx (+ y 360.0) 0.0) th 1 ltxt)
  )
  (sld:make-col-line lay 3 (list (+ xR 137.3) y 0.0) (list (- xY 137.3) y 0.0))
  (sld:make-col-line lay 3 (list (+ xY 137.3) y 0.0) (list (- xB 137.3) y 0.0))
)

(defun sld:ensure-block-incoming-mm (blkName layEqmt th / )
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 0) '(10 0.0 0.0 0.0)))
  (sld:make-fuse-3x2a layEqmt 7 0.0 0.0 412.6 1022.6 1536.4 th 7)
  (sld:make-pilot-lamps layEqmt 0.0 1673.7 2780.9 3888.1 th)
  (sld:make-fuse-3x2a layEqmt 4 0.0 -468.0 412.6 1022.6 1324.1 th 4)
  (sld:make-col-line layEqmt 6 '(1324.1 -468.0 0.0) '(1324.1 -979.2 0.0))
  (sld:make-col-line layEqmt 4 '(979.1 -979.2 0.0) '(1669.2 -979.2 0.0))
  (sld:make-col-line layEqmt 4 '(1669.2 -979.2 0.0) '(1669.2 -1371.9 0.0))
  (sld:make-col-line layEqmt 4 '(1669.2 -1371.9 0.0) '(979.1 -1371.9 0.0))
  (sld:make-col-line layEqmt 4 '(979.1 -1371.9 0.0) '(979.1 -979.2 0.0))
  (sld:make-col-text layEqmt 7 '(1324.1 -1175.5 0.0) th 1 "MM")
  (sld:make-col-arc layEqmt 4 '(-108.9 -1054.3 0.0) 121.2 (* 0.5 pi) (* 1.5 pi))
  (sld:make-col-arc layEqmt 4 '(-108.9 -1296.7 0.0) 121.2 (* 0.5 pi) (* 1.5 pi))
  (sld:make-col-line layEqmt 4 '(-108.9 -933.1 0.0) '(254.6 -933.1 0.0))
  (sld:make-col-line layEqmt 4 '(-108.9 -1417.9 0.0) '(254.6 -1417.9 0.0))
  (sld:make-col-line layEqmt 6 '(-108.9 -1175.5 0.0) '(979.1 -1175.5 0.0))
  (entmake '((0 . "ENDBLK")))
)

(defun sld:ensure-block-incoming-volt (blkName layEqmt th / )
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 0) '(10 0.0 0.0 0.0)))
  (sld:make-fuse-3x2a layEqmt 7 0.0 0.0 447.6 1217.9 1770.3 th 7)
  (sld:make-pilot-lamps layEqmt 0.0 1907.6 3014.8 4121.9 th)
  (sld:make-col-line layEqmt 4 '(1469.6 0.0 0.0) '(1469.6 -733.6 0.0))
  (sld:make-col-line layEqmt 4 '(1469.6 -733.6 0.0) '(1739.7 -733.6 0.0))
  (sld:make-col-circle layEqmt 4 '(1996.2 -733.6 0.0) 256.5)
  (sld:make-col-text layEqmt 7 '(1996.2 -733.6 0.0) th 1 "VS")
  (sld:make-col-line layEqmt 4 '(2252.7 -733.6 0.0) '(3197.3 -733.6 0.0))
  (sld:make-col-circle layEqmt 4 '(3453.8 -733.6 0.0) 256.5)
  (sld:make-col-text layEqmt 7 '(3453.8 -733.6 0.0) th 1 "V")
  (sld:make-col-text layEqmt 6 '(3453.8 -1274.8 0.0) th 1 "0-500V")
  (entmake '((0 . "ENDBLK")))
)

(defun sld:ensure-block-starter (blkName layEqmt th label / )
  (entmake (list '(0 . "BLOCK") (cons 2 blkName) '(70 . 0) '(10 0.0 0.0 0.0)))
  (sld:make-col-line layEqmt 4 '(-400.0 200.0 0.0) '(400.0 200.0 0.0))
  (sld:make-col-line layEqmt 4 '(400.0 200.0 0.0) '(400.0 -200.0 0.0))
  (sld:make-col-line layEqmt 4 '(400.0 -200.0 0.0) '(-400.0 -200.0 0.0))
  (sld:make-col-line layEqmt 4 '(-400.0 -200.0 0.0) '(-400.0 200.0 0.0))
  (sld:make-col-text layEqmt 7 '(0.0 0.0 0.0) th 1 label)
  (entmake '((0 . "ENDBLK")))
)

(defun sld:init-layers-and-blocks (cfg)
  (sld:ensure-linetype "DASHED")
  (sld:ensure-layer (cdr (assoc "LAY_EQMT" cfg)) 2 "Continuous")
  (sld:ensure-layer (cdr (assoc "LAY_CABLE" cfg)) 3 "Continuous")
  (sld:ensure-layer (cdr (assoc "LAY_BUSBAR" cfg)) 4 "Continuous")
  (sld:ensure-layer (cdr (assoc "LAY_TEXT" cfg)) 7 "Continuous")
  (sld:ensure-layer (cdr (assoc "LAY_SCHEMA" cfg)) 8 "DASHED")
  (sld:ensure-layer (cdr (assoc "LAY_TABLE" cfg)) 7 "Continuous")
  (sld:ensure-layer (cdr (assoc "LAY_EARTH" cfg)) 3 "Continuous")
  (sld:ensure-layer "E-SLD-REV" 1 "Continuous")

  (if (not (tblsearch "BLOCK" (cdr (assoc "BLOCK_CB" cfg))))
    (sld:ensure-block-cb (cdr (assoc "BLOCK_CB" cfg)) (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) (cdr (assoc "SCALE" cfg)))
  )
  (if (not (tblsearch "BLOCK" (cdr (assoc "BLOCK_RCCB" cfg))))
    (sld:ensure-block-rccb (cdr (assoc "BLOCK_RCCB" cfg)) (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) (cdr (assoc "SCALE" cfg)))
  )
  (if (not (tblsearch "BLOCK" "RCBO"))
    (sld:ensure-block-rcbo "RCBO" (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) (cdr (assoc "SCALE" cfg)))
  )
  (if (not (tblsearch "BLOCK" (cdr (assoc "BLOCK_EARTH" cfg))))
    (sld:ensure-block-earth (cdr (assoc "BLOCK_EARTH" cfg)) (cdr (assoc "LAY_EARTH" cfg)) (cdr (assoc "TEXT_H" cfg)))
  )
  (if (not (tblsearch "BLOCK" "INCOMING_MM"))
    (sld:ensure-block-incoming-mm "INCOMING_MM" (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)))
  )
  (if (not (tblsearch "BLOCK" "INCOMING_VOLT"))
    (sld:ensure-block-incoming-volt "INCOMING_VOLT" (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)))
  )
  (if (not (tblsearch "BLOCK" "VFD"))
    (sld:ensure-block-starter "VFD" (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) "VFD")
  )
  (if (not (tblsearch "BLOCK" "DOL"))
    (sld:ensure-block-starter "DOL" (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) "DOL")
  )
  (if (not (tblsearch "BLOCK" "SD"))
    (sld:ensure-block-starter "SD"  (cdr (assoc "LAY_EQMT" cfg)) (cdr (assoc "TEXT_H" cfg)) "S/D")
  )
)

;;; ----------------------------------------------------------------------------
;;; 3. Cac ham ve hinh hoc bang entmake + chen Block / Bang ACAD_TABLE
;;; ----------------------------------------------------------------------------
(defun sld:add-line (lay p1 p2)
  (entmake
    (list
      '(0 . "LINE")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      '(100 . "AcDbLine")
      (cons 10 p1)
      (cons 11 p2)
    )
  )
)

(defun sld:add-pline (lay pts closed / lst)
  (setq lst
    (list
      '(0 . "LWPOLYLINE")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      '(100 . "AcDbPolyline")
      (cons 90 (length pts))
      (cons 70 (if closed 1 0))
    )
  )
  (foreach p pts
    (setq lst (append lst (list (list 10 (float (car p)) (float (cadr p))))))
  )
  (entmake lst)
)

(defun sld:add-pline-w (lay pts closed w / lst)
  (setq lst
    (list
      '(0 . "LWPOLYLINE")
      '(100 . "AcDbEntity")
      (cons 8 lay)
      '(100 . "AcDbPolyline")
      (cons 90 (length pts))
      (cons 70 (if closed 1 0))
      (cons 43 (float (if (and w (> w 0.0)) w 0.0)))
    )
  )
  (foreach p pts
    (setq lst (append lst (list (list 10 (float (car p)) (float (cadr p))))))
  )
  (entmake lst)
)

(defun sld:add-arrow-down (lay x y tipSize / hw)
  (setq hw (* tipSize 0.57735))
  (sld:add-pline lay
    (list
      (list (- x hw) (+ y tipSize))
      (list (+ x hw) (+ y tipSize))
      (list x y)
    )
    T
  )
)

(defun sld:add-tap-triangle (lay x y size / hw)
  (setq hw (* size 0.57735))
  (sld:add-pline lay
    (list
      (list (+ x hw) y)
      (list (- x hw) y)
      (list x (- y size))
    )
    T
  )
)

(defun sld:str-replace-all (str oldStr newStr / pos startPos lenOld lenNew res)
  (setq lenOld   (strlen oldStr)
        lenNew   (strlen newStr)
        startPos 0
        res      str)
  (while (setq pos (vl-string-search oldStr res startPos))
    (setq res      (strcat (substr res 1 pos) newStr (substr res (+ pos lenOld 1)))
          startPos (+ pos lenNew))
  )
  res
)

(defun sld:add-cable-mtext (lay pt h maxSpan str / mtxt)
  (if (and str (/= str ""))
    (progn
      (setq mtxt (sld:str-replace-all str "\r\n" "\\P")
            mtxt (sld:str-replace-all mtxt "\n" "\\P")
            mtxt (sld:str-replace-all mtxt " + " "\\P+ ")
            mtxt (sld:str-replace-all mtxt "+ " "\\P+ ")
            mtxt (sld:str-replace-all mtxt "+PE" "\\P+PE")
            mtxt (sld:str-replace-all mtxt "\\P\\P+ " "\\P+ ")
            mtxt (sld:str-replace-all mtxt "\\P\\P" "\\P"))
      (entmake
        (list
          '(0 . "MTEXT")
          '(100 . "AcDbEntity")
          (cons 8 lay)
          '(100 . "AcDbMText")
          (cons 10 pt)
          (cons 40 h)
          (cons 41 maxSpan)
          '(71 . 7)
          '(72 . 1)
          (cons 1 mtxt)
          (cons 50 (* 0.5 pi))
        )
      )
    )
  )
)

(defun sld:add-text (lay pt h rot alignH str)
  (if (and str (/= str ""))
    (if (= alignH 1)
      (entmake
        (list
          '(0 . "TEXT")
          '(100 . "AcDbEntity")
          (cons 8 lay)
          '(100 . "AcDbText")
          (cons 10 pt)
          (cons 11 pt)
          (cons 40 h)
          (cons 50 rot)
          '(72 . 1)
          '(73 . 2)
          (cons 1 str)
        )
      )
      (entmake
        (list
          '(0 . "TEXT")
          '(100 . "AcDbEntity")
          (cons 8 lay)
          '(100 . "AcDbText")
          (cons 10 pt)
          (cons 40 h)
          (cons 50 rot)
          (cons 1 str)
        )
      )
    )
  )
)

(defun sld:insert-block-entmake (lay blkName pt sc tagVals / blkEnt ent edata attIdx val ax ay az ah atag)
  (setq blkEnt (tblobjname "BLOCK" blkName))
  (if blkEnt
    (progn
      (entmake
        (list
          '(0 . "INSERT")
          '(100 . "AcDbEntity")
          (cons 8 lay)
          '(100 . "AcDbBlockReference")
          (cons 66 (if tagVals 1 0))
          (cons 2 blkName)
          (cons 10 pt)
          (cons 41 sc)
          (cons 42 sc)
          (cons 43 sc)
          '(50 . 0.0)
        )
      )
      (if tagVals
        (progn
          (setq ent (entnext blkEnt)
                attIdx 0)
          (while ent
            (setq edata (entget ent))
            (if (= (cdr (assoc 0 edata)) "ATTDEF")
              (progn
                (setq ax (car (cdr (assoc 10 edata)))
                      ay (cadr (cdr (assoc 10 edata)))
                      az (caddr (cdr (assoc 10 edata)))
                      ah (* sc (cdr (assoc 40 edata)))
                      atag (cdr (assoc 2 edata))
                      val (if (< attIdx (length tagVals)) (nth attIdx tagVals) ""))
                (entmake
                  (list
                    '(0 . "ATTRIB")
                    '(100 . "AcDbEntity")
                    (cons 8 lay)
                    '(100 . "AcDbText")
                    (cons 10 (list (+ (car pt) (* sc ax)) (+ (cadr pt) (* sc ay)) (+ (caddr pt) (* sc az))))
                    (cons 40 ah)
                    (cons 1 (sld:safe-str val))
                    '(100 . "AcDbAttribute")
                    (cons 2 atag)
                    '(70 . 0)
                  )
                )
                (setq attIdx (1+ attIdx))
              )
            )
            (setq ent (entnext ent))
          )
          (entmake '((0 . "SEQEND")))
        )
      )
    )
  )
)

(defun sld:set-table-cell (tbl r c txt txtH align)
  (vla-SetText tbl r c (sld:safe-str txt))
  (vl-catch-all-apply 'vla-SetCellTextHeight (list tbl r c txtH))
  (vl-catch-all-apply 'vla-SetCellAlignment (list tbl r c align))
)

(defun sld:draw-grid-table (lay origin colWidths rowHeights cellMatrix txtH /
                            xCur yCur totalW totalH r c w h txt)
  (setq totalW (apply '+ colWidths)
        totalH (apply '+ rowHeights)
        yCur   (cadr origin))
  (sld:add-line lay (list (car origin) yCur 0.0) (list (+ (car origin) totalW) yCur 0.0))
  (foreach h rowHeights
    (setq yCur (- yCur h))
    (sld:add-line lay (list (car origin) yCur 0.0) (list (+ (car origin) totalW) yCur 0.0))
  )
  (setq xCur (car origin))
  (sld:add-line lay (list xCur (cadr origin) 0.0) (list xCur (- (cadr origin) totalH) 0.0))
  (foreach w colWidths
    (setq xCur (+ xCur w))
    (sld:add-line lay (list xCur (cadr origin) 0.0) (list xCur (- (cadr origin) totalH) 0.0))
  )
  (setq yCur (cadr origin) r 0)
  (foreach h rowHeights
    (setq xCur (car origin) c 0)
    (foreach w colWidths
      (if (< r (length cellMatrix))
        (progn
          (setq txt (nth c (nth r cellMatrix)))
          (if (and txt (/= txt ""))
            (sld:add-text lay (list (+ xCur (* 0.5 w)) (- yCur (* 0.5 h)) 0.0) txtH 0.0 1 txt)
          )
        )
      )
      (setq xCur (+ xCur w) c (1+ c))
    )
    (setq yCur (- yCur h) r (1+ r))
  )
)

;;; ----------------------------------------------------------------------------
;;; 4. Doc cau hinh tu CAU_HINH_CAD va doc du lieu 1 sheet tu
;;; ----------------------------------------------------------------------------
(defun sld:read-config (wb / ws vals cfg key val)
  (setq cfg (sld:default-config))
  (if (not (vl-catch-all-error-p (setq ws (vl-catch-all-apply 'vlax-get-property (list (vlax-get-property wb 'Sheets) 'Item "CAU_HINH_CAD")))))
    (progn
      (setq vals (sld:2d-to-list (vlax-get-property (vlax-get-property ws 'Range "A6:B19") 'Value2)))
      (foreach row vals
        (setq key (sld:var->str (car row))
              val (cadr row))
        (cond
          ((= key "BLOCK_CB_CHINH_NHANH") (if (/= (sld:var->str val) "") (setq cfg (subst (cons "BLOCK_CB" (sld:var->str val)) (assoc "BLOCK_CB" cfg) cfg))))
          ((= key "BLOCK_RCCB_NHOM")      (if (/= (sld:var->str val) "") (setq cfg (subst (cons "BLOCK_RCCB" (sld:var->str val)) (assoc "BLOCK_RCCB" cfg) cfg))))
          ((= key "BLOCK_TIEP_DIA")       (if (/= (sld:var->str val) "") (setq cfg (subst (cons "BLOCK_EARTH" (sld:var->str val)) (assoc "BLOCK_EARTH" cfg) cfg))))
          ((= key "TY_LE_BLOCK_CB")       (if (> (sld:var->num val) 0) (setq cfg (subst (cons "SCALE" (sld:var->num val)) (assoc "SCALE" cfg) cfg))))
          ((= key "KHOANG_CACH_LO")       (if (> (sld:var->num val) 0) (setq cfg (subst (cons "DX" (sld:var->num val)) (assoc "DX" cfg) cfg))))
          ((= key "CHIEU_CAO_TEXT_CAP")   (if (> (sld:var->num val) 0) (setq cfg (subst (cons "TEXT_H" (sld:var->num val)) (assoc "TEXT_H" cfg) cfg))))
          ((= key "LAYER_THIET_BI")       (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_EQMT" (sld:var->str val)) (assoc "LAY_EQMT" cfg) cfg))))
          ((= key "LAYER_CAP")            (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_CABLE" (sld:var->str val)) (assoc "LAY_CABLE" cfg) cfg))))
          ((= key "LAYER_THANH_CAI")      (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_BUSBAR" (sld:var->str val)) (assoc "LAY_BUSBAR" cfg) cfg))))
          ((= key "LAYER_TEXT")           (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_TEXT" (sld:var->str val)) (assoc "LAY_TEXT" cfg) cfg))))
          ((= key "LAYER_KHUNG_TU")       (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_SCHEMA" (sld:var->str val)) (assoc "LAY_SCHEMA" cfg) cfg))))
          ((= key "LAYER_BANG")           (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_TABLE" (sld:var->str val)) (assoc "LAY_TABLE" cfg) cfg))))
          ((= key "DO_RONG_THANH_CAI")    (if (>= (sld:var->num val) 0) (setq cfg (subst (cons "BUS_W" (sld:var->num val)) (assoc "BUS_W" cfg) cfg))))
          ((= key "LAYER_TIEP_DIA")       (if (/= (sld:var->str val) "") (setq cfg (subst (cons "LAY_EARTH" (sld:var->str val)) (assoc "LAY_EARTH" cfg) cfg))))
        )
      )
    )
  )
  cfg
)

(defun sld:cell-str (ws addr)
  (sld:var->str (vlax-get-property (vlax-get-property ws 'Range addr) 'Value2))
)

(defun sld:cell-num (ws addr)
  (sld:var->num (vlax-get-property (vlax-get-property ws 'Range addr) 'Value2))
)

(defun sld:read-cabinet (ws / meta uDay uPha voltStr rows rccbMap feeders maLo loai grp item)
  (setq uDay (sld:cell-num ws "C11")
        uPha (sld:cell-num ws "C12")
        voltStr (cond
                  ((and (> uDay 0) (> uPha 0)) (strcat (itoa (fix uDay)) "/" (itoa (fix uPha)) " V"))
                  ((> uDay 0) (strcat (itoa (fix uDay)) " V"))
                  ((> uPha 0) (strcat (itoa (fix uPha)) " V"))
                  (T "400/230 V")
                ))
  (setq meta
    (list
      (cons "CAB_NAME"  (sld:cell-str ws "C5"))
      (cons "CAB_DESC"  (sld:cell-str ws "C6"))
      (cons "PLACE"     (sld:cell-str ws "C7"))
      (cons "FROM"      (sld:cell-str ws "C8"))
      (cons "FORM"      (sld:cell-str ws "C9"))
      (cons "IP"        (sld:cell-str ws "C10"))
      (cons "VOLTAGE"   voltStr)
      (cons "ISC"       (if (> (sld:cell-num ws "Y12") 0.0) (strcat (rtos (sld:cell-num ws "Y12") 2 2) " kA") "-"))
      (cons "KS"        (rtos (sld:cell-num ws "J5") 2 3))
      (cons "PCAL"      (rtos (sld:cell-num ws "R7") 2 2))
      (cons "MAIN_ICU"      (sld:cell-str ws "J10"))
      (cons "MAIN_TYPE"     (sld:cell-str ws "J12"))
      (cons "MAIN_IN"       (sld:cell-str ws "J13"))
      (cons "INCOMING_OPT"  (strcase (sld:cell-str ws "J14")))
      (cons "MAIN_NOTE"     "")
    )
  )

  (setq rows (sld:2d-to-list (vlax-get-property (vlax-get-property ws 'Range "A18:AE117") 'Value2)))
  (setq rccbMap nil
        feeders nil)

  (foreach row rows
    (setq maLo (sld:var->str (nth 1 row)))
    (if (/= maLo "")
      (progn
        (setq loai (strcase (sld:var->str (nth 23 row))))
        (if (= loai "RCCB")
          (setq rccbMap
            (append rccbMap
              (list
                (cons maLo
                  (list
                    (cons "ID" maLo)
                    (cons "TAG1" (sld:var->str (nth 25 row)))
                    (cons "TAG2" (sld:var->str (nth 26 row)))
                    (cons "TAG3" (sld:var->str (nth 27 row)))
                    (cons "BLK"  (sld:var->str (nth 29 row)))
                  )
                )
              )
            )
          )
          (progn
            (setq grp (sld:var->str (nth 11 row)))
            (setq item
              (list
                (cons "ID"      maLo)
                (cons "EQUIP"   (sld:var->str (nth 2 row)))
                (cons "PHA"     (strcase (sld:var->str (nth 4 row))))
                (cons "PDAT"    (sld:var->num (nth 6 row)))
                (cons "PTT"     (sld:var->num (nth 12 row)))
                (cons "IR"      (sld:var->num (nth 13 row)))
                (cons "IY"      (sld:var->num (nth 14 row)))
                (cons "IB"      (sld:var->num (nth 15 row)))
                (cons "I3P"     (sld:var->num (nth 16 row)))
                (cons "GROUP"   grp)
                (cons "TAG1"    (sld:var->str (nth 25 row)))
                (cons "TAG2"    (sld:var->str (nth 26 row)))
                (cons "TAG3"    (sld:var->str (nth 27 row)))
                (cons "CABLE"   (sld:var->str (nth 28 row)))
                (cons "BLK"     (sld:var->str (nth 29 row)))
                (cons "STARTER" (strcase (sld:var->str (nth 30 row))))
              )
            )
            (setq feeders (append feeders (list item)))
          )
        )
      )
    )
  )
  (list (cons "META" meta) (cons "RCCBS" rccbMap) (cons "FEEDERS" feeders))
)

;;; ----------------------------------------------------------------------------
;;; 5. Ve 1 Tu Dien hoan chinh theo bo cuc SLD.dwg
;;; ----------------------------------------------------------------------------
(defun sld:draw-cabinet (ms cab cfg basePt unitMode /
                         meta rccbs feeders nFdr dx sc th
                         layEqmt layCable layBus layText laySchema layTable layEarth
                         blkCb blkRccb blkEarth
                         xLeft x0 xLast xMain xRight yBus yTop yBot yTblTop
                         i fdr fx grp grpSpanMap curGrp xs grpObj xFirst xLastG xMid ySubBus
                         cbY cbBlk cabTxt stOpt stBlk ySt stHalfH
                         tblInfo r tblLbl tblLoad colIdx pVal rowVals rStr yStr bStr ryStr
                         row0 row1 rowR rowY rowB row3 colWList
                         incOpt hasInc)

  (setq meta    (cdr (assoc "META" cab))
        rccbs   (cdr (assoc "RCCBS" cab))
        feeders (cdr (assoc "FEEDERS" cab))
        nFdr    (length feeders))

  (if (= nFdr 0)
    (progn
      (princ (strcat "\n[Bo qua] Tu '" (cdr (assoc "CAB_NAME" meta)) "' khong co lo nhanh nao."))
      0.0
    )
    (progn
      (setq dx        (cdr (assoc "DX" cfg))
            sc        (cdr (assoc "SCALE" cfg))
            th        (cdr (assoc "TEXT_H" cfg))
            layEqmt   (cdr (assoc "LAY_EQMT" cfg))
            layCable  (cdr (assoc "LAY_CABLE" cfg))
            layBus    (cdr (assoc "LAY_BUSBAR" cfg))
            layText   (cdr (assoc "LAY_TEXT" cfg))
            laySchema (cdr (assoc "LAY_SCHEMA" cfg))
            layTable  (cdr (assoc "LAY_TABLE" cfg))
            layEarth  (cdr (assoc "LAY_EARTH" cfg))
            blkCb     (cdr (assoc "BLOCK_CB" cfg))
            blkRccb   (cdr (assoc "BLOCK_RCCB" cfg))
            blkEarth  (cdr (assoc "BLOCK_EARTH" cfg)))

      (setq incOpt  (cdr (assoc "INCOMING_OPT" meta))
            hasInc  (or (= incOpt "MM") (= incOpt "VOLT"))
            xLeft   (car basePt)
            x0      (+ xLeft 4400.0)
            xLast   (+ x0 (* (1- nFdr) dx))
            xMain   (max (* 0.5 (+ x0 xLast)) (+ x0 8200.0))
            xRight  (max (+ xLast 2270.0) (+ x0 15500.0) (if hasInc (+ xMain 5200.0) 0.0))
            yBus    (cadr basePt)
            yTop    (+ yBus (if hasInc 6670.0 6070.0))
            yBot    (- yBus 6728.0)
            yTblTop (- yBus 12516.0))

      ;; 5.1 Khung SCHEMA net dut & Block Tiep dia
      (sld:add-pline laySchema
        (list
          (list (- x0 1350.0) yTop)
          (list xRight yTop)
          (list xRight yBot)
          (list (- x0 1350.0) yBot)
        )
        T
      )
      (sld:insert-block-entmake layEarth blkEarth (list (- xRight 1360.0) yBot 0.0) 1.0 nil)

      ;; 5.2 Bang thong so tu goc tren-trai
      (setq rowVals
        (list
          (list (cdr (assoc "CAB_NAME" meta)) (cdr (assoc "CAB_DESC" meta)))
          (list "PLACE" (cdr (assoc "PLACE" meta)))
          (list "VOLTAGE" (cdr (assoc "VOLTAGE" meta)))
          (list "Pcal(kW)" (cdr (assoc "PCAL" meta)))
          (list "Ks" (cdr (assoc "KS" meta)))
          (list "Isc" (cdr (assoc "ISC" meta)))
          (list "FORM" (cdr (assoc "FORM" meta)))
          (list "IP" (cdr (assoc "IP" meta)))
        )
      )
      (if ms
        (progn
          (setq tblInfo (vla-AddTable ms (vlax-3d-point (list (- x0 1010.0) (- yTop 260.0) 0.0)) 8 2 600.0 2500.0))
          (vla-put-Layer tblInfo layTable)
          (vla-put-RegenerateTableSuppressed tblInfo :vlax-true)
          (vl-catch-all-apply 'vla-UnmergeCells (list tblInfo 0 0 0 1))
          (vla-SetColumnWidth tblInfo 0 2100.0)
          (vla-SetColumnWidth tblInfo 1 3800.0)
          (setq r 0)
          (foreach rv rowVals
            (vla-SetRowHeight tblInfo r 600.0)
            (sld:set-table-cell tblInfo r 0 (car rv) th acMiddleCenter)
            (sld:set-table-cell tblInfo r 1 (cadr rv) th acMiddleCenter)
            (setq r (1+ r))
          )
          (vla-put-RegenerateTableSuppressed tblInfo :vlax-false)
        )
        (sld:draw-grid-table layTable (list (- x0 1010.0) (- yTop 260.0) 0.0) '(2100.0 3800.0) '(600.0 600.0 600.0 600.0 600.0 600.0 600.0 600.0) rowVals th)
      )

      ;; 5.3 Nguon cap den + Do luong Incoming + CB Tong + Thanh cai chinh
      (sld:add-line layCable (list xMain (+ yTop 200.0) 0.0) (list xMain (+ yBus 3824.0) 0.0))
      (sld:add-arrow-down layCable xMain (+ yTop 200.0) 395.0)
      (sld:add-text layText (list (+ xMain 280.0) (+ yTop 260.0) 0.0) th 0.0 0 (cdr (assoc "FROM" meta)))
      (cond
        ((= incOpt "MM")
         (sld:insert-block-entmake layEqmt "INCOMING_MM" (list xMain (+ yBus 5850.0) 0.0) 1.0 nil)
        )
        ((= incOpt "VOLT")
         (sld:insert-block-entmake layEqmt "INCOMING_VOLT" (list xMain (+ yBus 5850.0) 0.0) 1.0 nil)
        )
      )
      (sld:insert-block-entmake layEqmt blkCb
        (list xMain (+ yBus (* 19.63 sc)) 0.0)
        sc
        (list
          (cdr (assoc "MAIN_ICU" meta))
          (cdr (assoc "MAIN_TYPE" meta))
          (cdr (assoc "MAIN_IN" meta))
          (cdr (assoc "MAIN_NOTE" meta))
        )
      )
      (sld:add-line layCable (list xMain (+ yBus (* 15.78 sc)) 0.0) (list xMain yBus 0.0))

      (sld:add-pline-w layBus
        (list (list (- x0 500.0) yBus) (list (+ xLast 730.0) yBus))
        nil
        (cdr (assoc "BUS_W" cfg))
      )

      ;; 5.4 Bang nhan trai
      (if ms
        (progn
          (setq tblLbl (vla-AddTable ms (vlax-3d-point (list xLeft yBus 0.0)) 2 1 3200.0 2500.0))
          (vla-put-Layer tblLbl layTable)
          (vla-put-RegenerateTableSuppressed tblLbl :vlax-true)
          (vla-SetColumnWidth tblLbl 0 2950.0)
          (vla-SetRowHeight tblLbl 0 3200.0)
          (vla-SetRowHeight tblLbl 1 9300.0)
          (sld:set-table-cell tblLbl 0 0 "PROTECTIVE\nEQUIPMENT" th acMiddleCenter)
          (sld:set-table-cell tblLbl 1 0 "CABLE" th acMiddleCenter)
          (vla-put-RegenerateTableSuppressed tblLbl :vlax-false)
        )
        (sld:draw-grid-table layTable (list xLeft yBus 0.0) '(2450.0) '(3200.0 9300.0) '(("PROTECTIVE EQUIPMENT") ("CABLE")) th)
      )

      ;; 5.5 Ve cac nhom RCCB va thanh cai phu
      (setq grpSpanMap nil
            i 0)
      (foreach fdr feeders
        (setq grp (cdr (assoc "GROUP" fdr)))
        (if (/= grp "")
          (progn
            (setq fx (+ x0 (* i dx)))
            (if (assoc grp grpSpanMap)
              (setq grpSpanMap
                (subst (cons grp (append (cdr (assoc grp grpSpanMap)) (list fx)))
                       (assoc grp grpSpanMap)
                       grpSpanMap)
              )
              (setq grpSpanMap (append grpSpanMap (list (cons grp (list fx)))))
            )
          )
        )
        (setq i (1+ i))
      )

      (setq ySubBus (- yBus 2704.0))
      (foreach gSpan grpSpanMap
        (setq curGrp (car gSpan)
              xs     (cdr gSpan)
              xFirst (apply 'min xs)
              xLastG (apply 'max xs)
              xMid   (* 0.5 (+ xFirst xLastG))
              grpObj (cdr (assoc curGrp rccbs)))
        (sld:add-tap-triangle layCable xMid yBus 260.0)
        (sld:add-line layCable (list xMid yBus 0.0) (list xMid (- yBus 791.0) 0.0))
        (sld:insert-block-entmake layEqmt
          (if (and grpObj (/= (cdr (assoc "BLK" grpObj)) "")) (cdr (assoc "BLK" grpObj)) blkRccb)
          (list (+ xMid (* 2.5556 sc)) (- yBus 791.0 (* 9.0096 sc)) 0.0)
          sc
          (if grpObj
            (list (cdr (assoc "TAG1" grpObj)) (cdr (assoc "TAG2" grpObj)) (cdr (assoc "TAG3" grpObj)))
            (list "30mA" "RCCB-4P" "16 A")
          )
        )
        (sld:add-line layCable (list xMid (- yBus 791.0 (* 14.8166 sc)) 0.0) (list xMid ySubBus 0.0))
        (sld:add-pline-w layBus
          (list (list (- xFirst 460.0) ySubBus) (list (+ xLastG 890.0) ySubBus))
          nil
          (cdr (assoc "BUS_W" cfg))
        )
      )

      ;; 5.6 Ve tung lo nhanh
      (setq i 0)
      (foreach fdr feeders
        (setq fx  (+ x0 (* i dx))
              grp (cdr (assoc "GROUP" fdr)))
        (if (/= grp "")
          (progn
            (sld:add-tap-triangle layCable fx ySubBus 260.0)
            (sld:add-line layCable (list fx ySubBus 0.0) (list fx (- ySubBus 457.0) 0.0))
            (setq cbY (- ySubBus 457.0 (* 10.9644 sc)))
          )
          (progn
            (sld:add-tap-triangle layCable fx yBus 260.0)
            (sld:add-line layCable (list fx yBus 0.0) (list fx (- yBus 489.0) 0.0))
            (setq cbY (- yBus 489.0 (* 10.9644 sc)))
          )
        )
        (setq cbBlk (cond
                      ((/= (cdr (assoc "BLK" fdr)) "") (cdr (assoc "BLK" fdr)))
                      ((wcmatch (strcase (sld:safe-str (cdr (assoc "TAG2" fdr)))) "RCBO*") "RCBO")
                      ((wcmatch (strcase (sld:safe-str (cdr (assoc "TAG2" fdr)))) "RCCB*") blkRccb)
                      (T blkCb)
                    ))
        (if (= (strcase cbBlk) (strcase blkRccb))
          (sld:insert-block-entmake layEqmt cbBlk
            (list (+ fx (* 2.5556 sc)) (+ cbY (* 1.9548 sc)) 0.0)
            sc
            (list (cdr (assoc "TAG1" fdr)) (cdr (assoc "TAG2" fdr)) (cdr (assoc "TAG3" fdr)))
          )
          (sld:insert-block-entmake layEqmt cbBlk
            (list fx cbY 0.0)
            sc
            (list (cdr (assoc "TAG1" fdr)) (cdr (assoc "TAG2" fdr)) (cdr (assoc "TAG3" fdr)) "")
          )
        )
        (setq stOpt (strcase (sld:safe-str (cdr (assoc "STARTER" fdr))))
              stBlk (cond
                      ((= stOpt "VFD") "VFD")
                      ((= stOpt "DOL") "DOL")
                      ((or (= stOpt "S/D") (= stOpt "SD") (= stOpt "Y/D") (= stOpt "STAR-DELTA")) "SD")
                      (T "")
                    )
              ySt (+ yBot 860.0)
              stHalfH 200.0)
        (if (/= stBlk "")
          (progn
            (sld:add-line layCable (list fx (- cbY (* 3.8522 sc)) 0.0) (list fx (+ ySt stHalfH) 0.0))
            (sld:insert-block-entmake layEqmt stBlk (list fx ySt 0.0) 1.0 nil)
            (sld:add-line layCable (list fx (- ySt stHalfH) 0.0) (list fx yTblTop 0.0))
          )
          (sld:add-line layCable (list fx (- cbY (* 3.8522 sc)) 0.0) (list fx yTblTop 0.0))
        )
        (sld:add-arrow-down layCable fx yTblTop 245.0)
        (setq cabTxt (cdr (assoc "CABLE" fdr)))
        (if (/= cabTxt "")
          (sld:add-cable-mtext layText (list (- fx 150.0) (+ yTblTop 450.0) 0.0) th 4800.0 cabTxt)
        )
        ;; Danh dau lo thay doi (Revision) tren layer E-SLD-REV
        (if (and (assoc "CHANGED" fdr) (= (cdr (assoc "CHANGED" fdr)) 1))
          (progn
            (sld:add-pline "E-SLD-REV"
              (list
                (list (- fx (* 0.42 dx)) (+ yTblTop 100.0))
                (list (+ fx (* 0.42 dx)) (+ yTblTop 100.0))
                (list (+ fx (* 0.42 dx)) (- yBus 100.0))
                (list (- fx (* 0.42 dx)) (- yBus 100.0))
              )
              T
            )
            (sld:make-col-text "E-SLD-REV" 1 (list fx (- yBus 220.0) 0.0) (* th 0.85) 1 "REV")
          )
        )
        (setq i (1+ i))
      )

      ;; 5.7 Bang phu tai duoi cung
      (if ms
        (progn
          (setq tblLoad (vla-AddTable ms (vlax-3d-point (list xLeft yTblTop 0.0)) 6 (+ 2 nFdr) 750.0 dx))
          (vla-put-Layer tblLoad layTable)
          (vla-put-RegenerateTableSuppressed tblLoad :vlax-true)
          (vl-catch-all-apply 'vla-UnmergeCells (list tblLoad 0 0 0 (+ 1 nFdr)))
          (vla-SetColumnWidth tblLoad 0 1800.0)
          (vla-SetColumnWidth tblLoad 1 1250.0)
          (vla-MergeCells tblLoad 0 0 0 1)
          (vla-MergeCells tblLoad 1 1 0 1)
          (vla-MergeCells tblLoad 2 5 0 0)
          (sld:set-table-cell tblLoad 0 0 "ROUTING" th acMiddleCenter)
          (sld:set-table-cell tblLoad 1 0 "EQUIPMENT" th acMiddleCenter)
          (sld:set-table-cell tblLoad 2 0 (if (= unitMode "KW") "POWER\n(kW)" "CURRENT\n(A)") th acMiddleCenter)
          (sld:set-table-cell tblLoad 2 1 "R" th acMiddleCenter)
          (sld:set-table-cell tblLoad 3 1 "Y" th acMiddleCenter)
          (sld:set-table-cell tblLoad 4 1 "B" th acMiddleCenter)
          (sld:set-table-cell tblLoad 5 1 "RYBN" th acMiddleCenter)
          (setq r 0)
          (while (< r 6)
            (vla-SetRowHeight tblLoad r 700.0)
            (setq r (1+ r))
          )
          (setq i 0)
          (foreach fdr feeders
            (setq colIdx (+ 2 i))
            (vla-SetColumnWidth tblLoad colIdx dx)
            (sld:set-table-cell tblLoad 0 colIdx (cdr (assoc "ID" fdr)) th acMiddleCenter)
            (sld:set-table-cell tblLoad 1 colIdx (cdr (assoc "EQUIP" fdr)) th acMiddleCenter)
            (if (= unitMode "KW")
              (progn
                (setq pVal (cdr (assoc "PTT" fdr)))
                (setq rStr  (if (and (> pVal 0) (= (cdr (assoc "PHA" fdr)) "R")) (sld:fmt-num pVal 2) "")
                      yStr  (if (and (> pVal 0) (= (cdr (assoc "PHA" fdr)) "Y")) (sld:fmt-num pVal 2) "")
                      bStr  (if (and (> pVal 0) (= (cdr (assoc "PHA" fdr)) "B")) (sld:fmt-num pVal 2) "")
                      ryStr (if (and (> pVal 0) (or (= (cdr (assoc "PHA" fdr)) "RYB") (= (cdr (assoc "PHA" fdr)) "RYBN"))) (sld:fmt-num pVal 2) ""))
              )
              (progn
                (setq rStr  (sld:fmt-num (cdr (assoc "IR" fdr)) 1)
                      yStr  (sld:fmt-num (cdr (assoc "IY" fdr)) 1)
                      bStr  (sld:fmt-num (cdr (assoc "IB" fdr)) 1)
                      ryStr (sld:fmt-num (cdr (assoc "I3P" fdr)) 1))
              )
            )
            (sld:set-table-cell tblLoad 2 colIdx rStr th acMiddleCenter)
            (sld:set-table-cell tblLoad 3 colIdx yStr th acMiddleCenter)
            (sld:set-table-cell tblLoad 4 colIdx bStr th acMiddleCenter)
            (sld:set-table-cell tblLoad 5 colIdx ryStr th acMiddleCenter)
            (setq i (1+ i))
          )
          (vla-put-RegenerateTableSuppressed tblLoad :vlax-false)
        )
        (progn
          (setq colWList (list 1350.0 1200.0)
                row0 (list "ROUTING" "")
                row1 (list "EQUIPMENT" "")
                rowR (list (if (= unitMode "KW") "POWER(kW)" "CURRENT(A)") "R")
                rowY (list "" "Y")
                rowB (list "" "B")
                row3 (list "" "RYBN"))
          (foreach fdr feeders
            (setq colWList (append colWList (list dx))
                  row0 (append row0 (list (cdr (assoc "ID" fdr))))
                  row1 (append row1 (list (cdr (assoc "EQUIP" fdr))))
                  rowR (append rowR (list (sld:fmt-num (cdr (assoc "IR" fdr)) 1)))
                  rowY (append rowY (list (sld:fmt-num (cdr (assoc "IY" fdr)) 1)))
                  rowB (append rowB (list (sld:fmt-num (cdr (assoc "IB" fdr)) 1)))
                  row3 (append row3 (list (sld:fmt-num (cdr (assoc "I3P" fdr)) 1))))
          )
          (sld:draw-grid-table layTable (list xLeft yTblTop 0.0) colWList '(700.0 700.0 700.0 700.0 700.0 700.0) (list row0 row1 rowR rowY rowB row3) th)
        )
      )

      (+ (- xRight xLeft) 5000.0)
    )
  )
)

;;; ----------------------------------------------------------------------------
;;; 6. Giao dien song song CAD (Electrical Design Tool) & Cau noi Ve Tu UI
;;; ----------------------------------------------------------------------------
(defun sld:find-ui-script ( / p lspFile lspDir sameDirPath envPath)
  (setq lspFile (findfile "VeSoDoDonTuyen_UI.lsp")
        lspDir (if lspFile (vl-filename-directory lspFile) nil)
        sameDirPath (if lspDir (strcat lspDir "\\ElectricalDesignTool.ps1") nil)
        envPath (strcat (getenv "USERPROFILE") "\\.gemini\\antigravity\\scratch\\ElectricalDesignTool\\ElectricalDesignTool.ps1"))
  (cond
    ((and *sld-ui-path* (findfile *sld-ui-path*)) (findfile *sld-ui-path*))
    ((and sameDirPath (findfile sameDirPath)) (setq *sld-ui-path* (findfile sameDirPath)))
    ((findfile envPath) (setq *sld-ui-path* (findfile envPath)))
    ((findfile "ElectricalDesignTool.ps1") (setq *sld-ui-path* (findfile "ElectricalDesignTool.ps1")))
    (T
      (setq p (getfiled "Chon file giao dien ElectricalDesignTool.ps1" "" "ps1" 4))
      (if p (setq *sld-ui-path* p))
      p
    )
  )
)

(defun c:VESLDUI () (c:VESLD))
(defun c:VESODODONTUYEN () (c:VESLD))

;;; Lenh chinh: Mo giao dien Electrical Design Tool chay song song voi AutoCAD
(defun c:VESLD ( / uiPath wsh cmd)
  (setq uiPath (sld:find-ui-script))
  (if (not uiPath)
    (progn
      (princ "\n[Loi] Khong tim thay file ElectricalDesignTool.ps1!")
      (exit)
    )
  )
  (setq cmd (strcat "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File \"" uiPath "\""))
  (setq wsh (vl-catch-all-apply 'vlax-create-object (list "WScript.Shell")))
  (if (and wsh (not (vl-catch-all-error-p wsh)))
    (progn
      ;; Run(..., 0, :vlax-false) -> chay an console, khong block AutoCAD!
      (vlax-invoke-method wsh 'Run cmd 0 :vlax-false)
      (vlax-release-object wsh)
      (princ "\n[Electrical Design Tool] Da mo giao dien chay song song voi AutoCAD.")
    )
    (progn
      (startapp "powershell.exe" (strcat "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -STA -File \"" uiPath "\""))
      (princ "\n[Electrical Design Tool] Da khoi chay giao dien.")
    )
  )
  (princ)
)

;;; Entry point for the original PowerShell UI.
(defun sld:draw-from-ui ( / payloadPath)
  (setq payloadPath (strcat (getenv "TEMP") "\\sld_ui_payload.lsp"))
  (if (findfile payloadPath)
    (progn
      (setq *sld-ui-payload* nil)
      (load payloadPath)
      (sld:draw-payload *sld-ui-payload*)
    )
    (princ (strcat "\n[Loi] Khong tim thay du lieu tu giao dien: " payloadPath))
  )
  (princ)
)

;;; The desktop sends an association list as data. Only this renderer is loaded as code.
(defun sld:draw-data-file (payloadPath / stream line source data)
  (setq stream (vl-catch-all-apply 'open (list payloadPath "r" "utf8")))
  (cond
    ((or (vl-catch-all-error-p stream) (not stream))
      (princ "\n[Loi] Khong mo duoc du lieu UTF-8. Kiem tra file va LISPSYS.")
    )
    (T
      (setq source "")
      (while (setq line (read-line stream))
        (setq source (strcat source " " line))
      )
      (close stream)
      (vl-file-delete payloadPath)
      (setq data (vl-catch-all-apply 'read (list source)))
      (if (or (vl-catch-all-error-p data) (not (listp data)))
        (princ "\n[Loi] Du lieu ve khong hop le.")
        (sld:draw-payload data)
      )
    )
  )
  (princ)
)

;;; ----------------------------------------------------------------------------
;;; 6.1 Quan ly XDATA dinh danh tu ("MEP_SLD_PANEL") & Cap nhat tai cho (Upsert)
;;; ----------------------------------------------------------------------------
(defun sld:ensure-xdata-app ()
  (if (not (tblsearch "APPID" "MEP_SLD_PANEL"))
    (regapp "MEP_SLD_PANEL")
  )
)

(defun sld:pt3d (pt)
  (list
    (float (if (car pt) (car pt) 0.0))
    (float (if (cadr pt) (cadr pt) 0.0))
    (float (if (caddr pt) (caddr pt) 0.0))
  )
)

(defun sld:attach-xdata (ent panelUid cabName basePt wDrawn / edata etype uidStr nameStr pt3 xd newData vObj xType xData)
  (setq edata (if ent (entget ent '("MEP_SLD_PANEL")) nil))
  (if edata
    (progn
      (setq etype (cdr (assoc 0 edata)))
      (if (not (member etype '("ATTRIB" "SEQEND")))
        (progn
          (sld:ensure-xdata-app)
          (setq uidStr  (sld:safe-str panelUid)
                nameStr (strcase (sld:safe-str cabName))
                pt3     (sld:pt3d basePt)
                xd      (list -3
                          (list "MEP_SLD_PANEL"
                            (cons 1000 uidStr)
                            (cons 1000 nameStr)
                            (cons 1011 pt3)
                            (cons 1040 (float (if wDrawn wDrawn 0.0)))
                          )
                        ))
          (setq newData (append (vl-remove-if '(lambda (x) (= (car x) -3)) edata) (list xd)))
          (if (not (entmod newData))
            ;; Fallback cho ACAD_TABLE hoac VLA entity
            (vl-catch-all-apply
              '(lambda ()
                 (setq vObj  (vlax-ename->vla-object ent)
                       xType (vlax-make-safearray vlax-vbInteger '(0 . 4))
                       xData (vlax-make-safearray vlax-vbVariant '(0 . 4)))
                 (vlax-safearray-fill xType '(1001 1000 1000 1011 1040))
                 (vlax-safearray-fill xData
                   (list
                     (vlax-make-variant "MEP_SLD_PANEL" vlax-vbString)
                     (vlax-make-variant uidStr vlax-vbString)
                     (vlax-make-variant nameStr vlax-vbString)
                     (vlax-3d-point pt3)
                     (vlax-make-variant (float (if wDrawn wDrawn 0.0)) vlax-vbDouble)
                   )
                 )
                 (vla-SetXData vObj xType xData)
               )
            )
          )
        )
      )
    )
  )
)

(defun sld:tag-entities-after (lastEnt panelUid cabName basePt wDrawn / e)
  (setq e (if lastEnt (entnext lastEnt) (entnext)))
  (while e
    (sld:attach-xdata e panelUid cabName basePt wDrawn)
    (setq e (entnext e))
  )
)

(defun sld:get-panel-xdata (ent / edata xdList appData uid cab pt wd item)
  (setq edata  (if ent (entget ent '("MEP_SLD_PANEL")) nil)
        xdList (cdr (assoc -3 edata))
        appData (cdr (assoc "MEP_SLD_PANEL" xdList)))
  (if appData
    (progn
      (setq uid "" cab "" pt nil wd 0.0)
      (foreach item appData
        (cond
          ((= (car item) 1000)
            (if (= uid "")
              (setq uid (sld:safe-str (cdr item)))
              (if (= cab "") (setq cab (strcase (sld:safe-str (cdr item)))))
            )
          )
          ((= (car item) 1011) (setq pt (cdr item)))
          ((and (= (car item) 1010) (not pt)) (setq pt (cdr item)))
          ((= (car item) 1040) (setq wd (cdr item)))
        )
      )
      ;; Tuong thich nguoc neu chi co 1 truong 1000
      (if (and (= cab "") (/= uid ""))
        (setq cab (strcase uid))
      )
      (list uid cab pt wd)
    )
    nil
  )
)

(defun sld:find-cabinet-by-id (panelUid cabName / ssAll i ent info uid cab pt wd
                               targetUid targetName ssByUid ssByName ptUid wdUid ptName wdName)
  (setq ssAll (ssget "_X" (list (list -3 (list "MEP_SLD_PANEL")))))
  (if (not ssAll)
    nil
    (progn
      (setq targetUid  (sld:safe-str panelUid)
            targetName (strcase (sld:safe-str cabName))
            ssByUid    (ssadd)
            ssByName   (ssadd)
            ptUid      nil wdUid 0.0
            ptName     nil wdName 0.0
            i          0)
      (while (< i (sslength ssAll))
        (setq ent  (ssname ssAll i)
              info (sld:get-panel-xdata ent))
        (if info
          (progn
            (setq uid (nth 0 info)
                  cab (nth 1 info)
                  pt  (nth 2 info)
                  wd  (nth 3 info))
            (if (and (/= targetUid "") (= (strcase uid) (strcase targetUid)))
              (progn
                (ssadd ent ssByUid)
                (if (and (not ptUid) pt) (setq ptUid pt))
                (if (and (= wdUid 0.0) wd (> wd 0.0)) (setq wdUid wd))
              )
            )
            (if (and (/= targetName "") (= cab targetName))
              (progn
                (ssadd ent ssByName)
                (if (and (not ptName) pt) (setq ptName pt))
                (if (and (= wdName 0.0) wd (> wd 0.0)) (setq wdName wd))
              )
            )
          )
        )
        (setq i (1+ i))
      )
      (cond
        ((> (sslength ssByUid) 0)  (list ssByUid (if ptUid ptUid '(0.0 0.0 0.0)) wdUid))
        ((> (sslength ssByName) 0) (list ssByName (if ptName ptName '(0.0 0.0 0.0)) wdName))
        (T nil)
      )
    )
  )
)

(defun sld:set-layer-lock (layName lockFlag / tblEnt edata flags newFlags)
  (setq tblEnt (tblobjname "LAYER" layName))
  (if tblEnt
    (progn
      (setq edata (entget tblEnt)
            flags (cdr (assoc 70 edata))
            newFlags (if lockFlag (logior flags 4) (logand flags (lognot 4))))
      (if (/= flags newFlags)
        (entmod (subst (cons 70 newFlags) (assoc 70 edata) edata))
      )
    )
  )
)

(defun sld:delete-ss-safe (ss / i ent lay tblEnt flags lockedLays)
  (if (and ss (> (sslength ss) 0))
    (progn
      (setq lockedLays nil i 0)
      (while (< i (sslength ss))
        (setq ent (ssname ss i)
              lay (cdr (assoc 8 (entget ent))))
        (if (and lay (not (member lay lockedLays)))
          (progn
            (setq tblEnt (tblobjname "LAYER" lay)
                  flags  (if tblEnt (cdr (assoc 70 (entget tblEnt))) 0))
            (if (= (logand flags 4) 4)
              (progn
                (setq lockedLays (cons lay lockedLays))
                (sld:set-layer-lock lay nil)
              )
            )
          )
        )
        (setq i (1+ i))
      )
      (setq i 0)
      (while (< i (sslength ss))
        (setq ent (ssname ss i))
        (if (entget ent) (vl-catch-all-apply 'entdel (list ent)))
        (setq i (1+ i))
      )
      (foreach lay lockedLays
        (sld:set-layer-lock lay T)
      )
    )
  )
)

(defun sld:draw-payload (payload / *error* acadObj doc ms oldCmd oldOsm oldLay undoOpen
                           cfg unitMode cabList newBasePt curNewX cab meta panelUid cabName
                           found targetPt oldWidth lastEnt wDrawn updatedCount createdCount wasEmpty)
  (defun *error* (msg)
    (if oldOsm (setvar "OSMODE" oldOsm))
    (if oldLay (setvar "CLAYER" oldLay))
    (if oldCmd (setvar "CMDECHO" oldCmd))
    (if undoOpen (vl-catch-all-apply 'vla-EndUndoMark (list doc)))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*,*BREAK*")))
      (princ (strcat "\n[Loi VESLD UI] " msg))
    )
    (princ)
  )

  (if (not payload)
    (progn
      (princ "\n[Loi] Du lieu tu giao dien bi rong.")
      (exit)
    )
  )

  (setq cfg      (if (cdr (assoc "CFG" payload)) (cdr (assoc "CFG" payload)) (sld:default-config))
        unitMode (if (cdr (assoc "UNITMODE" payload)) (cdr (assoc "UNITMODE" payload)) "A")
        cabList  (cdr (assoc "CABINETS" payload)))

  (if (null cabList)
    (progn (princ "\n[Thong bao] Khong co tu dien nao de ve.") (exit))
  )

  (setq acadObj (vlax-get-acad-object)
        doc     (if acadObj (vl-catch-all-apply 'vla-get-ActiveDocument (list acadObj)) nil)
        ms      (if (and doc (not (vl-catch-all-error-p doc))) (vla-get-ModelSpace doc) nil))
  (if (vl-catch-all-error-p doc) (setq doc nil))

  (setq wasEmpty     (null (entlast))
        oldCmd       (getvar "CMDECHO")
        oldOsm       (getvar "OSMODE")
        oldLay       (getvar "CLAYER")
        newBasePt    nil
        curNewX      0.0
        updatedCount 0
        createdCount 0)
  (setvar "CMDECHO" 0)
  (setvar "OSMODE" 0)
  (if doc (progn (vla-StartUndoMark doc) (setq undoOpen T)))

  (sld:ensure-xdata-app)
  (sld:init-layers-and-blocks cfg)

  (foreach cab cabList
    (setq meta     (cdr (assoc "META" cab))
          cabName  (strcase (sld:safe-str (cdr (assoc "CAB_NAME" meta))))
          panelUid (sld:safe-str (cdr (assoc "PANEL_UID" meta))))
    (if (= panelUid "") (setq panelUid cabName))
    (setq found (sld:find-cabinet-by-id panelUid cabName))
    (if found
      ;; Nhanh A: Tu DA TON TAI tren ban ve -> Cap nhat tai cho
      (progn
        (setq targetPt (nth 1 found)
              oldWidth (nth 2 found))
        (princ (strcat "\n[Cap nhat tai cho] Tu " cabName " ..."))
        (sld:delete-ss-safe (nth 0 found))
        (setq lastEnt (entlast)
              wDrawn  (sld:draw-cabinet ms cab cfg targetPt unitMode))
        (sld:tag-entities-after lastEnt panelUid cabName targetPt wDrawn)
        (if (and oldWidth (> oldWidth 0.0) (> wDrawn (+ oldWidth 100.0)))
          (princ (strcat "\n[CANH BAO] Tu " cabName " mo rong sang phai, kiem tra khoang cach voi tu ben canh."))
        )
        (setq updatedCount (1+ updatedCount))
      )
      ;; Nhanh B: Tu MOI -> Hoi diem dat (chi hoi 1 lan cho nhom tu moi)
      (progn
        (if (not newBasePt)
          (progn
            (setq newBasePt (getpoint (strcat "\n[Electrical Design Studio] Chon diem dat goc thanh cai cho tu moi [" cabName "] (Enter = 0,0): ")))
            (if (not newBasePt) (setq newBasePt '(0.0 0.0 0.0)))
            (setq curNewX (car newBasePt))
          )
        )
        (setq targetPt (list curNewX (cadr newBasePt) 0.0))
        (princ (strcat "\n[Ve tu moi] Tu " cabName " ..."))
        (setq lastEnt (entlast)
              wDrawn  (sld:draw-cabinet ms cab cfg targetPt unitMode))
        (sld:tag-entities-after lastEnt panelUid cabName targetPt wDrawn)
        (if (> wDrawn 0.0)
          (setq curNewX (+ curNewX wDrawn))
        )
        (setq createdCount (1+ createdCount))
      )
    )
  )

  (if undoOpen (progn (vla-EndUndoMark doc) (setq undoOpen nil)))
  (setvar "OSMODE" oldOsm)
  (setvar "CLAYER" oldLay)
  (setvar "CMDECHO" oldCmd)
  (if (and wasEmpty (> createdCount 0) (= updatedCount 0))
    (command "_.ZOOM" "_E")
  )
  (princ (strcat "\n[Hoan thanh] Cap nhat tai cho: " (itoa updatedCount) " tu | Ve moi: " (itoa createdCount) " tu. (Ctrl+Z de hoan tac)"))
  (princ)
)

;;; ----------------------------------------------------------------------------
;;; 6.2 Bo lenh quan ly tu SLD truc tiep trong AutoCAD
;;; ----------------------------------------------------------------------------
(defun c:VESLD_LIST ( / ssAll i ent info key entry panels)
  (setq ssAll (ssget "_X" (list (list -3 (list "MEP_SLD_PANEL")))))
  (if (not ssAll)
    (princ "\n[VESLD_LIST] Chua co tu nao duoc gan dinh danh MEP_SLD_PANEL tren ban ve.")
    (progn
      (setq panels nil i 0)
      (while (< i (sslength ssAll))
        (setq ent  (ssname ssAll i)
              info (sld:get-panel-xdata ent))
        (if info
          (progn
            (setq key   (strcat (nth 1 info) " | UID=" (nth 0 info))
                  entry (assoc key panels))
            (if entry
              (setq panels (subst (list key (nth 1 entry) (1+ (nth 2 entry))) entry panels))
              (setq panels (cons (list key (nth 2 info) 1) panels))
            )
          )
        )
        (setq i (1+ i))
      )
      (princ (strcat "\n=== DANH SACH TU SLD TREN BAN VE (" (itoa (length panels)) " tu) ==="))
      (foreach entry (reverse panels)
        (princ (strcat "\n  - " (nth 0 entry)
                       " | Base=(" (rtos (car (nth 1 entry)) 2 1) ", " (rtos (cadr (nth 1 entry)) 2 1) ")"
                       " | Entities=" (itoa (nth 2 entry))))
      )
    )
  )
  (princ)
)

(defun c:VESLD_GANTHE ( / ss cabName basePt i ent)
  (princ "\n[VESLD_GANTHE] Quet chon toan bo doi tuong cua tu cu can gan the:")
  (setq ss (ssget))
  (if (not ss)
    (princ "\nDa huy.")
    (progn
      (setq cabName (strcase (vl-string-trim " \t\r\n" (getstring T "\nNhap ten tu (vd DB-OFF): "))))
      (if (= cabName "")
        (princ "\nTen tu khong hop le.")
        (progn
          (setq basePt (getpoint "\nChon diem goc thanh cai cua tu nay: "))
          (if (not basePt) (setq basePt '(0.0 0.0 0.0)))
          (sld:ensure-xdata-app)
          (setq i 0)
          (while (< i (sslength ss))
            (setq ent (ssname ss i))
            (sld:attach-xdata ent cabName cabName basePt 0.0)
            (setq i (1+ i))
          )
          (princ (strcat "\n[OK] Da gan the MEP_SLD_PANEL cho tu " cabName " (" (itoa (sslength ss)) " doi tuong)."))
        )
      )
    )
  )
  (princ)
)

(defun c:VESLD_XOA ( / sel info cabName uid found)
  (setq sel (entsel "\n[VESLD_XOA] Chon 1 net bat ky cua tu can xoa (Enter de nhap ten): "))
  (cond
    (sel
      (setq info (sld:get-panel-xdata (car sel)))
      (if info
        (setq uid (nth 0 info) cabName (nth 1 info))
        (princ "\nDoi tuong nay chua co the MEP_SLD_PANEL.")
      )
    )
    (T
      (setq cabName (strcase (vl-string-trim " \t\r\n" (getstring T "\nNhap ten tu can xoa: ")))
            uid cabName)
    )
  )
  (if (and cabName (/= cabName ""))
    (progn
      (setq found (sld:find-cabinet-by-id uid cabName))
      (if found
        (progn
          (sld:delete-ss-safe (nth 0 found))
          (princ (strcat "\n[OK] Da xoa sach tu " cabName "."))
        )
        (princ (strcat "\nKhong tim thay tu " cabName " tren ban ve."))
      )
    )
  )
  (princ)
)

(defun c:VESLD_CLEARREV ( / ss)
  (setq ss (ssget "_X" '((8 . "E-SLD-REV"))))
  (if ss
    (progn
      (sld:delete-ss-safe ss)
      (command "_.REGEN")
      (princ (strcat "\n[OK] Da xoa " (itoa (sslength ss)) " dau danh dau Revision tren layer E-SLD-REV."))
    )
    (princ "\nKhong co doi tuong nao tren layer E-SLD-REV.")
  )
  (princ)
)

;;; ----------------------------------------------------------------------------
;;; 7. Lenh du phong VESLD_CLASSIC (Ve truc tiep tu Excel khong qua giao dien)
;;; ----------------------------------------------------------------------------
(defun c:VESLD_CLASSIC ( / *error* acadObj doc ms oldCmd oldOsm oldLay
                           xlsPath excelApp wasRunning wbs wb sheets cabSheets
                           cfg idx sh name choice ans unitMode basePt curX cab wDrawn)
  (defun *error* (msg)
    (if (and wb (not (vlax-object-released-p wb))) (vl-catch-all-apply 'vlax-invoke-method (list wb 'Close :vlax-false)))
    (if (and excelApp (not wasRunning) (not (vlax-object-released-p excelApp)))
      (vl-catch-all-apply 'vlax-invoke-method (list excelApp 'Quit))
    )
    (if oldOsm (setvar "OSMODE" oldOsm))
    (if oldLay (setvar "CLAYER" oldLay))
    (if oldCmd (setvar "CMDECHO" oldCmd))
    (if doc (vl-catch-all-apply 'vla-EndUndoMark (list doc)))
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*QUIT*,*BREAK*")))
      (princ (strcat "\n[Loi VESLD_CLASSIC] " msg))
    )
    (princ)
  )

  (setq acadObj (vlax-get-acad-object)
        doc     (if acadObj (vl-catch-all-apply 'vla-get-ActiveDocument (list acadObj)) nil)
        ms      (if (and doc (not (vl-catch-all-error-p doc))) (vla-get-ModelSpace doc) nil))
  (if (vl-catch-all-error-p doc) (setq doc nil))

  (setq xlsPath (getfiled "Chon file Excel So Do Don Tuyen (.xlsx / .xlsm)" "" "xlsx;xlsm" 4))
  (if (not xlsPath) (progn (princ "\nDa huy chon file.") (exit)))

  (setq excelApp (vl-catch-all-apply 'vlax-get-object (list "Excel.Application")))
  (if (vl-catch-all-error-p excelApp)
    (progn (setq wasRunning nil) (setq excelApp (vlax-create-object "Excel.Application")))
    (setq wasRunning T)
  )
  (if (not excelApp) (progn (princ "\nKhong the khoi dong Microsoft Excel COM.") (exit)))

  (setq wbs (vlax-get-property excelApp 'Workbooks))
  (setq wb (vlax-invoke-method wbs 'Open xlsPath 0 :vlax-true))
  (setq cfg (sld:read-config wb))

  (setq sheets (vlax-get-property wb 'Sheets)
        cabSheets nil
        idx 1)
  (repeat (vlax-get-property sheets 'Count)
    (setq sh (vlax-get-property sheets 'Item idx)
          name (vlax-get-property sh 'Name))
    (if (not (sld:is-sys-sheet name))
      (setq cabSheets (append cabSheets (list (cons name sh))))
    )
    (setq idx (1+ idx))
  )

  (if (null cabSheets)
    (progn
      (vlax-invoke-method wb 'Close :vlax-false)
      (if (not wasRunning) (vlax-invoke-method excelApp 'Quit))
      (princ "\nKhong tim thay sheet tu dien nao trong file Excel.")
      (exit)
    )
  )

  (if (= (length cabSheets) 1)
    (setq choice cabSheets)
    (progn
      (princ (strcat "\nTim thay " (itoa (length cabSheets)) " sheet tu:"))
      (setq idx 1)
      (foreach cs cabSheets
        (princ (strcat "\n  [" (itoa idx) "] " (car cs)))
        (setq idx (1+ idx))
      )
      (initget 0)
      (setq ans (getstring "\nNhap so thu tu tu muon ve (Enter = Ve TAT CA): "))
      (if (or (= ans "") (not (numberp (read ans))))
        (setq choice cabSheets)
        (progn
          (setq idx (atoi ans))
          (if (and (>= idx 1) (<= idx (length cabSheets)))
            (setq choice (list (nth (1- idx) cabSheets)))
            (setq choice cabSheets)
          )
        )
      )
    )
  )

  (initget "A kW")
  (setq ans (getkword "\nBang phu tai duoi cung hien thi theo [A/kW] <A>: "))
  (setq unitMode (if (= ans "kW") "KW" "A"))

  (setq basePt (getpoint "\nChon diem dat goc thanh cai tu dau tien (Enter = 0,0): "))
  (if (not basePt) (setq basePt '(0.0 0.0 0.0)))

  (setq oldCmd (getvar "CMDECHO")
        oldOsm (getvar "OSMODE")
        oldLay (getvar "CLAYER"))
  (setvar "CMDECHO" 0)
  (setvar "OSMODE" 0)
  (if doc (vla-StartUndoMark doc))

  (sld:init-layers-and-blocks cfg)

  (setq curX (car basePt))
  (foreach cs choice
    (princ (strcat "\nDang ve tu: " (car cs) " ..."))
    (setq cab (sld:read-cabinet (cdr cs)))
    (setq wDrawn (sld:draw-cabinet ms cab cfg (list curX (cadr basePt) 0.0) unitMode))
    (if (> wDrawn 0.0)
      (setq curX (+ curX wDrawn))
    )
  )

  (vlax-invoke-method wb 'Close :vlax-false)
  (if (not wasRunning) (vlax-invoke-method excelApp 'Quit))
  (vlax-release-object wb)
  (vlax-release-object excelApp)
  (setq wb nil excelApp nil)

  (if doc (vla-EndUndoMark doc))
  (setvar "OSMODE" oldOsm)
  (setvar "CLAYER" oldLay)
  (setvar "CMDECHO" oldCmd)
  (command "_.ZOOM" "_E")
  (princ (strcat "\n[Hoan thanh] Da ve xong " (itoa (length choice)) " tu dien!"))
  (princ)
)

(princ "\nDa nap VeSoDoDonTuyen_UI.lsp - Go lenh VESLD de mo giao dien song song CAD!")
(princ)
