;;; mcpdump.lsp - geometry dump for preview rendering
(vl-load-com)

(defun zs (x) (if x (vl-princ-to-string x) ""))
(defun zp (p) (strcat (rtos (car p) 2 3) " " (rtos (cadr p) 2 3)))
(defun zcol (e) (zs (cdr (assoc 62 e))))

(defun zbbox (en / o mn mx r)
  (setq o (vlax-ename->vla-object en))
  (setq r (vl-catch-all-apply 'vla-getboundingbox (list o 'mn 'mx)))
  (if (vl-catch-all-error-p r)
    nil
    (list (vlax-safearray->list mn) (vlax-safearray->list mx))
  )
)

(defun zwrite-ent (f en e t0 bb / pts)
  (cond
    ((= t0 "LINE")
     (write-line (strcat "L|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (zp (cdr (assoc 10 e))) " " (zp (cdr (assoc 11 e)))) f))
    ((= t0 "LWPOLYLINE")
     (setq pts "")
     (foreach g e (if (= (car g) 10) (setq pts (strcat pts " " (zp (cdr g))))))
     (write-line (strcat "P|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (itoa (logand 1 (cdr (assoc 70 e)))) pts) f))
    ((= t0 "CIRCLE")
     (write-line (strcat "C|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (zp (cdr (assoc 10 e))) " " (rtos (cdr (assoc 40 e)) 2 3)) f))
    ((= t0 "ARC")
     (write-line (strcat "A|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (zp (cdr (assoc 10 e))) " " (rtos (cdr (assoc 40 e)) 2 3) " "
                         (rtos (cdr (assoc 50 e)) 2 4) " " (rtos (cdr (assoc 51 e)) 2 4)) f))
    ((= t0 "TEXT")
     (write-line (strcat "T|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (zp (cdr (assoc 10 e))) " " (rtos (cdr (assoc 40 e)) 2 2) " "
                         (rtos (cdr (assoc 50 e)) 2 3) "|" (cdr (assoc 1 e))) f))
    ((= t0 "MTEXT")
     (write-line (strcat "M|" (cdr (assoc 8 e)) "|" (zcol e) "|"
                         (zp (cdr (assoc 10 e))) " " (rtos (cdr (assoc 40 e)) 2 2)
                         " 0|" (cdr (assoc 1 e))) f))
    (T
     (write-line (strcat "B|" (cdr (assoc 8 e)) "|" t0 "|"
                         (zp (car bb)) " " (zp (cadr bb)) "|" (zs (cdr (assoc 2 e)))) f))
  )
)

;; explode a block reference temporarily to dump its visible geometry
(defun zwrite-insert (f en / o arr lst sub se)
  (setq o (vlax-ename->vla-object en))
  (setq arr (vl-catch-all-apply 'vla-explode (list o)))
  (if (not (vl-catch-all-error-p arr))
    (progn
      (setq lst (vlax-safearray->list (vlax-variant-value arr)))
      (foreach sub lst
        (setq se (vlax-vla-object->ename sub))
        (zwrite-any f se 1)
        (vla-delete sub)
      )
    )
  )
)

(defun zwrite-any (f en depth / e t0 bb)
  (setq e (entget en) t0 (cdr (assoc 0 e)))
  (if (and (= t0 "INSERT") (< depth 3))
    (zwrite-insert f en)
    (if (setq bb (zbbox en)) (zwrite-ent f en e t0 bb))
  )
)

;; dump model-space entities whose bbox touches window (x0,y0)-(x1,y1)
(defun zdump (fn x0 y0 x1 y1 / f s i en bb n)
  (setq f (open fn "w") s (ssget "_X" (list (cons 410 "Model"))) i 0 n 0)
  (if (and f s)
    (repeat (sslength s)
      (setq en (ssname s i) i (1+ i))
      (if (setq bb (zbbox en))
        (if (and (< (car (car bb)) x1) (> (car (cadr bb)) x0)
                 (< (cadr (car bb)) y1) (> (cadr (cadr bb)) y0))
          (progn (setq n (1+ n)) (zwrite-any f en 0))
        )
      )
    )
  )
  (if f (close f))
  n
)

;; faster: prefilter by insertion/start point inside window (+margin)
(defun zdumpw (fn x0 y0 x1 y1 / f s i en bb n m)
  (setq m 5.0)
  (setq f (open fn "w")
        s (ssget "_X" (list (cons 410 "Model")
                            (cons -4 "<AND")
                            (cons -4 ">,>,*") (list 10 (- x0 m) (- y0 m) 0.0)
                            (cons -4 "<,<,*") (list 10 (+ x1 m) (+ y1 m) 0.0)
                            (cons -4 "AND>")))
        i 0 n 0)
  (if (and f s)
    (repeat (sslength s)
      (setq en (ssname s i) i (1+ i))
      (if (setq bb (zbbox en))
        (progn (setq n (1+ n)) (zwrite-any f en 0))
      )
    )
  )
  (if f (close f))
  n
)

(princ)
