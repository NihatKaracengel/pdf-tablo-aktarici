# -*- coding: utf-8 -*-
"""
TARAMA -> DÜZENLENEBİLİR EXCEL / WORD
=====================================
Tarayıcıdan çıkan PDF / resim (JPG, PNG, TIFF) dosyalarını, sayfa düzenini
(tablo çizgileri, birleşik hücreler, hizalama, punto, boşluklar) koruyarak
düzenlenebilir .xlsx ve .docx dosyalarına çevirir.

KURULUM (bir kez):
    pip install pymupdf opencv-python numpy pillow pytesseract openpyxl python-docx
    + Tesseract-OCR (Windows): https://github.com/UB-Mannheim/tesseract/wiki
      Kurulumda "Additional language data" altında "Turkish" işaretlenmeli.

KULLANIM:
    python tarama_donusturucu.py                 -> pencereli program
    python tarama_donusturucu.py dosya.pdf ...   -> doğrudan dönüştürür (konsol)

NOT: OCR %100 doğru değildir. Çıktıyı mutlaka orijinal evrakla karşılaştırın
(özellikle sayılar, isimler, TC kimlik / tarih gibi alanlar).
"""
import sys
import os
import io

if sys.stdout is None:
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()

import re
import time
import shutil
import threading
import traceback
import statistics
from bisect import bisect_right
from collections import Counter
from dataclasses import dataclass, field

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except Exception:  # konsol modunda tkinter şart değil
    tk = None

IMG_EXT = (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp")
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
FONTS = ["Times New Roman", "Arial", "Calibri"]


# ======================================================================
# YARDIMCILAR
# ======================================================================
def clean_text(s):
    if s is None:
        return ""
    return ILLEGAL.sub("", str(s)).replace("\r\n", "\n").replace("\r", "\n").strip()


def safe_sheet_name(name, used):
    name = re.sub(r"[\[\]:*?/\\]", "_", clean_text(name)) or "Sayfa"
    name = name[:31]
    base, k = name, 2
    while name.lower() in used:
        suffix = f"_{k}"
        name = base[:31 - len(suffix)] + suffix
        k += 1
    used.add(name.lower())
    return name


def missing_deps():
    miss = []
    for mod, pipname in (("fitz", "pymupdf"), ("cv2", "opencv-python"),
                         ("numpy", "numpy"), ("PIL", "pillow"),
                         ("pytesseract", "pytesseract"),
                         ("openpyxl", "openpyxl"), ("docx", "python-docx")):
        try:
            __import__(mod)
        except Exception:
            miss.append(pipname)
    return miss


def cluster_positions(vals, tol):
    vals = sorted(vals)
    if not vals:
        return []
    out, grp = [], [vals[0]]
    for v in vals[1:]:
        if v - grp[-1] <= tol:
            grp.append(v)
        else:
            out.append(sum(grp) / len(grp))
            grp = [v]
    out.append(sum(grp) / len(grp))
    return out


def align_in(x0, x1, L, R):
    """Bir metnin [L,R] aralığındaki hizası: left / center / right."""
    w = max(1.0, R - L)
    cx, mid = (x0 + x1) / 2.0, (L + R) / 2.0
    if (x0 - L) > 0.08 * w and abs(cx - mid) < 0.04 * w:
        return "center"
    if (x0 - L) > 0.30 * w and (R - x1) < 0.03 * w:
        return "right"
    return "left"


NUM_RE = re.compile(r"^-?\d{1,3}(\.\d{3})+(,\d+)?$|^-?(0|[1-9]\d*)(,\d+)?$")


def to_number(s):
    """'1.234,56' -> (1234.56, '#,##0.00'); sayı değilse None. Baştaki sıfırlı
    değerler (telefon, TC vb.) metin olarak kalır."""
    t = s.strip()
    if not t or not NUM_RE.match(t):
        return None
    dec = len(t.split(",")[1]) if "," in t else 0
    try:
        v = float(t.replace(".", "").replace(",", "."))
    except ValueError:
        return None
    if dec == 0:
        v = int(v)
    fmt = ("#,##0" if "." in t else "0") + (("." + "0" * dec) if dec else "")
    return v, fmt


# ======================================================================
# VERİ MODELİ
# ======================================================================
@dataclass
class Word:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    conf: float = 100.0

    @property
    def cx(self):
        return (self.x0 + self.x1) / 2.0

    @property
    def cy(self):
        return (self.y0 + self.y1) / 2.0

    @property
    def h(self):
        return self.y1 - self.y0


@dataclass
class Line:
    words: list

    @property
    def x0(self):
        return min(w.x0 for w in self.words)

    @property
    def x1(self):
        return max(w.x1 for w in self.words)

    @property
    def y0(self):
        return min(w.y0 for w in self.words)

    @property
    def y1(self):
        return max(w.y1 for w in self.words)

    @property
    def h(self):
        hs = sorted(w.h for w in self.words)
        return hs[min(len(hs) - 1, int(len(hs) * 0.75))]

    @property
    def text(self):
        return " ".join(w.text for w in self.words)


def group_lines(words):
    """Kelimeleri y konumuna göre satırlara, satır içinde soldan sağa dizer."""
    if not words:
        return []
    ws = sorted(words, key=lambda w: (w.cy, w.x0))
    groups = []
    for w in ws:
        if groups:
            g = groups[-1]
            mcy = sum(x.cy for x in g) / len(g)
            mh = statistics.median(x.h for x in g)
            if abs(w.cy - mcy) <= 0.5 * max(mh, 1.0):
                g.append(w)
                continue
        groups.append([w])
    return [Line(sorted(g, key=lambda w: w.x0)) for g in groups]


@dataclass
class Cell:
    r0: int
    c0: int
    r1: int
    c1: int
    words: list = field(default_factory=list)
    lines: list = field(default_factory=list)
    frame_r0: int = None
    frame_r1: int = None

    @property
    def text(self):
        return "\n".join(l.text for l in self.lines)


class Table:
    def __init__(self, xs, ys, ruled):
        self.xs, self.ys, self.ruled = list(xs), list(ys), ruled
        self.cells = []
        self._map = {}

    @property
    def nrows(self):
        return len(self.ys) - 1

    @property
    def ncols(self):
        return len(self.xs) - 1

    def add_cell(self, r0, c0, r1, c1):
        c = Cell(r0, c0, r1, c1)
        self.cells.append(c)
        for i in range(r0, r1 + 1):
            for j in range(c0, c1 + 1):
                self._map[(i, j)] = c
        return c

    def box(self, c):
        return self.xs[c.c0], self.ys[c.r0], self.xs[c.c1 + 1], self.ys[c.r1 + 1]

    def contains(self, cx, cy):
        return (self.xs[0] - 4 <= cx <= self.xs[-1] + 4 and
                self.ys[0] - 4 <= cy <= self.ys[-1] + 4)

    def add_word(self, w):
        i = min(max(bisect_right(self.ys, w.cy) - 1, 0), self.nrows - 1)
        j = min(max(bisect_right(self.xs, w.cx) - 1, 0), self.ncols - 1)
        self._map[(i, j)].words.append(w)

    def finish(self):
        for c in self.cells:
            c.lines = group_lines(c.words)

    def matrix(self):
        m = [[""] * self.ncols for _ in range(self.nrows)]
        for c in self.cells:
            m[c.r0][c.c0] = c.text.replace("\n", " ")
        return m


@dataclass
class Page:
    width: int
    height: int
    dpi: float
    hfactor: float
    tables: list
    lines: list
    conf: float = 100.0
    body: float = 11.0
    mode: str = ""
    xtables: dict = field(default_factory=dict)
    lists: list = field(default_factory=list)

    def blocks(self):
        b = [("t", t, t.ys[0]) for t in self.tables]
        b += [("l", l, l.y0) for l in self.lines]
        return sorted(b, key=lambda x: x[2])

    def size(self, h_px):
        s = max(6.0, min(48.0, round(h_px * 72.0 / self.dpi / self.hfactor * 2) / 2))
        return self.body if abs(s - self.body) <= 1.0 else s

    def table_size(self, t):
        sz = [self.raw_size(l.h) for c in t.cells for l in c.lines]
        if not sz:
            return self.body
        m = statistics.median(sz)
        return self.body if abs(m - self.body) <= 1.5 else m

    def raw_size(self, h_px):
        return max(6.0, min(48.0, round(h_px * 72.0 / self.dpi / self.hfactor * 2) / 2))

    def bounds(self):
        xs0, xs1, ys0, ys1 = [], [], [], []
        for t in self.tables:
            xs0.append(t.xs[0]); xs1.append(t.xs[-1])
            ys0.append(t.ys[0]); ys1.append(t.ys[-1])
        for l in self.lines:
            xs0.append(l.x0); xs1.append(l.x1)
            ys0.append(l.y0); ys1.append(l.y1)
        if not xs0:
            return None
        return min(xs0), min(ys0), max(xs1), max(ys1)


# ======================================================================
# GÖRÜNTÜ İŞLEME
# ======================================================================
def binarize(gray):
    import cv2
    return cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
                                 cv2.THRESH_BINARY_INV, 25, 12)


def deskew(gray):
    """Hafif eğik taranmış sayfayı (±3°) düzeltir."""
    import cv2
    import numpy as np
    h, w = gray.shape
    sc = 1400.0 / max(h, w)
    small = cv2.resize(gray, (max(1, int(w * sc)), max(1, int(h * sc))),
                       interpolation=cv2.INTER_AREA)
    bw = cv2.threshold(small, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    sh, sw = bw.shape
    best, best_a = -1.0, 0.0
    for a in np.arange(-3.0, 3.01, 0.25):
        M = cv2.getRotationMatrix2D((sw / 2.0, sh / 2.0), float(a), 1.0)
        r = cv2.warpAffine(bw, M, (sw, sh), flags=cv2.INTER_NEAREST)
        s = float(np.var(r.sum(axis=1) / 255.0))
        if s > best:
            best, best_a = s, float(a)
    if abs(best_a) < 0.15:
        return gray, 0.0
    M = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), best_a, 1.0)
    out = cv2.warpAffine(gray, M, (w, h), flags=cv2.INTER_CUBIC, borderValue=255)
    return out, best_a


def detect_lines(gray, dpi):
    import cv2
    import numpy as np
    inv = binarize(gray)
    k = max(30, int(dpi * 0.2))
    hmask = cv2.morphologyEx(inv, cv2.MORPH_OPEN,
                             cv2.getStructuringElement(cv2.MORPH_RECT, (k, 1)))
    vmask = cv2.morphologyEx(inv, cv2.MORPH_OPEN,
                             cv2.getStructuringElement(cv2.MORPH_RECT, (1, k)))
    one = np.ones((3, 3), np.uint8)
    return cv2.dilate(hmask, one), cv2.dilate(vmask, one)


def _line_positions(profile, minlen, dpi):
    import numpy as np
    idx = np.where(profile >= minlen)[0]
    if idx.size == 0:
        return []
    groups = np.split(idx, np.where(np.diff(idx) > 6)[0] + 1)
    out = []
    mind = dpi * 0.06
    for g in groups:
        c = float(g.mean())
        if not out or c - out[-1] >= mind:
            out.append(c)
    return out


def find_ruled_grids(hmask, vmask, dpi):
    """Çizgili tabloların (xs, ys) ızgara koordinatlarını bulur."""
    import cv2
    import numpy as np
    H, W = hmask.shape
    comb = cv2.dilate(cv2.bitwise_or(hmask, vmask), np.ones((7, 7), np.uint8), iterations=2)
    cnts, _ = cv2.findContours(comb, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    grids = []
    minlen = max(20, int(dpi * 0.1))
    for c in cnts:
        x, y, w, h = cv2.boundingRect(c)
        if w < dpi * 0.5 or h < dpi * 0.2:
            continue
        x0, y0, x1, y1 = max(0, x), max(0, y), min(W, x + w), min(H, y + h)
        xs = [v + x0 for v in _line_positions(vmask[y0:y1, x0:x1].sum(axis=0) / 255.0, minlen, dpi)]
        ys = [v + y0 for v in _line_positions(hmask[y0:y1, x0:x1].sum(axis=1) / 255.0, minlen, dpi)]
        if len(xs) < 2 or len(ys) < 2:
            continue
        if (xs[-1] - xs[0]) < dpi * 0.4 or (ys[-1] - ys[0]) < dpi * 0.15:
            continue
        grids.append((xs, ys))
    return grids


def make_ruled_table(xs, ys, hmask, vmask):
    """Izgarayı kurar; çizgisi olmayan komşu hücreleri birleştirir."""
    nr, nc = len(ys) - 1, len(xs) - 1
    parent = list(range(nr * nc))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    pad = 4
    for i in range(nr):
        for j in range(nc):
            if j < nc - 1:
                xx = int(xs[j + 1])
                seg = vmask[int(ys[i]) + pad:int(ys[i + 1]) - pad, max(0, xx - 3):xx + 4]
                if seg.size and seg.any(axis=1).mean() < 0.6:
                    union(i * nc + j, i * nc + j + 1)
            if i < nr - 1:
                yy = int(ys[i + 1])
                seg = hmask[max(0, yy - 3):yy + 4, int(xs[j]) + pad:int(xs[j + 1]) - pad]
                if seg.size and seg.any(axis=0).mean() < 0.6:
                    union(i * nc + j, (i + 1) * nc + j)
    groups = {}
    for i in range(nr):
        for j in range(nc):
            groups.setdefault(find(i * nc + j), []).append((i, j))
    t = Table(xs, ys, ruled=True)
    for members in groups.values():
        r0 = min(m[0] for m in members); r1 = max(m[0] for m in members)
        c0 = min(m[1] for m in members); c1 = max(m[1] for m in members)
        if (r1 - r0 + 1) * (c1 - c0 + 1) == len(members):
            t.add_cell(r0, c0, r1, c1)
        else:  # dikdörtgen değilse güvenli tarafta kal: hücreleri ayır
            for (i, j) in members:
                t.add_cell(i, j, i, j)
    return t


def find_borderless_tables(lines, dpi):
    """Çizgisiz ama sütunlu görünen blokları (liste/tablo) tahmin eder."""
    if len(lines) < 3:
        return [], lines

    def segments(ln):
        thr = max(1.8 * ln.h, 0.18 * dpi)
        segs, cur = [], [ln.words[0]]
        for w in ln.words[1:]:
            if w.x0 - cur[-1].x1 > thr:
                segs.append(cur)
                cur = [w]
            else:
                cur.append(w)
        segs.append(cur)
        return segs

    nseg = [len(segments(l)) for l in lines]
    tables, used = [], set()
    i = 0
    while i < len(lines):
        if nseg[i] < 2:
            i += 1
            continue
        j = i
        while (j + 1 < len(lines) and nseg[j + 1] >= 2 and
               lines[j + 1].y0 - lines[j].y1 < 1.5 * lines[j].h):
            j += 1
        run = lines[i:j + 1]
        if len(run) >= 3:
            hmed = statistics.median(l.h for l in run)
            thr = max(1.8 * hmed, 0.18 * dpi)
            ivs = sorted((w.x0, w.x1) for l in run for w in l.words)
            cols = [list(ivs[0])]
            for a, b in ivs[1:]:
                if a - cols[-1][1] <= thr:
                    cols[-1][1] = max(cols[-1][1], b)
                else:
                    cols.append([a, b])
            if len(cols) >= 2:
                xs = [cols[0][0] - 4]
                xs += [(cols[k][1] + cols[k + 1][0]) / 2.0 for k in range(len(cols) - 1)]
                xs.append(cols[-1][1] + 4)
                ys = [run[0].y0 - 2]
                ys += [(run[k].y1 + run[k + 1].y0) / 2.0 for k in range(len(run) - 1)]
                ys.append(run[-1].y1 + 2)
                t = Table(xs, ys, ruled=False)
                for r in range(len(ys) - 1):
                    for c in range(len(xs) - 1):
                        t.add_cell(r, c, r, c)
                for l in run:
                    for w in l.words:
                        t.add_word(w)
                t.finish()
                tables.append(t)
                used.update(range(i, j + 1))
        i = j + 1
    rest = [l for k, l in enumerate(lines) if k not in used]
    return tables, rest


# ======================================================================
# OCR
# ======================================================================
_OCR = {"lang": None}


def setup_tesseract():
    import pytesseract
    # setup.bat'ın indirdiği yerel dil verisi (tessdata/tur.traineddata) varsa onu kullan
    local = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tessdata")
    if os.path.isfile(os.path.join(local, "tur.traineddata")):
        os.environ["TESSDATA_PREFIX"] = local
    cands = [shutil.which("tesseract"),
             r"C:\Program Files\Tesseract-OCR\tesseract.exe",
             r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs",
                          "Tesseract-OCR", "tesseract.exe")]
    for c in cands:
        if c and os.path.isfile(c):
            pytesseract.pytesseract.tesseract_cmd = c
            return c
    return None


def get_ocr_lang(log):
    if _OCR["lang"]:
        return _OCR["lang"]
    import pytesseract
    if not setup_tesseract():
        raise RuntimeError(
            "Tesseract-OCR bulunamadı. Kurulum: https://github.com/UB-Mannheim/tesseract/wiki "
            "(kurulumda 'Turkish' dil verisini de işaretleyin).")
    try:
        langs = pytesseract.get_languages(config="")
    except Exception:
        langs = []
    if "tur" in langs:
        lang = "tur+eng" if "eng" in langs else "tur"
    else:
        lang = "eng"
        log("UYARI: Türkçe dil verisi (tur.traineddata) yok! Türkçe karakterler bozuk çıkar. "
            "Tesseract'ı yeniden kurup 'Turkish' seçin.")
    _OCR["lang"] = lang
    log(f"OCR dili: {lang}")
    return lang


def ocr_words(gray_clean, lang):
    import pytesseract
    from pytesseract import Output
    d = pytesseract.image_to_data(gray_clean, lang=lang, config="--oem 1 --psm 6",
                                  output_type=Output.DICT, timeout=600)
    words = []
    for i in range(len(d["text"])):
        t = clean_text(d["text"][i])
        try:
            conf = float(d["conf"][i])
        except (TypeError, ValueError):
            conf = -1
        if not t or conf < 0 or re.fullmatch(r"[|_]+", t):
            continue
        x, y, w, h = d["left"][i], d["top"][i], d["width"][i], d["height"][i]
        words.append(Word(x, y, x + w, y + h, t, conf))
    return words


# ======================================================================
# HÜCRE İÇİ LİSTELERİ SATIRLARA AÇMA
# ======================================================================
LIST_NUM = re.compile(r"^\s*\d{1,3}\s*[.)]\s*\S")
LIST_PARSE = re.compile(r"^\s*(\d{1,3})\s*[.)]\s*(.+)$")


def is_list_cell(c, box):
    """Hücrede alt alta dizilmiş liste var mı? (numaralı ya da kısa satırlı)"""
    ls = c.lines
    if len(ls) < 3:
        return False
    if sum(1 for l in ls if LIST_NUM.match(l.text)) >= 0.5 * len(ls):
        return True
    w = max(1.0, box[2] - box[0])
    if len(ls) >= 4 and all((l.x1 - l.x0) < 0.8 * w for l in ls[:-1]):
        xs = [l.x0 for l in ls]
        return max(xs) - min(xs) < 0.05 * w
    return False


def explode_table(t):
    """Liste hücrelerini satır satır ayırır. (yeni_tablo, liste_hücreleri) döner."""
    lists = [c for c in t.cells if is_list_cell(c, t.box(c))]
    if not lists:
        return None, []
    lset = {id(c) for c in lists}
    tol = 0.5 * statistics.median(l.h for c in lists for l in c.lines)
    cuts = []
    for c in lists:
        for a, b in zip(c.lines, c.lines[1:]):
            cuts.append((a.y1 + b.y0) / 2.0)
    cuts = [y for y in cluster_positions(cuts, tol) if min(abs(y - v) for v in t.ys) > tol]
    ys = sorted(set(t.ys) | set(cuts))
    idx = {y: i for i, y in enumerate(ys)}
    nt = Table(t.xs, ys, t.ruled)
    for c in t.cells:
        s_, e_ = idx[t.ys[c.r0]], idx[t.ys[c.r1 + 1]] - 1
        if id(c) in lset:
            rows = {}
            for l in c.lines:
                r = min(max(bisect_right(ys, (l.y0 + l.y1) / 2.0) - 1, s_), e_)
                rows.setdefault(r, []).append(l)
            for r in range(s_, e_ + 1):
                n = nt.add_cell(r, c.c0, r, c.c1)
                n.lines = rows.get(r, [])
                n.frame_r0, n.frame_r1 = s_, e_
        else:
            n = nt.add_cell(s_, c.c0, e_, c.c1)
            n.lines = c.lines
    return nt, lists


def find_list_title(t, c, free_lines):
    best = None
    for o in t.cells:
        if o is c or not o.lines or o.r1 >= c.r0:
            continue
        if o.c0 <= c.c1 and o.c1 >= c.c0:
            if best is None or o.r1 > best.r1:
                best = o
    if best is not None:
        return " ".join(l.text for l in best.lines)
    bx0, _, bx1, _ = t.box(c)
    cand = [l for l in free_lines if l.y1 <= t.ys[0] + 5 and l.x0 < bx1 and l.x1 > bx0]
    if cand:
        return max(cand, key=lambda l: l.y1).text
    return "Liste"


def list_items(c):
    out, last = [], 0
    for l in c.lines:
        m = LIST_PARSE.match(l.text)
        if m:
            no, name = int(m.group(1)), m.group(2).strip()
            last = no
        else:
            name = l.text.strip()
            no = last + 1 if last else ""
            if no != "":
                last = no
        out.append((no, name))
    return out


# ======================================================================
# SAYFA ANALİZİ
# ======================================================================
def build_page(gray, dpi, text_words, log, opts=None):
    import cv2
    import numpy as np
    scanned = text_words is None
    skew = 0.0
    if scanned:
        gray, skew = deskew(gray)
    hmask, vmask = detect_lines(gray, dpi)
    if scanned:
        lang = get_ocr_lang(log)
        clean = gray.copy()
        lm = cv2.dilate(cv2.bitwise_or(hmask, vmask), np.ones((5, 5), np.uint8))
        clean[lm > 0] = 255  # çizgiler OCR'ı bozmasın
        words = ocr_words(clean, lang)
    else:
        words = text_words
    conf = (sum(w.conf for w in words) / len(words)) if (words and scanned) else 100.0

    tables = [make_ruled_table(xs, ys, hmask, vmask)
              for xs, ys in find_ruled_grids(hmask, vmask, dpi)]
    free = []
    for w in words:
        for t in tables:
            if t.contains(w.cx, w.cy):
                t.add_word(w)
                break
        else:
            free.append(w)
    for t in tables:
        t.finish()
    lines = [l for l in group_lines(free) if re.search(r"\w", l.text)]  # \ , gibi çöpleri at
    bl, lines = find_borderless_tables(lines, dpi)
    tables += bl
    xt, lists = {}, []
    if opts is None or opts.get("explode", True):
        found = []
        for t in tables:
            if not t.ruled:
                continue
            nt, lcells = explode_table(t)
            if nt is None:
                continue
            xt[id(t)] = nt
            for c in lcells:
                b = t.box(c)
                found.append((int((t.ys[0] + b[1]) // (0.3 * dpi)), b[0], find_list_title(t, c, lines), list_items(c)))
        found.sort(key=lambda f: (f[0], f[1]))
        lists = [(f[2], f[3]) for f in found]

    pg = Page(width=gray.shape[1], height=gray.shape[0], dpi=dpi,
              hfactor=0.9 if scanned else 1.15, tables=tables, lines=lines, conf=conf,
              mode="OCR" if scanned else "metin katmanı")
    sizes = [pg.raw_size(l.h) for l in lines]
    for t in tables:
        sizes += [pg.raw_size(l.h) for c in t.cells for l in c.lines]
    if sizes:
        pg.body = statistics.median(sizes)
    pg._skew = skew
    pg.xtables = xt
    pg.lists = lists
    return pg


# ======================================================================
# EXCEL ÇIKTISI
# ======================================================================
def write_excel(path, pages, stem, opts, log):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties

    fname = opts["font"]
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    matrices = []

    for pno, pg in enumerate(pages, start=1):
        bnd = pg.bounds()
        if not bnd:
            log(f"  Sayfa {pno}: içerik yok, Excel'e eklenmedi.")
            continue
        dpi = pg.dpi
        ws = wb.create_sheet(safe_sheet_name(f"{stem[:22]}_{pno}", used))
        left, right = bnd[0], max(bnd[2], bnd[0] + dpi)

        cand = [left, right]
        for t in pg.tables:
            cand += t.xs
        B = cluster_positions(cand, 0.04 * dpi)
        if len(B) < 2:
            B = [left, right]

        def nearest(x):
            return min(range(len(B)), key=lambda k: abs(B[k] - x))

        ncol = len(B) - 1
        for j in range(ncol):
            ws.column_dimensions[get_column_letter(j + 1)].width = max(
                2.0, (B[j + 1] - B[j]) / dpi * 13.5)

        row, prev_bottom = 1, None
        for kind, obj, top in pg.blocks():
            if prev_bottom is not None:
                gap_pt = (top - prev_bottom) * 72.0 / dpi
                if gap_pt >= 8:
                    ws.row_dimensions[row].height = min(gap_pt, 100)
                    row += 1
            if kind == "l":
                ln = obj
                size = pg.size(ln.h)
                al = align_in(ln.x0, ln.x1, left, right)
                if al == "left":
                    c0 = max([k for k in range(ncol) if B[k] <= ln.x0 + 0.04 * dpi] or [0])
                    indent = max(0, int((ln.x0 - B[c0]) / (dpi * 0.1)))
                else:
                    c0, indent = 0, 0
                cell = ws.cell(row=row, column=c0 + 1, value=clean_text(ln.text))
                cell.font = Font(name=fname, size=size)
                cell.alignment = Alignment(horizontal=al, vertical="center", indent=indent)
                if c0 < ncol - 1:
                    ws.merge_cells(start_row=row, start_column=c0 + 1,
                                   end_row=row, end_column=ncol)
                ws.row_dimensions[row].height = max(12.0, size * 1.4)
                row += 1
                prev_bottom = ln.y1
            else:
                orig = obj
                t = pg.xtables.get(id(orig), orig)
                base = row
                tsize = pg.table_size(t)
                for i in range(t.nrows):
                    ws.row_dimensions[base + i].height = min(
                        409.0, max(8.0, (t.ys[i + 1] - t.ys[i]) * 72.0 / dpi))
                for c in t.cells:
                    x0, y0, x1, y1 = t.box(c)
                    cc0 = nearest(x0)
                    cc1 = max(nearest(x1), cc0 + 1)
                    r0, r1 = base + c.r0, base + c.r1
                    text = c.text
                    val = text
                    fmt = None
                    if opts["numbers"] and text and "\n" not in text:
                        nv = to_number(text)
                        if nv:
                            val, fmt = nv
                    size = tsize
                    al = "left"
                    if c.lines:
                        al = align_in(min(l.x0 for l in c.lines),
                                      max(l.x1 for l in c.lines), x0, x1)
                    if t.ruled:
                        fr0 = c.frame_r0 if c.frame_r0 is not None else c.r0
                        fr1 = c.frame_r1 if c.frame_r1 is not None else c.r1
                        bd = Border(left=thin, right=thin,
                                    top=thin if c.r0 == fr0 else None,
                                    bottom=thin if c.r1 == fr1 else None)
                        for rr in range(r0, r1 + 1):
                            for cc in range(cc0 + 1, cc1 + 1):
                                ws.cell(row=rr, column=cc).border = bd
                    cell = ws.cell(row=r0, column=cc0 + 1, value=val)
                    if fmt:
                        cell.number_format = fmt
                    cell.font = Font(name=fname, size=size)
                    cell.alignment = Alignment(horizontal=al, vertical="center", wrap_text=True)
                    if r1 > r0 or cc1 - 1 > cc0:
                        ws.merge_cells(start_row=r0, start_column=cc0 + 1,
                                       end_row=r1, end_column=cc1)
                row += t.nrows
                prev_bottom = t.ys[-1]
                matrices.append(orig.matrix())

        ws.page_setup.paperSize = 9
        ws.page_setup.orientation = "landscape" if pg.width > pg.height else "portrait"
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    # --- Birleşik sayfa: aynı sütun sayılı tabloları alt alta ekler ---
    if opts["merge"] and len(matrices) >= 2 and not opts.get("explode", True):
        weight = Counter()
        for m in matrices:
            if m:
                weight[len(m[0])] += len(m)
        target = weight.most_common(1)[0][0]
        rows_all, header = [], None
        for m in matrices:
            if not m or len(m[0]) != target:
                continue
            for r in m:
                if not any(x.strip() for x in r):
                    continue
                if header is None:
                    header = r
                elif r == header:
                    continue
                rows_all.append(r)
        if header is not None:
            ws = wb.create_sheet(safe_sheet_name("Birlesik", used), 0)
            hfill = PatternFill("solid", start_color="D9D9D9")
            ws.append(header)
            for c in ws[1]:
                c.font = Font(name=fname, bold=True)
                c.fill = hfill
            for r in rows_all:
                vals = []
                for x in r:
                    nv = to_number(x) if opts["numbers"] else None
                    vals.append(nv[0] if nv else x)
                ws.append(vals)
            for row_cells in ws.iter_rows(min_row=2):
                for c in row_cells:
                    c.font = Font(name=fname)
            for j in range(target):
                L = max((len(str(r[j])) for r in [header] + rows_all), default=8)
                ws.column_dimensions[get_column_letter(j + 1)].width = max(8, min(60, L + 2))
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            log(f"  'Birlesik' sayfası: {len(rows_all)} satır, {target} sütun.")
    # --- Liste sayfası: her kişi ayrı satır (Kurul | No | Adı Soyadı) ---
    if opts.get("explode", True):
        groups, order = {}, []
        for pg in pages:
            for title, items in pg.lists:
                if title not in groups:
                    groups[title] = []
                    order.append(title)
                groups[title] += items
        if order:
            ws = wb.create_sheet(safe_sheet_name("Liste", used), 0)
            hfill = PatternFill("solid", start_color="D9D9D9")
            for j, lab in enumerate(("Kurul / Liste", "No", "Adı Soyadı"), start=1):
                c = ws.cell(row=1, column=j, value=lab)
                c.font = Font(name=fname, bold=True)
                c.fill = hfill
                c.border = border
            r = 2
            for title in order:
                for no, name in groups[title]:
                    vals = (title, no, name)
                    for j, v in enumerate(vals, start=1):
                        c = ws.cell(row=r, column=j, value=v)
                        c.font = Font(name=fname)
                        c.border = border
                    r += 1
            ws.column_dimensions["A"].width = 38
            ws.column_dimensions["B"].width = 6
            ws.column_dimensions["C"].width = 36
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:C{r - 1}"
            log(f"  'Liste' sayfası: {r - 2} kişi/satır, {len(order)} liste.")
    if not wb.sheetnames:
        wb.create_sheet("Bos")
    wb.save(path)


# ======================================================================
# WORD ÇIKTISI
# ======================================================================
def _insert_tblpr(tblPr, el):
    for tag in ("w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"):
        from docx.oxml.ns import qn
        ref = tblPr.find(qn(tag))
        if ref is not None:
            ref.addprevious(el)
            return
    tblPr.append(el)


def write_word(path, pages, opts, log):
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    fname = opts["font"]
    keep = opts["keep_lines"]
    doc = Document()
    pages = [p for p in pages]
    first = pages[0]
    dpi = first.dpi

    bs = [p.bounds() for p in pages if p.bounds()]
    if bs:
        Lpx = min(b[0] for b in bs)
        Tpx = min(b[1] for b in bs)
        Rpx = max(b[2] for b in bs)
        Bpx = max(b[3] for b in bs)
    else:
        Lpx, Tpx, Rpx, Bpx = 0, 0, first.width, first.height

    def clamp(v, a, b):
        return max(a, min(b, v))

    sec = doc.sections[0]
    sec.page_width = Inches(first.width / dpi)
    sec.page_height = Inches(first.height / dpi)
    sec.left_margin = Inches(clamp(Lpx / dpi, 0.3, 2.5))
    sec.right_margin = Inches(clamp((first.width - Rpx) / dpi, 0.3, 2.5))
    sec.top_margin = Inches(clamp(Tpx / dpi, 0.3, 2.0))
    sec.bottom_margin = Inches(clamp((first.height - Bpx) / dpi, 0.3, 2.0))
    Lpx = sec.left_margin.inches * dpi
    Rpx = first.width - sec.right_margin.inches * dpi
    Tpx = sec.top_margin.inches * dpi

    st = doc.styles["Normal"]
    st.font.name = fname
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), fname)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.space_before = Pt(0)

    def mark_size(p, size):
        pPr = p._p.get_or_add_pPr()
        rPr = OxmlElement("w:rPr")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(size * 2)))
        rPr.append(sz)
        pPr.append(rPr)

    def add_text(p, text, size):
        r = p.add_run(clean_text(text))
        r.font.size = Pt(size)
        r.font.name = fname
        r._element.rPr.rFonts.set(qn("w:eastAsia"), fname)

    def spacer(space_pt, page_break=False):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(max(0.0, min(space_pt, 1500.0)))
        pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(1)
        pf.page_break_before = page_break
        mark_size(p, 1)

    def set_align(p, al):
        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER,
                       "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(al, WD_ALIGN_PARAGRAPH.LEFT)

    def make_paragraphs(lines):
        if keep:
            return [[l] for l in lines]
        paras, cur = [], []
        for l in lines:
            if cur:
                pv = cur[-1]
                same = ((l.y0 - pv.y1) < 0.6 * pv.h and
                        abs(l.x0 - cur[0].x0) < 3 * pv.h and
                        (Rpx - pv.x1) < 0.12 * (Rpx - Lpx) and
                        align_in(l.x0, l.x1, Lpx, Rpx) == "left")
                if same:
                    cur.append(l)
                    continue
                paras.append(cur)
            cur = [l]
        if cur:
            paras.append(cur)
        return paras

    def add_table(pg, t):
        nr, nc = t.nrows, t.ncols
        tsize = pg.table_size(t)
        tb = doc.add_table(rows=nr, cols=nc)
        tb.autofit = False
        if t.ruled:
            tb.style = "Table Grid"
        ind = OxmlElement("w:tblInd")
        ind.set(qn("w:w"), str(int(max(0.0, t.xs[0] - Lpx) / dpi * 1440)))
        ind.set(qn("w:type"), "dxa")
        _insert_tblpr(tb._tbl.tblPr, ind)
        widths = [(t.xs[j + 1] - t.xs[j]) / dpi for j in range(nc)]
        for j in range(nc):
            tb.columns[j].width = Inches(widths[j])
        for i, row in enumerate(tb.rows):
            row.height = Inches(max(0.1, (t.ys[i + 1] - t.ys[i]) / dpi))
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            for j, cell in enumerate(row.cells):
                cell.width = Inches(widths[j])
        for c in t.cells:
            if c.r1 > c.r0 or c.c1 > c.c0:
                tb.cell(c.r0, c.c0).merge(tb.cell(c.r1, c.c1))
        for c in t.cells:
            wc = tb.cell(c.r0, c.c0)
            wc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for extra in wc.paragraphs[1:]:
                extra._element.getparent().remove(extra._element)
            x0, y0, x1, y1 = t.box(c)
            if not c.lines:
                p = wc.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                mark_size(p, 6)
                continue
            for k, ln in enumerate(c.lines):
                p = wc.paragraphs[0] if k == 0 else wc.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                set_align(p, align_in(ln.x0, ln.x1, x0, x1))
                add_text(p, ln.text, tsize)
                mark_size(p, tsize)

    started = False
    for pi, pg in enumerate(pages):
        blks = pg.blocks()
        if not blks:
            continue
        spacer((blks[0][2] - Tpx) * 72.0 / dpi, page_break=started)
        started = True
        prev_line, prev_bottom, prev_size = None, None, 11.0
        prev_any = False
        i = 0
        while i < len(blks):
            kind, obj, top = blks[i]
            if kind == "t":
                if prev_any:
                    ref = prev_line.y1 if prev_line is not None else prev_bottom
                    spacer(max(0.0, (obj.ys[0] - ref) * 72.0 / dpi - 2))
                add_table(pg, obj)
                prev_line, prev_bottom, prev_any = None, obj.ys[-1], True
                i += 1
                continue
            run = []
            while i < len(blks) and blks[i][0] == "l":
                run.append(blks[i][1])
                i += 1
            for para in make_paragraphs(run):
                ln = para[0]
                size = pg.size(max(l.h for l in para))
                p = doc.add_paragraph()
                pf = p.paragraph_format
                if prev_line is not None:
                    sb = (ln.y0 - prev_line.y0) * 72.0 / dpi - 1.2 * prev_size
                elif prev_bottom is not None:
                    sb = (ln.y0 - prev_bottom) * 72.0 / dpi
                else:
                    sb = 0.0
                pf.space_before = Pt(max(0.0, min(sb, 1500.0)))
                pf.space_after = Pt(0)
                al = align_in(ln.x0, ln.x1, Lpx, Rpx) if len(para) == 1 else "left"
                set_align(p, al)
                if al == "left":
                    pf.left_indent = Inches(max(0.0, (ln.x0 - Lpx) / dpi))
                add_text(p, " ".join(l.text for l in para), size)
                mark_size(p, size)
                prev_line, prev_bottom, prev_size, prev_any = para[-1], None, size, True
        # sayfa sonu: bir sonraki sayfa spacer ile (page_break_before) başlar
    spacer(0)
    doc.save(path)


# ======================================================================
# DÜZ METİN
# ======================================================================
def write_txt(path, pages):
    out = []
    for pno, pg in enumerate(pages, start=1):
        out.append(f"===== Sayfa {pno} =====")
        for kind, obj, _ in pg.blocks():
            if kind == "l":
                out.append(obj.text)
            else:
                for r in obj.matrix():
                    out.append("\t".join(r))
        out.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))


# ======================================================================
# DOSYA İŞLEME
# ======================================================================
def load_pages(path, opts, log, progress):
    import numpy as np
    pages = []
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        import fitz
        dpi = float(opts["dpi"])
        doc = fitz.open(path)
        total = len(doc)
        for pno in range(total):
            page = doc[pno]
            pix = page.get_pixmap(dpi=int(round(dpi)), colorspace=fitz.csGRAY, alpha=False)
            gray = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                pix.height, pix.stride)[:, :pix.width].copy()
            tw = None
            mode = opts["ocr"]
            if mode != "force" and page.rotation == 0:
                raw = page.get_text("words")
                nchar = sum(len(w[4]) for w in raw)
                if nchar >= 20 or mode == "off":
                    sc = dpi / 72.0
                    tw = [Word(w[0] * sc, w[1] * sc, w[2] * sc, w[3] * sc, clean_text(w[4]))
                          for w in raw if clean_text(w[4])]
            pg = build_page(gray, dpi, tw, log, opts)
            _log_page(pg, pno + 1, log)
            pages.append(pg)
            progress(pno + 1, total)
        doc.close()
    else:
        from PIL import Image, ImageOps, ImageSequence
        im = Image.open(path)
        frames = list(ImageSequence.Iterator(im))
        total = len(frames)
        for k, fr in enumerate(frames, start=1):
            try:
                fr = ImageOps.exif_transpose(fr)
            except Exception:
                pass
            gray = np.array(fr.convert("L"))
            d = im.info.get("dpi", (0, 0))[0] if isinstance(im.info.get("dpi"), tuple) else 0
            dpi = float(d) if 100 <= d <= 1200 else max(100.0, min(600.0, gray.shape[1] / 8.27))
            pg = build_page(gray, dpi, None, log, opts)
            _log_page(pg, k, log)
            pages.append(pg)
            progress(k, total)
    return pages


def _log_page(pg, no, log):
    ntab = len(pg.tables)
    nr = sum(t.nrows for t in pg.tables)
    msg = (f"Sayfa {no} [{pg.mode}]: {ntab} tablo ({nr} satır), "
           f"{len(pg.lines)} serbest metin satırı")
    if pg.mode == "OCR":
        msg += f", OCR güveni %{pg.conf:.0f}"
        if pg._skew:
            msg += f", eğiklik {pg._skew:+.2f}° düzeltildi"
        if pg.conf < 70:
            msg += "  <-- DÜŞÜK: tarama kalitesini/çözünürlüğü artırın"
    log(msg)


def convert_file(path, out_dir, opts, log, progress):
    t0 = time.perf_counter()
    stem = os.path.splitext(os.path.basename(path))[0]
    out_dir = out_dir or os.path.dirname(os.path.abspath(path))
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.join(out_dir, stem + "_duzenlenebilir")
    log(f"--- {os.path.basename(path)} ---")
    pages = load_pages(path, opts, log, progress)
    if not pages:
        raise RuntimeError("Sayfa okunamadı.")
    outs = []
    if opts["xlsx"]:
        write_excel(base + ".xlsx", pages, stem, opts, log)
        outs.append(base + ".xlsx")
    if opts["docx"]:
        write_word(base + ".docx", pages, opts, log)
        outs.append(base + ".docx")
    if opts["txt"]:
        write_txt(base + ".txt", pages)
        outs.append(base + ".txt")
    log(f"Bitti ({time.perf_counter() - t0:.1f} sn): " + ", ".join(os.path.basename(o) for o in outs))
    return outs


# ======================================================================
# ARAYÜZ
# ======================================================================
class App:
    def __init__(self, root):
        self.root = root
        root.title("Tarama → Düzenlenebilir Excel / Word")
        root.geometry("900x700")
        root.minsize(760, 600)
        self.files = []
        self.out_var = tk.StringVar()
        self.dpi_var = tk.StringVar(value="300")
        self.ocr_var = tk.StringVar(value="Otomatik")
        self.font_var = tk.StringVar(value=FONTS[0])
        self.xlsx_var = tk.BooleanVar(value=True)
        self.docx_var = tk.BooleanVar(value=True)
        self.txt_var = tk.BooleanVar(value=False)
        self.merge_var = tk.BooleanVar(value=True)
        self.num_var = tk.BooleanVar(value=False)
        self.keep_var = tk.BooleanVar(value=True)
        self.explode_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="Hazır. Dosya ekleyin.")
        self.running = False
        self.last_dir = None
        self._ui()
        miss = missing_deps()
        if miss:
            self._log("EKSİK KÜTÜPHANE: pip install " + " ".join(miss))
            messagebox.showwarning("Eksik kütüphane", "Şunu çalıştırın:\n\npip install " + " ".join(miss))

    def _ui(self):
        m = ttk.Frame(self.root, padding=12)
        m.pack(fill=tk.BOTH, expand=True)
        m.columnconfigure(0, weight=1)
        m.rowconfigure(6, weight=1)

        fr = ttk.LabelFrame(m, text="Kaynak dosyalar (PDF / JPG / PNG / TIFF)", padding=6)
        fr.grid(row=0, column=0, sticky="ew")
        fr.columnconfigure(0, weight=1)
        self.lb = tk.Listbox(fr, height=5, selectmode=tk.EXTENDED)
        self.lb.grid(row=0, column=0, rowspan=3, sticky="ew")
        self.btn_add = ttk.Button(fr, text="Ekle...", command=self._add)
        self.btn_add.grid(row=0, column=1, padx=6, sticky="ew")
        ttk.Button(fr, text="Seçileni sil", command=self._remove).grid(row=1, column=1, padx=6, sticky="ew")
        ttk.Button(fr, text="Temizle", command=self._clear).grid(row=2, column=1, padx=6, sticky="ew")

        of = ttk.Frame(m)
        of.grid(row=1, column=0, sticky="ew", pady=8)
        of.columnconfigure(1, weight=1)
        ttk.Label(of, text="Çıktı klasörü:").grid(row=0, column=0, sticky="w")
        ttk.Entry(of, textvariable=self.out_var).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(of, text="Seç...", command=self._pick_out).grid(row=0, column=2)
        ttk.Label(of, text="(boş = kaynakla aynı klasör)").grid(row=1, column=1, sticky="w", padx=6)

        op = ttk.LabelFrame(m, text="Seçenekler", padding=8)
        op.grid(row=2, column=0, sticky="ew")
        ttk.Label(op, text="Çözünürlük (PDF):").grid(row=0, column=0, sticky="w")
        ttk.Combobox(op, textvariable=self.dpi_var, width=6, state="readonly",
                     values=["200", "300", "400"]).grid(row=0, column=1, sticky="w", padx=(4, 16))
        ttk.Label(op, text="OCR:").grid(row=0, column=2, sticky="w")
        ttk.Combobox(op, textvariable=self.ocr_var, width=16, state="readonly",
                     values=["Otomatik", "Zorla OCR", "OCR kapalı"]).grid(row=0, column=3, sticky="w", padx=(4, 16))
        ttk.Label(op, text="Yazı tipi:").grid(row=0, column=4, sticky="w")
        ttk.Combobox(op, textvariable=self.font_var, width=16, state="readonly",
                     values=FONTS).grid(row=0, column=5, sticky="w", padx=4)
        ttk.Checkbutton(op, text="Excel (.xlsx)", variable=self.xlsx_var).grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Checkbutton(op, text="Word (.docx)", variable=self.docx_var).grid(row=1, column=2, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Checkbutton(op, text="Düz metin (.txt)", variable=self.txt_var).grid(row=1, column=4, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Checkbutton(op, text="Excel: aynı sütunlu tabloları 'Birlesik' sayfada topla",
                        variable=self.merge_var).grid(row=2, column=0, columnspan=6, sticky="w")
        ttk.Checkbutton(op, text="Excel: sayı gibi görünen hücreleri sayıya çevir (1.234,56)",
                        variable=self.num_var).grid(row=3, column=0, columnspan=6, sticky="w")
        ttk.Checkbutton(op, text="Excel: hücre içindeki listeleri satırlara aç + 'Liste' sayfası (No | Adı Soyadı)",
                        variable=self.explode_var).grid(row=5, column=0, columnspan=6, sticky="w")
        ttk.Checkbutton(op, text="Word: satır yapısını birebir koru (kapalıysa satırlar paragrafa birleşir)",
                        variable=self.keep_var).grid(row=4, column=0, columnspan=6, sticky="w")

        act = ttk.Frame(m)
        act.grid(row=3, column=0, sticky="ew", pady=10)
        act.columnconfigure(2, weight=1)
        self.btn_run = ttk.Button(act, text="Dönüştür", command=self._start)
        self.btn_run.grid(row=0, column=0, padx=(0, 8))
        ttk.Button(act, text="Klasörü aç", command=self._open_dir).grid(row=0, column=1, padx=(0, 10))
        self.progress = ttk.Progressbar(act, mode="determinate")
        self.progress.grid(row=0, column=2, sticky="ew")

        ttk.Label(m, textvariable=self.status_var).grid(row=4, column=0, sticky="w")
        ttk.Label(m, text="İşlem günlüğü").grid(row=5, column=0, sticky="w", pady=(8, 2))
        lf = ttk.Frame(m)
        lf.grid(row=6, column=0, sticky="nsew")
        lf.rowconfigure(0, weight=1)
        lf.columnconfigure(0, weight=1)
        self.log_text = tk.Text(lf, state=tk.DISABLED, wrap=tk.WORD, font=("Consolas", 9))
        sb = ttk.Scrollbar(lf, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

    # --- yardımcılar ---
    def _log(self, msg):
        self.root.after(0, self._append, f"[{time.strftime('%H:%M:%S')}] {msg}")

    def _append(self, msg):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _progress(self, done, total):
        def f():
            self.progress.configure(maximum=max(1, total), value=done)
        self.root.after(0, f)

    def _add(self):
        ps = filedialog.askopenfilenames(
            title="Dosya seç",
            filetypes=[("PDF / Resim", "*.pdf *.jpg *.jpeg *.png *.tif *.tiff *.bmp *.webp"),
                       ("Hepsi", "*.*")])
        for p in ps:
            if p not in self.files:
                self.files.append(p)
                self.lb.insert(tk.END, p)

    def _remove(self):
        for i in reversed(self.lb.curselection()):
            self.lb.delete(i)
            del self.files[i]

    def _clear(self):
        self.lb.delete(0, tk.END)
        self.files = []

    def _pick_out(self):
        d = filedialog.askdirectory(title="Çıktı klasörü")
        if d:
            self.out_var.set(d)

    def _open_dir(self):
        d = self.last_dir
        if not d or not os.path.isdir(d):
            messagebox.showinfo("Bilgi", "Henüz çıktı klasörü yok.")
            return
        try:
            if os.name == "nt":
                os.startfile(d)
            else:
                import subprocess
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", d])
        except Exception as e:
            messagebox.showerror("Hata", str(e))

    def _opts(self):
        return {"dpi": int(self.dpi_var.get()),
                "ocr": {"Otomatik": "auto", "Zorla OCR": "force", "OCR kapalı": "off"}[self.ocr_var.get()],
                "font": self.font_var.get(),
                "xlsx": self.xlsx_var.get(), "docx": self.docx_var.get(), "txt": self.txt_var.get(),
                "merge": self.merge_var.get(), "numbers": self.num_var.get(),
                "keep_lines": self.keep_var.get(), "explode": self.explode_var.get()}

    def _set_running(self, running, status=None):
        def f():
            self.running = running
            self.btn_run.configure(state=tk.DISABLED if running else tk.NORMAL)
            self.btn_add.configure(state=tk.DISABLED if running else tk.NORMAL)
            if status:
                self.status_var.set(status)
        self.root.after(0, f)

    def _start(self):
        if self.running:
            return
        if not self.files:
            messagebox.showwarning("Uyarı", "Önce dosya ekleyin.")
            return
        o = self._opts()
        if not (o["xlsx"] or o["docx"] or o["txt"]):
            messagebox.showwarning("Uyarı", "En az bir çıktı türü seçin.")
            return
        miss = missing_deps()
        if miss:
            messagebox.showerror("Eksik kütüphane", "pip install " + " ".join(miss))
            return
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)
        threading.Thread(target=self._work, args=(list(self.files), self.out_var.get().strip(), o),
                         daemon=True).start()

    def _work(self, files, out_dir, opts):
        self._set_running(True, "Çalışıyor...")
        ok, fail, outs = 0, 0, []
        for k, f in enumerate(files, start=1):
            self._set_running(True, f"({k}/{len(files)}) {os.path.basename(f)}")
            try:
                outs += convert_file(f, out_dir, opts, self._log, self._progress)
                self.last_dir = out_dir or os.path.dirname(os.path.abspath(f))
                ok += 1
            except Exception as exc:
                fail += 1
                self._log(f"HATA ({os.path.basename(f)}): {type(exc).__name__}: {exc}")
                self._log(traceback.format_exc())
        self._set_running(False, f"Tamamlandı: {ok} başarılı, {fail} hatalı.")
        msg = f"{ok} dosya dönüştürüldü, {fail} hata.\n\nÇıktıyı orijinal evrakla karşılaştırarak kontrol edin."
        if outs:
            msg += "\n\n" + "\n".join(outs[:8])
        self.root.after(0, lambda: messagebox.showinfo("Bitti", msg))


def cli(files):
    opts = {"dpi": 300, "ocr": "auto", "font": FONTS[0], "xlsx": True, "docx": True,
            "txt": False, "merge": True, "numbers": False, "keep_lines": True,
            "explode": True}
    miss = missing_deps()
    if miss:
        print("Eksik kütüphane: pip install " + " ".join(miss))
        return 1
    for f in files:
        try:
            convert_file(f, "", opts, print, lambda d, t: None)
        except Exception:
            traceback.print_exc()
    return 0


def main():
    if len(sys.argv) > 1 and not sys.argv[1].startswith("-"):
        sys.exit(cli(sys.argv[1:]))
    if tk is None:
        print("tkinter yok; dosya yolunu argüman olarak verin.")
        return
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
