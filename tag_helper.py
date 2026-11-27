#!/usr/bin/env python3
"""
Tag Extractor - local helper for tag_extractor.html

Run:   python tag_helper.py
Then the browser opens http://127.0.0.1:8765 (keep this window open).

* Standard library only - nothing to install, works fully offline.
* Reads .xlsx files as a stream, so multi-GB workbooks do not need to fit in RAM.
"""
import os
import sys
import re
import json
import math
import time
import mmap
import shutil
import pickle
import zipfile
import threading
import subprocess
import traceback
import posixpath
import multiprocessing
import webbrowser
from array import array
from heapq import heapify, heapreplace, heappop
from datetime import date, datetime, timedelta
from concurrent.futures import ProcessPoolExecutor, as_completed
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
HTML_PATH = os.path.join(HERE, "tag_extractor.html")

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
T_ROW, T_C, T_V, T_IS, T_T, T_R, T_SI, T_SD = (NS + x for x in ("row", "c", "v", "is", "t", "r", "si", "sheetData"))

DEFAULT_LAYOUT = dict(date_col=3, time_col=4, first_col=6, name_row=6, desc_row=7, unit_row=11, data_row=15)
MAX_SHEET_ROWS = 1048576
HEADER_ROWS = 3                      # row 1 = tag name, row 2 = description, row 3 = unit; data starts on row 4
MAX_DATA_ROWS = MAX_SHEET_ROWS - HEADER_ROWS
MAX_TAG_COLS = 16384 - 1             # Excel has 16384 columns; column A holds the timestamp
NAN = float("nan")


class UserError(Exception):
    pass


class Cancelled(Exception):
    pass


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------
_colcache = {}


def col_index(letters):
    v = _colcache.get(letters)
    if v is None:
        n = 0
        for ch in letters:
            n = n * 26 + (ord(ch) - 64)
        _colcache[letters] = v = n
    return v


def col_letters(n):
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]")


def xesc(s):
    return escape(_BAD_XML.sub("", s))


def norm_text(v):
    """Cell value -> clean string (or None)."""
    if v is None:
        return None
    if isinstance(v, float):
        s = str(int(v)) if v.is_integer() else repr(v)
    else:
        s = str(v)
    s = s.strip() if isinstance(v, str) else s
    return s or None


def clean_path(p):
    return (p or "").strip().strip('"').strip("'").strip()


_EPOCH_ORD = date(1899, 12, 30).toordinal()
_BASE_DT = datetime(1899, 12, 30)


def fmt_ts(sec):
    return (_BASE_DT + timedelta(seconds=sec)).strftime("%d-%m-%Y %H:%M:%S")


def fmt_fn(sec):
    return (_BASE_DT + timedelta(seconds=sec)).strftime("%d-%m-%Y_%H%M%S")


# --------------------------------------------------------------------------
# date / time parsing (works for real Excel dates AND for text)
# --------------------------------------------------------------------------
_DMY = re.compile(r"^\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?\s*$")
_YMD = re.compile(r"^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?\s*$")
_TIME = re.compile(r"^\s*(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?\s*([AaPp][Mm])?\s*$")
_MISSING = object()
_DCACHE = {}
_TCACHE = {}


def _parse_dt_string(s):
    m = _DMY.match(s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = _YMD.match(s)
        if not m:
            return None
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 100:
        y += 2000
    try:
        days = date(y, mo, d).toordinal() - _EPOCH_ORD
    except ValueError:
        return None
    hh, mi, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
    return days * 86400 + hh * 3600 + mi * 60 + ss


def _parse_time_string(s):
    m = _TIME.match(s)
    if not m:
        return None
    h, mi, se = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
    ap = m.group(4)
    if ap:
        ap = ap.lower()
        if ap == "pm" and h < 12:
            h += 12
        elif ap == "am" and h == 12:
            h = 0
    return (h * 3600 + mi * 60 + se) % 86400


def make_ts(d, t):
    """date cell + time cell -> integer seconds since 1899-12-30 00:00:00 (None if unreadable)."""
    if isinstance(d, float):
        total = round(d * 86400)
    else:
        total = _DCACHE.get(d, _MISSING)
        if total is _MISSING:
            if len(_DCACHE) > 200000:
                _DCACHE.clear()
            total = _DCACHE[d] = _parse_dt_string(d)
        if total is None:
            return None
    if t is None:
        return total
    if isinstance(t, float):
        tsec = round(t * 86400) % 86400
    else:
        if not t.strip():
            return total
        tsec = _TCACHE.get(t, _MISSING)
        if tsec is _MISSING:
            if len(_TCACHE) > 200000:
                _TCACHE.clear()
            tsec = _TCACHE[t] = _parse_time_string(t)
        if tsec is None:
            return None
    return (total // 86400) * 86400 + tsec


_USER_TS = re.compile(r"^\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*$")


def parse_user_ts(s):
    m = _USER_TS.match(s or "")
    if not m:
        raise UserError("Timestamp '%s' is not valid. Use dd-mm-yyyy hh:mm:ss" % (s or ""))
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    hh, mi, ss = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
    try:
        dt = datetime(y, mo, d, hh, mi, ss)
    except ValueError:
        raise UserError("Timestamp '%s' is not a real date/time. Use dd-mm-yyyy hh:mm:ss" % s)
    return int((dt - _BASE_DT).total_seconds())


# --------------------------------------------------------------------------
# streaming .xlsx reader (standard library only)
# --------------------------------------------------------------------------
def _free(el):
    el.clear()


def _si_text(el):
    parts = []
    for ch in el:
        if ch.tag == T_T:
            parts.append(ch.text or "")
        elif ch.tag == T_R:
            for t in ch:
                if t.tag == T_T:
                    parts.append(t.text or "")
    return "".join(parts)


def _iterparse(f):
    return ET.iterparse(f, events=("end",))


class _Counting:
    """Wraps a file object and counts the bytes read, so progress can be shown while a huge part is parsed."""

    def __init__(self, f):
        self.f = f
        self.n = 0

    def read(self, size=-1):
        b = self.f.read(size)
        self.n += len(b)
        return b


def _trim(it, container_tag):
    """Drop already-processed children so memory stays flat on huge sheets."""
    root = getattr(it, "root", None)
    if root is None:
        return
    box = root if container_tag is None else root.find(container_tag)
    if box is not None:
        box.clear()


def load_shared_strings(zf, progress=None):
    """progress(bytes_read, total_bytes) is called every few thousand strings."""
    try:
        info = zf.getinfo("xl/sharedStrings.xml")
    except KeyError:
        return []
    out = []
    with zf.open(info) as raw:
        f = _Counting(raw) if progress else raw
        it = _iterparse(f)
        for _, el in it:
            if el.tag != T_SI:
                continue
            out.append(_si_text(el))
            _free(el)
            if len(out) % 20000 == 0:
                _trim(it, None)
                if progress:
                    progress(f.n, info.file_size)
    if progress:
        progress(info.file_size, info.file_size)
    return out


def list_sheets(zf):
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rmap = {}
    for r in rels.iter(PKG + "Relationship"):
        rmap[r.get("Id")] = (r.get("Target"), r.get("Type") or "")
    out = []
    sheets = wb.find(NS + "sheets")
    if sheets is None:
        return out
    for s in sheets:
        rid = s.get(RNS + "id")
        if rid not in rmap:
            continue
        tgt, typ = rmap[rid]
        if not typ.endswith("/worksheet"):
            continue
        path = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath("xl/" + tgt)
        out.append({"name": s.get("name"), "path": path})
    return out


_NUM_RE = re.compile(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$")
# thousands separators only: 1,234,567 and the Indian 1,23,456 ("12,34" is NOT taken as 1234)
_GROUPED_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})+,\d{3})(?:\.\d+)?$")


def to_number(v):
    """Text that holds a number ('12.5', ' 7 ', '1,234.5', '1e3') -> float, otherwise None."""
    s = v.replace(" ", " ").strip()
    if _NUM_RE.match(s):
        f = float(s)
    elif _GROUPED_RE.match(s):
        f = float(s.replace(",", ""))
    else:
        return None
    return f if math.isfinite(f) else None


def _cell_value(c, ss):
    t = c.get("t")
    if t == "inlineStr":
        is_ = c.find(T_IS)
        if is_ is None:
            return None
        s = _si_text(is_)
        return s if s != "" else None
    v = c.find(T_V)
    if v is None:
        return None
    x = v.text
    if x is None or x == "":
        return None
    if t is None or t == "n":
        try:
            return float(x)
        except ValueError:
            return x
    if t == "s":
        try:
            return ss[int(x)]
        except (ValueError, IndexError):
            return x
    if t == "b":
        return 1.0 if x in ("1", "true") else 0.0
    return x  # 'str', 'e' (error text), 'd'


def iter_rows(zf, path, ss, need=None, min_row=1, max_row=None, rows=None, min_col=1, progress=None):
    """Yield (row_number, {col_index: value}).
    need     - set of column indexes to keep (None = all)
    rows     - set of row numbers to keep (None = all)
    min_col  - ignore columns left of this one
    progress - optional callback progress(bytes_read, row_number), called every few hundred rows
    """
    maxcol = max(need) if need else None
    if rows:
        max_row = max(rows) if max_row is None else min(max_row, max(rows))
    with zf.open(path) as raw:
        f = _Counting(raw) if progress else raw
        seq = 0
        count = 0
        it = _iterparse(f)
        for _, row in it:
            if row.tag != T_ROW:
                continue
            count += 1
            if count % 3000 == 0:
                _trim(it, T_SD)
            rn = row.get("r")
            rn = int(rn) if rn else seq + 1
            seq = rn
            if progress is not None and count % 400 == 0:
                progress(f.n, rn)
            if rn < min_row or (rows is not None and rn not in rows):
                if max_row is not None and rn > max_row:
                    break
                _free(row)
                continue
            if max_row is not None and rn > max_row:
                break
            vals = {}
            pos = 0
            for c in row:
                ref = c.get("r")
                if ref:
                    idx = col_index(ref.rstrip("0123456789"))
                else:
                    idx = pos + 1
                pos = idx
                if idx < min_col:
                    continue
                if need is not None and idx not in need:
                    if idx > maxcol:
                        break
                    continue
                vals[idx] = _cell_value(c, ss)
            yield rn, vals
            _free(row)


def read_tag_list(path, has_header):
    zf = zipfile.ZipFile(path)
    ss = load_shared_strings(zf)
    sheets = list_sheets(zf)
    if not sheets:
        raise UserError("File 2 has no worksheets.")
    tags, seen, dups = [], set(), 0
    first = True
    for rn, vals in iter_rows(zf, sheets[0]["path"], ss, need={1}):
        v = norm_text(vals.get(1))
        if v is None:
            continue
        if first:
            first = False
            if has_header:
                continue
        if v in seen:
            dups += 1
            continue
        seen.add(v)
        tags.append(v)
    zf.close()
    return tags, dups


# A name in File 2 that already ends with one of these is searched exactly as typed.
# Any other name is a "base tag" (e.g. 11FC001) and is searched as its siblings 11FC001.PV, .SV, .MV and .MODE.
SIBLING_SUFFIXES = (".PV", ".SV", ".MV", ".MODE")


def ends_with_suffix(tag):
    """True when the tag already ends with .PV, .SV, .MV or .MODE (upper/lower case does not matter)."""
    return tag.strip().upper().endswith(SIBLING_SUFFIXES)


def expand_tag_list(tags, keyf=lambda s: s):
    """File 2 names -> the list of tags to search, as (tag to search, base tag or None) pairs.
    A name ending in .PV/.SV/.MV/.MODE stays as it is; any other name is replaced by its four siblings.
    keyf makes the comparison used to drop repeats (case-insensitive when 'ignore case' is on).
    Returns (pairs, repeats dropped, number of base tags that were expanded)."""
    out, seen, repeats, n_base = [], set(), 0, 0
    for t in tags:
        if ends_with_suffix(t):
            cand = [(t, None)]
        else:
            n_base += 1
            cand = [(t + s, t) for s in SIBLING_SUFFIXES]
        for name, base in cand:
            k = keyf(name)
            if k in seen:
                repeats += 1
                continue
            seen.add(k)
            out.append((name, base))
    return out, repeats, n_base


# --------------------------------------------------------------------------
# minimal streaming .xlsx writer (standard library only)
# --------------------------------------------------------------------------
_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<numFmts count="3"><numFmt numFmtId="164" formatCode="dd\\-mm\\-yyyy"/>'
    '<numFmt numFmtId="165" formatCode="hh:mm:ss"/>'
    '<numFmt numFmtId="166" formatCode="dd\\-mm\\-yyyy\\ hh:mm:ss"/></numFmts>'
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="5">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '</cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>'
)
S_DATE, S_TIME, S_BOLD, S_DATETIME = 1, 2, 3, 4


class _SheetWriter:
    def __init__(self, zf, idx, widths, freeze=None):
        self.f = zf.open("xl/worksheets/sheet%d.xml" % idx, "w", force_zip64=True)
        head = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
        if freeze:                       # (columns to freeze, rows to freeze)
            fc, fr = freeze
            head.append('<sheetViews><sheetView workbookViewId="0"><pane %sySplit="%d" topLeftCell="%s%d" '
                        'activePane="%s" state="frozen"/></sheetView></sheetViews>'
                        % ('xSplit="%d" ' % fc if fc else "", fr, col_letters(fc + 1), fr + 1,
                           "bottomRight" if fc else "bottomLeft"))
        if widths:
            head.append("<cols>")
            for i, w in enumerate(widths, 1):
                head.append('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (i, i, w))
            head.append("</cols>")
        head.append("<sheetData>")
        self.raw("".join(head))

    def raw(self, s):
        self.f.write(s.encode("utf-8", "replace"))

    def row(self, r, cells):
        """cells: list of value or (value, style). None / '' are skipped."""
        parts = ['<row r="%d">' % r]
        for i, c in enumerate(cells, 1):
            style = 0
            if isinstance(c, tuple):
                c, style = c
            if c is None or c == "":
                continue
            ref = "%s%d" % (col_letters(i), r)
            sa = ' s="%d"' % style if style else ""
            if isinstance(c, (int, float)) and not isinstance(c, bool):
                parts.append('<c r="%s"%s><v>%r</v></c>' % (ref, sa, c))
            else:
                parts.append('<c r="%s"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                             % (ref, sa, xesc(str(c)[:32000])))
        parts.append("</row>")
        self.raw("".join(parts))

    def close(self):
        self.raw("</sheetData></worksheet>")
        self.f.close()


class MiniXlsx:
    def __init__(self, path):
        self.path = path
        self.zf = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, allowZip64=True, compresslevel=1)
        self.titles = []
        self.cur = None

    def _unique(self, title):
        base = re.sub(r"[\[\]:*?/\\]", "_", str(title)).strip().strip("'") or "Sheet"
        base = base[:31]
        low = {t.lower() for t in self.titles}
        t, n = base, 2
        while t.lower() in low:
            suf = "_%d" % n
            t = base[:31 - len(suf)] + suf
            n += 1
        return t

    def add_sheet(self, title, widths=(), freeze=None):
        if self.cur:
            self.cur.close()
        t = self._unique(title)
        self.titles.append(t)
        self.cur = _SheetWriter(self.zf, len(self.titles), widths, freeze)
        return self.cur, t

    def table(self, title, header, rows, widths=()):
        ws, t = self.add_sheet(title, widths)
        ws.row(1, [(h, S_BOLD) for h in header])
        for i, r in enumerate(rows, 2):
            ws.row(i, r)
        return t

    def close(self):
        if self.cur:
            self.cur.close()
            self.cur = None
        n = len(self.titles)
        if n == 0:
            self.abort()
            return
        ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>'
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
        for i in range(1, n + 1):
            ct.append('<Override PartName="/xl/worksheets/sheet%d.xml" '
                      'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i)
        ct.append("</Types>")
        self.zf.writestr("[Content_Types].xml", "".join(ct))
        self.zf.writestr("_rels/.rels",
                         '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                         '</Relationships>')
        wb = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>']
        for i, t in enumerate(self.titles, 1):
            wb.append('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (xesc(t).replace('"', "&quot;"), i, i))
        wb.append("</sheets></workbook>")
        self.zf.writestr("xl/workbook.xml", "".join(wb))
        rl = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
        for i in range(1, n + 1):
            rl.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                      'Target="worksheets/sheet%d.xml"/>' % (i, i))
        rl.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                  'Target="styles.xml"/></Relationships>' % (n + 1))
        self.zf.writestr("xl/_rels/workbook.xml.rels", "".join(rl))
        self.zf.writestr("xl/styles.xml", _STYLES)
        self.zf.close()

    def abort(self):
        try:
            if self.cur:
                self.cur.close()
                self.cur = None
            self.zf.close()
        finally:
            try:
                os.remove(self.path)
            except OSError:
                pass


# --------------------------------------------------------------------------
# jobs: shared state
# --------------------------------------------------------------------------
LOCK = threading.Lock()
JOB = dict(id=0, kind=None, state="idle", done=0, total=0, message="", log=[], result=None, error=None, cancel=False,
           live=None)
STATE = dict(scan=None)
_LIVE_SHARED = dict(arr=None, slots=[], ss_size={})      # shared-memory progress written by the worker processes


def log(msg, lvl="info"):
    """lvl: info | ok | warn | error"""
    with LOCK:
        JOB["log"].append([time.strftime("%H:%M:%S"), lvl, msg])
        if len(JOB["log"]) > 2000:
            del JOB["log"][:500]
        JOB["message"] = msg


def set_progress(done=None, total=None):
    with LOCK:
        if done is not None:
            JOB["done"] = done
        if total is not None:
            JOB["total"] = total


# ---- live telemetry: everything the "Live activity" panel in the page shows --------
def live_start(stages):
    with LOCK:
        JOB["live"] = dict(
            t0=time.time(), stages=[dict(key=k, label=l, state="wait", done=0, total=0, t0=None, t1=None, note="")
                                    for k, l in stages],
            sheets=[], tags=[], issues=[], write=None, workers=0, books=[], span=None)
    _LIVE_SHARED.update(arr=None, slots=[], ss_size={})


def live_stage(key, state=None, done=None, total=None, note=None):
    with LOCK:
        lv = JOB["live"]
        if not lv:
            return
        for st in lv["stages"]:
            if st["key"] != key:
                continue
            now = time.time()
            if state:
                if state == "run" and st["t0"] is None:
                    st["t0"] = now
                if state in ("done", "fail"):
                    st["t1"] = now
                    if st["t0"] is None:
                        st["t0"] = now
                st["state"] = state
            if done is not None:
                st["done"] = done
            if total is not None:
                st["total"] = total
            if note is not None:
                st["note"] = note


def live_set(**kw):
    with LOCK:
        if JOB["live"]:
            JOB["live"].update(kw)


def live_sheet(i, **kw):
    with LOCK:
        lv = JOB["live"]
        if lv and 0 <= i < len(lv["sheets"]):
            lv["sheets"][i].update(kw)


def live_tag(i, **kw):
    with LOCK:
        lv = JOB["live"]
        if lv and 0 <= i < len(lv["tags"]):
            lv["tags"][i].update(kw)


def live_issue(level, where, msg, hint=""):
    """level: error | warn | info. Shown in the 'Problems' box of the live panel and in the event feed."""
    with LOCK:
        lv = JOB["live"]
        if lv and len(lv["issues"]) < 300:
            lv["issues"].append(dict(level=level, where=where, msg=msg, hint=hint))
    log("%s: %s" % (where, msg), "error" if level == "error" else ("warn" if level == "warn" else "info"))


def _merge_shared(lv):
    """Copy what the worker processes wrote into shared memory onto the sheet entries (lock must be held)."""
    sh = _LIVE_SHARED["arr"]
    if sh is None:
        return
    for slot, si in enumerate(_LIVE_SHARED["slots"]):
        e = lv["sheets"][si]
        if e["state"] in ("done", "fail", "skip"):
            continue
        base = slot * 5
        st = int(sh[base])
        if st == 1:
            ssz = _LIVE_SHARED["ss_size"].get(e["book"]) or 0
            e.update(state="strings", pct=min(100.0, 100.0 * sh[base + 4] / ssz) if ssz else 0, t_start=sh[base + 3])
        elif st == 2:
            e.update(state="read", pct=min(100.0, 100.0 * sh[base + 1] / e["size"]) if e["size"] else 0,
                     row=int(sh[base + 2]), t_start=sh[base + 3])


def live_snapshot():
    """A copy of the live state that is safe to serialise (lock must be held)."""
    lv = JOB["live"]
    if not lv:
        return None
    _merge_shared(lv)
    out = dict(lv)
    out["sheets"] = [dict(e) for e in lv["sheets"]]
    out["tags"] = [dict(e) for e in lv["tags"]]
    out["stages"] = [dict(e) for e in lv["stages"]]
    out["issues"] = list(lv["issues"])
    out["write"] = dict(lv["write"]) if lv["write"] else None
    out["active"] = sum(1 for e in out["sheets"] if e["state"] in ("strings", "read"))
    return out


def check_cancel():
    if JOB["cancel"]:
        raise Cancelled()


def get_layout(p):
    L = dict(DEFAULT_LAYOUT)
    for k in L:
        try:
            v = int(p.get("layout", {}).get(k, L[k]))
        except (TypeError, ValueError):
            raise UserError("Layout setting '%s' must be a whole number." % k)
        if v < 1:
            raise UserError("Layout setting '%s' must be 1 or more." % k)
        L[k] = v
    return L


def run_parallel(fn, tasks, workers, on_result, initializer=None, initargs=()):
    if workers <= 1 or len(tasks) <= 1:
        if initializer:
            initializer(*initargs)
        for t in tasks:
            check_cancel()
            on_result(fn(t))
        return
    with ProcessPoolExecutor(max_workers=min(workers, len(tasks)), initializer=initializer, initargs=initargs) as ex:
        futs = [ex.submit(fn, t) for t in tasks]
        try:
            for fut in as_completed(futs):
                on_result(fut.result())
                if JOB["cancel"]:
                    raise Cancelled()
        except BaseException:
            for f in futs:
                f.cancel()
            raise


# --------------------------------------------------------------------------
# step 1: search tags
# --------------------------------------------------------------------------
def collect_books(p):
    """File 1 plus (when 'merge' is on) the extra workbooks, in the order their sheets are appended."""
    f1 = clean_path(p.get("file1"))
    if not f1 or not os.path.isfile(f1):
        raise UserError("File 1 not found: %s" % (f1 or "(empty)"))
    books, seen = [f1], {os.path.normcase(os.path.abspath(f1))}
    if p.get("merge"):
        for line in str(p.get("file1_more") or "").splitlines():
            q = clean_path(line)
            if not q:
                continue
            if not os.path.isfile(q):
                raise UserError("Workbook to merge not found: %s" % q)
            key = os.path.normcase(os.path.abspath(q))
            if key in seen:
                continue
            seen.add(key)
            books.append(q)
    for b in books:
        if not b.lower().endswith((".xlsx", ".xlsm")):
            raise UserError("Only .xlsx files are supported: %s" % os.path.basename(b))
    return books


def job_scan(p):
    books = collect_books(p)
    f1 = books[0]
    f2 = clean_path(p.get("file2"))
    if not f2 or not os.path.isfile(f2):
        raise UserError("File 2 not found: %s" % (f2 or "(empty)"))
    if not f2.lower().endswith((".xlsx", ".xlsm")):
        raise UserError("Only .xlsx files are supported: %s" % os.path.basename(f2))
    out_dir = clean_path(p.get("out_dir")) or os.path.join(os.path.dirname(f1), "tag_output")
    os.makedirs(out_dir, exist_ok=True)
    L = get_layout(p)
    ic = bool(p.get("ignore_case"))
    norm = lambda s: s.strip().casefold()
    keyf = norm if ic else (lambda s: s)
    t0 = time.time()
    live_start([("tags", "Read the tag list (File 2)"), ("open", "List the sheets"),
                ("strings", "Load shared strings"), ("headers", "Read tag headers on every sheet"),
                ("report", "Match tags and write reports")])

    live_stage("tags", "run")
    log("Reading the tag list from File 2...")
    tags, dups = read_tag_list(f2, bool(p.get("header2")))
    if not tags:
        live_stage("tags", "fail")
        raise UserError("No tags found in the first column of File 2.")
    n_entries = len(tags)
    # a name without .PV/.SV/.MV/.MODE is a base tag -> search its four siblings; otherwise search the name itself
    pairs, n_rep, n_base = expand_tag_list(tags, keyf)
    base_of = {name: base for name, base in pairs}
    tags = [name for name, _ in pairs]
    dup_note = " (%d duplicate rows ignored)" % dups if dups else ""
    if n_base:
        log("%d entries in File 2%s: %d base tag%s expanded into %s, so %d tags to search%s."
            % (n_entries, dup_note, n_base, "" if n_base == 1 else "s", " / ".join(SIBLING_SUFFIXES), len(tags),
               " (%d repeated after expanding were dropped)" % n_rep if n_rep else ""), "ok")
        note = "%d entries -> %d tags (%d base tag%s expanded)" % (n_entries, len(tags), n_base, "" if n_base == 1 else "s")
    else:
        log("%d tags to search%s." % (len(tags), dup_note + (" (%d repeated dropped)" % n_rep if n_rep else "")), "ok")
        note = "%d tags%s" % (len(tags), ", %d duplicate rows ignored" % dups if dups else "")
    live_stage("tags", "done", note=note)

    # sheet list: every sheet of File 1, then every sheet of each merged workbook (appended in order)
    live_stage("open", "run")
    sheets, used, book_info = [], set(), []
    for bi, bp in enumerate(books):
        zf = zipfile.ZipFile(bp)
        try:
            lst = list_sheets(zf)
            try:
                ss_size = zf.getinfo("xl/sharedStrings.xml").file_size
            except KeyError:
                ss_size = 0
            for sh in lst:
                try:
                    sh["size"] = zf.getinfo(sh["path"]).file_size
                except KeyError:
                    sh["size"] = 0
        finally:
            zf.close()
        if not lst:
            live_stage("open", "fail")
            raise UserError("%s has no worksheets." % os.path.basename(bp))
        book_info.append(dict(name=os.path.basename(bp), size=os.path.getsize(bp), ss_size=ss_size, sheets=len(lst)))
        for sh in lst:
            name = sh["name"]
            if name.lower() in used:       # same sheet name in two workbooks -> keep them apart
                base = os.path.splitext(os.path.basename(bp))[0]
                name, n = "%s [%s]" % (sh["name"], base), 2
                while name.lower() in used:
                    name = "%s [%s #%d]" % (sh["name"], base, n)
                    n += 1
            used.add(name.lower())
            sh["name"], sh["book"] = name, bi
            sheets.append(sh)
    if len(books) > 1:
        log("Merging %d workbooks: %d sheets in total (sheets of later workbooks are appended after File 1)."
            % (len(books), len(sheets)), "ok")
    live_stage("open", "done", note="%d sheets in %d workbook(s)" % (len(sheets), len(books)))
    with LOCK:
        JOB["live"]["books"] = book_info
        JOB["live"]["sheets"] = [dict(i=i, name=sh["name"], book=sh["book"], size=sh["size"], state="wait", pct=0,
                                      row=0, rows=0, tags=0, bad=0, secs=None, t_start=None, note="", warn=False)
                                 for i, sh in enumerate(sheets)]
    set_progress(0, len(sheets))
    live_stage("strings", total=len(books))
    live_stage("headers", total=len(sheets))
    log("%d sheets found. Reading tag headers (row %d) from every sheet..." % (len(sheets), L["name_row"]))

    rows_wanted = {L["name_row"], L["desc_row"], L["unit_row"]}
    by_key, by_ci = {}, {}
    zf, ss, cur, loaded = None, None, -1, 0
    try:
        for si, sh in enumerate(sheets):
            check_cancel()
            if sh["book"] != cur:
                if zf:
                    zf.close()
                ss = None
                cur = sh["book"]
                bi_info = book_info[cur]
                log("Opening %s and loading its shared strings (can take a minute for big files)..." % bi_info["name"])
                live_stage("strings", "run", note="%s: starting" % bi_info["name"])
                zf = zipfile.ZipFile(books[cur])

                def sprog(done_b, total_b, nm=bi_info["name"], k=loaded):
                    check_cancel()
                    live_stage("strings", note="%s: %d%%" % (nm, 100 * done_b // max(1, total_b)))
                ss = load_shared_strings(zf, sprog)
                loaded += 1
                live_stage("strings", "run" if loaded < len(books) else "done", done=loaded,
                           note="%s: %s text values loaded" % (bi_info["name"], format(len(ss), ",")))
                live_stage("headers", "run")
            ts0 = time.time()
            live_sheet(si, state="read", t_start=ts0)
            hdr = {}
            for rn, vals in iter_rows(zf, sh["path"], ss, rows=rows_wanted, min_col=L["first_col"]):
                field = "name" if rn == L["name_row"] else ("desc" if rn == L["desc_row"] else "unit")
                for col, v in vals.items():
                    hdr.setdefault(col, {})[field] = norm_text(v)
            sh["headers"] = {c: h for c, h in hdr.items() if h.get("name")}
            for col, h in sh["headers"].items():
                by_key.setdefault(keyf(h["name"]), []).append((si, col))
                by_ci.setdefault(norm(h["name"]), []).append((si, col))
            nt = len(sh["headers"])
            live_sheet(si, state="done", pct=100, tags=nt, secs=time.time() - ts0,
                       note="%d tag name%s found in row %d" % (nt, "" if nt == 1 else "s", L["name_row"]) if nt
                       else "no text in row %d from column %s" % (L["name_row"], col_letters(L["first_col"])),
                       warn=not nt)
            if not nt:
                live_issue("warn", "Sheet '%s'" % sh["name"],
                           "no tag names found in row %d (from column %s)." % (L["name_row"], col_letters(L["first_col"])),
                           "If this sheet should hold tags, check Sheet layout: Tag name row and First tag column.")
            set_progress(si + 1)
            live_stage("headers", done=si + 1)
            if (si + 1) % 10 == 0 or si + 1 == len(sheets):
                log("Scanned %d / %d sheets" % (si + 1, len(sheets)))
    except BaseException:
        live_stage("headers", "fail")
        raise
    finally:
        if zf:
            zf.close()
        ss = None
    live_stage("headers", "done")

    live_stage("report", "run")
    out_tags, rep_rows, txt, missing = [], [], [], []
    for t in tags:
        found = sorted(by_key.get(keyf(t), []))
        desc = unit = ""
        if found:
            h0 = sheets[found[0][0]]["headers"][found[0][1]]
            desc, unit = h0.get("desc") or "", h0.get("unit") or ""
        else:
            missing.append(t)
        names = []
        for si, _ in found:
            if sheets[si]["name"] not in names:
                names.append(sheets[si]["name"])
        locs = ", ".join("%s!%s" % (sheets[si]["name"], col_letters(c)) for si, c in found)
        base = base_of.get(t)
        out_tags.append(dict(tag=t, base=base, found=found, desc=desc, unit=unit, sheet_names=names, locations=locs))
        rep_rows.append([t, base or "", "Found" if found else "Not found", ", ".join(names), locs, desc, unit, len(found)])
        txt.append("%s\t%s%s" % (t, ("FOUND in sheet(s): " + ", ".join(names)) if found else "NOT FOUND",
                                 "\t(sibling of %s)" % base if base else ""))

    # tags that only differ by upper/lower case from a header in the workbook (explained further down)
    near = []
    for t in missing:
        hits = by_ci.get(norm(t))
        if not ic and hits:
            near.append((t, sheets[hits[0][0]]["headers"][hits[0][1]]["name"], sheets[hits[0][0]]["name"]))
    near_tags = {n[0] for n in near}

    # base tags: say which ones have no sibling at all, and which siblings are simply absent
    grp = {}
    for t in out_tags:
        if t["base"]:
            grp.setdefault(t["base"], []).append(t)
    dead = [b for b, ts in grp.items() if not any(x["found"] for x in ts) and not any(x["tag"] in near_tags for x in ts)]
    dead_names = {x["tag"] for b in dead for x in grp[b]}
    gaps = [x["tag"] for b, ts in grp.items() if b not in dead for x in ts if not x["found"] and x["tag"] not in near_tags]
    if dead:
        shown = ", ".join(dead[:8]) + (" ... and %d more" % (len(dead) - 8) if len(dead) > 8 else "")
        live_issue("warn", "%d base tag%s with no sibling found" % (len(dead), "" if len(dead) == 1 else "s"), shown,
                   "None of its siblings (%s) is in the workbook. Check the spelling. A name is only searched as typed "
                   "when it ends in %s." % (", ".join(SIBLING_SUFFIXES), ", ".join(SIBLING_SUFFIXES)))
    if gaps:
        shown = ", ".join(gaps[:8]) + (" ... and %d more" % (len(gaps) - 8) if len(gaps) > 8 else "")
        live_issue("info", "%d sibling%s not in the workbook" % (len(gaps), "" if len(gaps) == 1 else "s"), shown,
                   "Not every tag has all four endings (.PV, .SV, .MV, .MODE), so this can be normal. Check the spelling if you expected them.")

    # explain tags that were not found
    if missing:
        for t, actual, sn in near[:20]:
            live_issue("warn", "Tag '%s'" % t, "not found as typed, but '%s' exists on sheet '%s'." % (actual, sn),
                       "Tick 'Ignore upper/lower case and spaces around tag names' and search again.")
        base_missing = dead_names | set(gaps)           # already explained above
        rest = [t for t in missing if t not in near_tags and t not in base_missing]
        if rest:
            shown = ", ".join(rest[:8]) + (" ... and %d more" % (len(rest) - 8) if len(rest) > 8 else "")
            live_issue("warn", "%d tag%s not found" % (len(rest), "" if len(rest) == 1 else "s"), shown,
                       "Check the spelling, and that the Tag name row and First tag column in Sheet layout are right.")

    n_found = sum(1 for t in out_tags if t["found"])
    txt_path = os.path.join(out_dir, "tag_search_report.txt")
    with open(txt_path, "w", encoding="utf-8") as fh:
        fh.write("TAG SEARCH REPORT\nFile 1: %s\n" % f1)
        for extra in books[1:]:
            fh.write("Merged workbook: %s\n" % extra)
        fh.write("File 2: %s\n" % f2)
        if n_base:
            fh.write("Entries in File 2: %d   Base tags expanded to %s: %d\n" % (n_entries, "/".join(SIBLING_SUFFIXES), n_base))
        fh.write("Tags searched: %d   Found: %d   Not found: %d\n\n" % (len(tags), n_found, len(tags) - n_found))
        fh.write("\n".join(txt) + "\n")
    xl_path = os.path.join(out_dir, "tag_search_report.xlsx")
    book = MiniXlsx(xl_path)
    book.table("Search report", ["Tag", "Base tag (File 2)", "Status", "Sheet(s)", "Location(s)", "Description", "Unit",
                                 "Occurrences"], rep_rows, widths=(34, 22, 12, 40, 50, 40, 12, 12))
    book.close()
    live_stage("report", "done", note="%d found, %d not found" % (n_found, len(tags) - n_found))

    STATE["scan"] = dict(books=books, out_dir=out_dir, layout=L, sheets=sheets, tags=out_tags, book_info=book_info)
    log("Search finished in %.1fs: %d found, %d not found." % (time.time() - t0, n_found, len(tags) - n_found), "ok")
    return dict(
        out_dir=out_dir, report_txt=txt_path, report_xlsx=xl_path, n_sheets=len(sheets), n_books=len(books),
        total=len(tags), found=n_found, entries=n_entries, n_base=n_base,
        rows=[dict(tag=t["tag"], base=t["base"] or "", found=bool(t["found"]), sheets=t["sheet_names"], desc=t["desc"],
                   unit=t["unit"], locations=t["locations"]) for t in out_tags])


# --------------------------------------------------------------------------
# step 2: extract (workers)
# --------------------------------------------------------------------------
_BOOKS = None
_SS = None
_SS_BOOK = None
_SHARED = None          # shared-memory progress slots: [state, bytes read, row reached, started at, strings bytes] per task
LOOKAHEAD_ROWS = 20000  # after the data seems to end, look this many rows further to prove nothing is being missed


def _init_worker(books, shared=None):
    global _BOOKS, _SS, _SS_BOOK, _SHARED
    _BOOKS, _SS, _SS_BOOK, _SHARED = books, None, None, shared


def _shared_strings_for(bi, slot=None):
    """Shared strings of workbook bi (only one workbook's strings are kept in memory at a time)."""
    global _SS, _SS_BOOK
    if _SS_BOOK != bi:
        _SS = None
        zf = zipfile.ZipFile(_BOOKS[bi])
        try:
            sh = _SHARED
            if sh is not None and slot is not None:
                def prog(nb, total):
                    sh[slot * 5 + 4] = nb
                _SS = load_shared_strings(zf, prog)
            else:
                _SS = load_shared_strings(zf)
        finally:
            zf.close()
        _SS_BOOK = bi
    return _SS


def _blank(d):
    return d is None or (isinstance(d, str) and not d.strip())


def _extract_sheet_task(task):
    """Read one sheet, write one chunk file per wanted tag column (only rows inside the time range, if one is set)."""
    si, bi, path, cols, L, cache_dir, keep_empty, start_ts, end_ts, slot = task
    t_start = time.time()
    sh = _SHARED
    base = slot * 5
    try:
        if sh is not None:
            sh[base + 1] = sh[base + 2] = sh[base + 4] = 0
            sh[base + 3] = t_start
            sh[base] = 1                                  # 1 = loading shared strings
        ss = _shared_strings_for(bi, slot)
        zf = zipfile.ZipFile(_BOOKS[bi])
        if sh is not None:
            sh[base] = 2                                  # 2 = reading the sheet

            def prog(nbytes, rn):
                sh[base + 1] = nbytes
                sh[base + 2] = rn
        else:
            prog = None
        dc, tc, dr = L["date_col"], L["time_col"], L["data_row"]
        need = set(cols) | {dc, tc}
        TS = {c: array("q") for c in cols}
        V = {c: array("d") for c in cols}
        TX = {c: {} for c in cols}
        expected, nrows, bad, examples = dr, 0, 0, []
        total_valid, smin, smax, prev, ooo = 0, None, None, None, 0
        stop, after_dates, after_checked = None, 0, 0
        conv, text_by_col = 0, {}
        for rn, vals in iter_rows(zf, path, ss, need=need, min_row=dr, progress=prog):
            if stop is None:
                if rn != expected:
                    stop = "row %d is empty or missing" % expected
                elif _blank(vals.get(dc)):
                    stop = "blank date cell at row %d" % rn
                else:
                    expected += 1
            if stop is not None:                          # data seems to have ended: look ahead to prove it
                after_checked += 1
                if not _blank(vals.get(dc)):
                    after_dates += 1
                if after_checked >= LOOKAHEAD_ROWS:
                    break
                continue
            d = vals.get(dc)
            ts = make_ts(d, vals.get(tc))
            if ts is None:
                bad += 1
                if len(examples) < 3:
                    examples.append("row %d: %r / %r" % (rn, d, vals.get(tc)))
                continue
            total_valid += 1
            if smin is None or ts < smin:
                smin = ts
            if smax is None or ts > smax:
                smax = ts
            if prev is not None and ts < prev:
                ooo += 1
            prev = ts
            if (start_ts is not None and ts < start_ts) or (end_ts is not None and ts > end_ts):
                continue                   # outside the requested time range
            nrows += 1
            for c in cols:
                v = vals.get(c)
                if v is None or v == "":
                    if keep_empty:
                        TS[c].append(ts)
                        V[c].append(NAN)
                    continue
                TS[c].append(ts)
                if isinstance(v, float):
                    V[c].append(v)
                    continue
                num = to_number(v)
                if num is not None:                   # a number that was stored as text -> a real number
                    V[c].append(num)
                    conv += 1
                else:                                 # cannot be a number (e.g. 'Bad', '#N/A') -> kept as text
                    V[c].append(NAN)
                    TX[c][len(V[c]) - 1] = v
                    tb = text_by_col.setdefault(c, [0, []])
                    tb[0] += 1
                    if len(tb[1]) < 3 and v not in tb[1]:
                        tb[1].append(v)
        zf.close()
        out, counts = {}, {}
        for c in cols:
            counts[c] = len(TS[c])
            if len(TS[c]):
                p = os.path.join(cache_dir, "s%d_c%d.pkl" % (si, c))
                with open(p, "wb") as fh:
                    pickle.dump((TS[c], V[c], TX[c]), fh, protocol=4)
                out[c] = (p, len(TS[c]))
        if sh is not None:
            sh[base] = 3
        return dict(si=si, chunks=out, counts=counts, rows=nrows, rows_total=total_valid, bad=bad, examples=examples,
                    smin=smin, smax=smax, ooo=ooo, stop=stop, after_dates=after_dates, after_checked=after_checked,
                    last_row=expected - 1, secs=time.time() - t_start, error=None, conv=conv, text=text_by_col)
    except Exception as e:
        if sh is not None:
            sh[base] = 3
        return dict(si=si, chunks={}, counts={}, rows=0, rows_total=0, bad=0, examples=[], smin=None, smax=None, ooo=0,
                    stop=None, after_dates=0, after_checked=0, last_row=0, secs=time.time() - t_start,
                    error="%s: %s" % (type(e).__name__, e), conv=0, text={})


_CHUNK_SI = re.compile(r"s(\d+)_c\d+\.pkl$")


def load_chunks(paths):
    """Join the chunk files of one tag. Returns time-sorted (timestamps, values, texts, source-sheet index)."""
    TS, V, SRC, T = array("q"), array("d"), array("I"), {}
    for p in paths:
        with open(p, "rb") as fh:
            ts, v, t = pickle.load(fh)
        m = _CHUNK_SI.search(os.path.basename(p))
        off = len(V)
        TS.extend(ts)
        V.extend(v)
        SRC.extend(array("I", [int(m.group(1)) if m else 0]) * len(ts))
        for k, s in t.items():
            T[off + k] = s
    n = len(TS)
    if n > 1 and any(TS[i] > TS[i + 1] for i in range(n - 1)):
        order = sorted(range(n), key=TS.__getitem__)       # stable: equal timestamps keep the sheet order
        TS2 = array("q", [TS[i] for i in order])
        V2 = array("d", [V[i] for i in order])
        SRC2 = array("I", [SRC[i] for i in order])
        T2 = {}
        if T:
            for new, old in enumerate(order):
                s = T.get(old)
                if s is not None:
                    T2[new] = s
        TS, V, SRC, T = TS2, V2, SRC2, T2
    return TS, V, T, SRC


def _consolidate_task(args):
    """Join one tag's chunks from all sheets, sort by time and park it on disk as raw arrays
    (timestamps, values, source sheet)."""
    idx, item, cache_dir = args
    TS, V, T, SRC = load_chunks(item["chunks"])
    n = len(TS)
    path = None
    if n:
        path = os.path.join(cache_dir, "tag%d.bin" % idx)
        with open(path, "wb") as fh:
            TS.tofile(fh)
            V.tofile(fh)
            SRC.tofile(fh)
    return dict(idx=idx, n=n, path=path, texts=T)


class _Series:
    """Memory-mapped view of one tag's sorted samples, so thousands of tags can be merged without loading them in RAM."""

    def __init__(self, info):
        self.n, self.T = info["n"], info["texts"]
        self._views, self._mm = [], None
        with open(info["path"], "rb") as fh:
            self._mm = mmap.mmap(fh.fileno(), 0, access=mmap.ACCESS_READ)
        base = memoryview(self._mm)
        n, isz = self.n, array("I").itemsize
        h1, h2, h3 = base[:n * 8], base[n * 8:n * 16], base[n * 16:n * 16 + n * isz]
        self.TS, self.V, self.SRC = h1.cast("q"), h2.cast("d"), h3.cast("I")
        self._views = [self.TS, self.V, self.SRC, h1, h2, h3, base]

    def close(self):
        for v in self._views:
            try:
                v.release()
            except Exception:
                pass
        self._views = []
        if self._mm is not None:
            try:
                self._mm.close()
            except Exception:
                pass
            self._mm = None


def _raise_fd_limit(n):
    try:
        import resource
        soft, hard = resource.getrlimit(resource.RLIMIT_NOFILE)
        want = n + 64
        if soft != resource.RLIM_INFINITY and soft < want:
            resource.setrlimit(resource.RLIMIT_NOFILE, (want if hard == resource.RLIM_INFINITY else min(want, hard), hard))
    except Exception:
        pass


def _write_dup_sheets(book, it, s, sheet_names):
    """Repeated timestamps of one tag, one sheet per occurrence number, so no sheet ever holds a timestamp twice:
    the 1st reading stays in the main sheet, the 2nd goes to 'Dup 2 - <tag>', the 3rd to 'Dup 3 - <tag>', and so on.
    Each sheet: column A timestamp, column B value, column C the sheet of the source workbook it was read from."""
    TS, V, SRC, T, n = s.TS, s.V, s.SRC, s.T, s.n
    levels = {}                                    # occurrence number (2, 3, ...) -> indexes of those samples
    i = 0
    while i < n:
        ts = TS[i]
        j = i + 1
        while j < n and TS[j] == ts:
            levels.setdefault(j - i + 1, array("I")).append(j)
            j += 1
        i = j
    titles = []
    cap = MAX_SHEET_ROWS - HEADER_ROWS
    for occ in sorted(levels):
        idxs, pos = levels[occ], 0
        while pos < len(idxs):
            ws, t = book.add_sheet("Dup %d - %s" % (occ, it["tag"]), widths=(20, 16, 34), freeze=(0, HEADER_ROWS))
            titles.append(t)
            ws.row(1, [("Tag", S_BOLD), (it["tag"], S_BOLD), ("Source sheet", S_BOLD)])
            ws.row(2, [("Description", S_BOLD), it["desc"]])
            ws.row(3, [("Unit", S_BOLD), it["unit"]])
            chunk, pos = idxs[pos:pos + cap], pos + cap
            r, buf = HEADER_ROWS + 1, []
            for m in chunk:
                v = V[m]
                if v == v:
                    vc = '<c r="B%d"><v>%r</v></c>' % (r, v)
                else:
                    sv = T.get(m) if T else None
                    vc = ('<c r="B%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (r, xesc(sv[:32000]))
                          if sv else "")
                si = SRC[m]
                nm = sheet_names[si] if si < len(sheet_names) else str(si)
                buf.append('<row r="%d"><c r="A%d" s="%d"><v>%r</v></c>%s'
                           '<c r="C%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c></row>'
                           % (r, r, S_DATETIME, TS[m] / 86400, vc, r, xesc(nm)))
                r += 1
                if len(buf) >= 2000:
                    ws.raw("".join(buf))
                    buf = []
            if buf:
                ws.raw("".join(buf))
    return titles


def _write_wide(path, items, series, sheet_names, progress_total, progress_base):
    """One workbook, one column per tag.
    Row 1 = tag name, row 2 = description, row 3 = unit, data from row 4. Column A holds the timestamp.
    Rows are the sorted union of every tag's timestamps; a tag with no reading at a timestamp is left blank.
    If a tag has the same timestamp more than once (for example overlapping sheets), the first reading stays in the
    main sheet, the second goes to 'Dup 2 - <tag>', the third to 'Dup 3 - <tag>', and so on.
    Returns (rows written, duplicate timestamps per tag, extra readings per tag, duplicate sheet titles per tag)."""
    k = len(items)
    cols = [col_letters(j + 2) for j in range(k)]
    widths = (20,) + tuple(min(max(len(it["tag"]) + 2, 12), 40) for it in items)
    TSs, Vs, Ns, Ts = [s.TS for s in series], [s.V for s in series], [s.n for s in series], [s.T for s in series]
    ptr = [0] * k
    heap = [(TSs[j][0], j) for j in range(k) if Ns[j]]
    heapify(heap)
    tmin = min(TSs[j][0] for j in range(k) if Ns[j])
    tmax = max(TSs[j][Ns[j] - 1] for j in range(k) if Ns[j])
    prev_dup, dup_ts, dup_extra = [False] * k, [0] * k, [0] * k
    book = MiniXlsx(path)
    t_w0 = time.time()
    try:
        def start_sheet():
            ws, _ = book.add_sheet("Tag data", widths=widths, freeze=(1, HEADER_ROWS))
            ws.row(1, [("Tag", S_BOLD)] + [(it["tag"], S_BOLD) for it in items])
            ws.row(2, [("Description", S_BOLD)] + [it["desc"] for it in items])
            ws.row(3, [("Unit", S_BOLD)] + [it["unit"] for it in items])
            return ws

        ws = start_sheet()
        n_sheets = 1
        r, in_sheet, total_rows, consumed, buf = HEADER_ROWS + 1, 0, 0, 0, []
        while heap:
            if in_sheet >= MAX_DATA_ROWS:                  # sheet is full -> continue on a new sheet
                ws.raw("".join(buf))
                buf = []
                ws = start_sheet()
                n_sheets += 1
                r, in_sheet = HEADER_ROWS + 1, 0
            ts = heap[0][0]
            cells = []
            while heap and heap[0][0] == ts:
                j = heap[0][1]
                i = ptr[j]
                if i and TSs[j][i - 1] == ts:              # same timestamp again for this tag -> its duplicates sheet
                    if not prev_dup[j]:
                        prev_dup[j] = True
                        dup_ts[j] += 1
                    dup_extra[j] += 1
                else:
                    prev_dup[j] = False
                    v = Vs[j][i]
                    if v == v:
                        cells.append('<c r="%s%d"><v>%r</v></c>' % (cols[j], r, v))
                    else:
                        sv = Ts[j].get(i) if Ts[j] else None
                        if sv:
                            cells.append('<c r="%s%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                                         % (cols[j], r, xesc(sv[:32000])))
                consumed += 1
                i += 1
                if i < Ns[j]:
                    ptr[j] = i
                    heapreplace(heap, (TSs[j][i], j))
                else:
                    heappop(heap)
            buf.append('<row r="%d"><c r="A%d" s="%d"><v>%r</v></c>%s</row>' % (r, r, S_DATETIME, ts / 86400, "".join(cells)))
            r += 1
            in_sheet += 1
            total_rows += 1
            if len(buf) >= 2000:
                ws.raw("".join(buf))
                buf = []
                check_cancel()
                set_progress(progress_base + consumed, progress_total)
                live_stage("write", done=progress_base + consumed)
                el = max(1e-6, time.time() - t_w0)
                live_set(write=dict(consumed=progress_base + consumed, total=progress_total, rows=total_rows,
                                    cur=fmt_ts(ts), tmin=tmin, tmax=tmax, cur_ts=ts, sheets=n_sheets,
                                    rate=consumed / el, dup=sum(dup_extra)))
        if buf:
            ws.raw("".join(buf))
        set_progress(progress_base + consumed, progress_total)
        live_set(write=dict(consumed=progress_base + consumed, total=progress_total, rows=total_rows, cur=fmt_ts(tmax),
                            tmin=tmin, tmax=tmax, cur_ts=tmax, sheets=n_sheets,
                            rate=consumed / max(1e-6, time.time() - t_w0), dup=sum(dup_extra)))
        for j in range(k):
            live_tag(items[j]["li"], x="written", d=dup_ts[j])
        live_stage("write", "done", done=progress_base + consumed,
                   note="%s timestamp rows on %d sheet%s" % (format(total_rows, ","), n_sheets, "" if n_sheets == 1 else "s"))

        todo = [j for j in range(k) if dup_ts[j]]
        dup_titles = {}
        if todo:
            live_stage("dups", "run", done=0, total=len(todo), note="%d tag(s) have repeated timestamps" % len(todo))
            for n, j in enumerate(todo, 1):
                check_cancel()
                dup_titles[j] = _write_dup_sheets(book, items[j], series[j], sheet_names)
                live_stage("dups", done=n, note="wrote %s" % ", ".join(dup_titles[j]))
            live_stage("dups", "done", note="%d duplicate sheet(s) added" % sum(len(v) for v in dup_titles.values()))
        else:
            live_stage("dups", "done", note="no tag has a repeated timestamp")
        book.close()
        return total_rows, dup_ts, dup_extra, dup_titles
    except BaseException:
        book.abort()
        raise


SUMMARY_HEAD = ["Tag", "Description", "Unit", "Source sheet(s)", "Output file", "Column", "Samples",
                "First timestamp", "Last timestamp", "Duplicate timestamps", "Duplicate sheet"]


def _summary_rows(stats):
    return [[s["tag"], s["desc"], s["unit"], s["sources"], s["file"] or "(no data)", s["column"], s["rows"],
             s["first"], s["last"], s["dup_ts"] or "", s["dup_sheet"]] for s in stats]


def job_extract(p):
    sc = STATE["scan"]
    if not sc:
        raise UserError("Run the tag search (step 1) first.")
    out_dir, L, sheets = sc["out_dir"], sc["layout"], sc["sheets"]
    workers = max(1, int(p.get("workers") or 1))
    keep_empty = bool(p.get("keep_empty"))

    start_ts = end_ts = None
    suffix = ""
    if p.get("use_range"):
        s_txt, e_txt = (p.get("start") or "").strip(), (p.get("end") or "").strip()
        if not s_txt and not e_txt:
            raise UserError("Enter a start and/or an end timestamp, or untick the time-range option to extract everything.")
        start_ts = parse_user_ts(s_txt) if s_txt else None
        end_ts = parse_user_ts(e_txt) if e_txt else None
        if start_ts is not None and end_ts is not None and end_ts < start_ts:
            raise UserError("The end timestamp is before the start timestamp.")
        suffix = "_from_%s_to_%s" % (fmt_fn(start_ts) if start_ts is not None else "start",
                                     fmt_fn(end_ts) if end_ts is not None else "end")

    found = [t for t in sc["tags"] if t["found"]]
    if not found:
        raise UserError("None of the tags were found, so there is nothing to extract.")
    only = p.get("only_tags")                  # None = every found tag, otherwise the tag names chosen in step 2
    if only is not None:
        if not isinstance(only, list):
            raise UserError("The chosen tags could not be read. Choose the tags again.")
        want = {str(x) for x in only}
        found = [t for t in found if t["tag"] in want]
        if not found:
            raise UserError("None of the chosen tags was found in the workbook. Choose the tags again in step 2.")
        if len(found) < len(want):
            log("%d of the %d chosen tags are not among the found tags and were ignored." % (len(want) - len(found), len(want)))
    t0 = time.time()
    live_start([("read", "Read the sheets"), ("join", "Join and sort each tag"), ("write", "Write the workbook"),
                ("dups", "Duplicate-timestamp sheets"), ("summary", "Write the summary")])
    cache = os.path.join(out_dir, "_tag_cache")
    shutil.rmtree(cache, ignore_errors=True)
    os.makedirs(cache)
    series = []
    try:
        per_sheet = {}
        for t in found:
            for si, col in t["found"]:
                per_sheet.setdefault(si, set()).add(col)
        loc2tags = {}
        for ti, t in enumerate(found):
            for si, col in t["found"]:
                loc2tags.setdefault((si, col), []).append(ti)
        tasks = [(si, sheets[si]["book"], sheets[si]["path"], sorted(cols), L, cache, keep_empty, start_ts, end_ts, slot)
                 for slot, (si, cols) in enumerate(sorted(per_sheet.items()))]
        shared = multiprocessing.Array("d", max(1, len(tasks)) * 5, lock=False)
        with LOCK:
            lv = JOB["live"]
            lv["books"], lv["workers"] = sc["book_info"], workers
            lv["sheets"] = [dict(i=i, name=sh["name"], book=sh["book"], size=sh.get("size", 0),
                                 state="wait" if i in per_sheet else "skip", pct=0, row=0, rows=0,
                                 tags=len(per_sheet.get(i, ())), bad=0, secs=None, t_start=None, span=None,
                                 note="" if i in per_sheet else "none of your tags are on this sheet", warn=False)
                            for i, sh in enumerate(sheets)]
            lv["tags"] = [dict(n=t["tag"], s=0, sd=0, st=len(t["found"]), d=0, x="wait") for t in found]
        _LIVE_SHARED.update(arr=shared, slots=[t[0] for t in tasks],
                            ss_size={i: b["ss_size"] for i, b in enumerate(sc["book_info"])})
        set_progress(0, len(tasks))
        live_stage("read", "run", done=0, total=len(tasks),
                   note="%d of %d sheets contain your tags" % (len(tasks), len(sheets)))
        if start_ts is not None or end_ts is not None:
            log("Time range: %s  to  %s" % (fmt_ts(start_ts) if start_ts is not None else "start of data",
                                           fmt_ts(end_ts) if end_ts is not None else "end of data"))
        log("Extracting %d tags from %d sheets using %d worker(s)..." % (len(found), len(tasks), workers))

        results, warns = {}, []
        st = dict(done=0, rows_total=0, rows_in=0, smin=None, smax=None, conv=0)
        tag_text = {}                                   # tag index -> [readings kept as text, examples]
        tag_s, tag_sd = [0] * len(found), [0] * len(found)

        def on_res(r):
            st["done"] += 1
            set_progress(st["done"])
            live_stage("read", done=st["done"])
            si = r["si"]
            name = sheets[si]["name"]
            if r["error"]:
                warns.append("Sheet '%s' failed: %s" % (name, r["error"]))
                live_sheet(si, state="fail", pct=100, secs=r["secs"], warn=True, note=r["error"])
                live_issue("error", "Sheet '%s'" % name, "could not be read: %s" % r["error"],
                           "Check that the sheet is not corrupt and that the Sheet layout settings are right.")
            else:
                for c, v in r["chunks"].items():
                    results[(si, c)] = v
                st["rows_total"] += r["rows_total"]
                st["rows_in"] += r["rows"]
                if r["smin"] is not None:
                    st["smin"] = r["smin"] if st["smin"] is None else min(st["smin"], r["smin"])
                    st["smax"] = r["smax"] if st["smax"] is None else max(st["smax"], r["smax"])
                    with LOCK:
                        if JOB["live"]:
                            JOB["live"]["span"] = [fmt_ts(st["smin"]), fmt_ts(st["smax"])]
                span = [fmt_ts(r["smin"]), fmt_ts(r["smax"])] if r["smin"] is not None else None
                flag = False
                parts = []
                if r["rows_total"] == 0:
                    flag = True
                    parts.append("no data rows found from row %d" % L["data_row"])
                    live_issue("warn", "Sheet '%s'" % name, "no readable data rows from row %d." % L["data_row"],
                               "Check First data row, Date column and Time column in Sheet layout.")
                else:
                    parts.append("%s rows read" % format(r["rows"], ",") if (start_ts is None and end_ts is None)
                                 else "%s of %s rows in range" % (format(r["rows"], ","), format(r["rows_total"], ",")))
                if r["stop"]:
                    tail = "next %s rows checked: " % format(r["after_checked"], ",") if r["after_checked"] > 1 else ""
                    if r["after_dates"]:
                        flag = True
                        more = ("at least " if r["after_checked"] >= LOOKAHEAD_ROWS else "") + format(r["after_dates"], ",")
                        parts.append("STOPPED at %s but %s more rows with dates follow" % (r["stop"], more))
                        live_issue("warn", "Sheet '%s'" % name,
                                   "reading stopped at %s, but %s later rows still have a date (not extracted)."
                                   % (r["stop"], more),
                                   "Fill the blank date/time cell (or the gap) in the source sheet, then extract again.")
                    else:
                        parts.append("data ends: %s (%sno more dates)" % (r["stop"], tail))
                if r["bad"]:
                    flag = True
                    parts.append("%d rows skipped: date/time unreadable" % r["bad"])
                    live_issue("warn", "Sheet '%s'" % name,
                               "%d rows skipped because the date/time could not be read (%s)" % (r["bad"], "; ".join(r["examples"])),
                               "Check Date column and Time column in Sheet layout; the cells must hold a date and a time.")
                    warns.append("Sheet '%s': %d rows skipped because the date/time could not be read (%s)"
                                 % (name, r["bad"], "; ".join(r["examples"])))
                if r["ooo"]:
                    parts.append("time goes backwards %d times (will be sorted)" % r["ooo"])
                    live_issue("info", "Sheet '%s'" % name, "timestamps go backwards %d times; the data is sorted by time."
                               % r["ooo"])
                live_sheet(si, state="done", pct=100, rows=r["rows"], row=r["last_row"], bad=r["bad"], secs=r["secs"],
                           span=span, warn=flag, note=" · ".join(parts))
                st["conv"] += r["conv"]
                for c in per_sheet[si]:
                    for ti in loc2tags.get((si, c), []):
                        tb = r["text"].get(c)
                        if tb:
                            agg = tag_text.setdefault(ti, [0, []])
                            agg[0] += tb[0]
                            agg[1].extend(x for x in tb[1] if x not in agg[1] and len(agg[1]) < 3)
                        tag_s[ti] += r["counts"].get(c, 0)
                        tag_sd[ti] += 1
                        live_tag(ti, s=tag_s[ti], sd=tag_sd[ti], x="read" if tag_sd[ti] >= len(found[ti]["found"]) else "reading")
            if st["done"] % 5 == 0 or st["done"] == len(tasks):
                log("Read %d / %d sheets" % (st["done"], len(tasks)))

        try:
            run_parallel(_extract_sheet_task, tasks, workers, on_res, initializer=_init_worker, initargs=(sc["books"], shared))
        except BaseException:
            live_stage("read", "fail")
            raise
        _LIVE_SHARED["arr"] = None
        check_cancel()
        live_stage("read", "done", note="%s rows read from %d sheets" % (format(st["rows_total"], ","), len(tasks)))
        if st["conv"]:
            live_issue("info", "Numbers stored as text", "%s values were text that holds a number (for example '12.5') and "
                       "were written to the output as real numbers." % format(st["conv"], ","))
        shown = 0
        for ti in sorted(tag_text):
            cnt, ex = tag_text[ti]
            shown += 1
            if shown > 15:
                live_issue("warn", "Text readings", "%d more tags also have readings that are not numbers (see the log)."
                           % (len(tag_text) - 15))
                break
            msg = ("%s reading%s not %s (for example %s) and %s kept as text."
                   % (format(cnt, ","), " is" if cnt == 1 else "s are", "a number" if cnt == 1 else "numbers",
                      ", ".join("'%s'" % x for x in ex), "was" if cnt == 1 else "were"))
            live_issue("warn", "Tag '%s'" % found[ti]["tag"], msg,
                       "These cells are text in the output, so Excel will not use them in calculations. "
                       "Correct them in the source sheet if they should be numbers.")
            warns.append("Tag '%s': %s" % (found[ti]["tag"], msg))

        if (start_ts is not None or end_ts is not None) and st["rows_in"] == 0 and st["smin"] is not None:
            msg = "No data lies inside this time range. The data in the file runs from %s to %s." % (
                fmt_ts(st["smin"]), fmt_ts(st["smax"]))
            live_issue("error", "Time range", msg, "Choose a start/end inside that span, or leave one of them empty.")
            warns.append(msg)

        items = []
        for li, t in enumerate(found):
            chunks = [results[(si, c)][0] for si, c in t["found"] if (si, c) in results]
            items.append(dict(tag=t["tag"], desc=t["desc"], unit=t["unit"], sheets=t["sheet_names"], chunks=chunks, li=li))

        log("Joining and sorting each tag's data...")
        live_stage("join", "run", done=0, total=len(items))
        set_progress(0, len(items))
        cons = {}

        def on_cons(r):
            cons[r["idx"]] = r
            set_progress(len(cons))
            live_stage("join", done=len(cons))
            live_tag(r["idx"], x="joined" if r["n"] else "empty", s=r["n"])

        run_parallel(_consolidate_task, [(i, it, cache) for i, it in enumerate(items)], workers, on_cons)
        check_cancel()
        live_stage("join", "done", note="%s samples in total" % format(sum(c["n"] for c in cons.values()), ","))

        stats = []
        for i, it in enumerate(items):
            n = cons[i]["n"]
            stats.append(dict(tag=it["tag"], desc=it["desc"], unit=it["unit"], sources=", ".join(it["sheets"]),
                              file=None, column="", rows=n, first="", last="", dup_ts=0, dup_sheet=""))
            if not n:
                why = "no values inside the time range" if (start_ts is not None or end_ts is not None) else "only empty cells"
                live_issue("warn", "Tag '%s'" % it["tag"], "was found on %s but has %s." % (", ".join(it["sheets"]), why),
                           "It is left out of the output workbook; see the Summary file.")
        with_data = [i for i in range(len(items)) if cons[i]["n"] > 0]
        files, total_rows, dup_tags = [], 0, 0
        sheet_names = [sh["name"] for sh in sheets]
        if with_data:
            _raise_fd_limit(len(with_data))
            groups = [with_data[g:g + MAX_TAG_COLS] for g in range(0, len(with_data), MAX_TAG_COLS)]
            total_samples = sum(cons[i]["n"] for i in with_data)
            log("Writing one workbook with %d tag column(s) (%s samples)..." % (len(with_data), format(total_samples, ",")))
            live_stage("write", "run", done=0, total=total_samples,
                       note="%d tag column(s), %s samples" % (len(with_data), format(total_samples, ",")))
            set_progress(0, total_samples)
            base = 0
            for gi, grp in enumerate(groups):
                fname = "tag_data%s%s.xlsx" % (suffix, "" if len(groups) == 1 else "_part%02d" % (gi + 1))
                path = os.path.join(out_dir, fname)
                gs = []
                try:
                    for i in grp:
                        gs.append(_Series(cons[i]))
                    rows_w, d_ts, d_ex, d_titles = _write_wide(path, [items[i] for i in grp], gs, sheet_names,
                                                               total_samples, base)
                finally:
                    for x in gs:
                        x.close()
                total_rows += rows_w
                base += sum(cons[i]["n"] for i in grp)
                files.append(fname)
                for j, i in enumerate(grp):
                    stats[i].update(file=fname, column=col_letters(j + 2), dup_ts=d_ts[j],
                                    dup_sheet=", ".join(d_titles.get(j, [])))
                    if d_ts[j]:
                        dup_tags += 1
                        if dup_tags <= 12:
                            live_issue("info", "Tag '%s'" % items[i]["tag"],
                                       "%s timestamp%s appear more than once (%s extra readings). The 1st reading is in the main "
                                       "sheet, the 2nd, 3rd... are on: %s."
                                       % (format(d_ts[j], ","), "" if d_ts[j] == 1 else "s", format(d_ex[j], ","),
                                          stats[i]["dup_sheet"]),
                                       "Column C of each of those sheets shows which source sheet the reading came from.")
            if dup_tags > 12:
                live_issue("info", "Duplicates", "%d more tags also have repeated timestamps (see the Summary file)." % (dup_tags - 12))
            for i in with_data:
                x = _Series(cons[i])
                try:
                    stats[i].update(first=fmt_ts(x.TS[0]), last=fmt_ts(x.TS[x.n - 1]))
                finally:
                    x.close()
        else:
            live_stage("write", "done", note="nothing to write")
            live_stage("dups", "done", note="-")
            if start_ts is not None or end_ts is not None:
                warns.append("No data was found inside this time range, so no data workbook was written.")
            else:
                warns.append("No data rows were found for the tags, so no data workbook was written.")

        live_stage("summary", "run")
        summary_path = os.path.join(out_dir, "extraction_summary%s.xlsx" % suffix)
        book = MiniXlsx(summary_path)
        book.table("Summary", SUMMARY_HEAD, _summary_rows(stats), widths=(30, 36, 10, 30, 30, 10, 10, 20, 20, 12, 28))
        book.close()
        live_stage("summary", "done")
        log("Extraction finished in %.1f s." % (time.time() - t0), "ok")
        return dict(out_dir=out_dir, files=files, summary_xlsx=summary_path, warnings=warns,
                    rows=_summary_rows(stats), head=SUMMARY_HEAD, n_rows=total_rows, dup_tags=dup_tags,
                    elapsed=time.time() - t0)
    finally:
        _LIVE_SHARED["arr"] = None
        _init_worker(None)
        shutil.rmtree(cache, ignore_errors=True)


# --------------------------------------------------------------------------
# job runner
# --------------------------------------------------------------------------
def start_job(kind, fn, params):
    with LOCK:
        if JOB["state"] == "running":
            return False
        JOB.update(id=JOB["id"] + 1, kind=kind, state="running", done=0, total=0, message="Starting...",
                   log=[], result=None, error=None, cancel=False, live=None)

    def run():
        try:
            res = fn(params)
            with LOCK:
                JOB["result"] = res
                JOB["state"] = "done"
        except Cancelled:
            with LOCK:
                JOB["state"] = "cancelled"
                JOB["message"] = "Stopped."
            log("Stopped by user.", "warn")
        except UserError as e:
            with LOCK:
                JOB["state"] = "error"
                JOB["error"] = str(e)
        except Exception as e:
            traceback.print_exc()
            with LOCK:
                JOB["state"] = "error"
                JOB["error"] = "%s: %s" % (type(e).__name__, e)

    threading.Thread(target=run, daemon=True).start()
    return True


# --------------------------------------------------------------------------
# tiny local web server
# --------------------------------------------------------------------------
PORT = 8765


def _run_dialog(k):
    """Show a native file/folder dialog and print the choice (used in a separate process, see browse_dialog)."""
    import tkinter as tk
    from tkinter import filedialog
    r = tk.Tk()
    r.withdraw()
    r.attributes('-topmost', True)
    ft = [('Excel workbook', '*.xlsx *.xlsm'), ('All files', '*.*')]
    if k == 'folder':
        p = filedialog.askdirectory()
    elif k == 'files':
        p = '\n'.join(filedialog.askopenfilenames(filetypes=ft))
    else:
        p = filedialog.askopenfilename(filetypes=ft)
    print(p or '')


def browse_dialog(kind):
    if getattr(sys, "frozen", False):      # packaged .exe: sys.executable is the app itself, so call it again with a flag
        r = subprocess.run([sys.executable, "--browse-dialog", kind], capture_output=True, text=True)
        if r.returncode != 0:
            raise UserError("The file dialog is not available on this computer. Paste the path instead.")
        lines = [ln.strip() for ln in r.stdout.splitlines() if ln.strip()]
        return "\n".join(os.path.normpath(x) for x in lines)
    code = (
        "import sys, tkinter as tk\n"
        "from tkinter import filedialog\n"
        "r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True)\n"
        "k = sys.argv[1]\n"
        "ft = [('Excel workbook', '*.xlsx *.xlsm'), ('All files', '*.*')]\n"
        "if k == 'folder':\n"
        "    p = filedialog.askdirectory()\n"
        "elif k == 'files':\n"
        "    p = '\\n'.join(filedialog.askopenfilenames(filetypes=ft))\n"
        "else:\n"
        "    p = filedialog.askopenfilename(filetypes=ft)\n"
        "print(p or '')\n"
    )
    r = subprocess.run([sys.executable, "-c", code, kind], capture_output=True, text=True)
    if r.returncode != 0:
        raise UserError("The file dialog is not available on this computer. Paste the path instead.")
    lines = [ln.strip() for ln in r.stdout.splitlines() if ln.strip()]
    return "\n".join(os.path.normpath(x) for x in lines)


def open_folder(path):
    if not os.path.isdir(path):
        raise UserError("Folder does not exist: %s" % path)
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


class Handler(BaseHTTPRequestHandler):
    server_version = "TagHelper/1.0"

    def log_message(self, *a):
        pass

    def _ok_origin(self):
        host = self.headers.get("Host", "")
        if host not in ("127.0.0.1:%d" % PORT, "localhost:%d" % PORT):
            return False
        origin = self.headers.get("Origin")
        return origin is None or origin in ("http://127.0.0.1:%d" % PORT, "http://localhost:%d" % PORT)

    def _send(self, code, body, ctype="application/json"):
        if not isinstance(body, bytes):
            body = json.dumps(body).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype + ("; charset=utf-8" if ctype.startswith("text") else ""))
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if not self._ok_origin():
            return self._send(403, {"error": "Forbidden"})
        path = urlparse(self.path).path
        if path in ("/", "/index.html", "/tag_extractor.html"):
            try:
                with open(HTML_PATH, "rb") as fh:
                    return self._send(200, fh.read(), "text/html")
            except OSError:
                return self._send(500, b"tag_extractor.html must be in the same folder as tag_helper.py", "text/plain")
        if path == "/api/info":
            return self._send(200, dict(
                cpus=os.cpu_count() or 1, python=sys.version.split()[0],
                has_scan=bool(STATE["scan"]),
                scan=None if not STATE["scan"] else dict(out_dir=STATE["scan"]["out_dir"])))
        if path == "/api/status":
            with LOCK:
                s = {k: v for k, v in JOB.items() if k not in ("log", "live")}
                s["log"] = list(JOB["log"][-400:])
                s["live"] = live_snapshot()
                s["now"] = time.time()
            return self._send(200, s)
        self._send(404, {"error": "Not found"})

    def do_POST(self):
        if not self._ok_origin():
            return self._send(403, {"error": "Forbidden"})
        path = urlparse(self.path).path
        try:
            n = int(self.headers.get("Content-Length") or 0)
            p = json.loads(self.rfile.read(n) or b"{}")
        except Exception:
            return self._send(400, {"error": "Bad request"})
        try:
            if path == "/api/browse":
                return self._send(200, {"path": browse_dialog(p.get("kind", "file"))})
            if path == "/api/open-folder":
                open_folder(clean_path(p.get("path")))
                return self._send(200, {"ok": True})
            if path == "/api/cancel":
                JOB["cancel"] = True
                return self._send(200, {"ok": True})
            jobs = {"/api/scan": ("scan", job_scan), "/api/extract": ("extract", job_extract)}
            if path in jobs:
                kind, fn = jobs[path]
                if not start_job(kind, fn, p):
                    return self._send(409, {"error": "Another job is still running."})
                return self._send(200, {"ok": True})
        except UserError as e:
            return self._send(400, {"error": str(e)})
        except Exception as e:
            traceback.print_exc()
            return self._send(500, {"error": "%s: %s" % (type(e).__name__, e)})
        self._send(404, {"error": "Not found"})


def main():
    global PORT
    args = sys.argv[1:]
    if args[:1] == ["--browse-dialog"]:
        _run_dialog(args[1] if len(args) > 1 else "file")
        return
    open_browser = "--no-browser" not in args
    if "--port" in args:
        PORT = int(args[args.index("--port") + 1])
    server = None
    for port in range(PORT, PORT + 20):
        try:
            PORT = port
            server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
            break
        except OSError:
            continue
    if server is None:
        print("Could not open a local port.")
        sys.exit(1)
    url = "http://127.0.0.1:%d/" % PORT
    print("=" * 60)
    print(" Tag Extractor helper is running")
    print(" Open:  %s" % url)
    print(" Keep this window open. Press Ctrl+C to quit.")
    print("=" * 60)
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nBye.")


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()
