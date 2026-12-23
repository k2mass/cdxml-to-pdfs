#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
cdxml_to_pdfs.py  -  Export every structure / group of a ChemDraw CDXML file to its own
                     PDF, PNG, EPS and/or SVG file.

Output formats (-f / --format)
------------------------------
* pdf  (default)  vector PDF
* png             600 dpi, transparent background (fixed, not configurable)
* eps             vector EPS
* svg             vector SVG (text as outlines, so it looks the same everywhere)
* all             all four
Every format goes into its own folder next to the input (or inside -o DIR):
    <name>_pdf/   <name>_png/   <name>_eps/   <name>_svg/

What it does
------------
* Walks through the top-level objects of the CDXML page(s).
* Anything that is GROUPED (e.g. anion + counter-ion + brackets + charge, or a
  whole reaction scheme with arrow and text) becomes ONE PDF.
* Every ungrouped structure (fragment) becomes its own PDF.
* Small items that "belong" to a structure (charge symbols, square brackets,
  short charge texts such as "2-") are attached to the structure automatically
  if they overlap it (disable with --no-attach).
* Free-standing texts / arrows / other drawing objects are NOT exported by
  default (enable with --include-loose).

Two output backends
-------------------
1) chemdraw  (Windows + installed ChemDraw, recommended)
   Every piece is written to its own .cdxml (keeping the original font, color
   and style settings), then ChemDraw itself is asked via COM to save it as
   PDF. The output is therefore EXACTLY what ChemDraw draws (fonts, line
   widths, double bonds, arrows ...).
   If your ChemDraw version cannot save PDF directly, it saves EMF and
   converts it to PDF with Inkscape (if installed). The size of an EMF depends
   on the monitor, so it is measured in every run and corrected to 100 %.
   PNG: the ChemDraw PDF is rasterised at 600 dpi with pypdfium2 on a
   transparent background.
   EPS: made from the ChemDraw PDF with Inkscape, text as outlines. (ChemDraw's
   own EPS replaces fonts, e.g. Roboto -> Times, and loses bold / italic; it is
   only used if Inkscape is missing.)
   SVG: made from the ChemDraw PDF with PyMuPDF (or with Inkscape if PyMuPDF
   is missing).

2) python  (runs anywhere, no ChemDraw needed)
   Built-in renderer (pycairo). Uses the coordinates, fonts (e.g. Roboto),
   sizes and the LineWidth/BoldWidth/BondSpacing/MarginWidth/HashSpacing
   settings stored in the CDXML; text stays real, embedded font text in the
   PDF. Very close to the original, but not pixel-identical to ChemDraw's own
   rendering (e.g. arrowheads, rare bond types).

auto (default): on Windows tries ChemDraw first, falls back to python.

Usage
-----
    python cdxml_to_pdfs.py drawing.cdxml                   (PDF -> drawing_pdf/)
    python cdxml_to_pdfs.py drawing.cdxml -f png            (PNG -> drawing_png/)
    python cdxml_to_pdfs.py drawing.cdxml -f svg            (SVG -> drawing_svg/)
    python cdxml_to_pdfs.py drawing.cdxml -f all            (all four folders)
    python cdxml_to_pdfs.py drawing.cdxml -f eps -o output_folder --backend chemdraw
    python cdxml_to_pdfs.py drawing.cdxml --backend python --include-loose
    python cdxml_to_pdfs.py drawing.cdxml --keep-cdxml     (also keeps the per-piece .cdxml files)
    python cdxml_to_pdfs.py --diag                          (environment check)

Installation (Anaconda Prompt):
    pip install pycairo pywin32 pypdf pypdfium2 pillow pymupdf
(pywin32 is only needed for the chemdraw backend; pypdf + pypdfium2 + pillow for
 cropping the PDFs saved by ChemDraw and for making PNGs from them; pymupdf for
 making SVGs from them.)
"""

import argparse
import copy
import math
import os
import re
import sys
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET

# ----------------------------------------------------------------------------
#  General helpers
# ----------------------------------------------------------------------------

def nums(s):
    if s is None:
        return []
    try:
        return [float(v) for v in s.replace(',', ' ').split()]
    except ValueError:
        return []


def fnum(s, default=None):
    try:
        return float(s)
    except (TypeError, ValueError):
        return default


def norm_box(b):
    x1, y1, x2, y2 = b
    return (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))


def box_union(a, b):
    if a is None:
        return b
    if b is None:
        return a
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def box_expand(b, m):
    return (b[0] - m, b[1] - m, b[2] + m, b[3] + m)


def box_overlap_area(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    if w < 0 or h < 0:
        return -1.0
    return w * h


def elem_bbox(el):
    """Bounding box of an element and its descendants (in CDXML points)."""
    box = None
    for e in el.iter():
        bb = nums(e.get('BoundingBox'))
        if len(bb) == 4:
            box = box_union(box, norm_box(bb))
        for key in ('p', 'Head3D', 'Tail3D'):
            v = nums(e.get(key))
            if len(v) >= 2:
                box = box_union(box, (v[0], v[1], v[0], v[1]))
        cp = nums(e.get('CurvePoints'))
        for i in range(0, len(cp) - 1, 2):
            box = box_union(box, (cp[i], cp[i + 1], cp[i], cp[i + 1]))
    return box


def safe_name(s):
    s = re.sub(r'[^\w.\- ]+', '_', s, flags=re.UNICODE).strip()
    return s or 'cdxml'


# ----------------------------------------------------------------------------
#  Reading the CDXML and splitting it into units
# ----------------------------------------------------------------------------

SKIP_TAGS = {'scheme', 'step', 'objecttag', 'chemicalproperty', 'annotation',
             'geometry', 'constraint', 'border', 'splitter', 'templategrid',
             'bracketedgroup'}   # bracketedgroup: metadata only (which atoms a bracket encloses)
UNIT_TAGS = {'group', 'fragment', 'altgroup'}
FORMATS = ('pdf', 'png', 'eps', 'svg')
PNG_DPI = 600          # fixed resolution of the PNG output (transparent background)
CHARGE_TEXT_RE = re.compile(r'^\s*[0-9]*\s*[+\-\u2212\u2013\u2022\u00b7\u2295\u2296\u2219]+\s*[0-9]*\s*$|^\s*[nmxyz]\s*$')


class Unit:
    def __init__(self, kind, elems):
        self.kind = kind          # group / fragment / text / arrow / graphic ...
        self.elems = list(elems)  # top-level elements (in document order)
        self.bbox = None
        for e in self.elems:
            self.bbox = box_union(self.bbox, elem_bbox(e))

    def add(self, el):
        self.elems.append(el)
        self.bbox = box_union(self.bbox, elem_bbox(el))

    def label(self):
        if self.kind == 'group':
            for e in self.elems[0].iter():
                if e.tag in ('arrow', 'step', 'scheme'):
                    return 'reaction_group'
                # older files: arrow stored only as a line graphic with an arrowhead
                if e.tag == 'graphic' and e.get('GraphicType') == 'Line' \
                        and e.get('ArrowType') not in (None, '', 'NoHead'):
                    return 'reaction_group'
            return 'group'
        return self.kind


def text_of(t):
    parts = []
    if t.text:
        parts.append(t.text)
    for s in t.iter('s'):
        parts.append(s.text or '')
    return ''.join(parts)


def load_cdxml(path):
    # ChemDraw writes a DOCTYPE; ElementTree does not download it, which is fine.
    tree = ET.parse(path)
    root = tree.getroot()
    if root.tag != 'CDXML':
        raise SystemExit('This is not a CDXML file (root element: %s)' % root.tag)
    return root


def collect_units(root, include_loose=False, attach=True):
    units, loose = [], []
    pos = {}  # document order
    for i, e in enumerate(root.iter()):
        pos[id(e)] = i
    superseded = {}  # arrow id -> old graphic it replaced (kept in the .cdxml)
    for page in root.iter('page'):
        for el in list(page):
            if el.tag == 'graphic' and el.get('SupersededBy'):
                superseded.setdefault(el.get('SupersededBy'), []).append(el)
    for page in root.iter('page'):
        for el in list(page):
            tag = el.tag
            if tag in SKIP_TAGS:
                continue
            if tag == 'graphic' and el.get('SupersededBy'):
                continue
            if tag in UNIT_TAGS:
                units.append(Unit(tag, [el]))
            else:
                loose.append(el)

    bl = fnum(root.get('BondLength'), 30.0)
    remaining = []
    for el in loose:
        sat = False
        if attach and units:
            if el.tag == 'graphic' and el.get('GraphicType') in ('Symbol', 'Bracket'):
                sat = True
            elif el.tag == 't' and CHARGE_TEXT_RE.match(text_of(el) or 'xx'):
                sat = True
        if sat:
            eb = elem_bbox(el)
            best, best_ov = None, -1.0
            if eb is not None:
                for u in units:
                    if u.bbox is None:
                        continue
                    ov = box_overlap_area(box_expand(u.bbox, 0.35 * bl), box_expand(eb, 0.01))
                    if ov > best_ov:
                        best, best_ov = u, ov
            if best is not None and best_ov >= 0:
                best.add(el)
                continue
        remaining.append(el)

    skipped = []
    for el in remaining:
        if include_loose:
            kind = {'t': 'text', 'arrow': 'arrow', 'curve': 'arrow'}.get(el.tag, el.tag)
            units.append(Unit(kind, [el]))
        else:
            skipped.append(el)

    for u in units:
        u.elems.sort(key=lambda e: pos.get(id(e), 0))
        # old (superseded) arrow graphics also go into the .cdxml
        extra = []
        for e in u.elems:
            for a in e.iter('arrow'):
                extra.extend(superseded.get(a.get('id'), []))
        u.cdxml_extra = extra
    units.sort(key=lambda u: pos.get(id(u.elems[0]), 0))
    return units, skipped


def write_unit_cdxml(root, unit, path):
    """Stand-alone .cdxml containing only this unit; every document setting
    (fonttable, colortable, line widths etc.) is kept from the original."""
    new_root = ET.Element(root.tag, dict(root.attrib))
    if unit.bbox:
        new_root.set('BoundingBox', '%.2f %.2f %.2f %.2f' % unit.bbox)
    for child in root:
        if child.tag != 'page':
            new_root.append(copy.deepcopy(child))
    first_page = next(root.iter('page'), None)
    page = ET.SubElement(new_root, 'page', dict(first_page.attrib) if first_page is not None else {})
    for e in unit.elems + getattr(unit, 'cdxml_extra', []):
        page.append(copy.deepcopy(e))
    xml = ET.tostring(new_root, encoding='unicode')
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write('<?xml version="1.0" encoding="UTF-8" ?>\n')
        f.write('<!DOCTYPE CDXML SYSTEM "http://www.cambridgesoft.com/xml/cdxml.dtd" >\n')
        f.write(xml)
        f.write('\n')


# ----------------------------------------------------------------------------
#  ChemDraw backend (Windows COM)
# ----------------------------------------------------------------------------

def _is_pdf(path):
    try:
        with open(path, 'rb') as f:
            return f.read(5) == b'%PDF-'
    except OSError:
        return False


def _is_eps(path):
    """Plain EPS (%!PS) or DOS EPS binary (with TIFF/WMF preview)."""
    try:
        with open(path, 'rb') as f:
            head = f.read(4)
        return head == b'%!PS' or head == b'\xc5\xd0\xd3\xc6'
    except OSError:
        return False


def eps_set_page(path, width, height):
    """cairo (and so Inkscape) sets the bounding box of an EPS to the ink; this
    sets it to the whole page, so that the margin is the same as in the PDF."""
    with open(path, 'rb') as f:
        data = f.read()
    m = re.search(br'\n1 0 0 -1 0 ([\d.]+) cm', data)   # y of the top edge of the page
    if not m or not data.startswith(b'%!PS'):
        return False
    top = float(m.group(1))
    low = top - height
    box = '%d %d %d %d' % (0, math.floor(low + 1e-3), math.ceil(width - 1e-3), math.ceil(top - 1e-3))
    head = '%%%%BoundingBox: %s\n%%%%HiResBoundingBox: 0 %.3f %.3f %.3f' % (box, low, width, top)
    data = re.sub(br'%%HiResBoundingBox:[^\r\n]*[\r\n]+', b'', data)
    data = re.sub(br'%%BoundingBox:[^\r\n]*', lambda _: head.encode('ascii'), data, count=1)
    data = re.sub(br'%%PageBoundingBox:[^\r\n]*',
                  lambda _: ('%%PageBoundingBox: ' + box).encode('ascii'), data, count=1)
    with open(path, 'wb') as f:
        f.write(data)
    return True


def png_set_dpi(path, dpi=None):
    """Writes the resolution (pHYs chunk) into a PNG file, without extra packages."""
    import struct
    import zlib
    dpi = dpi or PNG_DPI
    with open(path, 'rb') as f:
        data = f.read()
    if data[:8] != b'\x89PNG\r\n\x1a\n':
        return False
    ppm = int(round(dpi / 0.0254))
    body = struct.pack('>IIB', ppm, ppm, 1)
    phys = (struct.pack('>I', len(body)) + b'pHYs' + body
            + struct.pack('>I', zlib.crc32(b'pHYs' + body) & 0xffffffff))
    out = [data[:8]]
    pos = 8
    while pos + 8 <= len(data):
        ln = struct.unpack('>I', data[pos:pos + 4])[0]
        typ = data[pos + 4:pos + 8]
        chunk = data[pos:pos + 12 + ln]
        pos += 12 + ln
        if typ == b'pHYs':
            continue
        out.append(chunk)
        if typ == b'IHDR':
            out.append(phys)
    tmp = path + '.tmp'
    with open(tmp, 'wb') as f:
        f.write(b''.join(out))
    os.replace(tmp, path)
    return True


def pdf_to_png(pdf_path, png_path):
    """Rasterises page 1 of a PDF at PNG_DPI on a transparent background
    (pypdfium2 + pillow)."""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(pdf_path)
    try:
        img = doc[0].render(scale=PNG_DPI / 72.0, fill_color=(255, 255, 255, 0)).to_pil()
    finally:
        doc.close()
    if img.mode != 'RGBA':
        img = img.convert('RGBA')
    img.save(png_path, format='PNG', dpi=(PNG_DPI, PNG_DPI))
    return _is_png(png_path)


def _is_png(path):
    try:
        with open(path, 'rb') as f:
            return f.read(8) == b'\x89PNG\r\n\x1a\n'
    except OSError:
        return False


def _is_svg(path):
    try:
        return ET.parse(path).getroot().tag == '{http://www.w3.org/2000/svg}svg'
    except (OSError, ET.ParseError):
        return False


def svg_finish(path, size_in_pt=True):
    """Clean-up of a freshly written SVG:
    * size_in_pt: cairo and MuPDF write the size in points but without a unit,
      which every program reads as px (= 75 % of the real size) -> add 'pt'.
    * the ids (glyph-0-1, font_1_1 ...) are the same in every file; if several
      SVGs are pasted into one HTML page, the letters of one drawing would show
      up in another -> make them unique per file."""
    import zlib
    with open(path, 'r', encoding='utf-8') as f:
        s = f.read()
    start = s.index('<svg')
    end = s.index('>', start)
    head, body = s[:end], s[end:]
    if size_in_pt:
        head = re.sub(r'(\s(?:width|height)="[\d.]+)"', r'\1pt"', head)
    prefix = 's%08x-' % (zlib.crc32(os.path.basename(path).encode('utf-8')) & 0xffffffff)
    body = re.sub(r'(\sid="|href="#|url\(#)', lambda m: m.group(1) + prefix, body)
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(head + body)
    return _is_svg(path)


def pdf_to_svg(pdf_path, svg_path):
    """Converts page 1 of a PDF to SVG, text as outlines (PyMuPDF)."""
    import pymupdf
    doc = pymupdf.open(pdf_path)
    try:
        svg = doc[0].get_svg_image(text_as_path=True)
    finally:
        doc.close()
    with open(svg_path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(svg)
    return svg_finish(svg_path)


def find_inkscape():
    exe = shutil.which('inkscape')
    if exe:
        return exe
    for base in (os.environ.get('ProgramFiles', r'C:\Program Files'),
                 os.environ.get('ProgramFiles(x86)', r'C:\Program Files (x86)')):
        for sub in (r'Inkscape\bin\inkscape.exe', r'Inkscape\inkscape.exe'):
            p = os.path.join(base, sub)
            if os.path.exists(p):
                return p
    return None


def find_chemdraw_progids():
    """Looks up the ChemDraw COM ProgIDs in the Windows registry
    (e.g. ChemDraw.Application, ChemDraw_x64.Application ...)."""
    found = []
    if not sys.platform.startswith('win'):
        return found
    try:
        import winreg
    except ImportError:
        return found
    for hive in (winreg.HKEY_CLASSES_ROOT,):
        try:
            k = winreg.OpenKey(hive, '')
        except OSError:
            continue
        i = 0
        while True:
            try:
                name = winreg.EnumKey(k, i)
            except OSError:
                break
            i += 1
            low = name.lower()
            if low.startswith('chemdraw') and 'application' in low:
                found.append(name)
    def key(n):
        v = re.findall(r'\d+', n)
        return (0 if n.lower() == 'chemdraw.application' else 1, -int(v[-1]) if v else 0)
    return sorted(set(found), key=key)


def progid_server(progid):
    """ProgID -> path of the registered exe/dll (for diagnostics)."""
    try:
        import winreg
        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, progid + r'\CLSID')
        for sub in ('LocalServer32', 'InprocServer32'):
            for view in (0, getattr(winreg, 'KEY_WOW64_32KEY', 0), getattr(winreg, 'KEY_WOW64_64KEY', 0)):
                try:
                    kk = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'CLSID\%s\%s' % (clsid, sub), 0,
                                        winreg.KEY_READ | view)
                    return '%s %s: %s' % (clsid, sub, winreg.QueryValue(kk, ''))
                except OSError:
                    pass
        return clsid + ' (no server path)'
    except Exception as ex:
        return 'unreadable (%s)' % ex


def diagnose():
    import platform
    import struct
    print('Python:', sys.version.split()[0], '%d-bit' % (struct.calcsize('P') * 8), sys.executable)
    print('OS:', platform.platform())
    try:
        import cairo
        print('pycairo: OK', cairo.version, '| cairo lib', cairo.cairo_version_string(),
              '| PDF:', cairo.HAS_PDF_SURFACE, '| EPS:', cairo.HAS_PS_SURFACE,
              '| PNG:', cairo.HAS_PNG_FUNCTIONS, '| SVG:', cairo.HAS_SVG_SURFACE)
    except Exception as ex:
        print('pycairo: ERROR ->', type(ex).__name__, ex)
    try:
        import win32com.client  # noqa
        print('pywin32: OK')
    except Exception as ex:
        print('pywin32: ERROR ->', type(ex).__name__, ex)
    for mod in ('pypdf', 'pypdfium2', 'PIL', 'pymupdf'):
        try:
            __import__(mod)
            print('%s: OK' % mod)
        except Exception as ex:
            print('%s: missing (%s)' % (mod, ex))
    ids = find_chemdraw_progids()
    print('ChemDraw ProgIDs in the registry:', ids or 'NONE')
    for p in ids:
        print('   ', p, '->', progid_server(p))
    if ids:
        try:
            cd = ChemDrawCOM()
            print('ChemDraw COM start: OK (%s)' % cd.progid)
            cd.quit()
        except Exception as ex:
            print('ChemDraw COM start: ERROR ->', ex)
    print('Inkscape:', find_inkscape() or 'not found')


class ChemDrawCOM:
    def __init__(self, progid=None):
        import win32com.client  # pywin32
        last = None
        cands = [progid] if progid else (find_chemdraw_progids() +
                                         ['ChemDraw.Application', 'ChemDraw.Application.23',
                                          'ChemDraw.Application.22', 'ChemDraw.Application.21',
                                          'ChemDraw.Application.20', 'ChemDraw.Application.19'])
        seen = set()
        for pid in cands:
            if pid in seen:
                continue
            seen.add(pid)
            try:
                self.app = win32com.client.Dispatch(pid)
                self.progid = pid
                break
            except Exception as ex:  # noqa
                last = '%s: %s' % (pid, ex)
        else:
            raise RuntimeError('ChemDraw COM is not available (%s)' % last)
        try:
            self.app.Visible = False
        except Exception:
            pass
        self.inkscape = find_inkscape()
        self.errors = []

    def _save(self, src, dst):
        doc = self.app.Documents.Open(os.path.abspath(src))
        try:
            doc.SaveAs(os.path.abspath(dst))
        finally:
            try:
                doc.Close(False)
            except Exception:
                try:
                    doc.Close()
                except Exception:
                    pass

    def to_pdf(self, src_cdxml, dst_pdf):
        self.errors = []
        # 1) save directly as PDF
        if not getattr(self, 'pdf_unsupported', False):
            try:
                if os.path.exists(dst_pdf):
                    os.remove(dst_pdf)
                self._save(src_cdxml, dst_pdf)
                if _is_pdf(dst_pdf):
                    return 'chemdraw-pdf'
                self.errors.append('PDF save: ChemDraw did not write a PDF')
            except Exception as ex:
                self.errors.append('PDF save: %s' % ex)
            if os.path.exists(dst_pdf) and not _is_pdf(dst_pdf):
                os.remove(dst_pdf)
            self.pdf_unsupported = True   # do not try again for the remaining pieces
        # 2) EMF -> PDF with Inkscape
        return 'chemdraw-emf-inkscape' if self._emf_pdf(src_cdxml, dst_pdf) else None

    def _emf_pdf(self, src_cdxml, dst_pdf):
        if not self.inkscape:
            self.errors.append('EMF fallback skipped: Inkscape not found')
            return False
        emf = os.path.splitext(dst_pdf)[0] + '.emf'
        try:
            self._save(src_cdxml, emf)
            if os.path.exists(emf):
                # --export-area-drawing: the frame of ChemDraw's EMF can be smaller
                # than the drawing (e.g. the bottom of brackets is outside), and
                # with the page as export area Inkscape would cut that part off.
                r = subprocess.run([self.inkscape, emf, '--export-type=pdf',
                                    '--export-area-drawing',
                                    '--export-filename=' + dst_pdf],
                                   capture_output=True, text=True)
                os.remove(emf)
                if _is_pdf(dst_pdf):
                    return True
                self.errors.append('Inkscape: %s' % (r.stderr or '').strip()[-300:])
            else:
                self.errors.append('EMF save: no file was created')
        except Exception as ex:
            self.errors.append('EMF save: %s' % ex)
        return False

    def emf_scale(self, root, work_dir):
        """Size of the EMF -> PDF drawings relative to the real size (1.0 = 100 %).

        ChemDraw draws the EMF with the logical resolution of the screen (Windows
        display scaling), but the EMF header holds the physical size of the
        monitor, and Inkscape uses that. E.g. on a 344 mm wide 1920 px display at
        125 % everything comes out at 84.6 %. So a square of known size goes
        through the same steps, and its sides are measured (once per run)."""
        if hasattr(self, '_emf_scale'):
            return self._emf_scale
        self._emf_scale = None
        side = 144.0
        x0, y0 = 100.0, 100.0
        frag = ET.Element('fragment', {'id': '900001'})
        corners = [(x0, y0), (x0 + side, y0), (x0 + side, y0 + side), (x0, y0 + side)]
        for i, (x, y) in enumerate(corners):
            ET.SubElement(frag, 'n', {'id': str(900002 + i), 'p': '%.2f %.2f' % (x, y)})
        for i in range(4):
            ET.SubElement(frag, 'b', {'id': str(900006 + i), 'B': str(900002 + i),
                                      'E': str(900002 + (i + 1) % 4)})
        cdx = os.path.join(work_dir, 'size_check.cdxml')
        pdf = os.path.join(work_dir, 'size_check.pdf')
        write_unit_cdxml(root, Unit('fragment', [frag]), cdx)
        self.errors = []
        if self._emf_pdf(cdx, pdf):
            try:
                w, h = _side_distances(pdf)
                if min(w, h) > 0.2 * side and abs(w - h) < 0.01 * max(w, h):
                    self._emf_scale = (w + h) / 2.0 / side
                else:
                    self.errors.append('unexpected size: %.2f x %.2f pt' % (w, h))
            except Exception as ex:
                self.errors.append('%s: %s' % (type(ex).__name__, ex))
        if self._emf_scale:
            print('Size check: the EMF of ChemDraw is %.1f %% of the real size, correcting it to 100 %%'
                  % (100 * self._emf_scale))
        else:
            print('  ! The size could not be measured, so the PDF / PNG / EPS / SVG files may be smaller\n'
                  '    or larger than the original drawing: %s' % '; '.join(self.errors))
        return self._emf_scale

    def to_eps(self, src_cdxml, dst_eps, pdf_path=None):
        """1) the ChemDraw PDF -> EPS with Inkscape (text as outlines, so the fonts
        are right everywhere), 2) ChemDraw's own EPS, which may replace the fonts."""
        self.errors = []
        if not self.inkscape:
            self.errors.append('PDF->EPS skipped: Inkscape not found')
        elif pdf_path and _is_pdf(pdf_path):
            tmp = os.path.splitext(dst_eps)[0] + '.tmp.svg'
            try:
                if os.path.exists(dst_eps):
                    os.remove(dst_eps)
                try:
                    pdf_to_svg(pdf_path, tmp)     # already outlines: no font is needed any more
                    src = tmp
                except Exception:
                    src = pdf_path
                r = subprocess.run([self.inkscape, src, '--export-type=eps', '--export-area-page',
                                    '--export-text-to-path', '--export-filename=' + dst_eps],
                                   capture_output=True, text=True)
                if _is_eps(dst_eps):
                    try:
                        eps_set_page(dst_eps, *_pdf_size(pdf_path))
                    except ImportError:
                        pass                      # only the margin is missing
                    return 'inkscape'
                self.errors.append('Inkscape (PDF->EPS): %s' % (r.stderr or '').strip()[-300:])
            except Exception as ex:
                self.errors.append('Inkscape (PDF->EPS): %s' % ex)
            finally:
                if os.path.exists(tmp):
                    os.remove(tmp)
        if not getattr(self, 'eps_unsupported', False):
            try:
                if os.path.exists(dst_eps):
                    os.remove(dst_eps)
                self._save(src_cdxml, dst_eps)
                if _is_eps(dst_eps):
                    return 'chemdraw-eps'
                self.errors.append('EPS save: ChemDraw did not write an EPS')
            except Exception as ex:
                self.errors.append('EPS save: %s' % ex)
            if os.path.exists(dst_eps) and not _is_eps(dst_eps):
                os.remove(dst_eps)
            self.eps_unsupported = True   # do not try again for the remaining pieces
        return None

    def to_svg(self, pdf_path, dst_svg):
        """The ChemDraw PDF -> SVG: 1) with PyMuPDF, 2) with Inkscape."""
        self.errors = []
        try:
            if pdf_to_svg(pdf_path, dst_svg):
                return 'mupdf'
            self.errors.append('PyMuPDF (PDF->SVG): no valid SVG was written')
        except ImportError as ex:
            self.errors.append('PyMuPDF not found (pip install -U pymupdf): %s' % ex)
        except Exception as ex:
            self.errors.append('PyMuPDF (PDF->SVG): %s' % ex)
        if os.path.exists(dst_svg):
            os.remove(dst_svg)
        if self.inkscape:
            try:
                r = subprocess.run([self.inkscape, pdf_path, '--export-type=svg', '--export-plain-svg',
                                    '--export-text-to-path', '--export-area-page',
                                    '--export-filename=' + dst_svg],
                                   capture_output=True, text=True)
                if _is_svg(dst_svg) and svg_finish(dst_svg, size_in_pt=False):
                    return 'inkscape'
                self.errors.append('Inkscape (PDF->SVG): %s' % (r.stderr or '').strip()[-300:])
            except Exception as ex:
                self.errors.append('Inkscape (PDF->SVG): %s' % ex)
        else:
            self.errors.append('PDF->SVG fallback skipped: Inkscape not found')
        return None

    def quit(self):
        try:
            self.app.Quit()
        except Exception:
            pass


def _pdf_size(path):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(path)
    try:
        return doc[0].get_size()
    finally:
        doc.close()


def _side_distances(path):
    """Distance (pt) between the left and right, and the top and bottom side of
    the square in a PDF, from centre line to centre line (so the line width does
    not matter)."""
    import pypdfium2 as pdfium
    scale = 8.0
    doc = pdfium.PdfDocument(path)
    try:
        img = doc[0].render(scale=scale).to_pil().convert('L')
    finally:
        doc.close()

    def dist(strip):
        dark = [i for i, v in enumerate(strip.tobytes()) if v < 128]
        runs = [[dark[0], dark[0]]]
        for i in dark[1:]:
            if i == runs[-1][1] + 1:
                runs[-1][1] = i
            else:
                runs.append([i, i])
        return (sum(runs[-1]) - sum(runs[0])) / 2.0 / scale

    w, h = img.size
    return (dist(img.crop((0, h // 2, w, h // 2 + 1))),
            dist(img.crop((w // 2, 0, w // 2 + 1, h))))


def fit_pdf_to_drawing(path, margin_pt=2.0, scale=None):
    """For the PDFs made from EMF: enlarges the drawing to its real size (scale:
    its present size, see ChemDrawCOM.emf_scale) and sets the page to the drawing
    plus the margin on every side. Needs pypdf + pypdfium2."""
    try:
        import pypdfium2 as pdfium
        from pypdf import PdfReader, PdfWriter, Transformation
        from pypdf.generic import RectangleObject
    except ImportError as ex:
        print('  ! size and margin not corrected (pip install pypdf pypdfium2 pillow): %s' % ex)
        return False
    k = 1.0 / scale if scale else 1.0
    res = 8.0
    doc = pdfium.PdfDocument(path)
    W, H = doc[0].get_size()
    img = doc[0].render(scale=res).to_pil().convert('L')
    doc.close()
    bb = img.point(lambda v: 255 if v < 250 else 0).getbbox()
    if not bb:
        return False
    x0, y0, x1, y1 = [v / res for v in bb]
    page = PdfReader(path).pages[0]
    # lower left corner of the drawing (PDF coordinates: y points up)
    left = float(page.mediabox.left) + x0
    low = float(page.mediabox.bottom) + H - y1
    w = PdfWriter()
    page = w.add_page(page)
    page.add_transformation(Transformation((k, 0, 0, k, margin_pt - k * left, margin_pt - k * low)))
    rect = RectangleObject([0, 0, k * (x1 - x0) + 2 * margin_pt, k * (y1 - y0) + 2 * margin_pt])
    page.mediabox = rect
    page.cropbox = rect
    tmp = path + '.tmp'
    with open(tmp, 'wb') as f:
        w.write(f)
    os.replace(tmp, path)
    return True


def crop_pdf_to_ink(path, margin_pt=2.0):
    """Crops a PDF saved by ChemDraw to the actual drawing (in case ChemDraw
    saved a whole page). Needs pypdf + pypdfium2; skipped if they are missing."""
    try:
        import pypdfium2 as pdfium
        from pypdf import PdfReader, PdfWriter
        from pypdf.generic import RectangleObject
    except ImportError:
        return False
    scale = 4.0
    doc = pdfium.PdfDocument(path)
    page = doc[0]
    W, H = page.get_size()
    img = page.render(scale=scale).to_pil().convert('L')
    doc.close()
    inv = img.point(lambda v: 255 if v < 250 else 0)
    bb = inv.getbbox()
    if not bb:
        return False
    x0, y0, x1, y1 = [v / scale for v in bb]
    # PDF coordinates: y points up
    llx, lly = max(0, x0 - margin_pt), max(0, H - y1 - margin_pt)
    urx, ury = min(W, x1 + margin_pt), min(H, H - y0 + margin_pt)
    if (urx - llx) > 0.98 * W and (ury - lly) > 0.98 * H:
        return False
    r = PdfReader(path)
    w = PdfWriter()
    for p in r.pages:
        off_x, off_y = float(p.mediabox.left), float(p.mediabox.bottom)
        rect = RectangleObject([llx + off_x, lly + off_y, urx + off_x, ury + off_y])
        p.mediabox = rect
        p.cropbox = rect
        w.add_page(p)
    tmp = path + '.tmp'
    with open(tmp, 'wb') as f:
        w.write(f)
    os.replace(tmp, path)
    return True


# ----------------------------------------------------------------------------
#  Python (pycairo) renderer
# ----------------------------------------------------------------------------

DEFAULTS = {
    'LineWidth': 1.0, 'BoldWidth': 4.0, 'BondLength': 30.0, 'BondSpacing': 12.0,
    'MarginWidth': 2.0, 'HashSpacing': 2.7, 'LabelFont': None, 'LabelSize': 10.0,
    'LabelFace': 96, 'CaptionFont': None, 'CaptionSize': 12.0, 'CaptionFace': 0,
    'color': 0, 'bgcolor': 1,
}

SUB_SCALE = 0.75
SUB_SHIFT = 0.25
SUP_SHIFT = -0.40


class Doc:
    def __init__(self, root):
        self.root = root
        self.parent = {c: p for p in root.iter() for c in p}
        self.fonts = {}
        for f in root.iter('font'):
            self.fonts[f.get('id')] = f.get('name') or 'Arial'
        self.colors = []
        ct = root.find('colortable')
        if ct is not None:
            for c in ct.findall('color'):
                self.colors.append((fnum(c.get('r'), 0), fnum(c.get('g'), 0), fnum(c.get('b'), 0)))
        self.nodes = {}
        for n in root.iter('n'):
            if n.get('id'):
                self.nodes[n.get('id')] = n

    def setting(self, el, name):
        e = el
        while e is not None:
            v = e.get(name)
            if v is not None:
                return v
            e = self.parent.get(e)
        return DEFAULTS.get(name)

    def fsetting(self, el, name):
        v = self.setting(el, name)
        return fnum(v, DEFAULTS.get(name) if isinstance(DEFAULTS.get(name), (int, float)) else 0.0)

    def color(self, idx):
        try:
            i = int(float(idx))
        except (TypeError, ValueError):
            i = 0
        if i == 0:
            return (0.0, 0.0, 0.0)
        if i == 1:
            return (1.0, 1.0, 1.0)
        if 0 <= i - 2 < len(self.colors):
            return self.colors[i - 2]
        return (0.0, 0.0, 0.0)

    def elem_color(self, el):
        return self.color(self.setting(el, 'color'))

    def font_name(self, fid, fallback_el=None, is_label=True):
        if fid is not None and fid in self.fonts:
            return self.fonts[fid]
        key = 'LabelFont' if is_label else 'CaptionFont'
        if fallback_el is not None:
            v = self.setting(fallback_el, key)
            if v is not None and v in self.fonts:
                return self.fonts[v]
        return 'Arial'


# --- geometry ---

def v_sub(a, b): return (a[0] - b[0], a[1] - b[1])
def v_add(a, b): return (a[0] + b[0], a[1] + b[1])
def v_mul(a, k): return (a[0] * k, a[1] * k)
def v_len(a): return math.hypot(a[0], a[1])
def v_norm(a):
    l = v_len(a)
    return (a[0] / l, a[1] / l) if l > 1e-9 else (0.0, 0.0)
def v_cross(a, b): return a[0] * b[1] - a[1] * b[0]
def v_lerp(a, b, t): return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)
def left_normal(u): return (u[1], -u[0])   # y grows downwards -> left side of the direction of travel


def seg_dist(p, a, b):
    ab = v_sub(b, a)
    l2 = ab[0] ** 2 + ab[1] ** 2
    if l2 < 1e-12:
        return v_len(v_sub(p, a))
    t = max(0.0, min(1.0, ((p[0] - a[0]) * ab[0] + (p[1] - a[1]) * ab[1]) / l2))
    return v_len(v_sub(p, (a[0] + ab[0] * t, a[1] + ab[1] * t)))


class LabelGeom:
    """Outline of an atom label (flattened glyph path), used to clip bonds."""

    def __init__(self, contours, margin):
        self.contours = [c for c in contours if len(c) >= 2]
        self.margin = margin
        xs = [p[0] for c in self.contours for p in c]
        ys = [p[1] for c in self.contours for p in c]
        self.box = (min(xs), min(ys), max(xs), max(ys)) if xs else None

    def inside(self, p):
        c_in = False
        for c in self.contours:
            n = len(c)
            j = n - 1
            for i in range(n):
                (xi, yi), (xj, yj) = c[i], c[j]
                if (yi > p[1]) != (yj > p[1]):
                    x = (xj - xi) * (p[1] - yi) / (yj - yi + 1e-300) + xi
                    if p[0] < x:
                        c_in = not c_in
                j = i
        return c_in

    def blocked(self, p):
        if self.box is None:
            return False
        m = self.margin
        if p[0] < self.box[0] - m or p[0] > self.box[2] + m or p[1] < self.box[1] - m or p[1] > self.box[3] + m:
            return False
        if self.inside(p):
            return True
        for c in self.contours:
            for i in range(len(c)):
                if seg_dist(p, c[i - 1], c[i]) < m:
                    return True
        return False

    def clip(self, a, b):
        """a: end at the atom (label), b: the other end. Returns the new 'a' point:
        where the segment, coming from outside, first hits the label + margin."""
        L = v_len(v_sub(b, a))
        if L < 1e-6 or self.box is None:
            return a
        steps = max(8, int(L / 0.2))
        prev = 1.0
        hit = None
        for k in range(steps, -1, -1):
            t = k / steps
            if self.blocked(v_lerp(a, b, t)):
                hit = t
                break
            prev = t
        if hit is None:
            return a
        lo, hi = hit, prev
        for _ in range(20):
            mid = (lo + hi) / 2
            if self.blocked(v_lerp(a, b, mid)):
                lo = mid
            else:
                hi = mid
        return v_lerp(a, b, hi)


# --- text ---

def _is_sign(c):
    return len(c) == 1 and c in '+-\u2212\u2013'


def expand_chars(doc, t, is_label):
    """List of [(character, (font name, size, face, color index))] from a <t> element."""
    out = []
    def_font = doc.setting(t, 'LabelFont' if is_label else 'CaptionFont')
    def_size = fnum(doc.setting(t, 'LabelSize' if is_label else 'CaptionSize'),
                    10.0 if is_label else 12.0)
    def_face = int(fnum(doc.setting(t, 'LabelFace' if is_label else 'CaptionFace'),
                        96 if is_label else 0))
    def_color = doc.setting(t, 'color')
    runs = t.findall('s')
    if not runs and t.text:
        runs = [None]
    for s in runs:
        if s is None:
            txt, font, size, face, col = t.text, def_font, def_size, def_face, def_color
        else:
            txt = s.text or ''
            font = s.get('font', def_font)
            size = fnum(s.get('size'), def_size)
            face = int(fnum(s.get('face'), def_face))
            col = s.get('color', def_color)
        name = doc.fonts.get(font) if font is not None else None
        if name is None:
            name = doc.font_name(None, t, is_label)
        for ch in txt.replace('\r\n', '\n').replace('\r', '\n'):
            out.append([ch, (name, size, face, col)])
    return out


def apply_formula(chars):
    """ChemDraw 'Formula' style (face 96): numbers subscript, charges superscript."""
    n = len(chars)
    res = []
    for i, (c, st) in enumerate(chars):
        name, size, face, col = st
        eff = face
        if (face & 96) == 96:
            eff = face & ~96
            if c.isdigit():
                j = i
                while j > 0 and chars[j - 1][0].isdigit():
                    j -= 1
                k = i
                while k < n and chars[k][0].isdigit():
                    k += 1
                before = chars[j - 1][0] if j > 0 else ''
                after = chars[k][0] if k < n else ''
                after2 = chars[k + 1][0] if k + 1 < n else ''
                if _is_sign(after) and (after2 == '' or after2 in ' \n)]') and before not in ('', ' ', '\n'):
                    eff |= 64
                elif before and (before.isalpha() or before in ')]}'):
                    eff |= 32
            elif _is_sign(c):
                prev = chars[i - 1][0] if i > 0 else ''
                nxt = chars[i + 1][0] if i + 1 < n else ''
                if prev not in ('', ' ', '\n') and nxt in ('', ' ', '\n', ')', ']'):
                    eff |= 64
            elif c in '\u2022\u00b7':
                if i > 0:
                    eff |= 64
        res.append((c, (name, size, eff, col)))
    return res


def set_font(ctx, name, size, face):
    import cairo
    slant = cairo.FONT_SLANT_ITALIC if face & 2 else cairo.FONT_SLANT_NORMAL
    weight = cairo.FONT_WEIGHT_BOLD if face & 1 else cairo.FONT_WEIGHT_NORMAL
    ctx.select_font_face(name, slant, weight)
    eff = size
    if face & 32 or face & 64:
        eff = size * SUB_SCALE
    ctx.set_font_size(eff)
    return eff


def layout_text(ctx, doc, t, is_label):
    """Returns a list of (x, y, text, font name, size, face, color index)."""
    chars = expand_chars(doc, t, is_label)
    if not chars:
        return []
    # line breaks from LineStarts
    ls = [int(v) for v in nums(t.get('LineStarts'))]
    if ls and '\n' not in ''.join(c for c, _ in chars):
        total = len(chars)
        for idx in sorted(set(ls), reverse=True):
            if 0 < idx < total:
                chars.insert(idx, ['\n', chars[idx - 1][1]])
    chars = apply_formula(chars)
    lines, cur = [], []
    for c, st in chars:
        if c == '\n':
            lines.append(cur)
            cur = []
        else:
            cur.append((c, st))
    lines.append(cur)

    p = nums(t.get('p'))
    bb = nums(t.get('BoundingBox'))
    bb = norm_box(bb) if len(bb) == 4 else None
    if len(p) < 2:
        if bb:
            p = [bb[0], bb[3]]
        else:
            return []
    just = t.get('LabelJustification') if is_label else t.get('Justification')
    just = just or t.get('Justification') or 'Left'
    if just in ('Auto', 'Full', 'Above', 'Below'):
        just = 'Left'

    sizes = [st[1] for c, st in chars] or [10.0]
    max_size = max(sizes)
    lh_attr = t.get('LineHeight')
    if lh_attr and lh_attr not in ('auto', 'variable'):
        lh = fnum(lh_attr, max_size * 1.15)
    else:
        set_font(ctx, chars[0][1][0], max_size, chars[0][1][2] & 3)
        lh = ctx.font_extents()[2] if not is_label else max_size * 1.0

    placed = []
    for li, line in enumerate(lines):
        # runs of identical style
        segs = []
        for c, st in line:
            if segs and segs[-1][1] == st:
                segs[-1][0] += c
            else:
                segs.append([c, st])
        widths = []
        for txt, (name, size, face, col) in segs:
            set_font(ctx, name, size, face)
            widths.append(ctx.text_extents(txt)[4])
        w = sum(widths)
        if just == 'Right':
            x = (bb[2] - w) if bb else p[0] - w
        elif just == 'Center':
            x = ((bb[0] + bb[2]) / 2 - w / 2) if bb else p[0] - w / 2
        else:
            x = p[0]
        y = p[1] + li * lh
        for (txt, (name, size, face, col)), wd in zip(segs, widths):
            dy = 0.0
            if face & 32:
                dy = SUB_SHIFT * size
            elif face & 64:
                dy = SUP_SHIFT * size
            placed.append((x, y + dy, txt, name, size, face, col))
            x += wd
    return placed


def draw_placed_text(ctx, doc, placed):
    for x, y, txt, name, size, face, col in placed:
        eff = set_font(ctx, name, size, face)
        ctx.set_source_rgb(*doc.color(col))
        ctx.move_to(x, y)
        ctx.show_text(txt)
        if face & 4:  # underline
            w = ctx.text_extents(txt)[4]
            ctx.set_line_width(max(0.05 * eff, 0.4))
            ctx.move_to(x, y + 0.12 * eff)
            ctx.line_to(x + w, y + 0.12 * eff)
            ctx.stroke()


def text_contours(ctx, placed):
    import cairo
    ctx.save()
    ctx.new_path()
    for x, y, txt, name, size, face, col in placed:
        set_font(ctx, name, size, face)
        ctx.move_to(x, y)
        ctx.text_path(txt)
    path = ctx.copy_path_flat()
    ctx.new_path()
    ctx.restore()
    contours, cur = [], []
    for kind, pts in path:
        if kind == cairo.PATH_MOVE_TO:
            if cur:
                contours.append(cur)
            cur = [pts]
        elif kind == cairo.PATH_LINE_TO:
            cur.append(pts)
        elif kind == cairo.PATH_CLOSE_PATH:
            if cur:
                contours.append(cur)
            cur = []
    if cur:
        contours.append(cur)
    return contours


# --- arrowhead ---

def draw_arrowhead(ctx, tip, u, L, C, W, kind, atype, lw):
    """tip: tip point, u: unit vector pointing to the tip. kind: Full/HalfLeft/HalfRight."""
    nL = left_normal(u)
    back = v_sub(tip, v_mul(u, L))
    center = v_sub(tip, v_mul(u, C))
    lb = v_add(back, v_mul(nL, W))
    rb = v_sub(back, v_mul(nL, W))
    if atype == 'Angle':
        ctx.set_line_width(lw)
        if kind in ('Full', 'HalfLeft'):
            ctx.move_to(*lb); ctx.line_to(*tip); ctx.stroke()
        if kind in ('Full', 'HalfRight'):
            ctx.move_to(*rb); ctx.line_to(*tip); ctx.stroke()
        return
    ctx.new_path()
    if kind == 'HalfLeft':
        pts = [tip, lb, center]
    elif kind == 'HalfRight':
        pts = [tip, rb, center]
    else:
        pts = [tip, lb, center, rb]
    ctx.move_to(*pts[0])
    for q in pts[1:]:
        ctx.line_to(*q)
    ctx.close_path()
    if atype == 'Hollow':
        ctx.set_line_width(lw)
        ctx.stroke()
    else:
        ctx.fill()


def head_params(doc, el):
    lw = doc.fsetting(el, 'LineWidth')
    hs = fnum(el.get('HeadSize'), 1000.0)
    cs = fnum(el.get('ArrowheadCenterSize'), hs * 0.875)
    ws = fnum(el.get('ArrowheadWidth'), hs * 0.25)
    return hs / 100.0 * lw, cs / 100.0 * lw, ws / 100.0 * lw


# --- the renderer ---

class Renderer:
    def __init__(self, doc):
        self.doc = doc

    # -- fragments --
    def draw_fragment(self, ctx, frag):
        doc = self.doc
        nodes = {}
        labels = {}
        for n in frag.findall('n'):
            nid = n.get('id')
            p = nums(n.get('p'))
            if len(p) < 2:
                continue
            nodes[nid] = (p[0], p[1])
            t = n.find('t')
            if t is not None and n.get('NodeType') not in ('ExternalConnectionPoint',) \
                    and t.get('Visible', 'yes') != 'no':
                placed = layout_text(ctx, doc, t, True)
                if placed:
                    margin = doc.fsetting(n, 'MarginWidth')
                    labels[nid] = (placed, LabelGeom(text_contours(ctx, placed), margin))
        bonds = [b for b in frag.findall('b') if b.get('B') in nodes and b.get('E') in nodes]
        adj = {nid: [] for nid in nodes}
        for b in bonds:
            adj[b.get('B')].append((b.get('E'), b))
            adj[b.get('E')].append((b.get('B'), b))
        for b in bonds:
            self.draw_bond(ctx, b, nodes, labels, adj)
        # unlabeled nodes where >= 2 bonds meet: small dot to fill the corners
        for nid, lst in adj.items():
            if nid not in labels and len(lst) >= 2:
                n = doc.nodes.get(nid)
                lw = doc.fsetting(n if n is not None else frag, 'LineWidth')
                ctx.set_source_rgb(*doc.elem_color(n if n is not None else frag))
                ctx.arc(nodes[nid][0], nodes[nid][1], lw / 2.0, 0, 2 * math.pi)
                ctx.fill()
        for n in frag.findall('n'):
            if n.get('ExternalConnectionType') == 'Wavy' and len(adj.get(n.get('id'), ())) == 1:
                self.draw_attachment_wave(ctx, n, nodes, adj)
        for nid, (placed, geom) in labels.items():
            draw_placed_text(ctx, doc, placed)
        # other fragment-level texts
        for t in frag.findall('t'):
            self.draw_text(ctx, t)
        # graphics stored inside the fragment (e.g. a circled charge symbol)
        for g in frag.findall('graphic'):
            if not g.get('SupersededBy'):
                ctx.save()
                self.draw_graphic(ctx, g)
                ctx.restore()

    def draw_attachment_wave(self, ctx, n, nodes, adj):
        """Wavy line across the end of a bond (attachment point): half circles,
        perpendicular to the bond. Proportions measured on ChemDraw's output."""
        import cairo
        doc = self.doc
        nid = n.get('id')
        P = nodes[nid]
        u = v_norm(v_sub(P, nodes[adj[nid][0][0]]))
        rad = doc.fsetting(n, 'BoldWidth') / 4.0
        if rad <= 0 or u == (0.0, 0.0):
            return
        cnt = max(3, int(round(1.18 * doc.fsetting(n, 'BondLength') / (2 * rad))))
        ctx.save()
        ctx.translate(*P)
        ctx.rotate(math.atan2(u[0], -u[1]))     # x axis: across the bond
        ctx.new_path()
        for i in range(cnt):
            x = (2 * i + 1 - cnt) * rad
            if i % 2:
                ctx.arc(x, 0, rad, math.pi, 2 * math.pi)
            else:
                ctx.arc_negative(x, 0, rad, math.pi, 0)
        ctx.restore()
        ctx.set_source_rgb(*doc.elem_color(n))
        ctx.set_line_width(doc.fsetting(n, 'LineWidth'))
        ctx.set_line_cap(cairo.LINE_CAP_BUTT)
        ctx.stroke()

    def ring_side(self, a, b, nodes, adj):
        """If the bond is in a ring: +1/-1 towards the ring center (relative to left_normal)."""
        from collections import deque
        prev = {a: None}
        dq = deque([a])
        while dq:
            x = dq.popleft()
            for y, bond in adj[x]:
                if (x == a and y == b) or (x == b and y == a):
                    continue
                if y not in prev:
                    prev[y] = x
                    if y == b:
                        dq.clear()
                        break
                    dq.append(y)
        if b not in prev:
            return 0
        path = []
        x = b
        while x is not None:
            path.append(x)
            x = prev[x]
        if len(path) > 8:
            return 0
        cx = sum(nodes[k][0] for k in path) / len(path)
        cy = sum(nodes[k][1] for k in path) / len(path)
        u = v_norm(v_sub(nodes[b], nodes[a]))
        d = (left_normal(u)[0] * (cx - nodes[a][0]) + left_normal(u)[1] * (cy - nodes[a][1]))
        return 1 if d > 0 else -1

    def auto_double_side(self, a, b, nodes, labels, adj):
        rs = self.ring_side(a, b, nodes, adj)
        if rs:
            return rs
        u = v_norm(v_sub(nodes[b], nodes[a]))
        nl = left_normal(u)
        score = 0
        terminal_label = False
        for end, other in ((a, b), (b, a)):
            nb = [y for y, _ in adj[end] if y != other]
            if not nb and end in labels:
                terminal_label = True
            for y in nb:
                d = v_sub(nodes[y], nodes[end])
                score += 1 if (nl[0] * d[0] + nl[1] * d[1]) > 0 else -1
        if terminal_label or score == 0:
            return 0
        return 1 if score > 0 else -1

    def shrink_at(self, end, other, side_vec, nodes, adj, d):
        """Shortening of the inner (offset) line at a node, based on the angle of the neighbouring bond."""
        u = v_norm(v_sub(nodes[other], nodes[end]))
        best = None
        for y, _ in adj[end]:
            if y == other:
                continue
            w = v_norm(v_sub(nodes[y], nodes[end]))
            if (w[0] * side_vec[0] + w[1] * side_vec[1]) <= 0:
                continue
            ang = math.acos(max(-1.0, min(1.0, u[0] * w[0] + u[1] * w[1])))
            if best is None or ang < best:
                best = ang
        if best is None or best < 1e-3:
            return 0.0
        return d / math.tan(best / 2.0)

    def draw_bond(self, ctx, b, nodes, labels, adj):
        doc = self.doc
        a, e = b.get('B'), b.get('E')
        A, E = nodes[a], nodes[e]
        L = v_len(v_sub(E, A))
        if L < 1e-6:
            return
        u = v_norm(v_sub(E, A))
        nl = left_normal(u)
        lw = doc.fsetting(b, 'LineWidth')
        bw = doc.fsetting(b, 'BoldWidth')
        hs = doc.fsetting(b, 'HashSpacing')
        if b.get('BondSpacingAbs'):
            sp = fnum(b.get('BondSpacingAbs'), 0.18 * L)
        else:
            sp = doc.fsetting(b, 'BondSpacing') / 100.0 * doc.fsetting(b, 'BondLength')
        ctx.set_source_rgb(*doc.elem_color(b))
        disp = b.get('Display', 'Solid')
        disp2 = b.get('Display2', 'Solid')
        order = b.get('Order', '1')

        def clipped(P, Q):
            if a in labels:
                P = labels[a][1].clip(P, Q)
            if e in labels:
                Q = labels[e][1].clip(Q, P)
            return P, Q

        if order in ('ionic',):
            return
        if order == 'hydrogen':
            P, Q = clipped(A, E)
            self.line(ctx, P, Q, lw, dash=[lw * 1.0, lw * 2.0])
            return
        if order == 'dative':
            P, Q = clipped(A, E)
            self.line(ctx, P, Q, lw)
            Lh, Ch, Wh = 10 * lw, 8.75 * lw, 2.5 * lw
            draw_arrowhead(ctx, Q, u, Lh, Ch, Wh, 'Full', 'Solid', lw)
            return

        try:
            o = float(order)
        except ValueError:
            o = 1.0

        if o >= 2.5:  # triple
            P, Q = clipped(A, E)
            self.styled_line(ctx, P, Q, disp, lw, bw, hs)
            for s in (1, -1):
                off = v_mul(nl, s * sp)
                P2, Q2 = clipped(v_add(A, off), v_add(E, off))
                self.line(ctx, P2, Q2, lw)
            return

        if o >= 1.5:  # double / aromatic
            pos = b.get('DoublePosition')
            if pos == 'Center':
                side = 0
            elif pos == 'Right':
                side = -1
            elif pos == 'Left':
                side = 1
            else:
                side = self.auto_double_side(a, e, nodes, labels, adj)
            second_style = 'Dash' if (o == 1.5 or disp2 == 'Dash') else disp2
            if side == 0:
                for s, st in ((1, disp), (-1, second_style)):
                    off = v_mul(nl, s * sp / 2.0)
                    P, Q = clipped(v_add(A, off), v_add(E, off))
                    if st == 'Dash':
                        self.line(ctx, P, Q, lw, dash=[hs * 0.9, hs * 0.9])
                    else:
                        self.line(ctx, P, Q, lw)
                return
            # main line + offset inner line
            P, Q = clipped(A, E)
            self.styled_line(ctx, P, Q, disp, lw, bw, hs)
            sv = v_mul(nl, side)
            off = v_mul(sv, sp)
            A2, E2 = v_add(A, off), v_add(E, off)
            if a not in labels:
                A2 = v_add(A2, v_mul(u, self.shrink_at(a, e, sv, nodes, adj, sp)))
            if e not in labels:
                E2 = v_sub(E2, v_mul(u, self.shrink_at(e, a, sv, nodes, adj, sp)))
            P2, Q2 = clipped(A2, E2)
            if v_len(v_sub(Q2, P2)) > 0 and ((Q2[0] - P2[0]) * u[0] + (Q2[1] - P2[1]) * u[1]) > 0:
                if second_style == 'Dash':
                    self.line(ctx, P2, Q2, lw, dash=[hs * 0.9, hs * 0.9])
                else:
                    self.line(ctx, P2, Q2, lw)
            return

        P, Q = clipped(A, E)
        self.styled_line(ctx, P, Q, disp, lw, bw, hs)

    def line(self, ctx, P, Q, lw, dash=None):
        import cairo
        ctx.set_line_width(lw)
        ctx.set_line_cap(cairo.LINE_CAP_BUTT)
        if dash:
            ctx.set_dash(dash)
        ctx.move_to(*P)
        ctx.line_to(*Q)
        ctx.stroke()
        if dash:
            ctx.set_dash([])

    def styled_line(self, ctx, P, Q, disp, lw, bw, hs):
        import cairo
        L = v_len(v_sub(Q, P))
        if L < 1e-6:
            return
        u = v_norm(v_sub(Q, P))
        nl = left_normal(u)
        wide = bw * 1.5 / 2.0  # half-width of the wide end of wedges
        if disp in ('WedgeBegin', 'WedgeEnd', 'HollowWedgeBegin', 'HollowWedgeEnd'):
            narrow, broad = (P, Q) if disp.endswith('Begin') else (Q, P)
            ctx.new_path()
            ctx.move_to(*narrow)
            ctx.line_to(*v_add(broad, v_mul(nl, wide)))
            ctx.line_to(*v_sub(broad, v_mul(nl, wide)))
            ctx.close_path()
            if disp.startswith('Hollow'):
                ctx.set_line_width(lw)
                ctx.set_line_join(cairo.LINE_JOIN_MITER)
                ctx.stroke()
            else:
                ctx.fill()
        elif disp in ('WedgedHashBegin', 'WedgedHashEnd'):
            narrow, broad = (P, Q) if disp.endswith('Begin') else (Q, P)
            du = v_norm(v_sub(broad, narrow))
            ctx.set_line_width(lw)
            ctx.set_line_cap(cairo.LINE_CAP_BUTT)
            k = 0
            while True:
                dist = L - k * hs - lw / 2.0
                if dist < hs * 0.4:
                    break
                c = v_add(narrow, v_mul(du, dist))
                half = wide * dist / L
                ctx.move_to(*v_add(c, v_mul(nl, half)))
                ctx.line_to(*v_sub(c, v_mul(nl, half)))
                ctx.stroke()
                k += 1
        elif disp == 'Hash':
            ctx.set_line_width(lw)
            k = 0
            while True:
                dist = lw / 2.0 + k * hs
                if dist > L - lw / 2.0 + 1e-6:
                    break
                c = v_add(P, v_mul(u, dist))
                ctx.move_to(*v_add(c, v_mul(nl, bw / 2)))
                ctx.line_to(*v_sub(c, v_mul(nl, bw / 2)))
                ctx.stroke()
                k += 1
        elif disp == 'Bold':
            self.line(ctx, P, Q, bw)
        elif disp == 'Dash':
            self.line(ctx, P, Q, lw, dash=[hs * 0.9, hs * 0.9])
        elif disp == 'Dot':
            ctx.set_line_cap(cairo.LINE_CAP_ROUND)
            self.line(ctx, P, Q, lw * 1.5, dash=[0.01, hs])
        elif disp == 'Wavy':
            amp = bw / 2.0
            wl = hs * 2.0
            nseg = max(2, int(round(L / wl * 2)))
            ctx.set_line_width(lw)
            ctx.move_to(*P)
            for i in range(nseg):
                t0, t1 = i / nseg, (i + 1) / nseg
                s = 1 if i % 2 == 0 else -1
                p1 = v_lerp(P, Q, t1)
                c1 = v_add(v_lerp(P, Q, t0 + (t1 - t0) / 3), v_mul(nl, s * amp * 1.33))
                c2 = v_add(v_lerp(P, Q, t0 + 2 * (t1 - t0) / 3), v_mul(nl, s * amp * 1.33))
                ctx.curve_to(c1[0], c1[1], c2[0], c2[1], p1[0], p1[1])
            ctx.stroke()
        else:
            self.line(ctx, P, Q, lw)

    # -- text --
    def draw_text(self, ctx, t):
        if t.get('Visible', 'yes') == 'no':
            return
        placed = layout_text(ctx, self.doc, t, False)
        draw_placed_text(ctx, self.doc, placed)

    # -- arrows --
    def draw_arrow(self, ctx, el):
        doc = self.doc
        lw = doc.fsetting(el, 'LineWidth')
        ctx.set_source_rgb(*doc.elem_color(el))
        head = nums(el.get('Head3D'))[:2]
        tail = nums(el.get('Tail3D'))[:2]
        if len(head) < 2 or len(tail) < 2:
            return
        head, tail = tuple(head), tuple(tail)
        Lh, Ch, Wh = head_params(doc, el)
        hk = el.get('ArrowheadHead')
        tk = el.get('ArrowheadTail')
        atype = el.get('ArrowheadType', 'Solid')
        ang = fnum(el.get('AngularSize'))
        center = nums(el.get('Center3D'))[:2]
        if ang and abs(ang) > 1e-3 and len(center) == 2:
            self._arc_arrow(ctx, el, tuple(center), tail, head, ang, lw, Lh, Ch, Wh, hk, tk, atype)
            return
        u = v_norm(v_sub(head, tail))
        nl = left_normal(u)
        shaft_sp = fnum(el.get('ArrowShaftSpacing'), 0.0)
        bold = (el.get('LineType') == 'Bold')
        slw = doc.fsetting(el, 'BoldWidth') if bold else lw
        if shaft_sp > 0 and hk and tk:
            sp = shaft_sp / 100.0 * lw
            # equilibrium arrow: two parallel shafts
            o1 = v_mul(nl, sp / 2.0)
            h1, t1 = v_add(head, o1), v_add(tail, o1)
            h2, t2 = v_sub(head, o1), v_sub(tail, o1)
            self.line(ctx, t1, v_sub(h1, v_mul(u, Ch if atype != 'Angle' else 0)), slw)
            draw_arrowhead(ctx, h1, u, Lh, Ch, Wh, hk, atype, lw)
            self.line(ctx, v_add(t2, v_mul(u, Ch if atype != 'Angle' else 0)), h2, slw)
            draw_arrowhead(ctx, t2, v_mul(u, -1), Lh, Ch, Wh, tk, atype, lw)
            return
        P, Q = tail, head
        if hk and atype != 'Angle':
            Q = v_sub(head, v_mul(u, Ch * 0.9))
        if tk and atype != 'Angle':
            P = v_add(tail, v_mul(u, Ch * 0.9))
        if el.get('ArrowType') == 'Retrosynthetic' or el.get('ArrowShaftSpacing') and not (hk and tk):
            sp = (shaft_sp / 100.0 * lw) if shaft_sp else Wh
            for s in (1, -1):
                self.line(ctx, v_add(tail, v_mul(nl, s * sp / 2)), v_add(v_sub(head, v_mul(u, Lh * 0.6)), v_mul(nl, s * sp / 2)), lw)
            if hk:
                draw_arrowhead(ctx, head, u, Lh, Lh, Wh * 1.6, 'Full', 'Angle', lw)
            return
        if el.get('LineType') == 'Dashed':
            self.line(ctx, P, Q, slw, dash=[3 * lw, 3 * lw])
        else:
            self.line(ctx, P, Q, slw)
        if hk:
            draw_arrowhead(ctx, head, u, Lh, Ch, Wh, hk, atype, lw)
        if tk:
            draw_arrowhead(ctx, tail, v_mul(u, -1), Lh, Ch, Wh, tk, atype, lw)
        nogo = el.get('NoGo')
        if nogo:
            mid = v_lerp(tail, head, 0.5)
            s = Lh * 0.8
            if nogo == 'Cross':
                for d in (v_add(u, nl), v_sub(u, nl)):
                    d = v_norm(d)
                    self.line(ctx, v_sub(mid, v_mul(d, s)), v_add(mid, v_mul(d, s)), lw)
            else:
                for k in (-1, 1):
                    c = v_add(mid, v_mul(u, k * s * 0.3))
                    self.line(ctx, v_sub(c, v_mul(nl, s)), v_add(c, v_mul(nl, s)), lw)

    def _arc_arrow(self, ctx, el, c, tail, head, ang, lw, Lh, Ch, Wh, hk, tk, atype):
        r = v_len(v_sub(tail, c))
        a1 = math.atan2(tail[1] - c[1], tail[0] - c[0])
        a2 = math.atan2(head[1] - c[1], head[0] - c[0])
        sweep_pos = (a2 - a1) % (2 * math.pi)
        target = math.radians(abs(ang))
        positive = abs(sweep_pos - target) <= abs((2 * math.pi - sweep_pos) - target)
        sgn = 1 if positive else -1
        da_h = (Ch * 0.9 / r) if (hk and atype != 'Angle' and r > 0) else 0
        da_t = (Ch * 0.9 / r) if (tk and atype != 'Angle' and r > 0) else 0
        ctx.set_line_width(lw)
        ctx.new_path()
        if positive:
            ctx.arc(c[0], c[1], r, a1 + da_t, a1 + sweep_pos - da_h)
        else:
            ctx.arc_negative(c[0], c[1], r, a1 - da_t, a1 - (2 * math.pi - sweep_pos) + da_h)
        ctx.stroke()
        # tangent direction at the head (corrected along half of the head length)
        def tangent(a, s):
            return (-math.sin(a) * s, math.cos(a) * s)
        if hk:
            ah = a2 - sgn * (Lh / 2.0 / r if r else 0)
            draw_arrowhead(ctx, head, v_norm(tangent(ah, sgn)), Lh, Ch, Wh, hk, atype, lw)
        if tk:
            at = a1 + sgn * (Lh / 2.0 / r if r else 0)
            draw_arrowhead(ctx, tail, v_norm(tangent(at, -sgn)), Lh, Ch, Wh, tk, atype, lw)

    def draw_curve(self, ctx, el):
        doc = self.doc
        pts = nums(el.get('CurvePoints'))
        P = [(pts[i], pts[i + 1]) for i in range(0, len(pts) - 1, 2)]
        if len(P) < 2:
            return
        lw = doc.fsetting(el, 'LineWidth')
        ctx.set_source_rgb(*doc.elem_color(el))
        ctx.set_line_width(lw)
        ctx.new_path()
        ctx.move_to(*P[0])
        if len(P) >= 4 and (len(P) - 1) % 3 == 0:
            for i in range(1, len(P), 3):
                ctx.curve_to(P[i][0], P[i][1], P[i + 1][0], P[i + 1][1], P[i + 2][0], P[i + 2][1])
        elif len(P) >= 4 and len(P) % 3 == 1:
            for i in range(1, len(P) - 2, 3):
                ctx.curve_to(P[i][0], P[i][1], P[i + 1][0], P[i + 1][1], P[i + 2][0], P[i + 2][1])
        else:
            for q in P[1:]:
                ctx.line_to(*q)
        if el.get('LineType') == 'Dashed':
            ctx.set_dash([3 * lw, 3 * lw])
        ctx.stroke()
        ctx.set_dash([])
        Lh, Ch, Wh = head_params(doc, el)
        atype = el.get('ArrowheadType', 'Solid')
        hk = el.get('ArrowheadHead')
        tk = el.get('ArrowheadTail')
        if hk:
            q = next((x for x in reversed(P[:-1]) if v_len(v_sub(P[-1], x)) > 1e-6), P[0])
            draw_arrowhead(ctx, P[-1], v_norm(v_sub(P[-1], q)), Lh, Ch, Wh, hk, atype, lw)
        if tk:
            q = next((x for x in P[1:] if v_len(v_sub(P[0], x)) > 1e-6), P[-1])
            draw_arrowhead(ctx, P[0], v_norm(v_sub(P[0], q)), Lh, Ch, Wh, tk, atype, lw)

    # -- graphics --
    def draw_graphic(self, ctx, el):
        doc = self.doc
        gt = el.get('GraphicType')
        lw = doc.fsetting(el, 'LineWidth')
        bw = doc.fsetting(el, 'BoldWidth')
        ctx.set_source_rgb(*doc.elem_color(el))
        bb = nums(el.get('BoundingBox'))
        if gt == 'Line':
            if len(bb) < 4:
                return
            head, tail = (bb[0], bb[1]), (bb[2], bb[3])
            at = el.get('ArrowType', 'NoHead')
            if at in (None, 'NoHead', ''):
                dash = [3 * lw, 3 * lw] if el.get('LineType') == 'Dashed' else None
                self.line(ctx, tail, head, bw if el.get('LineType') == 'Bold' else lw, dash)
                return
            Lh, Ch, Wh = head_params(doc, el)
            if at == 'Equilibrium':
                fake = ET.Element('arrow', {'ArrowheadHead': 'HalfLeft', 'ArrowheadTail': 'HalfLeft',
                                            'ArrowShaftSpacing': str(Wh / lw * 100 * 1.6)})
            elif at == 'Resonance':
                fake = ET.Element('arrow', {'ArrowheadHead': 'Full', 'ArrowheadTail': 'Full'})
            elif at == 'HalfHead':
                fake = ET.Element('arrow', {'ArrowheadHead': 'HalfLeft'})
            elif at == 'RetroSynthetic':
                fake = ET.Element('arrow', {'ArrowheadHead': 'Full', 'ArrowType': 'Retrosynthetic'})
            elif at == 'Hollow':
                fake = ET.Element('arrow', {'ArrowheadHead': 'Full', 'ArrowheadType': 'Hollow'})
            else:
                fake = ET.Element('arrow', {'ArrowheadHead': 'Full'})
            fake.set('Head3D', '%f %f 0' % head)
            fake.set('Tail3D', '%f %f 0' % tail)
            for k in ('HeadSize', 'ArrowheadCenterSize', 'ArrowheadWidth', 'LineWidth', 'color'):
                if el.get(k):
                    fake.set(k, el.get(k))
            doc.parent[fake] = el
            self.draw_arrow(ctx, fake)
            return
        if gt == 'Rectangle':
            if len(bb) < 4:
                return
            x0, y0, x1, y1 = norm_box(bb)
            rt = (el.get('RectangleType') or '').split()
            r = fnum(el.get('CornerRadius'), 0.0) if 'RoundEdge' in rt else 0.0
            if 'RoundEdge' in rt and r == 0:
                r = min(x1 - x0, y1 - y0) * 0.1
            def rect_path(dx=0.0, dy=0.0):
                ctx.new_path()
                if r > 0:
                    ctx.arc(x0 + r + dx, y0 + r + dy, r, math.pi, 1.5 * math.pi)
                    ctx.arc(x1 - r + dx, y0 + r + dy, r, 1.5 * math.pi, 2 * math.pi)
                    ctx.arc(x1 - r + dx, y1 - r + dy, r, 0, 0.5 * math.pi)
                    ctx.arc(x0 + r + dx, y1 - r + dy, r, 0.5 * math.pi, math.pi)
                    ctx.close_path()
                else:
                    ctx.rectangle(x0 + dx, y0 + dy, x1 - x0, y1 - y0)
            if 'Shadow' in rt:
                rect_path(2 * lw, 2 * lw); ctx.fill()
            if 'Filled' in rt or 'Shaded' in rt:
                rect_path()
                if 'Shaded' in rt:
                    ctx.save(); ctx.set_source_rgb(0.85, 0.85, 0.85); ctx.fill(); ctx.restore()
                else:
                    ctx.fill()
                if 'Filled' in rt:
                    return
            rect_path()
            if 'Shadow' in rt:
                ctx.save(); ctx.set_source_rgb(1, 1, 1); ctx.fill_preserve(); ctx.restore()
            ctx.set_line_width(bw if 'Bold' in rt else lw)
            if 'Dashed' in rt:
                ctx.set_dash([3 * lw, 3 * lw])
            ctx.stroke()
            ctx.set_dash([])
            return
        if gt == 'Oval':
            c = nums(el.get('Center3D'))[:2]
            ma = nums(el.get('MajorAxisEnd3D'))[:2]
            mi = nums(el.get('MinorAxisEnd3D'))[:2]
            if len(c) < 2 or len(ma) < 2:
                if len(bb) == 4:
                    x0, y0, x1, y1 = norm_box(bb)
                    c, ma, mi = [(x0 + x1) / 2, (y0 + y1) / 2], [x1, (y0 + y1) / 2], [(x0 + x1) / 2, y1]
                else:
                    return
            if len(mi) < 2:
                mi = ma
            ra = v_len(v_sub(ma, c))
            rb = v_len(v_sub(mi, c))
            rot = math.atan2(ma[1] - c[1], ma[0] - c[0])
            ot = (el.get('OvalType') or '').split()
            ctx.save()
            ctx.translate(c[0], c[1])
            ctx.rotate(rot)
            ctx.scale(max(ra, 1e-6), max(rb, 1e-6))
            ctx.new_path()
            ctx.arc(0, 0, 1, 0, 2 * math.pi)
            ctx.restore()
            if 'Filled' in ot:
                ctx.fill()
                return
            if 'Shaded' in ot:
                ctx.save(); ctx.set_source_rgb(0.85, 0.85, 0.85); ctx.fill_preserve(); ctx.restore()
            ctx.set_line_width(bw if 'Bold' in ot else lw)
            if 'Dashed' in ot:
                ctx.set_dash([3 * lw, 3 * lw])
            ctx.stroke()
            ctx.set_dash([])
            return
        if gt == 'Symbol':
            self.draw_symbol(ctx, el, bb, lw)
            return
        if gt == 'Bracket':
            self.draw_bracket(ctx, el, bb, lw)
            return
        # Orbital and others: not supported -> skipped

    def draw_symbol(self, ctx, el, bb, lw):
        if len(bb) < 4:
            return
        x0, y0, x1, y1 = norm_box(bb)
        c = ((x0 + x1) / 2, (y0 + y1) / 2)
        hs = max(x1 - x0, y1 - y0) / 2.0
        if hs < 0.5:
            hs = 2.5
        st = el.get('SymbolType', 'Plus')
        if st in ('CirclePlus', 'CircleMinus'):
            # the first point is the centre, the distance of the second gives the
            # size (proportions measured on ChemDraw's output)
            d = math.hypot(bb[2] - bb[0], bb[3] - bb[1])
            if d >= 0.5:
                c, hs, lw = (bb[0], bb[1]), 0.4725 * d, 0.83 * lw

        def plus(s):
            self.line(ctx, (c[0] - s, c[1]), (c[0] + s, c[1]), lw)
            self.line(ctx, (c[0], c[1] - s), (c[0], c[1] + s), lw)

        def minus(s):
            self.line(ctx, (c[0] - s, c[1]), (c[0] + s, c[1]), lw)

        def circle(rad, fill=False):
            ctx.new_path()
            ctx.arc(c[0], c[1], rad, 0, 2 * math.pi)
            if fill:
                ctx.fill()
            else:
                ctx.set_line_width(lw)
                ctx.stroke()

        if st == 'Plus':
            plus(hs)
        elif st == 'Minus':
            minus(hs)
        elif st == 'CirclePlus':
            circle(hs); plus(hs * 0.56)
        elif st == 'CircleMinus':
            circle(hs); minus(hs * 0.56)
        elif st in ('Radical', 'Electron'):
            circle(max(hs * 0.45, lw), True)
        elif st == 'LonePair':
            vert = (y1 - y0) > (x1 - x0)
            d = hs * 0.6
            r = max(hs * 0.3, lw * 0.8)
            for s in (-1, 1):
                ctx.new_path()
                if vert:
                    ctx.arc(c[0], c[1] + s * d, r, 0, 2 * math.pi)
                else:
                    ctx.arc(c[0] + s * d, c[1], r, 0, 2 * math.pi)
                ctx.fill()
        elif st in ('RadicalCation', 'RadicalAnion'):
            ctx.new_path(); ctx.arc(c[0] - hs * 0.9, c[1], max(hs * 0.3, lw), 0, 2 * math.pi); ctx.fill()
            c = (c[0] + hs * 0.4, c[1])
            if st == 'RadicalCation':
                plus(hs * 0.6)
            else:
                minus(hs * 0.6)
        else:
            plus(hs)

    def draw_bracket(self, ctx, el, bb, lw):
        import cairo
        if len(bb) < 4:
            return
        bt = el.get('BracketType', 'SquarePair')
        lip_pct = fnum(el.get('BracketLipPct'), 0.0)
        ctx.set_line_width(lw)
        ctx.set_line_join(cairo.LINE_JOIN_MITER)

        def one(p0, p1, kind):
            L = v_len(v_sub(p1, p0))
            if L < 1e-6:
                return
            u = v_norm(v_sub(p1, p0))
            n = left_normal(u)
            lip = (lip_pct / 100.0 * L) if lip_pct else max(0.1 * L, 2.0)
            ctx.new_path()
            if kind == 'Square':
                ctx.move_to(*v_add(p0, v_mul(n, lip)))
                ctx.line_to(*p0)
                ctx.line_to(*p1)
                ctx.line_to(*v_add(p1, v_mul(n, lip)))
            elif kind == 'Round':
                bulge = v_mul(n, -lip * 1.2)
                c1 = v_add(v_lerp(p0, p1, 0.25), bulge)
                c2 = v_add(v_lerp(p0, p1, 0.75), bulge)
                ctx.move_to(*v_add(p0, v_mul(n, lip * 0.3)))
                ctx.curve_to(c1[0], c1[1], c2[0], c2[1], *v_add(p1, v_mul(n, lip * 0.3)))
            else:  # Curly
                m = v_lerp(p0, p1, 0.5)
                tip = v_add(m, v_mul(n, -lip))
                q0 = v_add(p0, v_mul(n, lip * 0.6))
                q1 = v_add(p1, v_mul(n, lip * 0.6))
                ctx.move_to(*q0)
                ctx.curve_to(*p0, *v_lerp(p0, m, 0.6), *v_lerp(v_lerp(p0, m, 0.95), tip, 0.0))
                ctx.line_to(*tip)
                ctx.move_to(*tip)
                ctx.curve_to(*v_lerp(m, p1, 0.05), *v_lerp(m, p1, 0.4), *p1)
                ctx.line_to(*q1)
            ctx.stroke()

        if bt.endswith('Pair'):
            x0, y0, x1, y1 = norm_box(bb)
            kind = bt[:-4]
            one((x0, y0), (x0, y1), kind)   # left bracket: lips point right
            one((x1, y1), (x1, y0), kind)   # right bracket: lips point left
        else:
            # single bracket: ChemDraw stores it so that the lips point to the
            # right of the start->end direction -> draw it end->start
            one((bb[2], bb[3]), (bb[0], bb[1]), bt)

    # -- entry point --
    def gather(self, el, out):
        tag = el.tag
        if tag == 'fragment':
            out.append(('fragment', el))
        elif tag in ('group', 'altgroup', 'page'):
            for c in el:
                self.gather(c, out)
        elif tag == 't':
            out.append(('text', el))
        elif tag == 'graphic':
            if not el.get('SupersededBy'):
                out.append(('graphic', el))
        elif tag == 'arrow':
            out.append(('arrow', el))
        elif tag == 'curve':
            out.append(('curve', el))

    def draw_unit(self, ctx, unit):
        items = []
        for e in unit.elems:
            self.gather(e, items)
        zs = [fnum(e.get('Z')) for _, e in items]
        if items and all(z is not None for z in zs):
            items = [it for _, it in sorted(zip(zs, items), key=lambda x: x[0])]
        for kind, e in items:
            ctx.save()
            if kind == 'fragment':
                self.draw_fragment(ctx, e)
            elif kind == 'text':
                self.draw_text(ctx, e)
            elif kind == 'graphic':
                self.draw_graphic(ctx, e)
            elif kind == 'arrow':
                self.draw_arrow(ctx, e)
            elif kind == 'curve':
                self.draw_curve(ctx, e)
            ctx.restore()


def record_unit_python(doc, unit):
    """Draws the unit once onto a (vector) recording surface. Returns
    (surface, ink extents) or None if nothing was drawn."""
    import cairo
    rec = cairo.RecordingSurface(cairo.CONTENT_COLOR_ALPHA, None)
    ctx = cairo.Context(rec)
    Renderer(doc).draw_unit(ctx, unit)
    x, y, w, h = rec.ink_extents()
    if w <= 0 or h <= 0:
        return None
    return rec, (x, y, w, h)


def write_python(recorded, out_path, fmt, margin=2.0, title=None):
    """Writes a recorded unit as pdf / png (PNG_DPI, transparent) / eps / svg."""
    import cairo
    rec, (x, y, w, h) = recorded
    W, H = w + 2 * margin, h + 2 * margin
    if fmt == 'png':
        s = PNG_DPI / 72.0
        img = cairo.ImageSurface(cairo.FORMAT_ARGB32,
                                 max(1, int(math.ceil(W * s))), max(1, int(math.ceil(H * s))))
        c2 = cairo.Context(img)          # a new ARGB32 surface is fully transparent
        c2.scale(s, s)
        c2.set_source_surface(rec, -x + margin, -y + margin)
        c2.paint()
        img.flush()
        img.write_to_png(out_path)
        img.finish()
        png_set_dpi(out_path, PNG_DPI)
        return _is_png(out_path)
    if fmt == 'svg':
        surf = cairo.SVGSurface(out_path, W, H)
    elif fmt == 'eps':
        surf = cairo.PSSurface(out_path, W, H)
        surf.set_eps(True)
        try:
            surf.dsc_comment('%%Creator: cdxml_to_pdfs.py')
        except Exception:
            pass
    else:
        surf = cairo.PDFSurface(out_path, W, H)
        try:
            if title:
                surf.set_metadata(cairo.PDF_METADATA_TITLE, title)
            surf.set_metadata(cairo.PDF_METADATA_CREATOR, 'cdxml_to_pdfs.py')
        except Exception:
            pass
    c2 = cairo.Context(surf)
    c2.set_source_surface(rec, -x + margin, -y + margin)
    c2.paint()
    surf.finish()
    if fmt == 'svg':
        return svg_finish(out_path)
    if fmt == 'eps':
        eps_set_page(out_path, W, H)
    return True


# ----------------------------------------------------------------------------
#  Main program
# ----------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(
        description='ChemDraw CDXML -> one PDF / PNG / EPS / SVG file per structure / group')
    ap.add_argument('input', nargs='?', help='input .cdxml file')
    ap.add_argument('--diag', action='store_true', help='check the environment (pycairo, ChemDraw COM, ...)')
    ap.add_argument('--progid', help='ChemDraw COM ProgID to use (see --diag)')
    ap.add_argument('-f', '--format', choices=['pdf', 'png', 'eps', 'svg', 'all'], default='pdf',
                    help='output format: pdf (default), png (%d dpi, transparent background), '
                         'eps, svg, or all four. Every format goes into its own '
                         '<file name>_<format> folder' % PNG_DPI)
    ap.add_argument('-o', '--outdir',
                    help='folder in which the <file name>_pdf / _png / _eps / _svg folders are created '
                         '(default: the folder of the input file)')
    ap.add_argument('--backend', choices=['auto', 'chemdraw', 'python'], default='auto',
                    help='auto: ChemDraw if available, otherwise python (default)')
    ap.add_argument('--include-loose', action='store_true',
                    help='also export ungrouped free-standing texts/arrows/graphics as separate files')
    ap.add_argument('--no-attach', action='store_true',
                    help='do NOT attach charge symbols/brackets to the structure automatically')
    ap.add_argument('--keep-cdxml', action='store_true',
                    help='also keep the per-piece .cdxml files (in <file name>_cdxml)')
    ap.add_argument('--margin', type=float, default=2.0, help='margin around the drawing in points (default 2)')
    ap.add_argument('--no-crop', action='store_true', help='do not crop the PDFs saved by ChemDraw')
    args = ap.parse_args(argv)
    if args.diag:
        diagnose()
        return
    if not args.input:
        ap.error('please give the .cdxml file')

    src = os.path.abspath(args.input)
    if not os.path.exists(src):
        raise SystemExit('File not found: %s' % src)
    stem = safe_name(os.path.splitext(os.path.basename(src))[0])
    base = os.path.abspath(args.outdir or os.path.dirname(src))
    formats = list(FORMATS) if args.format == 'all' else [args.format]
    outdirs = {fmt: os.path.join(base, '%s_%s' % (stem, fmt)) for fmt in formats}
    for d in outdirs.values():
        os.makedirs(d, exist_ok=True)

    root = load_cdxml(src)
    units, skipped = collect_units(root, include_loose=args.include_loose, attach=not args.no_attach)
    if not units:
        raise SystemExit('No structure / group found in the file.')
    print('%d object(s) found (%s)' % (len(units), ', '.join(
        '%s: %d' % (k, sum(1 for u in units if u.label() == k)) for k in sorted({u.label() for u in units}))))
    if skipped:
        print('%d free-standing (ungrouped) text/arrow/graphic object(s) skipped (use --include-loose to export them)'
              % len(skipped))
    print('Format(s): %s%s' % (', '.join(formats),
                               ('  (PNG: %d dpi, transparent background)' % PNG_DPI) if 'png' in formats else ''))

    backend = args.backend
    cd = None
    if backend in ('auto', 'chemdraw'):
        if sys.platform.startswith('win'):
            try:
                cd = ChemDrawCOM(args.progid)
                print('ChemDraw COM: %s' % cd.progid)
            except Exception as ex:
                if backend == 'chemdraw':
                    raise SystemExit('Cannot start ChemDraw via COM: %s\n'
                                     '(pip install pywin32, and ChemDraw must be installed)' % ex)
                print('ChemDraw not available (%s) -> python renderer' % ex)
        elif backend == 'chemdraw':
            raise SystemExit('The chemdraw backend only works on Windows.')

    doc = None
    work_dir = tempfile.mkdtemp(prefix='cdxml_split_')   # intermediate files
    cdxml_dir = os.path.join(base, stem + '_cdxml') if args.keep_cdxml else work_dir
    os.makedirs(cdxml_dir, exist_ok=True)
    width = max(3, len(str(len(units))))
    ok = {fmt: 0 for fmt in formats}
    try:
        for i, u in enumerate(units, 1):
            name = '%s_%0*d_%s' % (stem, width, i, u.label())
            paths = {fmt: os.path.join(outdirs[fmt], name + '.' + fmt) for fmt in formats}
            cdx_path = os.path.join(cdxml_dir, name + '.cdxml')
            write_unit_cdxml(root, u, cdx_path)
            done = {}   # format -> how it was made

            # 1) ChemDraw: PDF first (also the source of the PNG, the SVG and the EPS)
            if cd is not None:
                pdf_path = paths.get('pdf') or os.path.join(work_dir, name + '.pdf')

                def make_pdf():
                    h = cd.to_pdf(cdx_path, pdf_path)
                    if h == 'chemdraw-emf-inkscape':
                        fit_pdf_to_drawing(pdf_path, args.margin, cd.emf_scale(root, work_dir))
                    elif h and not args.no_crop:
                        crop_pdf_to_ink(pdf_path, args.margin)
                    if h is None:
                        print('  ! %s: ChemDraw could not save it as PDF:\n      %s'
                              % (name, '\n      '.join(cd.errors)))
                    return h

                how = make_pdf()
                if how and 'pdf' in formats:
                    done['pdf'] = how
                if how and 'png' in formats:
                    try:
                        if pdf_to_png(pdf_path, paths['png']):
                            done['png'] = how + '+pdfium'
                    except Exception as ex:
                        print('  ! %s: PDF -> PNG failed (pip install pypdfium2 pillow): %s'
                              % (name, ex))
                if how and 'svg' in formats:
                    sh = cd.to_svg(pdf_path, paths['svg'])
                    if sh:
                        done['svg'] = how + '+' + sh
                    else:
                        print('  ! %s: PDF -> SVG failed:\n      %s'
                              % (name, '\n      '.join(cd.errors)))
                if 'eps' in formats:
                    eh = cd.to_eps(cdx_path, paths['eps'], pdf_path if how else None)
                    if eh == 'chemdraw-eps':
                        done['eps'] = eh
                        print('  ! %s: this EPS was saved by ChemDraw itself, check its fonts '
                              '(e.g. Roboto -> Times):\n      %s' % (name, '\n      '.join(cd.errors)))
                    elif eh:
                        done['eps'] = how + '+' + eh
                    else:
                        print('  ! %s: ChemDraw could not save it as EPS:\n      %s'
                              % (name, '\n      '.join(cd.errors)))

            # 2) python renderer for everything ChemDraw did not make
            missing = [fmt for fmt in formats if fmt not in done]
            if missing and backend != 'chemdraw':
                if doc is None:
                    try:
                        import cairo  # noqa
                    except Exception as ex:
                        raise SystemExit(
                            'pycairo cannot be loaded: %s: %s\n'
                            'Fix (Anaconda Prompt), one of:\n'
                            '  pip install --force-reinstall --no-cache-dir pycairo\n'
                            '  conda install -c conda-forge pycairo cairo'
                            % (type(ex).__name__, ex))
                    doc = Doc(root)
                recorded = record_unit_python(doc, u)
                if recorded is not None:
                    for fmt in missing:
                        if write_python(recorded, paths[fmt], fmt, margin=args.margin, title=name):
                            done[fmt] = 'python'

            if not done:
                print('  ! %s: empty, skipped' % name)
            for fmt in formats:
                if fmt in done:
                    ok[fmt] += 1
                    print('  %s/%s.%s  [%s]' % (os.path.basename(outdirs[fmt]), name, fmt, done[fmt]))
                elif done:
                    print('  ! %s.%s: not made' % (name, fmt))
    finally:
        if cd is not None:
            cd.quit()
        shutil.rmtree(work_dir, ignore_errors=True)
    print('Done:')
    for fmt in formats:
        print('  %d %s file(s) -> %s' % (ok[fmt], fmt.upper(), outdirs[fmt]))


if __name__ == '__main__':
    main()
