#! python3
# -*- coding: utf-8 -*-
"""
Image To Drafting View  v4.0
----------------------------
Accepts images (JPG/PNG/BMP) OR PDF files.

Pipeline
  1. Load source  : image → BMP  |  PDF page → BMP (via Ghostscript)
  2. Preprocess   : threshold → thinning (Centerline) or erosion (Outline),
                   in pure Python: GUI/ImageVectorizer.py
  3. Potrace      : Outline only, 1-bit PBM → SVG
  4. Parse SVG    : cursor-based parser — correctly handles implicit command
                   repetition without double-counting number tokens
  5. Coord map    : SVG (top-left / Y-down) → Revit (bottom-left / Y-up)
  6. Dedup        : merge near-duplicate pairs (residual double outlines)
  7. Create Revit detail lines on a new Drafting View

PDF support (v4.0)
  - Requires Ghostscript installed (https://www.ghostscript.com/)
  - Auto-detected from common Windows install paths and PATH
  - Preview rendered at 72 dpi; final export at 150 dpi

Author: Tran Tien Thanh
"""

__title__   = "Image To Drafting"
__author__  = "Tran Tien Thanh"
__version__ = "4.0.0"

import os
import sys
# ─── CPython 3 & lib bootstrap ────────────────────────────────────────────────
# CPython engine paths are injected by lib/_cpython_bootstrap.py below;
# it discovers the engine whatever the pyRevit clone is called.

_cur = os.path.dirname(os.path.abspath(__file__))
while _cur and not os.path.exists(os.path.join(_cur, 'lib')):
    _parent = os.path.dirname(_cur)
    if _parent == _cur:
        break
    _cur = _parent
_lib_dir = os.path.join(_cur, 'lib')
if os.path.exists(_lib_dir) and _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

try:
    import _cpython_bootstrap
    _cpython_bootstrap.init_cpython_paths()
except Exception:
    pass
# ──────────────────────────────────────────────────────────────────────────────

import re
import glob as _glob
import tempfile
import time
import subprocess
import xml.etree.ElementTree as ET

import clr
clr.AddReference('PresentationCore')
clr.AddReference('PresentationFramework')
clr.AddReference('WindowsBase')
clr.AddReference('System')
clr.AddReference('System.Drawing')

from System.Windows import Clipboard, WindowState, Visibility
from System.Windows.Media.Imaging import BitmapImage, BmpBitmapEncoder, BitmapFrame
from System.IO import FileStream, FileMode
from System import Uri
import Microsoft.Win32

from pyrevit import revit, DB
from GUI.WPF_Base import T3WPFWindow
from core.extension_paths import bundle_path
# Put the extension's lib/ on sys.path so GUI.ProgressPauseMixin imports
# (mirror main()'s "walk up to T3Lab.extension" logic).
_ext_dir = os.path.dirname(__file__)
while _ext_dir and not _ext_dir.endswith('T3Lab.extension'):
    _parent = os.path.dirname(_ext_dir)
    if _parent == _ext_dir:
        break
    _ext_dir = _parent
_lib_dir = os.path.join(_ext_dir, 'lib')
if _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

from GUI import ImageVectorizer
from GUI.ProgressPauseMixin import ProgressPauseMixin
from GUI.T3Dialog import show_error, show_info, show_warning
from Intelligence.knowledge.pdf_text import page_count as pdf_page_count
from Services.workset_naming import INVALID_NAME_CHARS
from Snippets._compat import committed, disposing
# Output width = model coordinates of the detail lines (the drafting view's
# scale is not applied), so it is a project-unit length.
from Snippets._units import project_length_unit

DEFAULT_WIDTH_MM = 300.0

# `revit.doc` / `revit.uidoc` RAISE AttributeError (not return None) when no
# UIDocument is active. At module scope that kills the import outright, so the
# tool dies before it can explain itself. Resolve defensively and let the entry
# point report the real problem.
try:
    doc = revit.doc
except Exception:
    doc = None


# ══════════════════════════════════════════════════════════════════════════════
# PDF HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def find_ghostscript():
    """
    Locate gswin64c.exe / gswin32c.exe on Windows.
    Checks common Program Files install paths, then falls back to PATH.
    Returns full path string, or None if not found.
    """
    patterns = [
        r"C:\Program Files\gs\gs*\bin\gswin64c.exe",
        r"C:\Program Files (x86)\gs\gs*\bin\gswin64c.exe",
        r"C:\Program Files\gs\gs*\bin\gswin32c.exe",
        r"C:\Program Files (x86)\gs\gs*\bin\gswin32c.exe",
    ]
    for pat in patterns:
        matches = _glob.glob(pat)
        if matches:
            return sorted(matches)[-1]   # newest version last alphabetically

    # Try bare executable name (must be in PATH)
    for exe in ('gswin64c', 'gswin32c', 'gs'):
        try:
            proc = subprocess.Popen(
                [exe, '--version'],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, shell=False
            )
            proc.communicate()
            if proc.returncode == 0:
                return exe
        except Exception:
            pass
    return None


def pdf_to_bmp(pdf_path, page_num, dpi=150, gs_path=None):
    """
    Convert one PDF page to a grayscale BMP using Ghostscript.
    Returns (bmp_path, None) on success, (None, error_msg) on failure.
    """
    out_path = os.path.join(
        tempfile.gettempdir(),
        "t3lab_pdf_{}_p{}.bmp".format(int(time.time() * 1000), page_num)
    )
    cmd = [
        gs_path,
        '-dBATCH', '-dNOPAUSE', '-dQUIET',
        '-sDEVICE=bmpgray',
        '-r{}'.format(dpi),
        '-dFirstPage={}'.format(page_num),
        '-dLastPage={}'.format(page_num),
        '-sOutputFile={}'.format(out_path),
        pdf_path,
    ]
    try:
        subprocess.call(cmd, shell=False)
    except Exception as exc:
        return None, "Ghostscript call failed: {}".format(exc)
    if not os.path.exists(out_path):
        return None, "Ghostscript produced no output."
    return out_path, None


# ══════════════════════════════════════════════════════════════════════════════
# SVG PATH PARSER  (cursor-based — no double-counting)
# ══════════════════════════════════════════════════════════════════════════════

_TOK_RE = re.compile(
    r'([MmLlHhVvCcSsQqTtZz])'
    r'|(-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)'
)

_CMD_ARGC = {
    'M':2,'m':2,'L':2,'l':2,'H':1,'h':1,'V':1,'v':1,
    'C':6,'c':6,'S':4,'s':4,'Q':4,'q':4,'T':2,'t':2,
    'Z':0,'z':0,
}


def _cubic(p0, p1, p2, p3, t):
    mt = 1.0 - t
    return (mt**3*p0[0]+3*mt**2*t*p1[0]+3*mt*t**2*p2[0]+t**3*p3[0],
            mt**3*p0[1]+3*mt**2*t*p1[1]+3*mt*t**2*p2[1]+t**3*p3[1])


def _tess(p0, p1, p2, p3, steps=8):
    return [_cubic(p0, p1, p2, p3, k / float(steps)) for k in range(steps + 1)]


def parse_svg_path(d):
    """
    Cursor-based SVG path parser.

    State: pos[0] walks through all tokens (cmd + num) in order.
    When a command is seen, pos advances past the command character and then
    take(n) reads exactly n subsequent number tokens — no separate array,
    no double-counting.
    """
    tokens = []
    for m in _TOK_RE.finditer(d):
        if m.group(1):
            tokens.append(('cmd', m.group(1)))
        else:
            tokens.append(('num', float(m.group(2))))

    pos = [0]          # mutable cursor (IronPython 2.7 has no nonlocal)
    n   = len(tokens)

    def peek_type():
        return tokens[pos[0]][0] if pos[0] < n else None

    def take(count):
        """Consume exactly `count` number tokens; return list or None."""
        end = pos[0] + count
        if end > n:
            return None
        vals = []
        for k in range(pos[0], end):
            if tokens[k][0] != 'num':
                return None
            vals.append(tokens[k][1])
        pos[0] = end
        return vals

    polylines = []
    current   = []
    cx = cy   = 0.0
    sx = sy   = 0.0
    lx1 = ly1 = None
    cmd       = None

    while pos[0] < n:
        t_type, t_val = tokens[pos[0]]

        # ── consume command character ────────────────────────────────────────
        if t_type == 'cmd':
            cmd = t_val
            pos[0] += 1

        # ── implicit lineto after moveto ─────────────────────────────────────
        elif cmd == 'M':
            cmd = 'L'
        elif cmd == 'm':
            cmd = 'l'

        # ── no pending command → skip stray number ───────────────────────────
        if cmd is None:
            pos[0] += 1
            continue

        # ── close path (no arguments) ────────────────────────────────────────
        if cmd in ('Z', 'z'):
            if current:
                current.append((sx, sy))
            if len(current) >= 2:
                polylines.append(list(current))
            current = [(sx, sy)]
            cx, cy  = sx, sy
            lx1 = ly1 = None
            cmd = None
            continue

        # ── stop if no numbers available ─────────────────────────────────────
        if peek_type() != 'num':
            cmd = None
            continue

        argc = _CMD_ARGC.get(cmd, 0)
        v    = take(argc)
        if v is None:
            cmd = None
            continue

        ABS = cmd.isupper()

        # ── dispatch ─────────────────────────────────────────────────────────
        if cmd in ('M', 'm'):
            cx2 = v[0] if ABS else cx + v[0]
            cy2 = v[1] if ABS else cy + v[1]
            if current:
                if len(current) >= 2:
                    polylines.append(list(current))
                current = []
            cx, cy = cx2, cy2
            sx, sy = cx, cy
            current.append((cx, cy))
            lx1 = ly1 = None
            cmd = 'L' if ABS else 'l'

        elif cmd in ('L', 'l'):
            cx = v[0] if ABS else cx + v[0]
            cy = v[1] if ABS else cy + v[1]
            current.append((cx, cy))
            lx1 = ly1 = None

        elif cmd in ('H', 'h'):
            cx = v[0] if ABS else cx + v[0]
            current.append((cx, cy)); lx1 = ly1 = None

        elif cmd in ('V', 'v'):
            cy = v[0] if ABS else cy + v[0]
            current.append((cx, cy)); lx1 = ly1 = None

        elif cmd in ('C', 'c'):
            x1, y1, x2, y2, x, y = v
            if not ABS: x1+=cx; y1+=cy; x2+=cx; y2+=cy; x+=cx; y+=cy
            pts = _tess((cx,cy),(x1,y1),(x2,y2),(x,y))
            current.extend(pts[1:])
            lx1, ly1 = x2, y2; cx, cy = x, y

        elif cmd in ('S', 's'):
            x2, y2, x, y = v
            if not ABS: x2+=cx; y2+=cy; x+=cx; y+=cy
            rx1 = 2*cx - lx1 if lx1 is not None else cx
            ry1 = 2*cy - ly1 if ly1 is not None else cy
            pts = _tess((cx,cy),(rx1,ry1),(x2,y2),(x,y))
            current.extend(pts[1:]); lx1,ly1=x2,y2; cx,cy=x,y

        elif cmd in ('Q', 'q'):
            x1, y1, x, y = v
            if not ABS: x1+=cx; y1+=cy; x+=cx; y+=cy
            cp1 = (cx+2*(x1-cx)/3., cy+2*(y1-cy)/3.)
            cp2 = (x +2*(x1-x )/3., y +2*(y1-y )/3.)
            pts = _tess((cx,cy),cp1,cp2,(x,y))
            current.extend(pts[1:]); lx1,ly1=x1,y1; cx,cy=x,y

        elif cmd in ('T', 't'):
            x, y = v
            if not ABS: x+=cx; y+=cy
            rx1 = 2*cx - lx1 if lx1 is not None else cx
            ry1 = 2*cy - ly1 if ly1 is not None else cy
            cp1 = (cx+2*(rx1-cx)/3., cy+2*(ry1-cy)/3.)
            cp2 = (x +2*(rx1-x )/3., y +2*(ry1-y )/3.)
            pts = _tess((cx,cy),cp1,cp2,(x,y))
            current.extend(pts[1:]); lx1,ly1=rx1,ry1; cx,cy=x,y

    if len(current) >= 2:
        polylines.append(current)
    return polylines


# ══════════════════════════════════════════════════════════════════════════════
# SVG FILE → REVIT SEGMENTS
# ══════════════════════════════════════════════════════════════════════════════

_TRANSFORM_RE = re.compile(r'(translate|scale)\s*\(([^)]*)\)')


def _svg_paths(elem, matrix=(1.0, 1.0, 0.0, 0.0)):
    """(path data, (sx, sy, tx, ty)) of every path below `elem`.

    Potrace writes its coordinates ten times too large with Y up, and a group
    transform that puts them back: "translate(0,H) scale(0.1,-0.1)".
    """
    sx, sy, tx, ty = matrix
    for kind, args in _TRANSFORM_RE.findall(elem.get('transform') or ''):
        v = [float(a) for a in re.split(r'[\s,]+', args.strip()) if a]
        if kind == 'translate':
            tx, ty = tx + sx * v[0], ty + sy * (v[1] if len(v) > 1 else 0.0)
        else:
            sx, sy = sx * v[0], sy * v[-1]
    if elem.tag.split('}')[-1] == 'path' and (elem.get('d') or '').strip():
        yield elem.get('d').strip(), (sx, sy, tx, ty)
    for child in elem:
        for found in _svg_paths(child, (sx, sy, tx, ty)):
            yield found


def svg_to_revit_segments(svg_path, target_width_mm, line_thickness_px, tol):
    """
    Parse potrace SVG → list of (DB.XYZ, DB.XYZ) in Revit feet.

    Coordinate mapping
      SVG  : origin top-left,    Y ↓
      Revit: origin bottom-left, Y ↑
        x_r = x_svg  * scale
        y_r = (svg_h - y_svg) * scale
    """
    try:
        tree = ET.parse(svg_path)
    except Exception as exc:
        return [], str(exc)

    root = tree.getroot()

    # ── canvas dimensions ─────────────────────────────────────────────────────
    svg_w = svg_h = 0.0
    vb = root.get('viewBox', '')
    if vb:
        parts = vb.split()
        if len(parts) == 4:
            try: svg_w, svg_h = float(parts[2]), float(parts[3])
            except: pass
    if not svg_w:
        svg_w = float(re.sub(r'[^\d.]','', root.get('width','100')) or '100')
    if not svg_h:
        svg_h = float(re.sub(r'[^\d.]','', root.get('height','100')) or '100')
    svg_w = max(svg_w, 1.0)
    svg_h = max(svg_h, 1.0)

    scale = (target_width_mm / (25.4 * 12.0)) / svg_w   # SVG px → Revit ft

    # ── parse all paths ───────────────────────────────────────────────────────
    raw_segs = []
    for d, (sx, sy, tx, ty) in _svg_paths(root):
        try:
            polys = parse_svg_path(d)
        except Exception:
            continue
        for poly in polys:
            raw_segs.extend(ImageVectorizer.chain_segments(
                [(x * sx + tx, y * sy + ty) for x, y in poly], tol / scale))

    if not raw_segs:
        return [], None

    # ── dedup double-outline pairs ────────────────────────────────────────────
    deduped = ImageVectorizer.dedup_segments(raw_segs, merge_px=max(2, line_thickness_px))

    # ── convert to Revit XYZ ─────────────────────────────────────────────────
    result = []
    for (x1,y1),(x2,y2) in deduped:
        p1 = DB.XYZ(x1*scale, (svg_h-y1)*scale, 0.0)
        p2 = DB.XYZ(x2*scale, (svg_h-y2)*scale, 0.0)
        if p1.DistanceTo(p2) > tol:
            result.append((p1, p2))

    return result, None

# ══════════════════════════════════════════════════════════════════════════════
# BITMAP HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def get_bitmap_bytes(bmp_path):
    from System.Drawing import Bitmap, Rectangle
    from System.Drawing.Imaging import PixelFormat, ImageLockMode
    from System.Runtime.InteropServices import Marshal
    import System

    src = Bitmap(bmp_path)
    w, h = src.Width, src.Height
    fmt = PixelFormat.Format32bppArgb
    src32 = src.Clone(Rectangle(0, 0, w, h), fmt)
    src.Dispose()

    bd = src32.LockBits(Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, fmt)
    stride = bd.Stride
    raw_array = System.Array.CreateInstance(System.Byte, stride * h)
    Marshal.Copy(bd.Scan0, raw_array, 0, len(raw_array))
    src32.UnlockBits(bd)
    src32.Dispose()
    
    return raw_array, w, h, stride


# ══════════════════════════════════════════════════════════════════════════════
# WPF WINDOW
# ══════════════════════════════════════════════════════════════════════════════

class ImageToDraftingWindow(T3WPFWindow):

    # ProgressPauseMixin — ImageToDrafting.xaml footer progress panel
    PP_PANEL      = "i2d_progress_panel"
    PP_BAR        = "i2d_pb"
    PP_PAUSE      = "i2d_btn_pause"
    PP_STOP       = "i2d_btn_stop"
    PP_PAUSE_ICON = "i2d_btn_pause_icon"
    PP_PAUSE_TEXT = "i2d_btn_pause_label"
    PP_STATUS     = "status_text"
    PP_STOP_MSG   = u"Stopping… finishing current line"

    def __init__(self, xaml_file=None, doc_param=None):
        if xaml_file is None:
            xaml_file = os.path.join(os.path.dirname(__file__), 'Tools', 'ImageToDrafting.xaml')
        T3WPFWindow.__init__(self, xaml_file)
        self._doc = doc_param or doc
        # Project length unit, read for the document this window works on.
        self._unit = project_length_unit(self._doc)
        self.lbl_output_width.Text = self._unit.label("OUTPUT WIDTH")
        self.WidthInput.Text = self._unit.default_text(DEFAULT_WIDTH_MM)
        self.image_path   = None   # path to BMP ready for potrace
        self.pdf_path     = None   # original PDF path (None for images)
        self.gs_path      = None   # cached Ghostscript path
        self.temp_files   = []
        self._pdf_pages   = 0      # 0 = could not be read
        self._shown_page  = None   # PDF page in the preview
        self.txt_pdf_page.LostFocus += self.pdf_page_changed
        self._working = False
        self.Closing += self.window_closing
        pb_potrace = bundle_path('ImageToDrafting.pushbutton', 'potrace.exe')
        self.potrace_path = pb_potrace if os.path.isfile(pb_potrace) else os.path.join(os.path.dirname(__file__), 'potrace.exe')

    # ── window chrome ──────────────────────────────────────────────────────────
    def minimize_button_clicked(self, sender, e):
        self.WindowState = WindowState.Minimized

    def maximize_button_clicked(self, sender, e):
        self.WindowState = (WindowState.Normal
                            if self.WindowState == WindowState.Maximized
                            else WindowState.Maximized)

    def close_button_clicked(self, sender, e):
        self.Close()

    # ── keyboard paste ─────────────────────────────────────────────────────────
    def Window_KeyDown(self, sender, args):
        if str(args.Key) == 'V' and str(args.KeyboardDevice.Modifiers) == 'Control':
            self.load_from_clipboard()

    # ── drag & drop ────────────────────────────────────────────────────────────
    def Border_Drop(self, sender, args):
        if args.Data.GetDataPresent('FileDrop'):
            files = args.Data.GetData('FileDrop')
            if files and len(files) > 0:
                self.load_file(files[0])

    # ── browse ─────────────────────────────────────────────────────────────────
    def Browse_Click(self, sender, args):
        dlg = Microsoft.Win32.OpenFileDialog()
        dlg.Filter = ("Image & PDF Files|*.jpg;*.jpeg;*.png;*.bmp;*.pdf"
                      "|PDF Files|*.pdf"
                      "|Image Files|*.jpg;*.jpeg;*.png;*.bmp"
                      "|All Files|*.*")
        if dlg.ShowDialog():
            self.load_file(dlg.FileName)

    # ── clear ──────────────────────────────────────────────────────────────────
    def Clear_Click(self, sender, args):
        self.ImagePreview.Source = None
        self.image_path = None
        self.pdf_path   = None
        self.sp_pdf_options.Visibility = Visibility.Collapsed

    # ── load dispatcher ────────────────────────────────────────────────────────
    def load_file(self, filepath):
        if not os.path.exists(filepath):
            return
        ext = os.path.splitext(filepath)[1].lower()
        if ext == '.pdf':
            self._load_pdf(filepath)
        else:
            self._load_image(filepath)

    # ── image loading ──────────────────────────────────────────────────────────
    def _load_image(self, filepath):
        bmp = BitmapImage()
        bmp.BeginInit()
        bmp.UriSource   = Uri(filepath)
        bmp.CacheOption = bmp.CacheOption.OnLoad
        bmp.EndInit()
        self.ImagePreview.Source = bmp
        self.image_path = self._save_bmp(bmp)
        self.pdf_path   = None
        self.sp_pdf_options.Visibility = Visibility.Collapsed

    def load_from_clipboard(self):
        if Clipboard.ContainsImage():
            img = Clipboard.GetImage()
            if img:
                self.ImagePreview.Source = img
                self.image_path = self._save_bmp(img)
                self.pdf_path   = None
                self.sp_pdf_options.Visibility = Visibility.Collapsed

    def _save_bmp(self, bitmap_source):
        tmp = os.path.join(tempfile.gettempdir(),
                           "t3lab_img_{}.bmp".format(int(time.time() * 1000)))
        self.temp_files.append(tmp)
        enc = BmpBitmapEncoder()
        enc.Frames.Add(BitmapFrame.Create(bitmap_source))
        s = FileStream(tmp, FileMode.Create)
        enc.Save(s); s.Close()
        return tmp

    def _display_bmp_file(self, bmp_path):
        """Load a BMP/PNG file from disk into ImagePreview."""
        bmp = BitmapImage()
        bmp.BeginInit()
        bmp.UriSource   = Uri(bmp_path)
        bmp.CacheOption = bmp.CacheOption.OnLoad
        bmp.EndInit()
        self.ImagePreview.Source = bmp

    # ── PDF loading ────────────────────────────────────────────────────────────
    def _load_pdf(self, filepath):
        # Find Ghostscript (cache for session)
        if self.gs_path is None:
            self.gs_path = find_ghostscript()
        if not self.gs_path:
            show_warning("Ghostscript not found.\n\n"
                "PDF support requires Ghostscript to be installed.\n"
                "Download from: https://www.ghostscript.com/\n\n"
                "Tip: Install the 64-bit version to C:\\Program Files\\gs\\",
                         owner=self)
            return

        # Page count
        self._pdf_pages = pdf_page_count(filepath)
        self.lbl_pdf_pages.Text = "of {} page{}".format(
            self._pdf_pages or "?", '' if self._pdf_pages == 1 else 's')
        self.txt_pdf_page.Text = "1"
        self.pdf_path = filepath
        self.sp_pdf_options.Visibility = Visibility.Visible

        self._preview_page(1)

    def pdf_page_changed(self, sender, e):
        """Preview the page that will be traced."""
        try:
            page = int(self.txt_pdf_page.Text.strip())
        except ValueError:
            return                          # Create Drafting View says what is wrong
        if self.pdf_path and page >= 1 and page != self._shown_page and \
                (not self._pdf_pages or page <= self._pdf_pages):
            self._preview_page(page)

    def _preview_page(self, page):
        # 72 dpi: fast, preview quality
        self._shown_page = page
        prev_path, err = pdf_to_bmp(self.pdf_path, page, dpi=72, gs_path=self.gs_path)
        if prev_path:
            self.temp_files.append(prev_path)
            self._display_bmp_file(prev_path)
            self.image_path = prev_path
        else:
            self.ImagePreview.Source = None
            self.image_path = None
            show_error("PDF preview failed:\n" + (err or "Unknown error"), owner=self)

    # ── settings events ────────────────────────────────────────────────────────
    def TracingMode_SelectionChanged(self, sender, e):
        if not hasattr(self, 'ThicknessInput') or self.ThicknessInput is None:
            return
        if sender.SelectedIndex == 0:
            self.lbl_thickness.Text = "Pruning Length (px)"
            self.ThicknessInput.Text = "2"
            self.ThicknessInput.ToolTip = "Pruning length for Centerline: removes short spurious branches."
        else:
            self.lbl_thickness.Text = "Line Thickness (px)"
            self.ThicknessInput.Text = "2"
            self.ThicknessInput.ToolTip = "Erosion thickness for Outline: removes interior pixels of thick lines."

    def ThresholdMode_SelectionChanged(self, sender, e):
        if not hasattr(self, 'ManualThresholdInput') or self.ManualThresholdInput is None:
            return
        if sender.SelectedIndex == 0:
            self.ManualThresholdInput.IsEnabled = False
            self.lbl_manual_threshold.Opacity = 0.5
        else:
            self.ManualThresholdInput.IsEnabled = True
            self.lbl_manual_threshold.Opacity = 1.0

    def window_closing(self, sender, e):
        """X / Esc / Alt+F4 during a run means Stop: the run still uses this window."""
        if self._working:
            e.Cancel = True
            self.stop_clicked()

    # ── create ─────────────────────────────────────────────────────────────────
    def Create_Click(self, sender, args):
        view_name = self.ViewNameInput.Text.strip()
        if not view_name:
            show_warning("Enter a Drafting View name.", owner=self); return

        width_text = (self.WidthInput.Text or "").strip() or \
            self._unit.default_text(DEFAULT_WIDTH_MM)
        try:
            width_mm = self._unit.parse_mm(width_text)
        except ValueError as ex:
            show_warning("Output Width: {}".format(ex), owner=self); return
        if width_mm <= 0:
            show_warning("Output Width must be greater than zero.", owner=self); return

        try:
            thickness = max(1, int(float(self.ThicknessInput.Text.strip() or '2')))
        except ValueError:
            show_warning("Thickness/Pruning must be a positive integer.", owner=self); return

        bad = [c for c in INVALID_NAME_CHARS if c in view_name]
        if bad:
            show_warning("Revit does not allow {} in a view name. Change the name and try again."
                         .format("  ".join(bad)), owner=self); return

        # Read settings
        tracing_mode = self.TracingModeInput.SelectedIndex  # 0: Centerline, 1: Outline
        
        auto_threshold = True
        threshold_val = 210
        if self.ThresholdModeInput.SelectedIndex == 1:
            auto_threshold = False
            try:
                threshold_val = int(float(self.ManualThresholdInput.Text.strip() or '210'))
                threshold_val = max(0, min(255, threshold_val))
            except ValueError:
                show_warning("Threshold must be an integer between 0 and 255.", owner=self); return

        try:
            rdp_tolerance = float(self.RdpToleranceInput.Text.strip() or '1.0')
            if rdp_tolerance < 0: raise ValueError
        except ValueError:
            show_warning("Tolerance must be a non-negative number.", owner=self); return

        invert_colors = bool(self.InvertInput.IsChecked)

        if tracing_mode == 1 and not os.path.exists(self.potrace_path):
            show_warning("potrace.exe not found next to this button. Cannot run Outline Mode.",
                         owner=self); return

        # ── resolve source BMP ─────────────────────────────────────────────────
        if self.pdf_path:
            # PDF mode: convert the selected page at export quality (150 dpi)
            if not self.gs_path:
                self.gs_path = find_ghostscript()
            if not self.gs_path:
                show_warning("Ghostscript not found. Cannot export PDF.", owner=self); return
            try:
                page_num = max(1, int(self.txt_pdf_page.Text.strip() or '1'))
            except ValueError:
                show_warning("Page number must be a positive integer.", owner=self); return
            if self._pdf_pages and page_num > self._pdf_pages:
                show_warning("This PDF has {} page(s). Enter a page from 1 to {}.".format(
                    self._pdf_pages, self._pdf_pages), owner=self); return

            bmp_path, err = pdf_to_bmp(
                self.pdf_path, page_num, dpi=150, gs_path=self.gs_path)
            if not bmp_path:
                show_error("PDF conversion failed:\n" + (err or "Unknown"), owner=self); return
            self.temp_files.append(bmp_path)
            img_path = bmp_path
        else:
            if not self.image_path:
                show_warning("Load or paste an image first.", owner=self); return
            img_path = self.image_path

        # The window stays open while it works: it owns the progress bar, Stop and
        # the messages. It closes once the view exists.
        self._working = True
        self.begin_progress(100, disable=[self.CreateBtn])
        try:
            message = self._run(view_name, img_path, width_mm, thickness, tracing_mode,
                                auto_threshold, threshold_val, rdp_tolerance, invert_colors)
        except Exception as exc:
            show_error("The drafting view was not created:\n{}".format(exc), owner=self)
            message = None
        finally:
            self._working = False
            self.end_progress()
        if message:
            show_info(message, title="Image to Drafting", owner=self)
            self.Close()
        else:
            self.status_text.Text = "Nothing was created."

    # ── core pipeline ──────────────────────────────────────────────────────────
    def _run(self, view_name, img_path, width_mm, thickness_px, tracing_mode, auto_threshold, threshold_val, rdp_tolerance, invert_colors):
        """Trace the image and create the view. The result message, or None when
        nothing was created (the reason has been shown)."""
        doc = self._doc
        tol = doc.Application.ShortCurveTolerance

        self.step_progress(5, "Reading the image...")
        try:
            raw_array, w, h, _stride = get_bitmap_bytes(img_path)
        except Exception as exc:
            show_error("Failed to read image pixels:\n" + str(exc), owner=self)
            return None
        gray = ImageVectorizer.gray_bytes(bytes(raw_array))
        if auto_threshold:
            threshold_val = ImageVectorizer.otsu_threshold(gray)
        bitmap = ImageVectorizer.Bitmap.from_gray(gray, w, h, threshold_val, invert_colors)
        if not self.step_progress(20, "Tracing lines..."):
            return None

        if tracing_mode == 0:
            # 1 ── Centerline Mode
            lines = ImageVectorizer.centerlines(
                bitmap, thickness_px, rdp_tolerance,
                step=lambda: self.step_progress(40, "Tracing lines..."))
            if lines is None:
                return None                 # stopped
            scale = (width_mm / (25.4 * 12.0)) / w   # px → Revit feet
            segments = []
            for line in lines:
                for p1, p2 in ImageVectorizer.chain_segments(line, tol / scale):
                    segments.append((DB.XYZ(p1[0] * scale, (h - p1[1]) * scale, 0.0),
                                     DB.XYZ(p2[0] * scale, (h - p2[1]) * scale, 0.0)))
        else:
            # 2 ── Outline Mode (1-bit image → Potrace → SVG)
            bitmap.erode(max(0, thickness_px // 3))
            pre_path = os.path.splitext(img_path)[0] + '_pre.pbm'
            self.temp_files.append(pre_path)
            svg_path = img_path + ".svg"
            self.temp_files.append(svg_path)
            try:
                with open(pre_path, 'wb') as handle:
                    handle.write(bitmap.pbm())
                subprocess.call(
                    [self.potrace_path, "-b", "svg",
                     "-O", "0.2",
                     "-t", "4",          # ignore tiny specks
                     pre_path, "-o", svg_path],
                    shell=False
                )
            except Exception as exc:
                show_error("Potrace error:\n" + str(exc), owner=self)
                return None

            if not os.path.exists(svg_path) or os.path.getsize(svg_path) < 50:
                show_warning("Potrace produced no output.\n"
                            "Use an image with dark lines on a white background.",
                             owner=self)
                return None

            # Parse SVG → Revit segments
            segments, err = svg_to_revit_segments(svg_path, width_mm, thickness_px, tol)
            if err:
                show_error("SVG parse error:\n" + err, owner=self)
                return None

        if not segments:
            show_warning("No line paths detected.", owner=self)
            return None

        # 3 ── Find Drafting view type
        vft = next(
            (t for t in DB.FilteredElementCollector(doc).OfClass(DB.ViewFamilyType)
             if t.ViewFamily == DB.ViewFamily.Drafting), None
        )
        if not vft:
            show_warning("No Drafting view family type found.", owner=self); return None

        existing   = {v.Name for v in DB.FilteredElementCollector(doc).OfClass(DB.View)}
        final_name = view_name
        if final_name in existing:
            final_name = "{} {}".format(view_name, int(time.time()))

        # 4 ── Create detail lines in Revit
        created = 0
        failed  = 0
        total_seg = len(segments)
        if self.is_cancelled:
            return None
        self._update_progress(0, total_seg)
        with disposing(DB.Transaction(doc, "Image to Drafting View")) as t:
            t.Start()
            dview = DB.ViewDrafting.Create(doc, vft.Id)
            dview.Name = final_name
            for _i2d_idx, (p1, p2) in enumerate(segments):
                if self.is_cancelled:
                    break
                # step_progress pumps WPF events — throttle so thousands of
                # segments stay fast while Pause/Stop stay responsive.
                if _i2d_idx % 25 == 0:
                    self.step_progress(_i2d_idx, "Creating detail lines {}/{}...".format(_i2d_idx, total_seg))
                try:
                    doc.Create.NewDetailCurve(dview, DB.Line.CreateBound(p1, p2))
                    created += 1
                except Exception:
                    failed += 1
            if not committed(t):
                show_error("Revit rolled the drafting view back; nothing was created.", owner=self)
                return None

        try:
            revit.uidoc.ActiveView = dview
        except Exception:
            pass                            # the view exists; the message names it
        if self.is_cancelled:
            msg = "Stopped — {} detail line(s) created in '{}'.".format(created, final_name)
        else:
            msg = "Done — {} detail lines in '{}'.".format(created, final_name)
        if failed:
            msg += " ({} segment(s) could not be created and were skipped.)".format(failed)
        return msg

    # ── cleanup ────────────────────────────────────────────────────────────────
    def cleanup(self):
        for f in self.temp_files:
            try:
                if os.path.exists(f): os.remove(f)
            except Exception:
                pass


# ══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def show_image_to_drafting_dialog(doc=None):
    d = doc or revit.doc
    if not d:
        show_warning("No active Revit document.", title="Image to Drafting")
        return
    xaml_file = os.path.join(os.path.dirname(__file__), 'Tools', 'ImageToDrafting.xaml')
    win = ImageToDraftingWindow(xaml_file, doc_param=d)
    try:
        win.ShowDialog()
    finally:
        win.cleanup()

if __name__ == '__main__':
    show_image_to_drafting_dialog()
