#!/usr/bin/python3
# Word for Raspberry Pi: a Windows 11 style word processor that opens and saves .docx files.
import os
import sys
import re
import json
import math
import time
import shutil
import signal
import threading
import subprocess

import gi
gi.require_version("Gtk", "3.0")
gi.require_version("Gdk", "3.0")
gi.require_version("GdkPixbuf", "2.0")
from gi.repository import Gtk, Gdk, GLib, GdkPixbuf, Pango, Gio, GObject  # noqa: E402,F401
import cairo  # noqa: E402

HOME = os.path.expanduser("~")
C_ACCENT = "#4CC2FF"
def hexc(h, a=1.0):
    h = h.lstrip("#")
    return (int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255, a)


def _rr(cr, x, y, w, h, r):
    r = min(r, w / 2, h / 2)
    cr.new_sub_path()
    cr.arc(x + w - r, y + r, r, -math.pi / 2, 0)
    cr.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
    cr.arc(x + r, y + h - r, r, math.pi / 2, math.pi)
    cr.arc(x + r, y + r, r, math.pi, 1.5 * math.pi)
    cr.close_path()


def _line(cr, *pts):
    cr.move_to(*pts[0])
    for p in pts[1:]:
        cr.line_to(*p)
    cr.stroke()


def draw_glyph(cr, name, s, col):
    """Monochrome line icons for buttons."""
    cr.save()
    cr.scale(s / 16.0, s / 16.0)
    cr.set_source_rgba(*col)
    cr.set_line_width(1.15)
    cr.set_line_cap(cairo.LINE_CAP_ROUND)
    cr.set_line_join(cairo.LINE_JOIN_ROUND)
    pi = math.pi
    L = lambda *p: _line(cr, *p)  # noqa: E731
    if name == "back":
        L((13.5, 8), (2.5, 8))
        L((7, 3.5), (2.5, 8), (7, 12.5))
    elif name == "forward":
        L((2.5, 8), (13.5, 8))
        L((9, 3.5), (13.5, 8), (9, 12.5))
    elif name == "up":
        L((8, 13.5), (8, 2.5))
        L((3.5, 7), (8, 2.5), (12.5, 7))
    elif name == "refresh":
        cr.arc(8, 8, 5.5, -pi * 0.35, pi * 1.55)
        cr.stroke()
        L((12.9, 1.8), (12.6, 4.9), (9.6, 4.6))
    elif name == "plus":
        L((8, 2.5), (8, 13.5))
        L((2.5, 8), (13.5, 8))
    elif name == "new":
        cr.set_source_rgba(*hexc(C_ACCENT))
        cr.arc(8, 8, 6.5, 0, 2 * pi)
        cr.stroke()
        L((8, 4.8), (8, 11.2))
        L((4.8, 8), (11.2, 8))
    elif name == "cut":
        cr.arc(4.5, 12, 2, 0, 2 * pi)
        cr.stroke()
        cr.arc(11.5, 12, 2, 0, 2 * pi)
        cr.stroke()
        L((5.8, 10.5), (11, 1.8))
        L((10.2, 10.5), (5, 1.8))
    elif name == "copy":
        _rr(cr, 5, 1.5, 9, 10.5, 1.5)
        cr.stroke()
        cr.move_to(3, 4.5)
        cr.line_to(3, 13)
        cr.arc_negative(4.5, 13, 1.5, pi, pi / 2)
        cr.line_to(11, 14.5)
        cr.stroke()
    elif name == "paste":
        _rr(cr, 2.5, 3, 11, 11.5, 1.5)
        cr.stroke()
        _rr(cr, 5.5, 1.5, 5, 3, 1)
        cr.stroke()
        L((5.5, 8), (10.5, 8))
        L((5.5, 11), (9, 11))
    elif name == "rename":
        _rr(cr, 1.5, 4.5, 13, 7, 1.3)
        cr.stroke()
        L((4, 8), (8, 8))
        L((10.5, 2.5), (10.5, 13.5))
        L((9, 2.5), (12, 2.5))
        L((9, 13.5), (12, 13.5))
    elif name == "delete" or name == "trash":
        L((2.5, 4), (13.5, 4))
        L((6, 4), (6.5, 2), (9.5, 2), (10, 4))
        cr.move_to(4, 4)
        cr.line_to(4.8, 14)
        cr.line_to(11.2, 14)
        cr.line_to(12, 4)
        cr.stroke()
        L((6.8, 6.8), (7, 11.5))
        L((9.2, 6.8), (9, 11.5))
    elif name == "sort":
        L((4.5, 2.5), (4.5, 13.5))
        L((2, 5), (4.5, 2.5), (7, 5))
        L((11.5, 2.5), (11.5, 13.5))
        L((9, 11), (11.5, 13.5), (14, 11))
    elif name == "view":
        for y in (3, 8, 13):
            L((2, y), (14, y))
    elif name == "more":
        for x in (3, 8, 13):
            cr.arc(x, 8, 1.1, 0, 2 * pi)
            cr.fill()
    elif name == "chevdown":
        L((4, 6), (8, 10), (12, 6))
    elif name == "chevright":
        L((6, 4), (10, 8), (6, 12))
    elif name == "close":
        L((3.5, 3.5), (12.5, 12.5))
        L((12.5, 3.5), (3.5, 12.5))
    elif name == "min":
        L((3, 8), (13, 8))
    elif name == "max":
        _rr(cr, 3, 3, 10, 10, 1.2)
        cr.stroke()
    elif name == "restore":
        _rr(cr, 3, 5, 8, 8, 1.2)
        cr.stroke()
        L((5, 3), (12, 3), (13, 4), (13, 11))
    elif name == "search":
        cr.arc(6.6, 6.6, 4.6, 0, 2 * pi)
        cr.stroke()
        L((10, 10), (14, 14))
    elif name == "pane":
        _rr(cr, 1.5, 2.5, 13, 11, 1.5)
        cr.stroke()
        L((10, 2.5), (10, 13.5))
    elif name == "terminal":
        _rr(cr, 1.5, 2.5, 13, 11, 1.5)
        cr.stroke()
        L((4, 6), (6.5, 8), (4, 10))
        L((8, 10.5), (11.5, 10.5))
    elif name == "properties":
        _rr(cr, 2.5, 1.5, 11, 13, 1.5)
        cr.stroke()
        for y in (5, 8, 11):
            cr.arc(5.2, y, 0.8, 0, 2 * pi)
            cr.fill()
            L((7.2, y), (11, y))
    elif name == "pin":
        cr.move_to(6, 2)
        cr.line_to(10, 2)
        cr.line_to(9.5, 6.5)
        cr.line_to(12, 9)
        cr.line_to(4, 9)
        cr.line_to(6.5, 6.5)
        cr.close_path()
        cr.stroke()
        L((8, 9), (8, 14))
    elif name == "pin-fill":
        cr.set_line_width(1.0)
        cr.translate(8, 8)
        cr.rotate(pi / 4)
        cr.translate(-8, -8)
        cr.move_to(6, 2)
        cr.line_to(10, 2)
        cr.line_to(9.5, 6.5)
        cr.line_to(12, 9)
        cr.line_to(4, 9)
        cr.line_to(6.5, 6.5)
        cr.close_path()
        cr.stroke()
        L((8, 9), (8, 14))
    elif name == "folder":
        cr.move_to(1.5, 4)
        cr.line_to(6, 4)
        cr.line_to(7.5, 5.5)
        cr.line_to(14.5, 5.5)
        cr.line_to(14.5, 13)
        cr.line_to(1.5, 13)
        cr.close_path()
        cr.stroke()
    elif name == "file":
        cr.move_to(3.5, 1.5)
        cr.line_to(9.5, 1.5)
        cr.line_to(12.5, 4.5)
        cr.line_to(12.5, 14.5)
        cr.line_to(3.5, 14.5)
        cr.close_path()
        cr.stroke()
        L((9.5, 1.5), (9.5, 4.5), (12.5, 4.5))
    elif name == "zip":
        _rr(cr, 2.5, 1.5, 11, 13, 1.5)
        cr.stroke()
        for y in (3, 5, 7):
            L((7, y), (9, y))
        _rr(cr, 6.5, 9, 3, 3.5, 0.6)
        cr.stroke()
    elif name == "extract":
        _rr(cr, 2.5, 6.5, 11, 8, 1.5)
        cr.stroke()
        L((8, 1.5), (8, 10))
        L((5.5, 7.5), (8, 10), (10.5, 7.5))
    elif name == "restoreitem":
        cr.arc(8.5, 8.5, 5, -pi * 0.9, pi * 0.6)
        cr.stroke()
        L((2, 3.5), (3.6, 6.6), (6.6, 5.4))
    elif name == "open":
        _rr(cr, 1.5, 1.5, 13, 13, 2)
        cr.stroke()
        L((7, 9), (12.5, 3.5))
        L((8.5, 3.5), (12.5, 3.5), (12.5, 7.5))
    elif name == "newtab":
        _rr(cr, 1.5, 3.5, 13, 10, 1.5)
        cr.stroke()
        L((1.5, 6), (8, 6))
        L((8, 3.5), (8, 6))
    elif name == "check":
        L((3, 8.5), (6.5, 12), (13, 4.5))
    elif name == "eject":
        cr.move_to(8, 3)
        cr.line_to(13, 9)
        cr.line_to(3, 9)
        cr.close_path()
        cr.stroke()
        L((3, 12.5), (13, 12.5))
    elif name == "details-view":
        for y in (3.5, 8, 12.5):
            _rr(cr, 1.5, y - 1.2, 2.4, 2.4, 0.5)
            cr.stroke()
            L((6, y), (14.5, y))
    elif name == "icons-view":
        for x in (2, 9):
            for y in (2, 9):
                _rr(cr, x, y, 5, 5, 1.2)
                cr.stroke()
    elif name == "selectall":
        _rr(cr, 2, 2, 12, 12, 1.5)
        cr.stroke()
        L((5, 8), (7.2, 10.2), (11, 6))
    elif name == "info":
        cr.arc(8, 8, 6, 0, 2 * pi)
        cr.stroke()
        L((8, 7), (8, 11.5))
        cr.arc(8, 4.8, 0.9, 0, 2 * pi)
        cr.fill()
    elif name == "share":
        cr.arc(4, 8, 1.8, 0, 2 * pi)
        cr.stroke()
        cr.arc(12, 3.8, 1.8, 0, 2 * pi)
        cr.stroke()
        cr.arc(12, 12.2, 1.8, 0, 2 * pi)
        cr.stroke()
        L((5.6, 7.1), (10.4, 4.7))
        L((5.6, 8.9), (10.4, 11.3))
    elif name == "network":
        _rr(cr, 5, 1.5, 6, 4.5, 1)
        cr.stroke()
        L((8, 6), (8, 9))
        L((3, 9), (13, 9))
        L((3, 9), (3, 11))
        L((13, 9), (13, 11))
        _rr(cr, 1, 11, 4, 3.5, 0.8)
        cr.stroke()
        _rr(cr, 11, 11, 4, 3.5, 0.8)
        cr.stroke()
    elif name == "link":
        cr.arc(5.5, 10.5, 3, pi * 0.25, pi * 1.75)
        cr.stroke()
        cr.arc(10.5, 5.5, 3, pi * 1.25, pi * 0.75)
        cr.stroke()
        L((6.5, 9.5), (9.5, 6.5))
    else:
        draw_glyph_extra(cr, name, L, pi)
    cr.restore()




# ----------------------------------------------------------------------------
# Shared Windows 11 dark style
# ----------------------------------------------------------------------------
BASE_CSS = """
* { font-family: "Segoe UI Variable Text", "Segoe UI", "Selawik", "Open Sans", "Noto Sans", sans-serif; }
window.fx, window.fx-dialog { background-color: #202020; color: #ffffff; font-size: 12px; }
.fx label { color: #ffffff; }
headerbar.fx-title { background: #202020; border: none; box-shadow: none; min-height: 40px; padding: 0; margin: 0; }
headerbar.fx-title:backdrop { background: #202020; }
.app-title { font-size: 12px; color: #ffffff; margin-left: 4px; }
.app-title:backdrop { color: rgba(255,255,255,0.55); }
button.wc { background: transparent; border: none; border-radius: 0; min-width: 46px; min-height: 32px; padding: 0; box-shadow: none; }
button.wc:hover { background-color: rgba(255,255,255,0.06); }
button.wc.close:hover { background-color: #C42B1C; }
.tabstrip { margin-top: 6px; margin-left: 6px; }
button.tab { outline-color: transparent; background: transparent; border: none; border-radius: 8px 8px 0 0; min-height: 34px;
   padding: 0 6px 0 12px; box-shadow: none; margin-right: 1px; }
button.tab:hover { background-color: rgba(255,255,255,0.04); }
button.tab.active { background-color: #2C2C2C; }
button.tab label { font-size: 12px; }
button.tab-x { background: transparent; border: none; border-radius: 4px; min-width: 24px; min-height: 24px; padding: 0; box-shadow: none; }
button.tab-x:hover { background-color: rgba(255,255,255,0.08); }
button.tab-new { background: transparent; border: none; border-radius: 4px; min-width: 32px; min-height: 28px; padding: 0;
   box-shadow: none; margin-top: 4px; margin-left: 2px; }
button.tab-new:hover { background-color: rgba(255,255,255,0.06); }
.bar { background-color: #2C2C2C; padding: 4px 8px; }
.bar-bottom { border-bottom: 1px solid rgba(255,255,255,0.06); }
button.tb, button.nb { background: transparent; border: none; border-radius: 4px; min-height: 32px; padding: 0 9px; box-shadow: none; color: #ffffff; }
button.nb { min-width: 34px; padding: 0; }
button.tb:hover, button.nb:hover { background-color: rgba(255,255,255,0.06); }
button.tb:active, button.nb:active { background-color: rgba(255,255,255,0.04); }
button.tb:disabled label { color: rgba(255,255,255,0.36); }
button.tb label { font-size: 12px; }
button.tb.on, button.nb.on { background-color: rgba(255,255,255,0.09); }
.vsep { background-color: rgba(255,255,255,0.08); min-width: 1px; margin: 6px 6px; }
.status { background-color: #202020; padding: 4px 12px; border-top: 1px solid rgba(255,255,255,0.06); }
.status label { font-size: 12px; color: rgba(255,255,255,0.786); }
.sec { color: rgba(255,255,255,0.786); }
.ter { color: rgba(255,255,255,0.545); }
.big-title { font-size: 20px; font-weight: 600; }
.sect-title { font-size: 14px; font-weight: 600; }
entry.field, entry.fx-search { background-color: rgba(255,255,255,0.06); color: #ffffff; border: 1px solid rgba(255,255,255,0.07);
   border-bottom: 1px solid rgba(255,255,255,0.54); border-radius: 4px; min-height: 30px; padding: 0 10px; box-shadow: none;
   font-size: 12px; caret-color: #ffffff; }
entry.field:focus, entry.fx-search:focus { background-color: #1c1c1c; border-bottom: 2px solid #4CC2FF; }
entry selection, textview text selection, entry selection:focus, textview text selection:focus { background-color: #0078D4; color: #ffffff; }
scrollbar { background: transparent; border: none; }
scrollbar slider { background-color: rgba(255,255,255,0.45); border-radius: 6px; min-width: 3px; min-height: 3px; border: none; }
scrollbar:hover slider { min-width: 6px; min-height: 6px; background-color: rgba(255,255,255,0.55); }
scrollbar trough { background: transparent; border: none; }
scale trough { background-color: rgba(255,255,255,0.3); border: none; border-radius: 2px; min-height: 4px; min-width: 4px; }
scale highlight { background-color: #4CC2FF; border: none; border-radius: 2px; min-height: 4px; min-width: 4px; }
scale slider { background-color: #4CC2FF; border: 5px solid #454545; border-radius: 50%; min-width: 12px; min-height: 12px; box-shadow: none; }
scale slider:hover { border-width: 4px; }
menu, .menu, .context-menu { background-color: #2C2C2C; color: #ffffff; border: 1px solid rgba(0,0,0,0.45); border-radius: 8px; padding: 4px; }
menu menuitem { padding: 6px 12px; border-radius: 4px; color: #ffffff; min-height: 18px; }
menu menuitem:hover { background-color: rgba(255,255,255,0.06); }
menu menuitem:disabled label { color: rgba(255,255,255,0.36); }
menu menuitem label { color: #ffffff; font-size: 12px; }
menu menuitem arrow { color: rgba(255,255,255,0.786); }
menu separator { background-color: rgba(255,255,255,0.08); margin: 4px 0; min-height: 1px; }
window.fx button, window.fx-dialog button { background-image: none; text-shadow: none; -gtk-icon-shadow: none; }
button.primary { background-color: #4CC2FF; color: #000000; border: none; border-radius: 4px; min-height: 30px; padding: 0 16px; box-shadow: none; }
button.primary label { color: #000000; }
button.primary:hover { background-color: #48B1E8; }
button.secondary { background-color: rgba(255,255,255,0.06); color: #ffffff; border: 1px solid rgba(255,255,255,0.09); border-radius: 4px; min-height: 30px; padding: 0 16px; box-shadow: none; }
button.secondary:hover { background-color: rgba(255,255,255,0.09); }
.dlg-body { background-color: #2B2B2B; padding: 24px; }
.dlg-foot { background-color: #202020; padding: 22px 24px; border-top: 1px solid rgba(0,0,0,0.3); }
.dlg-title { font-size: 20px; font-weight: 600; }
.fx-dialog label { color: #ffffff; }
.fx-dialog label.sec { color: rgba(255,255,255,0.786); }
.fx-dialog label.ter { color: rgba(255,255,255,0.545); }
checkbutton check { background-color: rgba(0,0,0,0.1); border: 1px solid rgba(255,255,255,0.6); border-radius: 4px; min-width: 18px; min-height: 18px; -gtk-icon-source: none; color: #000000; }
checkbutton check:checked { background-color: #4CC2FF; border-color: #4CC2FF; -gtk-icon-source: -gtk-icontheme("object-select-symbolic"); }
checkbutton label { color: #ffffff; font-size: 12px; margin-left: 6px; }
radiobutton radio { background-color: rgba(0,0,0,0.1); border: 1px solid rgba(255,255,255,0.6); border-radius: 50%; min-width: 18px; min-height: 18px; -gtk-icon-source: none; }
radiobutton radio:checked { background-color: #000000; border: 5px solid #4CC2FF; }
radiobutton label { color: #ffffff; font-size: 12px; margin-left: 6px; }
switch { background-color: transparent; border: 1px solid rgba(255,255,255,0.6); border-radius: 12px; min-width: 40px; min-height: 18px; }
switch:checked { background-color: #4CC2FF; border-color: #4CC2FF; }
switch slider { background-color: rgba(255,255,255,0.8); border-radius: 50%; min-width: 12px; min-height: 12px; margin: 3px; border: none; box-shadow: none; }
switch:checked slider { background-color: #000000; }
switch image { color: transparent; }
combobox button, combobox box { background-color: rgba(255,255,255,0.06); color: #ffffff; border: 1px solid rgba(255,255,255,0.07); border-radius: 4px; box-shadow: none; min-height: 30px; }
combobox button cellview, combobox button label, combobox arrow { color: #ffffff; }
spinbutton { background-color: rgba(255,255,255,0.06); color: #ffffff; border: 1px solid rgba(255,255,255,0.07); border-radius: 4px; box-shadow: none; }
spinbutton entry { background: transparent; border: none; box-shadow: none; color: #ffffff; }
spinbutton button { background: transparent; border: none; box-shadow: none; color: #ffffff; }
tooltip, tooltip.background { background-color: #2C2C2C; border: 1px solid rgba(0,0,0,0.4); border-radius: 4px; }
tooltip label { color: #ffffff; font-size: 12px; }
.set-group { background-color: rgba(255,255,255,0.05); border-radius: 4px; border: 1px solid rgba(0,0,0,0.2); padding: 12px 16px; }
.set-head { font-size: 13px; }
.set-desc { font-size: 12px; color: rgba(255,255,255,0.6); }

"""


def apply_css(extra=""):
    prov = Gtk.CssProvider()
    prov.load_from_data((BASE_CSS + extra).encode())
    Gtk.StyleContext.add_provider_for_screen(Gdk.Screen.get_default(), prov,
                                             Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION + 10)
    Gtk.Settings.get_default().set_property("gtk-application-prefer-dark-theme", True)


def draw_glyph_extra(cr, name, L, pi):
    if name == "save":
        _rr(cr, 2, 2, 12, 12, 1.5)
        cr.stroke()
        _rr(cr, 4.5, 2, 6, 4, 0.5)
        cr.stroke()
        _rr(cr, 4.5, 9, 7, 5, 0.5)
        cr.stroke()
    elif name == "undo":
        cr.move_to(3, 7)
        cr.curve_to(6, 3.5, 13, 4.5, 13, 10)
        cr.stroke()
        L((3, 3), (3, 7), (7, 7))
    elif name == "redo":
        cr.move_to(13, 7)
        cr.curve_to(10, 3.5, 3, 4.5, 3, 10)
        cr.stroke()
        L((13, 3), (13, 7), (9, 7))
    elif name == "replace":
        L((2, 5), (10, 5))
        L((7.5, 2.5), (10, 5), (7.5, 7.5))
        L((14, 11), (6, 11))
        L((8.5, 8.5), (6, 11), (8.5, 13.5))
    elif name == "zoomin":
        cr.arc(6.6, 6.6, 4.6, 0, 2 * pi)
        cr.stroke()
        L((10, 10), (14, 14))
        L((4.6, 6.6), (8.6, 6.6))
        L((6.6, 4.6), (6.6, 8.6))
    elif name == "zoomout":
        cr.arc(6.6, 6.6, 4.6, 0, 2 * pi)
        cr.stroke()
        L((10, 10), (14, 14))
        L((4.6, 6.6), (8.6, 6.6))
    elif name == "fit":
        L((2, 5.5), (2, 2), (5.5, 2))
        L((10.5, 2), (14, 2), (14, 5.5))
        L((14, 10.5), (14, 14), (10.5, 14))
        L((5.5, 14), (2, 14), (2, 10.5))
    elif name == "wrap":
        L((2, 3), (14, 3))
        cr.move_to(2, 8)
        cr.line_to(11.5, 8)
        cr.curve_to(15, 8, 15, 13, 11.5, 13)
        cr.line_to(8, 13)
        cr.stroke()
        L((9.5, 11.3), (8, 13), (9.5, 14.7))
        L((2, 13), (5, 13))
    elif name == "play":
        cr.move_to(4.5, 2.5)
        cr.line_to(13, 8)
        cr.line_to(4.5, 13.5)
        cr.close_path()
        cr.fill()
    elif name == "pause":
        _rr(cr, 3.5, 2.5, 3, 11, 0.8)
        cr.fill()
        _rr(cr, 9.5, 2.5, 3, 11, 0.8)
        cr.fill()
    elif name in ("next", "prev"):
        if name == "prev":
            cr.translate(16, 0)
            cr.scale(-1, 1)
        cr.move_to(3, 3)
        cr.line_to(10.5, 8)
        cr.line_to(3, 13)
        cr.close_path()
        cr.fill()
        _rr(cr, 11, 3, 2, 10, 0.6)
        cr.fill()
    elif name == "shuffle":
        L((2, 4), (5, 4), (11, 12), (14, 12))
        L((2, 12), (5, 12), (11, 4), (14, 4))
        L((12, 2), (14, 4), (12, 6))
        L((12, 10), (14, 12), (12, 14))
    elif name in ("repeat", "repeat1"):
        cr.move_to(3, 9)
        cr.line_to(3, 6)
        cr.arc(5, 6, 2, pi, 1.5 * pi)
        cr.line_to(13, 4)
        cr.stroke()
        L((11, 2), (13, 4), (11, 6))
        cr.move_to(13, 7)
        cr.line_to(13, 10)
        cr.arc(11, 10, 2, 0, 0.5 * pi)
        cr.line_to(3, 12)
        cr.stroke()
        L((5, 10), (3, 12), (5, 14))
        if name == "repeat1":
            cr.set_font_size(5)
            cr.move_to(6.8, 9.8)
            cr.show_text("1")
    elif name in ("volume", "mute"):
        cr.move_to(1.5, 6)
        cr.line_to(4.5, 6)
        cr.line_to(8, 2.5)
        cr.line_to(8, 13.5)
        cr.line_to(4.5, 10)
        cr.line_to(1.5, 10)
        cr.close_path()
        cr.stroke()
        if name == "mute":
            L((10.5, 6), (14.5, 10))
            L((14.5, 6), (10.5, 10))
        else:
            cr.arc(8, 8, 3.5, -pi / 3.5, pi / 3.5)
            cr.stroke()
            cr.arc(8, 8, 6.2, -pi / 3.5, pi / 3.5)
            cr.stroke()
    elif name == "fullscreen":
        L((2, 6), (2, 2), (6, 2))
        L((10, 2), (14, 2), (14, 6))
        L((14, 10), (14, 14), (10, 14))
        L((6, 14), (2, 14), (2, 10))
        L((2, 2), (6, 6))
        L((14, 14), (10, 10))
    elif name == "unfullscreen":
        L((6, 2), (6, 6), (2, 6))
        L((10, 2), (10, 6), (14, 6))
        L((10, 14), (10, 10), (14, 10))
        L((6, 14), (6, 10), (2, 10))
    elif name == "rotate":
        cr.arc(8, 9, 5, pi * 1.15, pi * 2.85)
        cr.stroke()
        L((2.5, 2.5), (3.4, 6.4), (7.2, 5.4))
    elif name == "heart":
        cr.move_to(8, 13.5)
        cr.curve_to(1, 8, 1.5, 2.5, 5, 2.5)
        cr.curve_to(6.5, 2.5, 7.5, 3.5, 8, 4.5)
        cr.curve_to(8.5, 3.5, 9.5, 2.5, 11, 2.5)
        cr.curve_to(14.5, 2.5, 15, 8, 8, 13.5)
        cr.stroke()
    elif name == "pen":
        L((2.5, 13.5), (3.2, 10.5), (11, 2.7), (13.3, 5), (5.5, 12.8), (2.5, 13.5))
        L((9.5, 4.2), (11.8, 6.5))
    elif name == "highlighter":
        L((3, 13.5), (13, 13.5))
        cr.move_to(5, 11)
        cr.line_to(11, 3)
        cr.line_to(13.5, 5)
        cr.line_to(7.5, 12.5)
        cr.line_to(5, 12.5)
        cr.close_path()
        cr.stroke()
    elif name == "eraser":
        cr.move_to(2.5, 10)
        cr.line_to(9, 3.5)
        cr.line_to(13.5, 8)
        cr.line_to(8, 13.5)
        cr.line_to(5.5, 13.5)
        cr.close_path()
        cr.stroke()
        L((6, 6.5), (10.5, 11))
        L((8, 13.5), (14, 13.5))
    elif name == "crop":
        L((4.5, 1.5), (4.5, 11.5), (14.5, 11.5))
        L((1.5, 4.5), (11.5, 4.5), (11.5, 14.5))
    elif name == "camera":
        _rr(cr, 1.5, 4, 13, 9.5, 1.6)
        cr.stroke()
        L((5, 4), (6, 2.5), (10, 2.5), (11, 4))
        cr.arc(8, 8.8, 2.6, 0, 2 * pi)
        cr.stroke()
    elif name == "timer":
        cr.arc(8, 9, 5.5, 0, 2 * pi)
        cr.stroke()
        L((8, 9), (8, 5.8))
        L((6.3, 1.8), (9.7, 1.8))
    elif name == "settings":
        n = 8
        cr.new_path()
        for i in range(n * 2):
            a = i * pi / n
            r = 6.6 if i % 2 == 0 else 5.0
            a1, a2 = a - pi / (n * 2.4), a + pi / (n * 2.4)
            cr.line_to(8 + r * math.cos(a1), 8 + r * math.sin(a1))
            cr.line_to(8 + r * math.cos(a2), 8 + r * math.sin(a2))
        cr.close_path()
        cr.stroke()
        cr.arc(8, 8, 2.2, 0, 2 * pi)
        cr.stroke()
    elif name == "history":
        cr.arc(8, 8, 6, pi * 1.05, pi * 2.85)
        cr.stroke()
        L((1.2, 6.2), (2.3, 8.6), (4.6, 7.3))
        L((8, 4.6), (8, 8.2), (10.5, 9.7))
    elif name == "image":
        _rr(cr, 1.5, 2.5, 13, 11, 1.5)
        cr.stroke()
        L((1.5, 11), (5.5, 7), (9, 10.5), (11, 8.5), (14.5, 12))
        cr.arc(10.5, 5.5, 1.2, 0, 2 * pi)
        cr.stroke()
    elif name == "music":
        cr.arc(4.5, 12, 2, 0, 2 * pi)
        cr.stroke()
        cr.arc(12, 10.5, 2, 0, 2 * pi)
        cr.stroke()
        L((6.5, 12), (6.5, 3.5), (14, 2), (14, 10.5))
    elif name == "video":
        _rr(cr, 1.5, 3.5, 9.5, 9, 1.5)
        cr.stroke()
        L((11, 6.5), (14.5, 4.5), (14.5, 11.5), (11, 9.5))
    elif name == "queue":
        for y in (3, 7):
            L((2, y), (14, y))
        L((2, 11), (8, 11))
        cr.move_to(10.5, 9)
        cr.line_to(14, 11.5)
        cr.line_to(10.5, 14)
        cr.close_path()
        cr.fill()
    elif name == "edit":
        L((2.5, 13.5), (3.2, 10.5), (11, 2.7), (13.3, 5), (5.5, 12.8), (2.5, 13.5))
    elif name == "slideshow":
        _rr(cr, 1.5, 2.5, 13, 9, 1.5)
        cr.stroke()
        cr.move_to(6.5, 5)
        cr.line_to(10, 7)
        cr.line_to(6.5, 9)
        cr.close_path()
        cr.fill()
        L((5, 14), (11, 14))
    elif name == "print":
        _rr(cr, 1.5, 6, 13, 6, 1.2)
        cr.stroke()
        L((4.5, 6), (4.5, 1.5), (11.5, 1.5), (11.5, 6))
        _rr(cr, 4.5, 9.5, 7, 5, 0.5)
        cr.stroke()
    elif name == "wallpaper":
        _rr(cr, 1.5, 2.5, 13, 9, 1.2)
        cr.stroke()
        L((1.5, 9.5), (5, 6), (8, 9), (10, 7), (14.5, 10.5))
        L((5.5, 14), (10.5, 14))
        L((8, 11.5), (8, 14))
    elif name == "list":
        for y in (3.5, 8, 12.5):
            cr.arc(2.5, y, 0.9, 0, 2 * pi)
            cr.fill()
            L((5.5, y), (14, y))
    elif name == "add":
        L((8, 2.5), (8, 13.5))
        L((2.5, 8), (13.5, 8))
    elif name == "split":
        _rr(cr, 1.5, 2.5, 13, 11, 1.5)
        cr.stroke()
        L((8, 2.5), (8, 13.5))
    elif name == "keyboard":
        _rr(cr, 1, 3.5, 14, 9, 1.5)
        cr.stroke()
        for x in (4, 6.7, 9.3, 12):
            cr.rectangle(x - 0.5, 6, 1, 1)
        cr.fill()
        L((4.5, 10), (11.5, 10))


ICON_COLORS = {
    "paste": (0.85, 0.5, 0.0, 1), "cut": (0.85, 0.3, 0.15, 1), "copy": (0.85, 0.5, 0.0, 1),
    "fcolor": (0.85, 0.1, 0.15, 1), "hilite": (0.9, 0.65, 0.0, 1), "clearfmt": (0.8, 0.2, 0.45, 1),
    "bullets": (0.1, 0.6, 0.3, 1), "numbers": (0.1, 0.6, 0.3, 1),
    "al-left": (0.0, 0.5, 0.65, 1), "al-center": (0.0, 0.5, 0.65, 1),
    "al-right": (0.0, 0.5, 0.65, 1), "al-fill": (0.0, 0.5, 0.65, 1),
    "search": (0.45, 0.25, 0.8, 1), "replace": (0.45, 0.25, 0.8, 1),
    "image": (0.1, 0.6, 0.3, 1), "table": (0.1, 0.35, 0.75, 1), "pbreak": (0.85, 0.5, 0.0, 1),
    "history": (0.0, 0.5, 0.65, 1), "zoomin": (0.1, 0.35, 0.75, 1), "zoomout": (0.1, 0.35, 0.75, 1),
}


THEME = {"dark": True}
ACCENTS = {"blue": ("#185ABD", "#2B6BD1", "#103f8f", "Blue"), "purple": ("#6B3FC0", "#8257D8", "#4A2690", "Purple"),
           "green": ("#1E7B45", "#2A9A58", "#135A31", "Green"), "red": ("#B8283A", "#D2384B", "#8A1A2A", "Red"),
           "orange": ("#C2580F", "#DD6E1E", "#8F3F08", "Orange"), "teal": ("#0E7C86", "#1597A3", "#08585F", "Teal"),
           "gray": ("#3A3D44", "#4A4E57", "#26282D", "Graphite")}
PAPERS = {"white": ("#ffffff", "White"), "warm": ("#FBF6EA", "Warm"), "soft": ("#EEF0F3", "Soft gray")}
UISIZES = {"normal": (12, "Normal"), "large": (14, "Large"), "xl": (16, "Extra large")}
_theme_prov = None


def theme_css(st):
    a1, a2, a0, _ = ACCENTS.get(st.get("accent"), ACCENTS["blue"])
    paper = PAPERS.get(st.get("paper"), PAPERS["white"])[0]
    fs = UISIZES.get(st.get("uisize"), UISIZES["normal"])[0]
    dark = st.get("theme", "dark") == "dark"
    c = f"""
window.fx {{ font-size: {fs}px; }}
.ribbon label, button.rtab label, .status label {{ font-size: {fs + 1}px; }}
.rgcap {{ font-size: {fs - 1}px; }}
headerbar.fx-title, headerbar.fx-title:backdrop, .ribbon-tabs {{ background-image: linear-gradient(90deg, {a0}, {a1} 60%, {a2}); }}
.status {{ background-color: {a1}; }}
.status label, .status button.rb label {{ color: #ffffff; }}
button.rtab.sel label {{ color: {a1 if not dark else '#ffffff'}; }}
button.rtab.file label {{ color: {a1}; }}
.ribbon {{ border-bottom: 2px solid {a1}; }}
.paper, .paper textview, .paper textview text {{ background-color: {paper}; }}
"""
    if dark:
        c += f"""
button.rtab.sel {{ background-color: #26272b; border-bottom: 3px solid {a2}; }}
.ribbon {{ background-color: #26272b; min-height: 104px; padding: 8px 12px 4px 12px; }}
.ribbon label {{ color: #f2f2f2; }}
.rgroup {{ background-color: #323338; border: 1px solid #3d3f45; border-radius: 12px; padding: 6px 10px 2px 10px; margin: 0 4px; }}
.rgcap {{ color: shade({a2}, 1.5); font-weight: 700; }}
button.rb label, button.rbig label {{ color: #f2f2f2; }}
button.rb {{ min-width: 38px; min-height: 38px; }}
button.rbig {{ min-width: 72px; }}
button.rb:hover, button.rbig:hover {{ background-color: alpha({a2}, 0.28); }}
button.rb.on {{ background-color: alpha({a2}, 0.45); }}
.paper-bg {{ background-image: none; background-color: #17181b; }}
.paper {{ box-shadow: 0 4px 22px rgba(0,0,0,0.7); }}
"""
    else:
        c += f"""
button.rtab.sel {{ background-color: #f5f6f8; }}
.ribbon {{ background-color: #f5f6f8; min-height: 104px; padding: 8px 12px 4px 12px; }}
.ribbon label {{ color: #222; }}
.rgroup {{ background-color: #ffffff; border: 1px solid #e1e4e8; border-radius: 12px; padding: 6px 10px 2px 10px; margin: 0 4px; }}
.rgcap {{ color: {a1}; font-weight: 700; }}
button.rb label, button.rbig label {{ color: #222; }}
button.rb {{ min-width: 38px; min-height: 38px; }}
button.rbig {{ min-width: 72px; }}
button.rb:hover, button.rbig:hover {{ background-color: alpha({a1}, 0.12); }}
button.rb.on {{ background-color: alpha({a1}, 0.25); }}
.ribbon combobox button, .ribbon combobox entry, .ribbon combobox {{ background-color: #ffffff; color: #222; border-color: #c9ced6; }}
.ribbon combobox arrow {{ color: #444; }}
.paper-bg {{ background-image: none; background-color: #e9ebef; }}
.paper {{ box-shadow: 0 4px 18px rgba(0,0,0,0.18); }}
"""
    return c


def apply_theme(st):
    global _theme_prov
    THEME["dark"] = st.get("theme", "dark") == "dark"
    if _theme_prov is None:
        _theme_prov = Gtk.CssProvider()
        Gtk.StyleContext.add_provider_for_screen(Gdk.Screen.get_default(), _theme_prov,
                                                 Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION + 11)
    _theme_prov.load_from_data(theme_css(st).encode())


class Icon(Gtk.DrawingArea):
    """Monochrome glyph icon."""

    def __init__(self, name, size=16, color=None):
        super().__init__()
        self.name = name
        self.size = size
        self.color = color
        self.set_size_request(size, size)
        self.set_valign(Gtk.Align.CENTER)
        self.connect("draw", self._draw)

    def set_icon(self, name):
        self.name = name
        self.queue_draw()

    def _draw(self, w, cr):
        col = self.color or ICON_COLORS.get(self.name)
        if col is not None and THEME["dark"] and not self.color:
            col = tuple(c + (1 - c) * 0.35 for c in col[:3]) + (1,)
        if col is None:
            col = (1, 1, 1, 1)
            a = self.get_parent() if not THEME["dark"] else None
            while a is not None:
                if a.get_style_context().has_class("ribbon"):
                    col = (0.2, 0.2, 0.24, 1)
                    break
                a = a.get_parent()
        p = self.get_parent()
        if not self.is_sensitive() or (p and not p.is_sensitive()):
            col = (1, 1, 1, 0.36)
        draw_glyph(cr, self.name, self.size, col)


class WinTitlebar(Gtk.HeaderBar):
    """Title bar with Windows 11 caption buttons. Pack your own widgets with pack_start()."""

    def __init__(self, window):
        super().__init__()
        self.win = window
        self.get_style_context().add_class("fx-title")
        self.set_show_close_button(False)
        self.set_custom_title(Gtk.Box())
        wc = Gtk.Box(spacing=0)
        wc.set_valign(Gtk.Align.START)
        for name, cb, extra in (("min", lambda *_: window.iconify(), ""),
                                ("max", lambda *_: self.toggle_max(), ""),
                                ("close", lambda *_: window.close(), "close")):
            b = Gtk.Button()
            b.get_style_context().add_class("wc")
            if extra:
                b.get_style_context().add_class(extra)
            ic = Icon(name, 10)
            b.add(ic)
            b.connect("clicked", cb)
            if name == "max":
                self.max_icon = ic
            wc.pack_start(b, False, False, 0)
        self.pack_end(wc)
        window.connect("window-state-event", self._wstate)
        window.set_titlebar(self)

    def toggle_max(self):
        if self.win.is_maximized():
            self.win.unmaximize()
        else:
            self.win.maximize()

    def _wstate(self, w, ev):
        maxed = bool(ev.new_window_state & Gdk.WindowState.MAXIMIZED)
        self.max_icon.set_icon("restore" if maxed else "max")
        return False


def app_title(text, logo_draw):
    """Little logo + app name for the left of the title bar."""
    box = Gtk.Box(spacing=8)
    box.set_margin_start(14)
    da = Gtk.DrawingArea()
    da.set_size_request(16, 16)
    da.set_valign(Gtk.Align.CENTER)
    da.connect("draw", lambda w, cr: logo_draw(cr, 16))
    box.pack_start(da, False, False, 0)
    lb = Gtk.Label(label=text)
    lb.get_style_context().add_class("app-title")
    box.pack_start(lb, False, False, 0)
    return box, lb


class JsonSettings(dict):
    def __init__(self, app_dir, defaults):
        super().__init__(defaults)
        self.dir = os.path.join(HOME, ".config", app_dir)
        self.file = os.path.join(self.dir, "settings.json")
        try:
            with open(self.file) as f:
                self.update(json.load(f))
        except (OSError, ValueError):
            pass

    def save(self):
        try:
            os.makedirs(self.dir, exist_ok=True)
            tmp = self.file + ".tmp"
            with open(tmp, "w") as f:
                json.dump(self, f, indent=1)
            os.replace(tmp, self.file)
        except OSError:
            pass


def vsep():
    s = Gtk.Box()
    s.get_style_context().add_class("vsep")
    return s


def logo_pixbuf(draw, size):
    surf = cairo.ImageSurface(cairo.FORMAT_ARGB32, size, size)
    draw(cairo.Context(surf), size)
    return Gdk.pixbuf_get_from_surface(surf, 0, 0, size, size)
def label(text="", cls=None, xalign=0.0, ellipsize=False, wrap=False, markup=False):
    lb = Gtk.Label()
    if markup:
        lb.set_markup(text)
    else:
        lb.set_text(text)
    lb.set_xalign(xalign)
    if cls:
        for c in cls.split():
            lb.get_style_context().add_class(c)
    if ellipsize:
        lb.set_ellipsize(Pango.EllipsizeMode.END)
    if wrap:
        lb.set_line_wrap(True)
        lb.set_line_wrap_mode(Pango.WrapMode.WORD_CHAR)
    return lb


def add_cls(w, *cls):
    ctx = w.get_style_context()
    for c in cls:
        ctx.add_class(c)
    return w


def tb_button(icon, text, cb=None, chev=False, tip=None):
    b = Gtk.Button()
    add_cls(b, "tb")
    box = Gtk.Box(spacing=7)
    if icon:
        box.pack_start(Icon(icon), False, False, 0)
    if text:
        box.pack_start(Gtk.Label(label=text), False, False, 0)
    if chev:
        box.pack_start(Icon("chevdown", 10), False, False, 0)
    b.add(box)
    b.set_relief(Gtk.ReliefStyle.NONE)
    b.set_tooltip_text(tip or text or None)
    if cb:
        b.connect("clicked", lambda w: cb(w))
    return b


def icon_button(icon, cb, cls="nb", tip=None, size=16):
    b = Gtk.Button()
    add_cls(b, cls)
    b.add(Icon(icon, size))
    b.set_relief(Gtk.ReliefStyle.NONE)
    if tip:
        b.set_tooltip_text(tip)
    b.connect("clicked", lambda w: cb(w))
    return b


def build_menu(spec):
    """spec: list of None (separator) or dicts: label, cb, icon, place, accel, sensitive, checked, sub."""
    menu = Gtk.Menu()
    add_cls(menu, "context-menu")
    for it in spec:
        if it is None:
            menu.append(Gtk.SeparatorMenuItem())
            continue
        mi = Gtk.MenuItem()
        box = Gtk.Box(spacing=12)
        ic = None
        if it.get("checked"):
            ic = Icon("check", 16)
        elif it.get("pixbuf") is not None:
            ic = Gtk.Image.new_from_pixbuf(it["pixbuf"])
        elif it.get("icon"):
            ic = Icon(it["icon"], 16)
        if ic is None:
            ic = Gtk.Box()
            ic.set_size_request(16, 16)
        box.pack_start(ic, False, False, 0)
        lb = Gtk.Label(label=it["label"])
        lb.set_xalign(0)
        box.pack_start(lb, True, True, 0)
        if it.get("accel"):
            al = Gtk.Label(label=it["accel"])
            al.get_style_context().add_class("dim-label")
            al.set_opacity(0.55)
            al.set_margin_start(24)
            box.pack_end(al, False, False, 0)
        mi.add(box)
        mi.set_sensitive(it.get("sensitive", True))
        if it.get("sub") is not None:
            mi.set_submenu(build_menu(it["sub"]))
        elif it.get("cb"):
            cb = it["cb"]
            mi.connect("activate", lambda w, cb=cb: GLib.idle_add(cb))
        menu.append(mi)
    menu.show_all()
    return menu


def popup_menu(menu, widget, event=None):
    menu.attach_to_widget(widget, None)
    if event is not None:
        menu.popup_at_pointer(event)
    else:
        menu.popup_at_widget(widget, Gdk.Gravity.SOUTH_WEST, Gdk.Gravity.NORTH_WEST, None)


# ----------------------------------------------------------------------------
# Windows 11 style dialogs
# ----------------------------------------------------------------------------
class WinDialog(Gtk.Window):
    def __init__(self, parent, title, body=None, primary="OK", secondary="Cancel", width=440, extra=None,
                 markup=False):
        super().__init__(transient_for=parent, modal=True)
        add_cls(self, "fx-dialog")
        self.set_decorated(False)
        self.set_resizable(False)
        self.set_default_size(width, -1)
        self.set_position(Gtk.WindowPosition.CENTER_ON_PARENT)
        self.set_type_hint(Gdk.WindowTypeHint.DIALOG)
        self.set_title(title)
        self.cb = None
        outer = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        self.body = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=12)
        add_cls(self.body, "dlg-body")
        self.body.pack_start(label(title, "dlg-title"), False, False, 0)
        if body:
            lb = label(body, wrap=True, markup=markup)
            lb.set_max_width_chars(60)
            self.body.pack_start(lb, False, False, 0)
        if extra:
            self.body.pack_start(extra, False, False, 0)
        outer.pack_start(self.body, True, True, 0)
        self.foot = Gtk.Box(spacing=8, homogeneous=True)
        add_cls(self.foot, "dlg-foot")
        self.primary_btn = None
        if primary:
            pb = Gtk.Button(label=primary)
            add_cls(pb, "primary")
            pb.connect("clicked", lambda *_: self.done(True))
            self.foot.pack_start(pb, True, True, 0)
            pb.set_can_default(True)
            self.set_default(pb)
            self.primary_btn = pb
        if secondary:
            sb = Gtk.Button(label=secondary)
            add_cls(sb, "secondary")
            sb.connect("clicked", lambda *_: self.done(False))
            self.foot.pack_start(sb, True, True, 0)
        if primary or secondary:
            outer.pack_start(self.foot, False, False, 0)
        self.add(outer)
        self.connect("key-press-event", self._key)

    def _key(self, w, ev):
        if ev.keyval == Gdk.KEY_Escape:
            self.done(False)
            return True
        return False

    def done(self, ok):
        cb = self.cb
        self.cb = None
        self.hide()
        if cb:
            cb(ok)
        self.destroy()

    def ask(self, cb=None):
        self.cb = cb
        self.show_all()
        if self.primary_btn:
            self.primary_btn.grab_focus()


def info_dialog(parent, title, body):
    WinDialog(parent, title, body, primary="OK", secondary=None).ask()


def confirm(parent, title, body, yes, cb, no="Cancel"):
    WinDialog(parent, title, body, primary=yes, secondary=no).ask(cb)


def error_list_dialog(parent, title, errors):
    lines = []
    for p, msg in errors[:12]:
        lines.append(f"{os.path.basename(p) or p}: {msg}" if p else msg)
    if len(errors) > 12:
        lines.append(f"...and {len(errors) - 12} more")
    info_dialog(parent, title, "\n".join(lines))




# ----------------------------------------------------------------------------
# Word
# ----------------------------------------------------------------------------
import io  # noqa: E402
import datetime  # noqa: E402
gi.require_version("GtkSource", "4")
gi.require_version("PangoCairo", "1.0")
from gi.repository import GtkSource, PangoCairo  # noqa: E402

APP_ID = "io.github.piword"
DEFAULTS = {"theme": "dark", "accent": "blue", "uisize": "normal", "paper": "white", "statusbar": True,
            "ribbon": True, "autosave": 0, "startzoom": "last", "width": 1200, "height": 820, "max": False, "page": "letter", "margins": "normal", "zoom": 100, "recent": []}
FONTS = ["Calibri", "Cambria", "Arial", "Times New Roman", "Courier New", "Georgia", "Verdana", "Comic Sans MS",
         "DejaVu Sans", "DejaVu Serif", "Liberation Sans", "Liberation Serif", "Noto Sans", "Open Sans"]
# fonts that look and measure the same as the Microsoft ones, used for drawing on the Pi
FONT_SUB = {"Calibri": "Carlito", "Cambria": "Caladea", "Arial": "Liberation Sans", "Times New Roman": "Liberation Serif",
            "Courier New": "Liberation Mono"}
SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]
PAGES = {"letter": (8.5, 11.0, "Letter (8.5 x 11 in)"), "a4": (8.27, 11.69, "A4 (8.27 x 11.69 in)"),
         "legal": (8.5, 14.0, "Legal (8.5 x 14 in)")}
MARGINS = {"normal": (1.0, "Normal (1 in)"), "narrow": (0.5, "Narrow (0.5 in)"), "wide": (1.5, "Wide (1.5 in)")}
STYLES = {  # name: (font, size pt, bold, italic, color, space before pt, space after pt)
    "Normal": ("Calibri", 11, False, False, None, 0, 8),
    "Title": ("Calibri", 28, False, False, None, 0, 4),
    "Subtitle": ("Calibri", 14, False, True, "#595959", 0, 8),
    "Heading 1": ("Calibri", 16, True, False, "#2F5496", 12, 4),
    "Heading 2": ("Calibri", 13, True, False, "#2F5496", 8, 4),
    "Heading 3": ("Calibri", 12, True, False, "#1F3763", 6, 2),
    "Quote": ("Calibri", 11, False, True, "#404040", 6, 8),
}
PX_PER_IN = 96.0
PT = PX_PER_IN / 72.0
TEXT_COLORS = ["#000000", "#C00000", "#FF0000", "#FFC000", "#00B050", "#0070C0", "#002060", "#7030A0", "#7F7F7F", "#FFFFFF"]
HIGHLIGHTS = {"yellow": "#FFFF00", "green": "#00FF00", "cyan": "#00FFFF", "magenta": "#FF00FF", "blue": "#0000FF",
              "red": "#FF0000", "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000", "darkMagenta": "#800080",
              "darkRed": "#800000", "darkYellow": "#808000", "darkGray": "#808080", "lightGray": "#C0C0C0", "black": "#000000"}

CSS = """
.ribbon-tabs { background-color: #1f1f1f; padding: 2px 10px 0 10px; }
button.rtab { background: transparent; border: none; box-shadow: none; border-radius: 6px 6px 0 0; padding: 8px 16px; min-height: 30px; }
button.rtab label { font-size: 14px; color: rgba(255,255,255,0.78); }
button.rtab:hover { background-color: rgba(255,255,255,0.06); }
button.rtab.sel { background-color: #2C2C2C; border-bottom: 3px solid #4CC2FF; }
button.rtab.sel label { color: #ffffff; font-weight: 700; }
button.rtab.file { background-color: #185ABD; border-radius: 6px; margin: 4px 6px 4px 0; padding: 4px 16px; }
button.rtab.file label { color: #ffffff; font-weight: 700; }
button.rtab.file:hover { background-color: #2B6BD1; }
.ribbon { background-color: #2C2C2C; padding: 6px 10px 2px 10px; border-bottom: 1px solid rgba(0,0,0,0.45); min-height: 92px; }
.rgroup { padding: 0 4px; }
.rgcap { font-size: 11px; color: rgba(255,255,255,0.55); margin-top: 2px; }
.rsep { background-color: rgba(255,255,255,0.12); min-width: 1px; margin: 4px 8px 10px 8px; }
button.rb { background: transparent; border: none; box-shadow: none; border-radius: 6px; min-width: 34px; min-height: 34px; padding: 0 7px; }
button.rb:hover { background-color: rgba(255,255,255,0.09); }
button.rb.on { background-color: rgba(76,194,255,0.28); }
button.rb label { font-size: 13px; color: #ffffff; }
button.rbig { background: transparent; border: none; box-shadow: none; border-radius: 8px; min-width: 64px; padding: 4px 8px; }
button.rbig:hover { background-color: rgba(255,255,255,0.09); }
button.rbig label { font-size: 12px; color: #ffffff; }
button.savebtn { background-color: #185ABD; border: none; border-radius: 6px; padding: 2px 12px; box-shadow: none; }
button.savebtn label { color: #ffffff; font-weight: 700; }
button.savebtn:hover { background-color: #2B6BD1; }
button.style-chip { background-color: #ffffff; border: 1px solid #c8c8c8; border-radius: 6px; padding: 4px 12px; box-shadow: none; min-height: 52px; }
headerbar.fx-title, headerbar.fx-title:backdrop { background-image: linear-gradient(90deg, #103f8f, #185ABD 60%, #2B6BD1); }
.ribbon-tabs { background-image: linear-gradient(90deg, #103f8f, #185ABD 60%, #2B6BD1); }
button.rtab label { color: rgba(255,255,255,0.85); }
button.rtab:hover { background-color: rgba(255,255,255,0.14); }
button.rtab.sel { background-color: #2f2f33; border-bottom: none; }
button.rtab.file { background-color: #ffffff; }
button.rtab.file label { color: #185ABD; }
button.rtab.file:hover { background-color: #e8f0ff; }
button.savebtn { background-color: rgba(255,255,255,0.18); }
button.savebtn:hover { background-color: rgba(255,255,255,0.3); }
.ribbon { background-color: #2f2f33; border-bottom: 2px solid #185ABD; }
.rgroup { background-color: rgba(255,255,255,0.04); border-radius: 10px; padding: 4px 8px 0 8px; margin: 0 2px; }
.rsep { background-color: transparent; margin: 0 2px; }
.rgcap { color: #8fc6ff; font-weight: 600; }
button.rb:hover, button.rbig:hover { background-color: rgba(76,194,255,0.18); }
button.style-chip:hover { border-color: #4CC2FF; }
.paper-bg { background-image: linear-gradient(180deg, #44464d, #34363b); }
.status { background-color: #185ABD; }
.status label { color: #ffffff; }
button.style-chip label { color: #202020; }
button.style-chip.on { border: 2px solid #4CC2FF; }
.paper-bg { background-color: #3a3a3a; }
.paper { background-color: #ffffff; box-shadow: 0 2px 12px rgba(0,0,0,0.6); }
textview.doc, textview.doc text { background-color: #ffffff; color: #000000; }
textview.doc text selection { background-color: #9BC4F0; color: #000000; }
.status { background-color: #2C2C2C; padding: 4px 12px; }
.status label { font-size: 13px; }
combobox.fontbox button, combobox.sizebox button { min-height: 32px; padding: 0 8px; }
combobox.fontbox entry, combobox.sizebox entry { min-height: 32px; font-size: 13px; }
.findbar { background-color: #2C2C2C; border: 1px solid rgba(0,0,0,0.5); border-radius: 8px; padding: 6px; }
.pbreak { color: #7f7f7f; font-size: 10px; }
entry.cell { background-color: #ffffff; color: #000000; border: none; border-radius: 0; box-shadow: none; min-height: 24px; padding: 2px 4px; font-family: "Carlito", "Calibri", sans-serif; font-size: 11pt; }
.tbl { background-color: #9a9a9a; padding: 1px; }
"""


def draw_logo(cr, s):
    cr.save()
    cr.scale(s / 16.0, s / 16.0)
    g = cairo.LinearGradient(0, 0, 16, 16)
    g.add_color_stop_rgb(0, 0.24, 0.52, 0.94)
    g.add_color_stop_rgb(1, 0.08, 0.30, 0.70)
    _rr(cr, 5, 1.5, 10, 13, 1.5)
    cr.set_source_rgb(0.36, 0.62, 0.98)
    cr.fill()
    cr.set_source_rgba(1, 1, 1, 0.7)
    for y in (4.5, 7, 9.5, 12):
        cr.rectangle(9, y - 0.5, 4.5, 1)
        cr.fill()
    _rr(cr, 1, 3.5, 9, 9, 1.4)
    cr.set_source(g)
    cr.fill()
    cr.set_source_rgb(1, 1, 1)
    cr.set_line_width(1.1)
    cr.set_line_join(cairo.LINE_JOIN_ROUND)
    cr.move_to(2.8, 5.6)
    cr.line_to(4, 10.4)
    cr.line_to(5.5, 7)
    cr.line_to(7, 10.4)
    cr.line_to(8.2, 5.6)
    cr.stroke()
    cr.restore()


_orig_extra = draw_glyph_extra


def draw_glyph_extra(cr, name, L, pi):  # noqa: F811
    if name in ("al-left", "al-center", "al-right", "al-fill"):
        for i, (w, y) in enumerate(((12, 3.5), (8, 6.5), (12, 9.5), (8, 12.5))):
            if name == "al-fill":
                w = 12
            x0 = {"al-left": 2, "al-center": 8 - w / 2, "al-right": 14 - w, "al-fill": 2}[name]
            L((x0, y), (x0 + w, y))
    elif name == "bullets":
        for y in (4, 8, 12):
            cr.arc(3, y, 1, 0, 2 * pi)
            cr.fill()
            L((6, y), (14, y))
    elif name == "numbers":
        cr.set_font_size(4.5)
        for i, y in enumerate((5.5, 9.5, 13.5)):
            cr.move_to(1.2, y)
            cr.show_text(str(i + 1))
            L((6, y - 1.5), (14, y - 1.5))
    elif name == "fcolor":
        L((4, 11), (8, 2.5), (12, 11))
        L((5.6, 7.8), (10.4, 7.8))
        cr.rectangle(2.5, 12.8, 11, 2)
        cr.fill()
    elif name == "hilite":
        L((5, 10), (11, 4), (13, 6), (7, 12), (5, 10))
        L((5, 10), (3.5, 11.5))
        cr.rectangle(2.5, 13, 11, 1.6)
        cr.fill()
    elif name == "clearfmt":
        L((5, 3), (12, 3))
        L((8.5, 3), (6.5, 12))
        L((10, 9), (14, 13))
        L((14, 9), (10, 13))
    elif name == "pbreak":
        L((3, 2), (3, 5), (13, 5), (13, 2))
        cr.set_dash([1.5, 1.5])
        L((1, 8), (15, 8))
        cr.set_dash([])
        L((3, 14), (3, 11), (13, 11), (13, 14))
    elif name == "table":
        _rr(cr, 2, 3, 12, 10, 1)
        cr.stroke()
        L((2, 6.5), (14, 6.5))
        L((2, 10), (14, 10))
        L((6, 3), (6, 13))
        L((10, 3), (10, 13))
    elif name == "pdf":
        L((4, 1.5), (10, 1.5), (13, 4.5), (13, 14.5), (4, 14.5), (4, 1.5))
        L((10, 1.5), (10, 4.5), (13, 4.5))
        L((6, 9), (11, 9))
        L((6, 11.5), (11, 11.5))
    elif name == "indent-more":
        L((2, 5), (5, 8), (2, 11))
        L((7, 4), (14, 4))
        L((7, 8), (14, 8))
        L((7, 12), (14, 12))
    elif name == "indent-less":
        L((5, 5), (2, 8), (5, 11))
        L((7, 4), (14, 4))
        L((7, 8), (14, 8))
        L((7, 12), (14, 12))
    else:
        _orig_extra(cr, name, L, pi)


def font_for(name):
    return FONT_SUB.get(name, name)


def hex_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


# ---------------------------------------------------------------- document model
# A document is a list of blocks:
#   {"t": "p", "style": "Normal", "align": "left", "list": None|"bullet"|"number", "level": 0, "runs": [run...]}
#      run: {"text": str, "b": bool, "i": bool, "u": bool, "s": bool, "font": str|None, "size": float|None,
#            "fg": "#rrggbb"|None, "bg": "#rrggbb"|None}  or  {"img": bytes, "w": px, "h": px}
#   {"t": "table", "rows": [[str, ...], ...]}
#   {"t": "break"}

def new_run(text="", **kw):
    r = {"text": text, "b": False, "i": False, "u": False, "s": False, "font": None, "size": None, "fg": None, "bg": None}
    r.update(kw)
    return r


def load_docx(path):
    import docx
    from docx.oxml.ns import qn
    d = docx.Document(path)
    blocks = []
    body = d.element.body
    tables = {t._tbl: t for t in d.tables}
    paras = {p._p: p for p in d.paragraphs}
    sect = d.sections[0] if d.sections else None
    page = None
    if sect is not None and sect.page_width:
        page = (sect.page_width.inches, sect.page_height.inches, sect.left_margin.inches if sect.left_margin else 1.0)
    for el in body.iterchildren():
        if el.tag == qn("w:tbl") and el in tables:
            t = tables[el]
            rows = []
            for r in t.rows:
                rows.append([c.text for c in r.cells])
            blocks.append({"t": "table", "rows": rows})
            continue
        if el.tag != qn("w:p") or el not in paras:
            continue
        p = paras[el]
        sname = p.style.name if p.style is not None else "Normal"
        lst = None
        if sname in ("List Bullet", "List Bullet 2", "List Paragraph") or p._p.pPr is not None and p._p.pPr.numPr is not None:
            lst = "number" if "Number" in sname else "bullet"
            if p._p.pPr is not None and p._p.pPr.numPr is not None and "Bullet" not in sname:
                # numbering definitions are complex; numbers unless the style says bullets
                lst = "number" if "Number" in sname else "bullet"
        if sname.startswith("List Number"):
            lst = "number"
        style = sname if sname in STYLES else "Normal"
        al = p.alignment
        align = {0: "left", 1: "center", 2: "right", 3: "fill"}.get(int(al) if al is not None else 0, "left")
        blk = {"t": "p", "style": style, "align": align, "list": lst, "level": 0, "runs": []}
        page_break_after = False
        for child in p._p.iterchildren():
            if child.tag != qn("w:r"):
                continue
            from docx.text.run import Run
            r = Run(child, p)
            for br in child.findall(qn("w:br")):
                if br.get(qn("w:type")) == "page":
                    page_break_after = True
            blips = child.findall(".//" + qn("a:blip"))
            for blip in blips:
                rid = blip.get(qn("r:embed"))
                try:
                    part = d.part.related_parts[rid]
                    ext = child.find(".//" + qn("wp:extent"))
                    w = int(ext.get("cx")) / 914400 * PX_PER_IN if ext is not None else 300
                    h = int(ext.get("cy")) / 914400 * PX_PER_IN if ext is not None else 200
                    blk["runs"].append({"img": part.blob, "w": w, "h": h})
                except Exception:
                    pass
            text = r.text
            if not text:
                continue
            f = r.font
            fg = None
            try:
                if f.color is not None and f.color.rgb is not None:
                    fg = "#" + str(f.color.rgb)
            except (AttributeError, ValueError):
                pass
            bg = None
            try:
                if f.highlight_color is not None:
                    nm = str(f.highlight_color).split(".")[-1].split(" ")[0].lower()
                    for k, v in HIGHLIGHTS.items():
                        if k.lower() == nm.replace("_", ""):
                            bg = v
                    bg = bg or "#FFFF00"
            except (AttributeError, ValueError):
                pass
            blk["runs"].append(new_run(text, b=bool(r.bold), i=bool(r.italic), u=bool(r.underline), s=bool(f.strike),
                                       font=f.name, size=f.size.pt if f.size else None, fg=fg, bg=bg))
        blocks.append(blk)
        if page_break_after:
            blocks.append({"t": "break"})
    return blocks or [{"t": "p", "style": "Normal", "align": "left", "list": None, "level": 0, "runs": []}], page


def save_docx(blocks, path, page_key, margin_key):
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
    d = docx.Document()
    s = d.sections[0]
    pw, ph, _ = PAGES[page_key]
    m = MARGINS[margin_key][0]
    s.page_width, s.page_height = Inches(pw), Inches(ph)
    s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Inches(m)
    normal = d.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    hl_map = {"#FFFF00": WD_COLOR_INDEX.YELLOW, "#00FF00": WD_COLOR_INDEX.BRIGHT_GREEN, "#00FFFF": WD_COLOR_INDEX.TURQUOISE,
              "#FF00FF": WD_COLOR_INDEX.PINK, "#0000FF": WD_COLOR_INDEX.BLUE, "#FF0000": WD_COLOR_INDEX.RED,
              "#C0C0C0": WD_COLOR_INDEX.GRAY_25, "#808080": WD_COLOR_INDEX.GRAY_50, "#000000": WD_COLOR_INDEX.BLACK}
    last_p = None
    text_w = pw - 2 * m
    for blk in blocks:
        if blk["t"] == "break":
            if last_p is None:
                last_p = d.add_paragraph()
            last_p.add_run().add_break(WD_BREAK.PAGE)
            continue
        if blk["t"] == "table":
            rows = blk["rows"]
            if not rows:
                continue
            t = d.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            t.style = "Table Grid"
            for i, r in enumerate(rows):
                for j, v in enumerate(r):
                    t.cell(i, j).text = v
            last_p = None
            continue
        style = blk["style"]
        if blk["list"] == "bullet":
            style = "List Bullet"
        elif blk["list"] == "number":
            style = "List Number"
        try:
            p = d.add_paragraph(style=style)
        except KeyError:
            p = d.add_paragraph()
        p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
                       "right": WD_ALIGN_PARAGRAPH.RIGHT, "fill": WD_ALIGN_PARAGRAPH.JUSTIFY}[blk["align"]]
        for r in blk["runs"]:
            if "img" in r:
                w_in = min(r["w"] / PX_PER_IN, text_w)
                try:
                    p.add_run().add_picture(io.BytesIO(r["img"]), width=Inches(w_in))
                except Exception:
                    pass
                continue
            run = p.add_run(r["text"])
            run.bold = r["b"] or None
            run.italic = r["i"] or None
            run.underline = r["u"] or None
            run.font.strike = r["s"] or None
            if r["font"]:
                run.font.name = r["font"]
            if r["size"]:
                run.font.size = Pt(r["size"])
            if r["fg"]:
                run.font.color.rgb = RGBColor.from_string(r["fg"].lstrip("#").upper())
            if r["bg"]:
                run.font.highlight_color = hl_map.get(r["bg"].upper(), WD_COLOR_INDEX.YELLOW)
        last_p = p
    d.save(path)


# ---------------------------------------------------------------- PDF export
def render_pdf(blocks, path, page_key, margin_key):
    pw, ph, _ = PAGES[page_key]
    m = MARGINS[margin_key][0] * 72
    W, H = pw * 72, ph * 72
    surf = cairo.PDFSurface(path, W, H)
    cr = cairo.Context(surf)
    tw = W - 2 * m
    y = m
    num = 0

    def new_page():
        nonlocal y
        cr.show_page()
        y = m

    for blk in blocks:
        if blk["t"] == "break":
            new_page()
            continue
        if blk["t"] == "table":
            rows = blk["rows"]
            if not rows:
                continue
            cols = max(len(r) for r in rows)
            cw = tw / cols
            for r in rows:
                lays = []
                rh = 18
                for j in range(cols):
                    lay = PangoCairo.create_layout(cr)
                    lay.set_font_description(Pango.FontDescription(f"{font_for('Calibri')} 10.5"))
                    lay.set_width(int((cw - 8) * Pango.SCALE))
                    lay.set_wrap(Pango.WrapMode.WORD_CHAR)
                    lay.set_text(r[j] if j < len(r) else "", -1)
                    lays.append(lay)
                    rh = max(rh, lay.get_pixel_size()[1] + 8)
                if y + rh > H - m:
                    new_page()
                for j, lay in enumerate(lays):
                    cr.set_source_rgb(0.4, 0.4, 0.4)
                    cr.set_line_width(0.6)
                    cr.rectangle(m + j * cw, y, cw, rh)
                    cr.stroke()
                    cr.set_source_rgb(0, 0, 0)
                    cr.move_to(m + j * cw + 4, y + 4)
                    PangoCairo.show_layout(cr, lay)
                y += rh
            y += 8
            continue
        st = STYLES.get(blk["style"], STYLES["Normal"])
        y += st[5]
        # pictures in the paragraph go on their own lines
        texts = []
        for r in blk["runs"]:
            if "img" in r:
                if texts:
                    y = _pdf_text(cr, blk, texts, st, m, tw, y, H, new_page, num)
                    texts = []
                y = _pdf_image(cr, r, m, tw, y, H, new_page)
            else:
                texts.append(r)
        if blk["list"] == "number":
            num += 1
        else:
            num = 0
        if texts or not blk["runs"]:
            y = _pdf_text(cr, blk, texts, st, m, tw, y, H, new_page, num)
        y += st[6]
    surf.finish()


def run_markup(r, st):
    esc = GLib.markup_escape_text(r["text"])
    attrs = []
    font = font_for(r["font"] or st[0])
    attrs.append(f'font_family="{GLib.markup_escape_text(font)}"')
    attrs.append(f'size="{int((r["size"] or st[1]) * 1024)}"')
    if r["b"] or (st[2] and not r.get("_nob")):
        attrs.append('weight="bold"')
    if r["i"] or st[3]:
        attrs.append('style="italic"')
    if r["u"]:
        attrs.append('underline="single"')
    if r["s"]:
        attrs.append('strikethrough="true"')
    fg = r["fg"] or st[4]
    if fg:
        attrs.append(f'foreground="{fg}"')
    if r["bg"]:
        attrs.append(f'background="{r["bg"]}"')
    return f"<span {' '.join(attrs)}>{esc}</span>"


def _pdf_text(cr, blk, runs, st, m, tw, y, H, new_page, num):
    lay = PangoCairo.create_layout(cr)
    indent = 0
    prefix = ""
    if blk["list"] == "bullet":
        prefix, indent = "•\t", 18
    elif blk["list"] == "number":
        prefix, indent = f"{num}.\t", 18
    lay.set_width(int((tw - indent) * Pango.SCALE))
    lay.set_wrap(Pango.WrapMode.WORD_CHAR)
    lay.set_alignment({"left": Pango.Alignment.LEFT, "center": Pango.Alignment.CENTER,
                       "right": Pango.Alignment.RIGHT, "fill": Pango.Alignment.LEFT}[blk["align"]])
    if blk["align"] == "fill":
        lay.set_justify(True)
    mk = "".join(run_markup(r, st) for r in runs) or run_markup(new_run(" "), st)
    lay.set_markup(mk, -1)
    if prefix:
        pl = PangoCairo.create_layout(cr)
        pl.set_markup(run_markup(new_run(prefix.strip("\t")), st), -1)
    it = lay.get_iter()
    first = True
    base_y = None
    while True:
        line = it.get_line_readonly()
        ink, logical = it.get_line_extents()
        lh = logical.height / Pango.SCALE
        if y + lh > H - m:
            new_page()
            base_y = None
        if base_y is None:
            base_y = y - logical.y / Pango.SCALE
        ly = base_y + it.get_baseline() / Pango.SCALE
        cr.set_source_rgb(0, 0, 0)
        if first and prefix:
            cr.move_to(m, ly - pl.get_baseline() / Pango.SCALE)
            PangoCairo.show_layout(cr, pl)
        cr.move_to(m + indent + logical.x / Pango.SCALE, ly)
        PangoCairo.show_layout_line(cr, line)
        y = base_y + (logical.y + logical.height) / Pango.SCALE
        first = False
        if not it.next_line():
            break
    return y


def _pdf_image(cr, r, m, tw, y, H, new_page):
    try:
        loader = GdkPixbuf.PixbufLoader()
        loader.write(r["img"])
        loader.close()
        pb = loader.get_pixbuf()
    except GLib.Error:
        return y
    w = min(r["w"] * 72 / PX_PER_IN, tw)
    h = w * pb.get_height() / pb.get_width()
    if y + h > H - m:
        new_page()
        y = m
    cr.save()
    cr.translate(m, y)
    cr.scale(w / pb.get_width(), h / pb.get_height())
    Gdk.cairo_set_source_pixbuf(cr, pb, 0, 0)
    cr.paint()
    cr.restore()
    return y + h + 4


# ---------------------------------------------------------------- editor
class TableBlock(Gtk.EventBox):
    """A simple table inside the document."""

    def __init__(self, rows, width):
        super().__init__()
        self.grid = Gtk.Grid()
        self.grid.set_column_homogeneous(True)
        self.grid.set_row_spacing(1)
        self.grid.set_column_spacing(1)
        add_cls(self.grid, "tbl")
        self.add(self.grid)
        self.set_size_request(width, -1)
        self.entries = []
        for i, r in enumerate(rows):
            self._add_row(r, i)
        self.show_all()

    def _add_row(self, values, i):
        row = []
        for j, v in enumerate(values):
            e = Gtk.Entry()
            add_cls(e, "cell")
            e.set_text(v)
            e.set_width_chars(4)
            self.grid.attach(e, j, i, 1, 1)
            row.append(e)
        self.entries.append(row)

    def rows(self):
        return [[e.get_text() for e in r] for r in self.entries]

    def add_row(self):
        n = len(self.entries[0]) if self.entries else 2
        self._add_row([""] * n, len(self.entries))
        self.show_all()


class Doc:
    """Text buffer with Word-like formatting tags, plus conversion to and from the block model."""

    def __init__(self, view):
        self.view = view
        self.buf = view.get_buffer()
        self.tt = self.buf.get_tag_table()
        self.images = {}       # pixbuf -> (bytes, display width px)
        self.anchors = {}      # TextChildAnchor -> ("table", TableBlock) | ("break", widget)
        self.zoom = 1.0
        self.margin = 96          # page margin in px at the current zoom (list and quote indents add to it)
        self.busy = 0             # >0 while the program edits the buffer (typed-format carrying is off)
        for k in ("b", "i", "u", "s", "marker"):
            self.tag(k)

    def tag(self, name):
        t = self.tt.lookup(name)
        if t:
            return t
        t = Gtk.TextTag.new(name)
        self.tt.add(t)
        if name.startswith(("style:", "align:", "list:")):
            t.set_priority(0)      # paragraph formatting sits under character formatting
        self.style_tag(t, name)
        return t

    def style_tag(self, t, name):
        z = self.zoom
        if name == "b":
            t.props.weight = Pango.Weight.BOLD
        elif name == "i":
            t.props.style = Pango.Style.ITALIC
        elif name == "u":
            t.props.underline = Pango.Underline.SINGLE
        elif name == "s":
            t.props.strikethrough = True
        elif name == "marker":
            t.props.editable = False
        elif name.startswith("font:"):
            t.props.family = font_for(name[5:])
        elif name.startswith("size:"):
            t.props.size_points = float(name[5:]) * z
        elif name.startswith("fg:"):
            t.props.foreground = name[3:]
        elif name.startswith("bg:"):
            t.props.background = name[3:]
        elif name.startswith("align:"):
            t.props.justification = {"left": Gtk.Justification.LEFT, "center": Gtk.Justification.CENTER,
                                     "right": Gtk.Justification.RIGHT, "fill": Gtk.Justification.FILL}[name[6:]]
        elif name.startswith("style:"):
            st = STYLES[name[6:]]
            t.props.family = font_for(st[0])
            t.props.size_points = st[1] * z
            t.props.weight = Pango.Weight.BOLD if st[2] else Pango.Weight.NORMAL
            t.props.style = Pango.Style.ITALIC if st[3] else Pango.Style.NORMAL
            if st[4]:
                t.props.foreground = st[4]
            t.props.pixels_above_lines = int(st[5] * PT * z)
            t.props.pixels_below_lines = int(st[6] * PT * z)
            if name == "style:Quote":
                t.props.left_margin = self.margin + int(36 * z)
        elif name.startswith("list:"):
            t.props.left_margin = self.margin + int(24 * z)
            t.props.indent = int(-24 * z)
            tabs = Pango.TabArray.new(1, True)
            tabs.set_tab(0, Pango.TabAlign.LEFT, 0)
            t.props.tabs = tabs

    def rezoom(self, z, margin=None):
        self.zoom = z
        if margin is not None:
            self.margin = margin
        self.tt.foreach(lambda t: self.style_tag(t, t.props.name) if t.props.name else None)

    # ---- reading tags
    @staticmethod
    def names(it):
        return [t.props.name for t in it.get_tags() if t.props.name]

    def char_props(self, it):
        """The run properties of the character at iter."""
        r = new_run()
        for n in self.names(it):
            if n in ("b", "i", "u", "s"):
                r[n] = True
            elif n.startswith("font:"):
                r["font"] = n[5:]
            elif n.startswith("size:"):
                r["size"] = float(n[5:])
            elif n.startswith("fg:"):
                r["fg"] = n[3:]
            elif n.startswith("bg:"):
                r["bg"] = n[3:]
        return r

    def para_props(self, line):
        it = self.buf.get_iter_at_line(line)
        p = {"style": "Normal", "align": "left", "list": None}
        for n in self.names(it) + (self.names(self._after_marker(it)) if self._has_marker(it) else []):
            if n.startswith("style:"):
                p["style"] = n[6:]
            elif n.startswith("align:"):
                p["align"] = n[6:]
            elif n.startswith("list:"):
                p["list"] = n[5:]
        return p

    def _has_marker(self, it):
        return self.tag("marker") in it.get_tags()

    def _after_marker(self, it):
        it = it.copy()
        while self._has_marker(it) and not it.ends_line():
            it.forward_char()
        return it

    def line_range(self, line):
        s = self.buf.get_iter_at_line(line)
        e = s.copy()
        if not e.ends_line():
            e.forward_to_line_end()
        e2 = e.copy()
        e2.forward_char()   # include the newline so Enter carries the paragraph format
        return s, e2

    def sel_lines(self):
        a, b = self.buf.get_selection_bounds() or (self.buf.get_iter_at_mark(self.buf.get_insert()),) * 2
        return range(a.get_line(), b.get_line() + 1)

    # ---- paragraph formatting
    def set_para(self, prefix, value):
        """Replace a paragraph property (style:, align:, list:) on the selected lines."""
        self.buf.begin_user_action()
        for ln in self.sel_lines():
            s, e = self.line_range(ln)
            for n in list({n for n in self._names_in(s, e) if n.startswith(prefix)}):
                self.buf.remove_tag_by_name(n, s, e)
            if value is not None:
                self.buf.apply_tag(self.tag(prefix + value), s, e)
        self.buf.end_user_action()

    def _names_in(self, s, e):
        out = set()
        it = s.copy()
        out.update(self.names(it))
        while it.forward_to_tag_toggle(None) and it.compare(e) < 0:
            out.update(self.names(it))
        return out

    def set_list(self, kind):
        self.busy += 1
        try:
            return self._set_list(kind)
        finally:
            self.busy -= 1

    def _set_list(self, kind):
        lines = list(self.sel_lines())
        cur = self.para_props(lines[0])["list"]
        new = None if cur == kind else kind
        self.buf.begin_user_action()
        for ln in lines:
            s = self.buf.get_iter_at_line(ln)
            if self._has_marker(s):
                e = self._after_marker(s)
                self.buf.delete(s, e)
            s, e = self.line_range(ln)
            for n in [n for n in self._names_in(s, e) if n.startswith("list:")]:
                self.buf.remove_tag_by_name(n, s, e)
            if new:
                self.buf.apply_tag(self.tag("list:" + new), s, e)
                s = self.buf.get_iter_at_line(ln)
                self.buf.insert_with_tags(s, "•\t" if new == "bullet" else "1.\t",
                                          self.tag("marker"), self.tag("list:" + new),
                                          *[t for t in s.get_tags() if t.props.name and t.props.name.startswith(("style:", "align:"))])
        self.buf.end_user_action()
        self.renumber()

    def renumber(self):
        self.busy += 1
        try:
            return self._renumber()
        finally:
            self.busy -= 1

    def _renumber(self):
        n = 0
        for ln in range(self.buf.get_line_count()):
            s = self.buf.get_iter_at_line(ln)
            pp = self.para_props(ln)
            if pp["list"] == "number" and self._has_marker(s):
                n += 1
                want = f"{n}.\t"
                e = self._after_marker(s)
                if self.buf.get_text(s, e, True) != want:
                    tags = [t for t in s.get_tags()]
                    self.buf.delete(s, e)
                    s = self.buf.get_iter_at_line(ln)
                    self.buf.insert_with_tags(s, want, *tags)
            elif pp["list"] != "number":
                n = 0

    # ---- character formatting
    def toggle_char(self, name):
        sel = self.buf.get_selection_bounds()
        if not sel:
            return False
        s, e = sel
        t = self.tag(name)
        all_on = True
        it = s.copy()
        while it.compare(e) < 0:
            if not it.has_tag(t) and not self._has_marker(it):
                all_on = False
                break
            it.forward_char()
        if all_on:
            self.buf.remove_tag(t, s, e)
        else:
            self.buf.apply_tag(t, s, e)
        return True

    def set_char(self, prefix, value):
        sel = self.buf.get_selection_bounds()
        if not sel:
            return False
        s, e = sel
        for n in [n for n in self._names_in(s, e) if n.startswith(prefix)]:
            self.buf.remove_tag_by_name(n, s, e)
        if value:
            self.buf.apply_tag(self.tag(prefix + value), s, e)
        return True

    def clear_format(self):
        sel = self.buf.get_selection_bounds()
        if not sel:
            return
        s, e = sel
        for n in self._names_in(s, e):
            if n in ("b", "i", "u", "s") or n.startswith(("font:", "size:", "fg:", "bg:")):
                self.buf.remove_tag_by_name(n, s, e)

    # ---- inserting objects
    def insert_image(self, data, width=None):
        loader = GdkPixbuf.PixbufLoader()
        loader.write(data)
        loader.close()
        pb = loader.get_pixbuf()
        maxw = self.view.text_width / self.zoom
        w = width or min(pb.get_width(), maxw)
        self._insert_pixbuf(pb, data, w)

    def _insert_pixbuf(self, pb, data, w, at=None):
        self.busy += 1
        try:
            return self._insert_pixbuf_raw(pb, data, w, at)
        finally:
            self.busy -= 1

    def _insert_pixbuf_raw(self, pb, data, w, at=None):
        z = self.zoom
        h = w * pb.get_height() / pb.get_width()
        shown = pb.scale_simple(max(1, int(w * z)), max(1, int(h * z)), GdkPixbuf.InterpType.BILINEAR)
        self.images[shown] = (data, w)
        it = at or self.buf.get_iter_at_mark(self.buf.get_insert())
        self.buf.insert_pixbuf(it, shown)

    def insert_table(self, rows):
        self.busy += 1
        try:
            return self._insert_table(rows)
        finally:
            self.busy -= 1

    def _insert_table(self, rows):
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        if not it.starts_line():
            self.buf.insert(it, "\n")
            it = self.buf.get_iter_at_mark(self.buf.get_insert())
        anchor = self.buf.create_child_anchor(it)
        tb = TableBlock(rows, int(self.view.text_width))
        self.anchors[anchor] = ("table", tb)
        self.view.add_child_at_anchor(tb, anchor)
        it = self.buf.get_iter_at_child_anchor(anchor)
        it.forward_char()
        self.buf.insert(it, "\n")

    def insert_break(self):
        self.busy += 1
        try:
            return self._insert_break()
        finally:
            self.busy -= 1

    def _insert_break(self):
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        if not it.starts_line():
            self.buf.insert(it, "\n")
            it = self.buf.get_iter_at_mark(self.buf.get_insert())
        anchor = self.buf.create_child_anchor(it)
        box = Gtk.Box(spacing=8)
        box.set_size_request(int(self.view.text_width), 18)
        for side in (0, 1):
            sep = Gtk.Separator()
            sep.set_valign(Gtk.Align.CENTER)
            box.pack_start(sep, True, True, 0)
            if side == 0:
                box.pack_start(label("Page break", "pbreak"), False, False, 0)
        box.show_all()
        self.anchors[anchor] = ("break", box)
        self.view.add_child_at_anchor(box, anchor)
        it = self.buf.get_iter_at_child_anchor(anchor)
        it.forward_char()
        self.buf.insert(it, "\n")

    # ---- model conversion
    def to_blocks(self):
        blocks = []
        buf = self.buf
        for ln in range(buf.get_line_count()):
            s = buf.get_iter_at_line(ln)
            anchor = s.get_child_anchor()
            if anchor is not None and anchor in self.anchors:
                kind, w = self.anchors[anchor]
                blocks.append({"t": "table", "rows": w.rows()} if kind == "table" else {"t": "break"})
                continue
            pp = self.para_props(ln)
            blk = {"t": "p", "style": pp["style"], "align": pp["align"], "list": pp["list"], "level": 0, "runs": []}
            it = s.copy()
            cur = None
            while not it.ends_line():
                if self._has_marker(it):
                    it.forward_char()
                    continue
                pb = it.get_pixbuf()
                if pb is not None:
                    data, w = self.images.get(pb, (None, None))
                    if data is None:
                        ok, b = pb.save_to_bufferv("png", [], [])
                        data, w = bytes(b), pb.get_width() / self.zoom
                    blk["runs"].append({"img": data, "w": w, "h": w * pb.get_height() / pb.get_width()})
                    cur = None
                    it.forward_char()
                    continue
                ch = it.get_char()
                props = self.char_props(it)
                key = tuple(sorted((k, v) for k, v in props.items() if k != "text"))
                if cur is not None and cur[0] == key:
                    cur[1]["text"] += ch
                else:
                    props["text"] = ch
                    cur = (key, props)
                    blk["runs"].append(props)
                it.forward_char()
            blocks.append(blk)
        # drop the empty line that always follows a table or page break
        out = []
        for i, b in enumerate(blocks):
            if b["t"] == "p" and not b["runs"] and i > 0 and blocks[i - 1]["t"] in ("table", "break") and b["style"] == "Normal":
                continue
            out.append(b)
        return out

    def from_blocks(self, blocks):
        self.busy += 1
        try:
            return self._from_blocks(blocks)
        finally:
            self.busy -= 1

    def _from_blocks(self, blocks):
        buf = self.buf
        buf.begin_not_undoable_action()
        buf.set_text("")
        for a, (kind, w) in list(self.anchors.items()):
            w.destroy()
        self.anchors.clear()
        self.images.clear()
        first = True
        prev = []
        for blk in blocks:
            if blk["t"] in ("table", "break"):
                if not first:
                    buf.insert_with_tags(buf.get_end_iter(), "\n", *prev)
                prev = []
                buf.place_cursor(buf.get_end_iter())
                if blk["t"] == "table":
                    anchor = buf.create_child_anchor(buf.get_end_iter())
                    tb = TableBlock(blk["rows"], int(self.view.text_width))
                    self.anchors[anchor] = ("table", tb)
                    self.view.add_child_at_anchor(tb, anchor)
                else:
                    self.insert_break_at_end()
                first = False
                continue
            if not first:
                buf.insert_with_tags(buf.get_end_iter(), "\n", *prev)
            first = False
            ln = buf.get_line_count() - 1
            ptags = [self.tag("style:" + blk["style"]), self.tag("align:" + blk["align"])]
            if blk["list"]:
                ptags.append(self.tag("list:" + blk["list"]))
                buf.insert_with_tags(buf.get_end_iter(), "•\t" if blk["list"] == "bullet" else "1.\t",
                                     self.tag("marker"), *ptags)
            for r in blk["runs"]:
                if "img" in r:
                    try:
                        loader = GdkPixbuf.PixbufLoader()
                        loader.write(r["img"])
                        loader.close()
                        self._insert_pixbuf(loader.get_pixbuf(), r["img"], min(r["w"], self.view.text_width / self.zoom),
                                            at=buf.get_end_iter())
                    except GLib.Error:
                        pass
                    continue
                tags = list(ptags)
                for k in ("b", "i", "u", "s"):
                    if r[k]:
                        tags.append(self.tag(k))
                if r["font"]:
                    tags.append(self.tag("font:" + r["font"]))
                if r["size"]:
                    tags.append(self.tag(f"size:{r['size']:g}"))
                if r["fg"]:
                    tags.append(self.tag("fg:" + r["fg"].upper()))
                if r["bg"]:
                    tags.append(self.tag("bg:" + r["bg"].upper()))
                buf.insert_with_tags(buf.get_end_iter(), r["text"], *tags)
            s, e = self.line_range(ln)
            for t in ptags:
                buf.apply_tag(t, s, e)
            prev = ptags
        self.renumber()
        buf.place_cursor(buf.get_start_iter())
        buf.end_not_undoable_action()
        buf.set_modified(False)

    def insert_break_at_end(self):
        self.busy += 1
        try:
            return self._insert_break_at_end()
        finally:
            self.busy -= 1

    def _insert_break_at_end(self):
        buf = self.buf
        anchor = buf.create_child_anchor(buf.get_end_iter())
        box = Gtk.Box(spacing=8)
        box.set_size_request(int(self.view.text_width), 18)
        sep = Gtk.Separator()
        sep.set_valign(Gtk.Align.CENTER)
        box.pack_start(sep, True, True, 0)
        box.pack_start(label("Page break", "pbreak"), False, False, 0)
        sep2 = Gtk.Separator()
        sep2.set_valign(Gtk.Align.CENTER)
        box.pack_start(sep2, True, True, 0)
        box.show_all()
        self.anchors[anchor] = ("break", box)
        self.view.add_child_at_anchor(box, anchor)


# ---------------------------------------------------------------- window
class WordWindow(Gtk.ApplicationWindow):
    def __init__(self, app, path=None):
        super().__init__(application=app)
        self.app = app
        self.st = app.settings
        self.path = None
        self.pending = {}          # formatting chosen with nothing selected, used for the next typing
        self.updating = False
        self.set_icon_name("pi-word")
        add_cls(self, "fx")
        self.set_default_size(self.st["width"], self.st["height"])
        if self.st.get("max"):
            self.maximize()
        self.connect("delete-event", self._on_close)
        self.connect("configure-event", self._cfg)
        self.connect("key-press-event", self._key)
        tb = WinTitlebar(self)
        t, self.title_lb = app_title("Document1 - Word", draw_logo)
        tb.pack_start(t)
        qs = Gtk.Box(spacing=0)
        qs.set_margin_start(12)
        sv = Gtk.Button()
        add_cls(sv, "savebtn")
        svb = Gtk.Box(spacing=6)
        svb.pack_start(Icon("save", 14), False, False, 0)
        svb.pack_start(Gtk.Label(label="Save"), False, False, 0)
        sv.add(svb)
        sv.set_tooltip_text("Save (Ctrl+S)")
        sv.connect("clicked", lambda w: self.save())
        qs.pack_start(sv, False, False, 4)
        qs.pack_start(icon_button("settings", lambda w: self.settings_dialog(), tip="Settings"), False, False, 0)
        qs.pack_start(icon_button("undo", lambda w: self.undo(), tip="Undo (Ctrl+Z)"), False, False, 0)
        qs.pack_start(icon_button("redo", lambda w: self.redo(), tip="Redo (Ctrl+Y)"), False, False, 0)
        tb.pack_start(qs)
        tb.show_all()

        root = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        self.tabs = Gtk.Box()
        add_cls(self.tabs, "ribbon-tabs")
        self.ribbon = Gtk.Stack()
        self.ribbon.set_transition_type(Gtk.StackTransitionType.NONE)
        self.ribbon.set_vhomogeneous(False)
        self.ribbon.set_hhomogeneous(False)
        self.tab_btns = {}
        fb = Gtk.Button(label="File")
        add_cls(fb, "rtab", "file")
        fb.connect("clicked", self.file_menu)
        self.tabs.pack_start(fb, False, False, 0)
        for key, name, builder in (("home", "Home", self.rib_home), ("insert", "Insert", self.rib_insert),
                                   ("layout", "Layout", self.rib_layout), ("view", "View", self.rib_view)):
            b = Gtk.Button(label=name)
            add_cls(b, "rtab")
            b.connect("clicked", lambda w, k=key: self.show_tab(k))
            self.tabs.pack_start(b, False, False, 0)
            self.tab_btns[key] = b
            box = Gtk.Box(spacing=2)
            add_cls(box, "ribbon")
            builder(box)
            self.ribbon.add_named(box, key)
        root.pack_start(self.tabs, False, False, 0)
        root.pack_start(self.ribbon, False, False, 0)

        # paper
        self.ov = Gtk.Overlay()
        self.sw = Gtk.ScrolledWindow()
        add_cls(self.sw, "paper-bg")
        self.sw.set_policy(Gtk.PolicyType.AUTOMATIC, Gtk.PolicyType.AUTOMATIC)
        outer = Gtk.Box(orientation=Gtk.Orientation.VERTICAL)
        add_cls(outer, "paper-bg")
        self.paper = Gtk.Box()
        add_cls(self.paper, "paper")
        self.paper.set_halign(Gtk.Align.CENTER)
        self.paper.set_margin_top(24)
        self.paper.set_margin_bottom(40)
        self.buf = GtkSource.Buffer()
        self.buf.set_highlight_syntax(False)
        self.buf.set_highlight_matching_brackets(False)
        self.buf.set_max_undo_levels(500)
        self.view = GtkSource.View(buffer=self.buf)
        add_cls(self.view, "doc")
        self.view.set_wrap_mode(Gtk.WrapMode.WORD_CHAR)
        self.view.text_width = 600
        self.view.set_pixels_below_lines(int(8 * PT))
        self.doc = Doc(self.view)
        self.paper.pack_start(self.view, True, True, 0)
        outer.pack_start(self.paper, False, False, 0)
        self.sw.add(outer)
        self.ov.add(self.sw)
        self.findbar = self._build_find()
        self.ov.add_overlay(self.findbar)
        root.pack_start(self.ov, True, True, 0)

        sb = Gtk.Box(spacing=16)
        self.statusbar = sb
        add_cls(sb, "status")
        self.st_page = label("", "sec")
        self.st_words = label("", "sec")
        sb.pack_start(self.st_page, False, False, 0)
        sb.pack_start(self.st_words, False, False, 0)
        self.zoom_lb = label("", "sec")
        sb.pack_end(self.zoom_lb, False, False, 0)
        self.zoom_sc = Gtk.Scale.new_with_range(Gtk.Orientation.HORIZONTAL, 50, 200, 10)
        self.zoom_sc.set_draw_value(False)
        self.zoom_sc.set_size_request(140, -1)
        self.zoom_sc.set_value(self.st.get("zoom", 100))
        self.zoom_sc.connect("value-changed", lambda w: self.set_zoom(w.get_value()))
        sb.pack_end(self.zoom_sc, False, False, 0)
        fitb = Gtk.Button(label="Fit width")
        add_cls(fitb, "rb")
        fitb.set_tooltip_text("Make the page fill the window")
        fitb.connect("clicked", lambda w: self.fit_width())
        sb.pack_end(fitb, False, False, 0)
        root.pack_start(sb, False, False, 0)
        self.add(root)
        root.show_all()
        self.findbar.hide()

        self.buf.connect("insert-text", self._before_insert)
        self.buf.connect_after("insert-text", self._after_insert)
        self.buf.connect("mark-set", lambda b, it, mark: self._cursor_moved() if mark == b.get_insert() else None)
        self.buf.connect("changed", lambda b: self._changed())
        self.buf.connect("modified-changed", lambda b: self.update_title())
        self.view.connect("key-press-event", self._view_key)
        self.apply_page()
        self.set_zoom(self.st.get("zoom", 100))
        self.new_doc()
        self.show_tab("home")
        self.apply_prefs()
        sz = self.st.get("startzoom", "last")
        if sz == "100":
            self.zoom_sc.set_value(100)
        elif sz == "fit":
            GLib.timeout_add(300, lambda: (self.fit_width(), False)[1])
        if path:
            GLib.idle_add(lambda: (self.open_path(path), False)[1])

    # ---------------- ribbon
    def show_tab(self, key):
        for k, b in self.tab_btns.items():
            (b.get_style_context().add_class if k == key else b.get_style_context().remove_class)("sel")
        self.ribbon.set_visible_child_name(key)

    def rsep(self, box):
        s = Gtk.Box()
        add_cls(s, "rsep")
        box.pack_start(s, False, False, 0)

    def group(self, box, caption, sep=True):
        """A ribbon group: content on top, caption underneath (like Word)."""
        if sep and box.get_children():
            self.rsep(box)
        g = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=2)
        add_cls(g, "rgroup")
        inner = Gtk.Box(spacing=2)
        g.pack_start(inner, True, True, 0)
        cap = Gtk.Label(label=caption)
        add_cls(cap, "rgcap")
        g.pack_end(cap, False, False, 0)
        box.pack_start(g, False, False, 0)
        return inner

    def rows(self, box):
        """Two stacked rows inside a group."""
        col = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
        col.set_valign(Gtk.Align.CENTER)
        a, b = Gtk.Box(spacing=2), Gtk.Box(spacing=2)
        col.pack_start(a, False, False, 0)
        col.pack_start(b, False, False, 0)
        box.pack_start(col, False, False, 0)
        return a, b

    def bigbtn(self, box, icon, text, tip, cb):
        b = Gtk.Button()
        add_cls(b, "rbig")
        v = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
        if icon:
            ic = Icon(icon, 32)
            ic.set_halign(Gtk.Align.CENTER)
            v.pack_start(ic, False, False, 0)
        v.pack_start(Gtk.Label(label=text), False, False, 0)
        b.add(v)
        b.set_tooltip_text(tip)
        b.connect("clicked", lambda w: (cb(), self.view.grab_focus()))
        box.pack_start(b, False, False, 0)
        return b

    def rbtn(self, box, icon, tip, cb, text=None, toggle_key=None):  # noqa
        b = Gtk.Button()
        add_cls(b, "rb")
        h = Gtk.Box(spacing=6)
        if icon:
            h.pack_start(Icon(icon, 20), False, False, 0)
        if text:
            h.pack_start(Gtk.Label(label=text), False, False, 0)
        b.add(h)
        b.set_tooltip_text(tip)
        b.connect("clicked", lambda w: (cb(), self.view.grab_focus()))
        box.pack_start(b, False, False, 0)
        return b

    def letter_btn(self, box, text, markup, tip, key):
        b = Gtk.Button()
        add_cls(b, "rb")
        lb = Gtk.Label()
        lb.set_markup(markup)
        b.add(lb)
        b.set_tooltip_text(tip)
        b.connect("clicked", lambda w: (self.toggle(key), self.view.grab_focus()))
        box.pack_start(b, False, False, 0)
        return b

    def rib_home(self, box):
        g = self.group(box, "Clipboard", sep=False)
        self.bigbtn(g, "paste", "Paste", "Paste (Ctrl+V)", lambda: self.view.emit("paste-clipboard"))
        r1, r2 = self.rows(g)
        self.rbtn(r1, "cut", "Cut (Ctrl+X)", lambda: self.view.emit("cut-clipboard"), text="Cut")
        self.rbtn(r2, "copy", "Copy (Ctrl+C)", lambda: self.view.emit("copy-clipboard"), text="Copy")

        g = self.group(box, "Font")
        r1, r2 = self.rows(g)
        self.font_cb = Gtk.ComboBoxText.new_with_entry()
        add_cls(self.font_cb, "fontbox")
        for f in FONTS:
            self.font_cb.append_text(f)
        self.font_cb.get_child().set_width_chars(15)
        self.font_cb.set_tooltip_text("Font")
        self.font_cb.connect("changed", self._font_changed)
        r1.pack_start(self.font_cb, False, False, 0)
        self.size_cb = Gtk.ComboBoxText.new_with_entry()
        add_cls(self.size_cb, "sizebox")
        for sz in SIZES:
            self.size_cb.append_text(f"{sz:g}")
        self.size_cb.get_child().set_width_chars(4)
        self.size_cb.set_tooltip_text("Font size")
        self.size_cb.connect("changed", self._size_changed)
        r1.pack_start(self.size_cb, False, False, 4)
        self.rbtn(r1, "clearfmt", "Clear formatting", self.clear_format)
        self.fmt_btns = {}
        for key, mk, tip in (("b", "<b>B</b>", "Bold (Ctrl+B)"), ("i", "<i>I</i>", "Italic (Ctrl+I)"),
                             ("u", "<u>U</u>", "Underline (Ctrl+U)"), ("s", "<s>ab</s>", "Strikethrough")):
            self.fmt_btns[key] = self.letter_btn(r2, None, mk, tip, key)
        self.rbtn(r2, "fcolor", "Font color", lambda: None).connect("clicked", lambda w: self.color_menu(w, "fg"))
        self.rbtn(r2, "hilite", "Highlight", lambda: None).connect("clicked", lambda w: self.color_menu(w, "bg"))

        g = self.group(box, "Paragraph")
        r1, r2 = self.rows(g)
        self.list_btns = {"bullet": self.rbtn(r1, "bullets", "Bullets", lambda: self.set_list("bullet"), text="Bullets"),
                          "number": self.rbtn(r1, "numbers", "Numbering", lambda: self.set_list("number"), text="Numbers")}
        self.align_btns = {}
        for a_, tip in (("left", "Align left (Ctrl+L)"), ("center", "Center (Ctrl+E)"), ("right", "Align right (Ctrl+R)"),
                        ("fill", "Justify (Ctrl+J)")):
            self.align_btns[a_] = self.rbtn(r2, "al-" + a_, tip, lambda a_=a_: self.set_align(a_))

        g = self.group(box, "Styles")
        self.style_btns = {}
        for name in ("Normal", "Title", "Heading 1", "Heading 2", "Heading 3", "Quote"):
            b_ = Gtk.Button()
            add_cls(b_, "style-chip")
            st = STYLES[name]
            lb = Gtk.Label()
            weight = "bold" if st[2] else "normal"
            ital = ' style="italic"' if st[3] else ""
            color = st[4] or "#202020"
            lb.set_markup(f'<span font_family="{font_for(st[0])}" size="{min(st[1], 14) * 1024:.0f}" weight="{weight}" '
                          f'foreground="{color}"{ital}>{name}</span>')
            b_.add(lb)
            b_.set_tooltip_text(f"Make this paragraph {name}")
            b_.set_valign(Gtk.Align.CENTER)
            b_.connect("clicked", lambda w, n=name: (self.set_style(n), self.view.grab_focus()))
            g.pack_start(b_, False, False, 2)
            self.style_btns[name] = b_

        g = self.group(box, "Editing")
        self.bigbtn(g, "search", "Find", "Find (Ctrl+F)", lambda: self.show_find(False))
        self.bigbtn(g, "replace", "Replace", "Replace (Ctrl+H)", lambda: self.show_find(True))

    def rib_insert(self, box):
        g = self.group(box, "Pages and media", sep=False)
        self.bigbtn(g, "image", "Picture", "Insert a picture", self.insert_picture)
        self.bigbtn(g, "table", "Table", "Insert a table", self.insert_table)
        self.bigbtn(g, "pbreak", "Page break", "Start the next part on a new page (Ctrl+Enter)",
                    lambda: self.doc.insert_break())
        g = self.group(box, "Text")
        self.bigbtn(g, "history", "Date and time", "Insert the date and time", self.insert_date)
        self.bigbtn(g, None, "Symbol", "Insert a symbol", lambda: None).connect("clicked", self.symbol_menu)

    def rib_layout(self, box):
        g = self.group(box, "Page setup", sep=False)
        r1, r2 = self.rows(g)
        r1.pack_start(label("Paper size  ", "sec"), False, False, 4)
        self.page_cb = Gtk.ComboBoxText()
        for k, (w, h, name) in PAGES.items():
            self.page_cb.append(k, name)
        self.page_cb.set_active_id(self.st.get("page", "letter"))
        self.page_cb.connect("changed", lambda w: (self.st.update(page=w.get_active_id()), self.apply_page()))
        r1.pack_start(self.page_cb, False, False, 0)
        r2.pack_start(label("Margins      ", "sec"), False, False, 4)
        self.margin_cb = Gtk.ComboBoxText()
        for k, (v, name) in MARGINS.items():
            self.margin_cb.append(k, name)
        self.margin_cb.set_active_id(self.st.get("margins", "normal"))
        self.margin_cb.connect("changed", lambda w: (self.st.update(margins=w.get_active_id()), self.apply_page()))
        r2.pack_start(self.margin_cb, False, False, 0)

    def rib_view(self, box):
        g = self.group(box, "Zoom", sep=False)
        self.bigbtn(g, "zoomout", "Smaller", "Zoom out", lambda: self.zoom_sc.set_value(self.zoom_sc.get_value() - 10))
        self.bigbtn(g, "zoomin", "Bigger", "Zoom in", lambda: self.zoom_sc.set_value(self.zoom_sc.get_value() + 10))
        self.bigbtn(g, None, "100%", "Zoom to 100%", lambda: self.zoom_sc.set_value(100))
        self.bigbtn(g, None, "Fit width", "Make the page fill the window", self.fit_width)
        g = self.group(box, "Tools")
        self.bigbtn(g, None, "Word count", "Count words and characters", self.word_count_dialog)
        self.bigbtn(g, "settings", "Settings", "Theme, colors, sizes and more", self.settings_dialog)

    def apply_prefs(self):
        self.statusbar.set_visible(bool(self.st.get("statusbar", True)))
        self.ribbon.set_visible(bool(self.st.get("ribbon", True)))
        if getattr(self, "_autosave_id", None):
            GLib.source_remove(self._autosave_id)
            self._autosave_id = None
        mins = int(self.st.get("autosave", 0) or 0)
        if mins:
            self._autosave_id = GLib.timeout_add_seconds(mins * 60, self._autosave_tick)

    def _autosave_tick(self):
        if self.path and self.buf.get_modified() and self.path.lower().endswith((".docx", ".txt")):
            try:
                self.write(self.path)
            except Exception:
                pass
        return True

    def settings_dialog(self):
        dlg = Gtk.Dialog(title="Settings", transient_for=self, modal=True)
        add_cls(dlg, "fx-dialog")
        dlg.set_default_size(460, -1)
        grid = Gtk.Grid(column_spacing=18, row_spacing=12, margin=20)
        dlg.get_content_area().add(grid)
        row = [0]

        def heading(text):
            lb = Gtk.Label(xalign=0)
            lb.set_markup(f"<b>{text}</b>")
            grid.attach(lb, 0, row[0], 2, 1)
            row[0] += 1

        def choice(text, key, opts):
            grid.attach(Gtk.Label(label=text, xalign=0, hexpand=True), 0, row[0], 1, 1)
            cb = Gtk.ComboBoxText()
            for k, name in opts:
                cb.append(k, name)
            cb.set_active_id(str(self.st.get(key)))
            cb.connect("changed", lambda w: self._set_pref(key, w.get_active_id()))
            grid.attach(cb, 1, row[0], 1, 1)
            row[0] += 1

        def toggle(text, key):
            grid.attach(Gtk.Label(label=text, xalign=0, hexpand=True), 0, row[0], 1, 1)
            sw = Gtk.Switch(halign=Gtk.Align.END)
            sw.set_active(bool(self.st.get(key, True)))
            sw.connect("notify::active", lambda w, p: self._set_pref(key, w.get_active()))
            grid.attach(sw, 1, row[0], 1, 1)
            row[0] += 1

        heading("Look")
        choice("Theme", "theme", [("dark", "Dark"), ("light", "Light")])
        choice("Accent color", "accent", [(k, v[3]) for k, v in ACCENTS.items()])
        choice("Interface size", "uisize", [(k, v[1]) for k, v in UISIZES.items()])
        choice("Page color", "paper", [(k, v[1]) for k, v in PAPERS.items()])
        heading("Layout")
        toggle("Show the ribbon", "ribbon")
        toggle("Show the status bar", "statusbar")
        choice("Zoom when opening", "startzoom", [("last", "Same as last time"), ("fit", "Fit width"), ("100", "100%")])
        heading("Saving")
        choice("Auto-save", "autosave", [("0", "Off"), ("1", "Every minute"), ("5", "Every 5 minutes"), ("10", "Every 10 minutes")])
        choice("Paper size for new files", "page", [(k, v[2]) for k, v in PAGES.items()])
        choice("Margins for new files", "margins", [(k, v[1]) for k, v in MARGINS.items()])
        dlg.add_button("Done", Gtk.ResponseType.CLOSE)
        dlg.show_all()
        dlg.run()
        dlg.destroy()

    def _set_pref(self, key, val):
        if key == "autosave":
            val = int(val)
        self.st[key] = val
        self.st.save()
        if key in ("theme", "accent", "uisize", "paper"):
            apply_theme(self.st)
        for w in self.app.get_windows():
            if isinstance(w, WordWindow):
                if key == "page":
                    w.page_cb.set_active_id(val)
                elif key == "margins":
                    w.margin_cb.set_active_id(val)
                w.apply_prefs()
                w.queue_draw()

    def fit_width(self):
        w_in = PAGES.get(self.st.get("page", "letter"), PAGES["letter"])[0]
        avail = self.sw.get_allocated_width() - 80
        if avail > 100:
            self.zoom_sc.set_value(max(50, min(200, avail / (w_in * PX_PER_IN) * 100)))

    # ---------------- page / zoom
    def apply_page(self):
        pw, ph, _ = PAGES[self.st.get("page", "letter")]
        m = MARGINS[self.st.get("margins", "normal")][0]
        z = self.doc.zoom
        W = int(pw * PX_PER_IN * z)
        mpx = int(m * PX_PER_IN * z)
        self.paper.set_size_request(W, int(ph * PX_PER_IN * z))
        self.view.set_left_margin(mpx)
        self.view.set_right_margin(mpx)
        self.view.set_top_margin(mpx)
        self.view.set_bottom_margin(mpx)
        self.view.text_width = W - 2 * mpx
        self.doc.rezoom(z, mpx)
        for a, (kind, w) in self.doc.anchors.items():
            w.set_size_request(int(self.view.text_width), -1 if kind == "table" else 18)

    def set_zoom(self, pct):
        pct = int(round(pct / 10) * 10)
        self.st["zoom"] = pct
        z = pct / 100
        # images are rescaled by rebuilding the document from its model
        blocks = self.doc.to_blocks() if self.doc.images and abs(z - self.doc.zoom) > 0.01 else None
        mod = self.buf.get_modified()
        self.doc.rezoom(z)
        self.view.set_pixels_below_lines(int(8 * PT * z))
        base = Pango.FontDescription(f"{font_for('Calibri')} {11 * z:.1f}")
        self.view.override_font(base)
        self.apply_page()
        if blocks is not None:
            pos = self.buf.get_iter_at_mark(self.buf.get_insert()).get_offset()
            self.doc.from_blocks(blocks)
            self.buf.place_cursor(self.buf.get_iter_at_offset(pos))
            self.buf.set_modified(mod)
        self.zoom_lb.set_text(f"{pct}%")

    # ---------------- formatting
    def sel(self):
        return self.buf.get_selection_bounds()

    def toggle(self, key):
        if not self.doc.toggle_char(key):
            cur = self._props_at_cursor()
            self.pending[key] = not (self.pending.get(key) if key in self.pending else cur[key])
        self._cursor_moved()

    def _font_changed(self, cb):
        if self.updating:
            return
        name = cb.get_active_text() or cb.get_child().get_text()
        if not name or cb.get_active() < 0:
            return
        if not self.doc.set_char("font:", name):
            self.pending["font"] = name
        self.view.grab_focus()

    def _size_changed(self, cb):
        if self.updating:
            return
        try:
            v = float((cb.get_active_text() or cb.get_child().get_text()).strip())
        except ValueError:
            return
        if cb.get_active() < 0 and not cb.get_child().has_focus():
            return
        if not 1 <= v <= 400:
            return
        if not self.doc.set_char("size:", f"{v:g}"):
            self.pending["size"] = v
        if cb.get_active() >= 0:
            self.view.grab_focus()

    def color_menu(self, w, kind):
        if kind == "fg":
            items = [{"label": "Automatic", "cb": lambda: self.set_color("fg", None)}, None]
            items += [{"label": c, "pixbuf": self._swatch(c), "cb": lambda c=c: self.set_color("fg", c)} for c in TEXT_COLORS]
        else:
            items = [{"label": "No color", "cb": lambda: self.set_color("bg", None)}, None]
            items += [{"label": n, "pixbuf": self._swatch(c), "cb": lambda c=c: self.set_color("bg", c)}
                      for n, c in (("Yellow", "#FFFF00"), ("Bright green", "#00FF00"), ("Turquoise", "#00FFFF"),
                                   ("Pink", "#FF00FF"), ("Red", "#FF0000"), ("Gray", "#C0C0C0"))]
        popup_menu(build_menu(items), w)

    @staticmethod
    def _swatch(c):
        pb = GdkPixbuf.Pixbuf.new(GdkPixbuf.Colorspace.RGB, False, 8, 16, 16)
        r, g, b = (int(c[i:i + 2], 16) for i in (1, 3, 5))
        pb.fill((r << 24) | (g << 16) | (b << 8) | 0xFF)
        return pb

    def set_color(self, kind, c):
        if not self.doc.set_char(kind + ":", c.upper() if c else None):
            self.pending[kind] = c
        self.view.grab_focus()

    def clear_format(self):
        if self.sel():
            self.doc.clear_format()
        else:
            self.pending = {"b": False, "i": False, "u": False, "s": False, "font": None, "size": None, "fg": None, "bg": None}
        self._cursor_moved()

    def set_align(self, a):
        self.doc.set_para("align:", a)
        self._cursor_moved()

    def set_style(self, name):
        self.doc.set_para("style:", name)
        self._cursor_moved()

    def set_list(self, kind):
        self.doc.set_list(kind)
        self._cursor_moved()

    # ---------------- typing carries formatting
    def _props_at_cursor(self):
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        prev = it.copy()
        if not prev.starts_line():
            prev.backward_char()
        return self.doc.char_props(prev)

    def _before_insert(self, buf, it, text, length):
        if self.doc.busy:
            return
        self._ins_offset = it.get_offset()
        prev = it.copy()
        if it.starts_line():
            self._carry = [t for t in it.get_tags() if t.props.name and not t.props.name == "marker"]
            if not self._carry and it.get_line() > 0:
                above = buf.get_iter_at_line(it.get_line() - 1)
                if not above.ends_line():
                    above.forward_to_line_end()
                if not above.starts_line():
                    above.backward_char()
                self._carry = [t for t in above.get_tags() if t.props.name and t.props.name != "marker"
                               and not t.props.name.startswith("list:")]
        else:
            prev.backward_char()
            self._carry = [t for t in prev.get_tags() if t.props.name and t.props.name != "marker"]

    def _after_insert(self, buf, it, text, length):
        if self.updating or self.doc.busy:
            return
        s = buf.get_iter_at_offset(self._ins_offset)
        e = it
        names = {t.props.name for t in self._carry}
        for t in self._carry:
            buf.apply_tag(t, s, e)
        for k, v in self.pending.items():
            if k in ("b", "i", "u", "s"):
                (buf.apply_tag_by_name if v else buf.remove_tag_by_name)(k, s, e)
            else:
                prefix = {"font": "font:", "size": "size:", "fg": "fg:", "bg": "bg:"}[k]
                for n in names:
                    if n.startswith(prefix):
                        buf.remove_tag_by_name(n, s, e)
                if v:
                    buf.apply_tag(self.doc.tag(prefix + (f"{v:g}" if k == "size" else str(v).upper() if k in ("fg", "bg") else v)), s, e)
        self.pending = {}
        if "\n" in text:
            GLib.idle_add(self._after_newline)

    def _after_newline(self):
        """Enter on an empty list item ends the list; new list items get a marker."""
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        ln = it.get_line()
        pp = self.doc.para_props(ln)
        self.updating = True
        if pp["list"] and not self.doc._has_marker(self.buf.get_iter_at_line(ln)):
            prev = self.buf.get_iter_at_line(ln - 1)
            pe = self.doc._after_marker(prev)
            if pe.ends_line() and self.doc._has_marker(prev):
                # Enter on an empty item ends the list: that item becomes a normal paragraph
                self.buf.delete(prev, pe)
                a = self.buf.get_iter_at_line(ln - 1)
                b = self.buf.get_iter_at_line(ln)
                self.buf.delete(a, b)
                s, e = self.doc.line_range(ln - 1)
                self.buf.remove_tag_by_name("list:" + pp["list"], s, e)
                self.buf.place_cursor(self.buf.get_iter_at_line(ln - 1))
            else:
                s = self.buf.get_iter_at_line(ln)
                tags = [t for t in s.get_tags() if t.props.name and t.props.name.startswith(("list:", "style:", "align:"))]
                self.buf.insert_with_tags(s, "•\t" if pp["list"] == "bullet" else "1.\t", self.doc.tag("marker"), *tags)
        # a heading is followed by normal text, like Word
        prevpp = self.doc.para_props(ln - 1) if ln > 0 else None
        if prevpp and prevpp["style"] in ("Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3") and \
                self.buf.get_iter_at_line(ln).ends_line():
            s, e = self.doc.line_range(ln)
            self.buf.remove_tag_by_name("style:" + prevpp["style"], s, e)
            self.buf.apply_tag(self.doc.tag("style:Normal"), s, e)
        self.updating = False
        self.doc.renumber()
        return False

    def _view_key(self, w, ev):
        ctrl = ev.state & Gdk.ModifierType.CONTROL_MASK
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        if ev.keyval == Gdk.KEY_BackSpace and not self.sel():
            ln = it.get_line()
            s = self.buf.get_iter_at_line(ln)
            if self.doc._has_marker(s) and it.equal(self.doc._after_marker(s)):
                self.buf.begin_user_action()
                self.buf.delete(s, self.doc._after_marker(s))
                pp = self.doc.para_props(ln)
                if pp["list"]:
                    a, b = self.doc.line_range(ln)
                    self.buf.remove_tag_by_name("list:" + pp["list"], a, b)
                self.buf.end_user_action()
                self.doc.renumber()
                return True
        if ev.keyval in (Gdk.KEY_Return, Gdk.KEY_KP_Enter) and ctrl:
            self.doc.insert_break()
            return True
        if ev.keyval == Gdk.KEY_Tab and self.doc.para_props(it.get_line())["list"]:
            return True
        return False

    # ---------------- status
    def _cursor_moved(self):
        props = self._props_at_cursor()
        props.update({k: v for k, v in self.pending.items()})
        for k, b in self.fmt_btns.items():
            (b.get_style_context().add_class if props.get(k) else b.get_style_context().remove_class)("on")
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        pp = self.doc.para_props(it.get_line())
        st = STYLES.get(pp["style"], STYLES["Normal"])
        self.updating = True
        self.font_cb.get_child().set_text(props.get("font") or st[0])
        self.size_cb.get_child().set_text(f"{props.get('size') or st[1]:g}")
        self.updating = False
        for a, b in self.align_btns.items():
            (b.get_style_context().add_class if pp["align"] == a else b.get_style_context().remove_class)("on")
        for k, b in self.list_btns.items():
            (b.get_style_context().add_class if pp["list"] == k else b.get_style_context().remove_class)("on")
        for n, b in self.style_btns.items():
            (b.get_style_context().add_class if pp["style"] == n else b.get_style_context().remove_class)("on")
        self._update_status()

    def _changed(self):
        GLib.idle_add(self._update_status)

    def _update_status(self):
        text = self.buf.get_text(self.buf.get_start_iter(), self.buf.get_end_iter(), False)
        words = len(re.findall(r"\w+", text))
        self.st_words.set_text(f"{words} word{'s' if words != 1 else ''}")
        _, ph, _ = PAGES[self.st.get("page", "letter")]
        m = MARGINS[self.st.get("margins", "normal")][0]
        page_h = (ph - 2 * m) * PX_PER_IN * self.doc.zoom
        it = self.buf.get_iter_at_mark(self.buf.get_insert())
        loc = self.view.get_iter_location(it)
        end = self.view.get_iter_location(self.buf.get_end_iter())
        pages = max(1, int((end.y + end.height) // page_h) + 1 + sum(1 for k, _ in self.doc.anchors.values() if k == "break"))
        cur = min(pages, int(loc.y // page_h) + 1)
        self.st_page.set_text(f"Page {cur} of {pages}")
        return False

    def word_count_dialog(self):
        text = self.buf.get_text(self.buf.get_start_iter(), self.buf.get_end_iter(), False)
        words = len(re.findall(r"\w+", text))
        chars = len(text.replace("\n", ""))
        nospace = len(re.sub(r"\s", "", text))
        paras = sum(1 for ln in text.split("\n") if ln.strip())
        info_dialog(self, "Word count", f"Words: {words}\nCharacters (no spaces): {nospace}\n"
                                        f"Characters (with spaces): {chars}\nParagraphs: {paras}")

    # ---------------- insert
    def insert_picture(self):
        dlg = Gtk.FileChooserNative.new("Insert picture", self, Gtk.FileChooserAction.OPEN, "Insert", "Cancel")
        f = Gtk.FileFilter()
        f.set_name("Pictures")
        f.add_pixbuf_formats()
        dlg.add_filter(f)
        dlg.set_current_folder(os.path.join(HOME, "Pictures"))
        if dlg.run() == Gtk.ResponseType.ACCEPT:
            try:
                with open(dlg.get_filename(), "rb") as fh:
                    data = fh.read()
                if not data.startswith((b"\x89PNG", b"\xff\xd8", b"GIF8", b"BM")):
                    pb = GdkPixbuf.Pixbuf.new_from_file(dlg.get_filename())
                    ok, b = pb.save_to_bufferv("png", [], [])
                    data = bytes(b)
                self.doc.insert_image(data)
            except (OSError, GLib.Error) as e:
                info_dialog(self, "Couldn't insert the picture", str(e))

    def insert_table(self):
        g = Gtk.Grid()
        g.set_column_spacing(10)
        g.set_row_spacing(8)
        cols = Gtk.SpinButton.new_with_range(1, 12, 1)
        cols.set_value(3)
        rows = Gtk.SpinButton.new_with_range(1, 60, 1)
        rows.set_value(3)
        g.attach(label("Columns"), 0, 0, 1, 1)
        g.attach(cols, 1, 0, 1, 1)
        g.attach(label("Rows"), 0, 1, 1, 1)
        g.attach(rows, 1, 1, 1, 1)
        dlg = WinDialog(self, "Insert table", primary="Insert", secondary="Cancel", width=320, extra=g)
        dlg.ask(lambda ok: ok and self.doc.insert_table([[""] * int(cols.get_value()) for _ in range(int(rows.get_value()))]))

    def insert_date(self):
        now = datetime.datetime.now()
        opts = [now.strftime("%B %d, %Y").replace(" 0", " "), now.strftime("%m/%d/%Y"), now.strftime("%A, %B %d, %Y").replace(" 0", " "),
                now.strftime("%I:%M %p").lstrip("0"), now.strftime("%B %d, %Y %I:%M %p").replace(" 0", " ")]
        popup_menu(build_menu([{"label": o, "cb": lambda o=o: self.buf.insert_at_cursor(o)} for o in opts]), self.tabs)

    def symbol_menu(self, w):
        syms = ["©", "®", "™", "°", "±", "×", "÷", "≠", "≤", "≥",
                "∞", "½", "¼", "€", "£", "¥", "•", "–", "—", "…",
                "←", "→", "↑", "↓", "✓", "π", "Ω", "µ", "§", "¶"]
        popup_menu(build_menu([{"label": s, "cb": lambda s=s: self.buf.insert_at_cursor(s)} for s in syms]), w)

    # ---------------- find / replace
    def _build_find(self):
        bar = Gtk.Box(spacing=6)
        add_cls(bar, "findbar")
        bar.set_halign(Gtk.Align.END)
        bar.set_valign(Gtk.Align.START)
        bar.set_margin_top(8)
        bar.set_margin_end(24)
        v = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=6)
        r1 = Gtk.Box(spacing=4)
        self.f_entry = Gtk.Entry()
        add_cls(self.f_entry, "field")
        self.f_entry.set_placeholder_text("Find")
        self.f_entry.set_width_chars(24)
        self.f_entry.connect("activate", lambda e: self.find_next())
        self.f_entry.connect("changed", lambda e: self.find_next(restart=True))
        r1.pack_start(self.f_entry, True, True, 0)
        r1.pack_start(icon_button("up", lambda w: self.find_next(back=True), tip="Previous"), False, False, 0)
        r1.pack_start(icon_button("chevdown", lambda w: self.find_next(), tip="Next"), False, False, 0)
        r1.pack_start(icon_button("close", lambda w: (bar.hide(), self.view.grab_focus()), tip="Close"), False, False, 0)
        v.pack_start(r1, False, False, 0)
        self.r_row = Gtk.Box(spacing=4)
        self.r_entry = Gtk.Entry()
        add_cls(self.r_entry, "field")
        self.r_entry.set_placeholder_text("Replace with")
        self.r_row.pack_start(self.r_entry, True, True, 0)
        b1 = Gtk.Button(label="Replace")
        add_cls(b1, "secondary")
        b1.connect("clicked", lambda w: self.replace_one())
        b2 = Gtk.Button(label="All")
        add_cls(b2, "secondary")
        b2.connect("clicked", lambda w: self.replace_all())
        self.r_row.pack_start(b1, False, False, 0)
        self.r_row.pack_start(b2, False, False, 0)
        v.pack_start(self.r_row, False, False, 0)
        self.f_info = label("", "ter")
        v.pack_start(self.f_info, False, False, 0)
        bar.pack_start(v, True, True, 0)
        bar.show_all()
        return bar

    def show_find(self, replace):
        self.findbar.show()
        self.r_row.set_visible(replace)
        s = self.sel()
        if s and s[0].get_line() == s[1].get_line():
            self.f_entry.set_text(self.buf.get_text(s[0], s[1], False))
        self.f_entry.grab_focus()

    def find_next(self, back=False, restart=False):
        q = self.f_entry.get_text()
        if not q:
            self.f_info.set_text("")
            return False
        flags = Gtk.TextSearchFlags.CASE_INSENSITIVE | Gtk.TextSearchFlags.VISIBLE_ONLY
        s = self.sel()
        if back:
            start = s[0] if s else self.buf.get_iter_at_mark(self.buf.get_insert())
            res = start.backward_search(q, flags, None) or self.buf.get_end_iter().backward_search(q, flags, None)
        else:
            start = (s[0] if restart else s[1]) if s else self.buf.get_iter_at_mark(self.buf.get_insert())
            res = start.forward_search(q, flags, None) or self.buf.get_start_iter().forward_search(q, flags, None)
        if res:
            self.buf.select_range(res[0], res[1])
            self.view.scroll_to_iter(res[0], 0.2, False, 0, 0)
            text = self.buf.get_text(self.buf.get_start_iter(), self.buf.get_end_iter(), False).lower()
            n = text.count(q.lower())
            self.f_info.set_text(f"{n} result{'s' if n != 1 else ''}")
            return True
        self.f_info.set_text("No results")
        return False

    def replace_one(self):
        s = self.sel()
        q = self.f_entry.get_text()
        if s and self.buf.get_text(s[0], s[1], False).lower() == q.lower():
            self.buf.begin_user_action()
            self.buf.delete(s[0], s[1])
            self.buf.insert_at_cursor(self.r_entry.get_text())
            self.buf.end_user_action()
        self.find_next()

    def replace_all(self):
        q, r = self.f_entry.get_text(), self.r_entry.get_text()
        if not q:
            return
        n = 0
        flags = Gtk.TextSearchFlags.CASE_INSENSITIVE | Gtk.TextSearchFlags.VISIBLE_ONLY
        self.buf.begin_user_action()
        it = self.buf.get_start_iter()
        while True:
            res = it.forward_search(q, flags, None)
            if not res:
                break
            a, b = res
            mark = self.buf.create_mark(None, a, True)
            self.buf.delete(a, b)
            self.buf.insert(self.buf.get_iter_at_mark(mark), r)
            it = self.buf.get_iter_at_mark(mark)
            it.forward_chars(len(r))
            self.buf.delete_mark(mark)
            n += 1
        self.buf.end_user_action()
        self.f_info.set_text(f"Replaced {n}")

    # ---------------- files
    def file_menu(self, w):
        recent = [p for p in self.st.get("recent", []) if os.path.exists(p)][:8]
        items = [{"label": "New", "icon": "new", "accel": "Ctrl+N", "cb": lambda: self.app.new_window()},
                 {"label": "Open...", "icon": "open", "accel": "Ctrl+O", "cb": self.open_dialog},
                 {"label": "Save", "icon": "save", "accel": "Ctrl+S", "cb": self.save},
                 {"label": "Save as...", "icon": "save", "accel": "Ctrl+Shift+S", "cb": self.save_as},
                 {"label": "Export as PDF...", "icon": "pdf", "cb": self.export_pdf}, None]
        if recent:
            items.append({"label": "Recent", "sub": [{"label": os.path.basename(p), "cb": lambda p=p: self.open_path(p)} for p in recent]})
            items.append(None)
        items.append({"label": "Settings", "icon": "settings", "cb": self.settings_dialog})
        items.append(None)
        items.append({"label": "Close", "icon": "close", "accel": "Ctrl+W", "cb": self.close})
        popup_menu(build_menu(items), w)

    def new_doc(self):
        self.doc.from_blocks([{"t": "p", "style": "Normal", "align": "left", "list": None, "level": 0, "runs": []}])
        self.path = None
        self.update_title()
        self._cursor_moved()

    def is_blank(self):
        return self.path is None and not self.buf.get_modified() and self.buf.get_char_count() == 0

    def update_title(self):
        name = os.path.basename(self.path) if self.path else "Document1"
        mod = "*" if self.buf.get_modified() else ""
        self.set_title(f"{mod}{name} - Word")
        self.title_lb.set_text(f"{mod}{name} - Word")

    def open_dialog(self):
        dlg = Gtk.FileChooserNative.new("Open", self, Gtk.FileChooserAction.OPEN, "Open", "Cancel")
        for name, pats in (("Word documents and text", ["*.docx", "*.txt"]), ("All files", ["*"])):
            f = Gtk.FileFilter()
            f.set_name(name)
            for p in pats:
                f.add_pattern(p)
            dlg.add_filter(f)
        dlg.set_current_folder(os.path.dirname(self.path) if self.path else os.path.join(HOME, "Documents"))
        if dlg.run() == Gtk.ResponseType.ACCEPT:
            path = dlg.get_filename()
            if self.is_blank():
                self.open_path(path)
            else:
                self.app.new_window(path)

    def open_path(self, path):
        try:
            if path.lower().endswith(".docx"):
                blocks, page = load_docx(path)
                if page:
                    for k, (w, h, _) in PAGES.items():
                        if abs(w - page[0]) < 0.1 and abs(h - page[1]) < 0.1:
                            self.page_cb.set_active_id(k)
                    best = min(MARGINS, key=lambda k: abs(MARGINS[k][0] - page[2]))
                    self.margin_cb.set_active_id(best)
            else:
                with open(path, encoding="utf-8", errors="replace") as f:
                    txt = f.read()
                blocks = [{"t": "p", "style": "Normal", "align": "left", "list": None, "level": 0, "runs": [new_run(ln)] if ln else []}
                          for ln in txt.split("\n")]
            self.doc.from_blocks(blocks)
        except Exception as e:
            info_dialog(self, "Couldn't open this file", f"{os.path.basename(path)}\n{e}")
            return
        self.path = path
        self._remember(path)
        self.update_title()
        self._cursor_moved()

    def _remember(self, path):
        r = [p for p in self.st.get("recent", []) if p != path]
        self.st["recent"] = [path] + r[:14]
        self.st.save()
        try:
            Gtk.RecentManager.get_default().add_item(GLib.filename_to_uri(path, None))
        except GLib.Error:
            pass

    def save(self):
        if not self.path or not self.path.lower().endswith((".docx", ".txt")):
            return self.save_as()
        return self.write(self.path)

    def save_as(self):
        dlg = Gtk.FileChooserNative.new("Save as", self, Gtk.FileChooserAction.SAVE, "Save", "Cancel")
        dlg.set_do_overwrite_confirmation(True)
        f = Gtk.FileFilter()
        f.set_name("Word document (.docx)")
        f.add_pattern("*.docx")
        dlg.add_filter(f)
        f2 = Gtk.FileFilter()
        f2.set_name("Plain text (.txt)")
        f2.add_pattern("*.txt")
        dlg.add_filter(f2)
        dlg.set_current_folder(os.path.dirname(self.path) if self.path else os.path.join(HOME, "Documents"))
        dlg.set_current_name(os.path.splitext(os.path.basename(self.path))[0] + ".docx" if self.path else "Document1.docx")
        if dlg.run() != Gtk.ResponseType.ACCEPT:
            return False
        path = dlg.get_filename()
        if dlg.get_filter() is f2 and not path.lower().endswith(".txt"):
            path += ".txt"
        elif not path.lower().endswith((".docx", ".txt")):
            path += ".docx"
        return self.write(path)

    def write(self, path):
        try:
            blocks = self.doc.to_blocks()
            if path.lower().endswith(".txt"):
                with open(path, "w", encoding="utf-8") as f:
                    f.write(self.buf.get_text(self.buf.get_start_iter(), self.buf.get_end_iter(), False))
            else:
                tmp = path + ".saving"
                save_docx(blocks, tmp, self.st.get("page", "letter"), self.st.get("margins", "normal"))
                os.replace(tmp, path)
        except Exception as e:
            info_dialog(self, "Couldn't save", str(e))
            return False
        self.path = path
        self.buf.set_modified(False)
        self._remember(path)
        self.update_title()
        return True

    def export_pdf(self):
        dlg = Gtk.FileChooserNative.new("Export as PDF", self, Gtk.FileChooserAction.SAVE, "Export", "Cancel")
        dlg.set_do_overwrite_confirmation(True)
        dlg.set_current_folder(os.path.dirname(self.path) if self.path else os.path.join(HOME, "Documents"))
        base = os.path.splitext(os.path.basename(self.path))[0] if self.path else "Document1"
        dlg.set_current_name(base + ".pdf")
        if dlg.run() != Gtk.ResponseType.ACCEPT:
            return
        path = dlg.get_filename()
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        try:
            render_pdf(self.doc.to_blocks(), path, self.st.get("page", "letter"), self.st.get("margins", "normal"))
        except Exception as e:
            info_dialog(self, "Couldn't export", str(e))
            return
        confirm(self, "Exported", os.path.basename(path) + " was saved.", "Open it",
                lambda ok: ok and subprocess.Popen(["xdg-open", path], start_new_session=True))

    # ---------------- misc
    def undo(self):
        if self.buf.can_undo():
            self.buf.undo()

    def redo(self):
        if self.buf.can_redo():
            self.buf.redo()

    def _key(self, w, ev):
        ctrl = ev.state & Gdk.ModifierType.CONTROL_MASK
        shift = ev.state & Gdk.ModifierType.SHIFT_MASK
        k = Gdk.keyval_to_lower(ev.keyval)
        if ev.keyval == Gdk.KEY_Escape and self.findbar.get_visible():
            self.findbar.hide()
            self.view.grab_focus()
            return True
        if not ctrl:
            return False
        acts = {Gdk.KEY_s: (self.save_as if shift else self.save), Gdk.KEY_o: self.open_dialog, Gdk.KEY_n: self.app.new_window,
                Gdk.KEY_w: self.close, Gdk.KEY_b: lambda: self.toggle("b"), Gdk.KEY_i: lambda: self.toggle("i"),
                Gdk.KEY_u: lambda: self.toggle("u"), Gdk.KEY_l: lambda: self.set_align("left"), Gdk.KEY_e: lambda: self.set_align("center"),
                Gdk.KEY_r: lambda: self.set_align("right"), Gdk.KEY_j: lambda: self.set_align("fill"),
                Gdk.KEY_f: lambda: self.show_find(False), Gdk.KEY_h: lambda: self.show_find(True),
                Gdk.KEY_z: self.undo, Gdk.KEY_y: self.redo, Gdk.KEY_p: self.export_pdf,
                Gdk.KEY_equal: lambda: self.zoom_sc.set_value(self.zoom_sc.get_value() + 10),
                Gdk.KEY_plus: lambda: self.zoom_sc.set_value(self.zoom_sc.get_value() + 10),
                Gdk.KEY_minus: lambda: self.zoom_sc.set_value(self.zoom_sc.get_value() - 10)}
        if k in acts:
            acts[k]()
            return True
        return False

    def _cfg(self, *a):
        if not self.is_maximized():
            self.st["width"], self.st["height"] = self.get_size()
        self.st["max"] = self.is_maximized()
        return False

    def _on_close(self, *a):
        self.st.save()
        if not self.buf.get_modified():
            return False
        name = os.path.basename(self.path) if self.path else "Document1"
        dlg = WinDialog(self, "Word", f"Do you want to save your changes to {name}?", primary="Save", secondary="Don't save")
        cancel = Gtk.Button(label="Cancel")
        add_cls(cancel, "secondary")
        cancel.connect("clicked", lambda w: (setattr(dlg, "cb", None), dlg.destroy()))
        dlg.foot.pack_start(cancel, True, True, 0)

        def done(ok):
            if ok and not self.save():
                return
            self.buf.set_modified(False)
            self.destroy()
        dlg.ask(done)
        return True


class WordApp(Gtk.Application):
    def __init__(self):
        super().__init__(application_id=APP_ID, flags=Gio.ApplicationFlags.HANDLES_COMMAND_LINE)

    def do_startup(self):
        Gtk.Application.do_startup(self)
        self.settings = JsonSettings("pi-word", DEFAULTS)
        apply_css(CSS)
        apply_theme(self.settings)

    def new_window(self, path=None):
        w = WordWindow(self, path)
        w.present()
        return w

    def do_command_line(self, cmd):
        files = [a for a in cmd.get_arguments()[1:] if not a.startswith("-")]
        if files:
            for f in files:
                p = cmd.create_file_for_arg(f).get_path()
                wins = [w for w in self.get_windows() if isinstance(w, WordWindow) and w.is_blank()]
                if wins:
                    wins[0].open_path(p)
                    wins[0].present()
                else:
                    self.new_window(p)
        else:
            self.new_window()
        return 0


def main():
    GLib.set_prgname("pi-word")
    GLib.set_application_name("Word")
    app = WordApp()
    signal.signal(signal.SIGINT, signal.SIG_DFL)
    return app.run(sys.argv)


if __name__ == "__main__":
    sys.exit(main())
