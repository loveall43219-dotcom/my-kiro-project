#!/usr/bin/env python3
"""
Build a McKinsey-style A4 portrait PPTX whitepaper from humanized-output.docx
without using python-pptx. The PPTX is constructed by assembling OOXML XML
parts and zipping them.

All text, tables and shapes are fully editable in PowerPoint.
"""
from __future__ import annotations
import os, io, zipfile, datetime, html, textwrap

# ---------------------------------------------------------------------------
# A4 portrait dimensions in EMU (1 cm = 360000 EMU, 1 inch = 914400 EMU)
# A4 = 21.0 cm x 29.7 cm
# ---------------------------------------------------------------------------
PAGE_W = 7560000          # 21.0 cm
PAGE_H = 10692000         # 29.7 cm

MARGIN_L = 540000         # 1.5 cm
MARGIN_R = 540000
MARGIN_T = 720000         # 2.0 cm
MARGIN_B = 720000
CONTENT_W = PAGE_W - MARGIN_L - MARGIN_R   # 6480000
CONTENT_H = PAGE_H - MARGIN_T - MARGIN_B   # 9252000

# McKinsey-inspired palette
COLOR_NAVY      = "051C2C"
COLOR_INK       = "1A1A1A"
COLOR_ACCENT    = "2251FF"     # primary blue
COLOR_ACCENT2   = "00A9E0"     # secondary cyan-blue
COLOR_GRAY_DK   = "595959"
COLOR_GRAY_MD   = "8C8C8C"
COLOR_GRAY_LT   = "D9D9D9"
COLOR_BG_SOFT   = "F4F5F7"
COLOR_DIVIDER   = "1F2A44"
COLOR_RED       = "C8102E"     # used sparingly for risk callouts
COLOR_AMBER     = "E89B0A"
COLOR_GREEN     = "1F8A4C"

FONT_HEAD = "Calibri"
FONT_BODY = "Calibri"

# ---------------------------------------------------------------------------
# Low-level XML helpers
# ---------------------------------------------------------------------------
def esc(s: str) -> str:
    return html.escape(s, quote=True)

def pt(v):  # convert points -> centipoints (sz="2400" = 24pt)
    return str(int(round(v * 100)))

def emu_cm(cm: float) -> int:
    return int(round(cm * 360000))

def emu_mm(mm: float) -> int:
    return int(round(mm * 36000))

# ---------------------------------------------------------------------------
# Counter for unique shape ids per slide
# ---------------------------------------------------------------------------
class IdGen:
    def __init__(self):
        self.n = 1
    def next(self):
        self.n += 1
        return self.n

# ---------------------------------------------------------------------------
# Shape primitives
# ---------------------------------------------------------------------------
def sp_rect(idg, x, y, w, h, fill=None, line=None, line_w=0):
    sid = idg.next()
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
    if line:
        line_xml = (f'<a:ln w="{line_w}"><a:solidFill>'
                    f'<a:srgbClr val="{line}"/></a:solidFill></a:ln>')
    else:
        line_xml = '<a:ln><a:noFill/></a:ln>'
    return f'''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{sid}" name="rect{sid}"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    {fill_xml}
    {line_xml}
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p>
  </p:txBody>
</p:sp>'''

def sp_line(idg, x1, y1, x2, y2, color=COLOR_GRAY_LT, weight=6350):
    sid = idg.next()
    x = min(x1, x2); y = min(y1, y2)
    w = abs(x2 - x1); h = abs(y2 - y1)
    flipH = ' flipH="1"' if x2 < x1 else ''
    flipV = ' flipV="1"' if y2 < y1 else ''
    return f'''<p:cxnSp>
  <p:nvCxnSpPr>
    <p:cNvPr id="{sid}" name="line{sid}"/>
    <p:cNvCxnSpPr/>
    <p:nvPr/>
  </p:nvCxnSpPr>
  <p:spPr>
    <a:xfrm{flipH}{flipV}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
    <a:ln w="{weight}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln>
  </p:spPr>
</p:cxnSp>'''

def _runs_xml(parts):
    """parts: list of (text, props_dict) where props_dict may include
       size (pt), bold, italic, color (hex), font, underline."""
    out = []
    for text, p in parts:
        sz = pt(p.get("size", 10))
        b = ' b="1"' if p.get("bold") else ''
        i = ' i="1"' if p.get("italic") else ''
        u = ' u="sng"' if p.get("underline") else ''
        color = p.get("color", COLOR_INK)
        font = p.get("font", FONT_BODY)
        spc = p.get("spc", 0)
        spc_attr = f' spc="{spc}"' if spc else ''
        out.append(
            f'<a:r><a:rPr lang="en-US" sz="{sz}"{b}{i}{u}{spc_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/>'
            f'<a:cs typeface="{font}"/>'
            f'</a:rPr><a:t>{esc(text)}</a:t></a:r>'
        )
    return "".join(out)

def _para(parts, *, align="l", bullet=None, indent=0, spc_before=0,
          spc_after=0, line_spc=110):
    """Build one <a:p>. parts is a list of (text, props) or [] for blank."""
    align_map = {"l": "l", "c": "ctr", "r": "r", "j": "just"}
    a = align_map.get(align, "l")
    pPr = []
    pPr.append(f'<a:lnSpc><a:spcPct val="{int(line_spc*1000)}"/></a:lnSpc>')
    if spc_before:
        pPr.append(f'<a:spcBef><a:spcPts val="{int(spc_before*100)}"/></a:spcBef>')
    if spc_after:
        pPr.append(f'<a:spcAft><a:spcPts val="{int(spc_after*100)}"/></a:spcAft>')
    bullet_xml = ""
    margL_attr = ""
    indent_attr = ""
    if bullet == "dot":
        margL_attr = ' marL="171450"'
        indent_attr = ' indent="-171450"'
        bullet_xml = (
            '<a:buClr><a:srgbClr val="' + COLOR_ACCENT + '"/></a:buClr>'
            f'<a:buFont typeface="{FONT_BODY}" pitchFamily="34" charset="0"/>'
            '<a:buChar char="\u2022"/>'
        )
    elif bullet == "dash":
        margL_attr = ' marL="171450"'
        indent_attr = ' indent="-171450"'
        bullet_xml = (
            '<a:buClr><a:srgbClr val="' + COLOR_GRAY_DK + '"/></a:buClr>'
            f'<a:buFont typeface="{FONT_BODY}"/>'
            '<a:buChar char="\u2013"/>'
        )
    elif bullet == "num":
        margL_attr = ' marL="228600"'
        indent_attr = ' indent="-228600"'
        bullet_xml = (
            '<a:buClr><a:srgbClr val="' + COLOR_ACCENT + '"/></a:buClr>'
            '<a:buFont typeface="Calibri"/>'
            '<a:buAutoNum type="arabicPeriod"/>'
        )
    elif bullet is None and indent:
        margL_attr = f' marL="{indent}"'

    pPrAttrs = (f'<a:pPr algn="{a}"{margL_attr}{indent_attr}>'
                + "".join(pPr) + bullet_xml + '</a:pPr>')
    runs = _runs_xml(parts) if parts else '<a:endParaRPr lang="en-US"/>'
    return f'<a:p>{pPrAttrs}{runs}</a:p>'

def text_box(idg, x, y, w, h, paragraphs, *, anchor="t", auto_fit=False,
             margins=(91440, 91440, 91440, 91440), name=None):
    """paragraphs: list of dicts:
       {"runs":[(t,p),...], "align":"l", "bullet":None, "size":10, ...}
       or already-built _para via "raw":string."""
    sid = idg.next()
    nm = name or f"tx{sid}"
    body_paras = []
    for para in paragraphs:
        if isinstance(para, str):
            body_paras.append(para)
            continue
        body_paras.append(_para(
            para.get("runs", []),
            align=para.get("align", "l"),
            bullet=para.get("bullet"),
            indent=para.get("indent", 0),
            spc_before=para.get("spc_before", 0),
            spc_after=para.get("spc_after", 0),
            line_spc=para.get("line_spc", 110),
        ))
    autofit_xml = '<a:normAutofit/>' if auto_fit else '<a:noAutofit/>'
    lIns, tIns, rIns, bIns = margins
    return f'''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{sid}" name="{nm}"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" lIns="{lIns}" tIns="{tIns}" rIns="{rIns}" bIns="{bIns}" anchor="{anchor}">{autofit_xml}</a:bodyPr>
    <a:lstStyle/>
    {''.join(body_paras)}
  </p:txBody>
</p:sp>'''

# ---------------------------------------------------------------------------
# Editable native PowerPoint table
# ---------------------------------------------------------------------------
def table(idg, x, y, w, col_widths, rows, *,
          header_fill=COLOR_NAVY, header_color="FFFFFF",
          band_fill=COLOR_BG_SOFT, body_color=COLOR_INK,
          row_h=360000, header_h=420000, font=FONT_BODY,
          header_size=10, body_size=9, first_col_bold=False):
    """rows: list[list[str|list[(text,props)]]]; first row = header."""
    sid = idg.next()
    assert sum(col_widths) == w, "col_widths must sum to w"
    n_cols = len(col_widths)
    h = header_h + row_h * (len(rows) - 1)
    # Build grid
    grid = "".join(f'<a:gridCol w="{cw}"><a:extLst><a:ext uri="{{9D8B030D-6E8A-4147-A177-3AD203B41FA5}}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="{i+1}"/></a:ext></a:extLst></a:gridCol>'
                   for i, cw in enumerate(col_widths))
    rows_xml_parts = []
    for ri, row in enumerate(rows):
        is_header = (ri == 0)
        rh = header_h if is_header else row_h
        cells = []
        for ci, cell in enumerate(row):
            # cell may be string or list of (text,props)
            if isinstance(cell, str):
                if is_header:
                    parts = [(cell, dict(size=header_size, bold=True,
                                         color=header_color, font=font))]
                else:
                    p = dict(size=body_size, color=body_color, font=font)
                    if first_col_bold and ci == 0:
                        p["bold"] = True
                    parts = [(cell, p)]
            else:
                parts = cell
            # cell fill
            if is_header:
                fill = header_fill
            else:
                fill = band_fill if ri % 2 == 0 else "FFFFFF"
            tcPr = (
                f'<a:lnL w="0"><a:noFill/></a:lnL>'
                f'<a:lnR w="0"><a:noFill/></a:lnR>'
                f'<a:lnT w="6350"><a:solidFill><a:srgbClr val="{COLOR_GRAY_LT}"/></a:solidFill></a:lnT>'
                f'<a:lnB w="6350"><a:solidFill><a:srgbClr val="{COLOR_GRAY_LT}"/></a:solidFill></a:lnB>'
                f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
            )
            # paragraph(s) inside cell
            if isinstance(parts, list) and parts and isinstance(parts[0], dict):
                # already paragraph objects
                paras = []
                for para in parts:
                    paras.append(_para(
                        para.get("runs", []),
                        align=para.get("align", "l"),
                        bullet=para.get("bullet"),
                        line_spc=para.get("line_spc", 110),
                    ))
                cell_paras = "".join(paras)
            else:
                cell_paras = _para(parts, align="l" if not is_header else "l",
                                   line_spc=110)
            anchor = "ctr"
            cells.append(
                f'<a:tc><a:txBody><a:bodyPr wrap="square" anchor="{anchor}" '
                f'lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>'
                f'<a:lstStyle/>{cell_paras}</a:txBody>'
                f'<a:tcPr>{tcPr}</a:tcPr></a:tc>'
            )
        rows_xml_parts.append(f'<a:tr h="{rh}">{"".join(cells)}</a:tr>')
    rows_xml = "".join(rows_xml_parts)
    return f'''<p:graphicFrame>
  <p:nvGraphicFramePr>
    <p:cNvPr id="{sid}" name="tbl{sid}"/>
    <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>
    <p:nvPr/>
  </p:nvGraphicFramePr>
  <p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>
  <a:graphic>
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
      <a:tbl>
        <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId></a:tblPr>
        <a:tblGrid>{grid}</a:tblGrid>
        {rows_xml}
      </a:tbl>
    </a:graphicData>
  </a:graphic>
</p:graphicFrame>''', h

# ---------------------------------------------------------------------------
# Page chrome: header bar, title block, footer
# ---------------------------------------------------------------------------
def chrome(idg, page_no, total_pages, section_label, kicker=None,
           branded=True, dark_cover=False):
    parts = []
    # Top thin accent bar
    parts.append(sp_rect(idg, 0, 0, PAGE_W, emu_mm(4),
                         fill=COLOR_NAVY))
    parts.append(sp_rect(idg, 0, emu_mm(4), emu_mm(40), emu_mm(2),
                         fill=COLOR_ACCENT))
    # Header row text (kicker / brand)
    if kicker:
        parts.append(text_box(
            idg, MARGIN_L, emu_mm(7), CONTENT_W, emu_mm(6),
            [{"runs": [(kicker.upper(), dict(size=8, color=COLOR_GRAY_DK,
                                             font=FONT_HEAD, spc=300, bold=True))]}],
            margins=(0, 0, 0, 0)))
    if branded:
        parts.append(text_box(
            idg, MARGIN_L, emu_mm(7), CONTENT_W, emu_mm(6),
            [{"runs": [("PEOPLE BUSINESS  |  WHITEPAPER",
                        dict(size=8, color=COLOR_GRAY_DK, font=FONT_HEAD,
                             spc=300, bold=True))],
              "align": "r"}],
            margins=(0, 0, 0, 0)))
    # Footer divider line
    parts.append(sp_line(idg, MARGIN_L, PAGE_H - emu_mm(15),
                         PAGE_W - MARGIN_R, PAGE_H - emu_mm(15),
                         color=COLOR_GRAY_LT, weight=6350))
    # Footer left
    parts.append(text_box(
        idg, MARGIN_L, PAGE_H - emu_mm(13), CONTENT_W, emu_mm(8),
        [{"runs": [("Bridging the Pipeline  ",
                    dict(size=8, color=COLOR_GRAY_DK, font=FONT_HEAD, bold=True)),
                   ("\u2013  What India\u2019s Leadership Data Really Reveals",
                    dict(size=8, color=COLOR_GRAY_MD, font=FONT_HEAD))]}],
        margins=(0, 0, 0, 0)))
    # Footer right (page no)
    parts.append(text_box(
        idg, MARGIN_L, PAGE_H - emu_mm(13), CONTENT_W, emu_mm(8),
        [{"runs": [(f"{page_no:02d} / {total_pages:02d}",
                    dict(size=8, color=COLOR_NAVY, font=FONT_HEAD, bold=True))],
          "align": "r"}],
        margins=(0, 0, 0, 0)))
    return parts

# ---------------------------------------------------------------------------
# Slide builder wrapper
# ---------------------------------------------------------------------------
SLIDE_HEAD = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/><a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
'''
SLIDE_TAIL = '''
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
'''

def build_slide(shapes_xml: list[str]) -> str:
    return SLIDE_HEAD + "\n".join(shapes_xml) + SLIDE_TAIL

# ===========================================================================
# Slide content authoring
# ===========================================================================

def title_block(idg, kicker, title, subtitle=None, y=None):
    """Standard McKinsey-style title block."""
    if y is None:
        y = emu_mm(20)
    out = []
    out.append(text_box(
        idg, MARGIN_L, y, CONTENT_W, emu_mm(7),
        [{"runs": [(kicker.upper(),
                    dict(size=9, color=COLOR_ACCENT, font=FONT_HEAD,
                         bold=True, spc=400))]}],
        margins=(0, 0, 0, 0)))
    # accent short rule under kicker
    out.append(sp_rect(idg, MARGIN_L, y + emu_mm(7),
                       emu_mm(14), emu_mm(0.7), fill=COLOR_ACCENT))
    # main title
    out.append(text_box(
        idg, MARGIN_L, y + emu_mm(10), CONTENT_W, emu_mm(20),
        [{"runs": [(title, dict(size=22, bold=True, color=COLOR_NAVY,
                                font=FONT_HEAD))],
          "line_spc": 110}],
        margins=(0, 0, 0, 0)))
    if subtitle:
        out.append(text_box(
            idg, MARGIN_L, y + emu_mm(28), CONTENT_W, emu_mm(14),
            [{"runs": [(subtitle, dict(size=11, color=COLOR_GRAY_DK,
                                       font=FONT_HEAD, italic=False))],
              "line_spc": 130}],
            margins=(0, 0, 0, 0)))
    bottom_y = y + emu_mm(28 + (12 if subtitle else 4))
    return out, bottom_y

def section_heading(idg, x, y, w, text, *, color=COLOR_NAVY, size=14):
    return [
        text_box(idg, x, y, w, emu_mm(8),
                 [{"runs": [(text, dict(size=size, bold=True,
                                         color=color, font=FONT_HEAD))]}],
                 margins=(0, 0, 0, 0)),
        sp_rect(idg, x, y + emu_mm(7.5), emu_mm(10), emu_mm(0.6),
                fill=COLOR_ACCENT),
    ]

def body_paragraph(idg, x, y, w, h, text, *, size=10, color=COLOR_INK,
                   line_spc=130, bold=False, align="l"):
    return text_box(idg, x, y, w, h,
                    [{"runs": [(text, dict(size=size, color=color,
                                            font=FONT_BODY, bold=bold))],
                      "line_spc": line_spc, "align": align}],
                    margins=(0, 0, 0, 0))

def bullet_block(idg, x, y, w, h, items, *, size=10, color=COLOR_INK,
                 line_spc=130, bullet="dot", spc_after=300):
    paras = []
    for it in items:
        if isinstance(it, str):
            runs = [(it, dict(size=size, color=color, font=FONT_BODY))]
        else:
            runs = it
        paras.append({"runs": runs, "bullet": bullet, "line_spc": line_spc,
                      "spc_after": spc_after, "indent": 0})
    return text_box(idg, x, y, w, h, paras, margins=(0, 0, 0, 0))

# Editable horizontal bar chart built from rectangles + text boxes
def horizontal_bars(idg, x, y, w, h, title, items, *, max_value=100,
                    bar_color=COLOR_ACCENT, alt_color=None, label_w=None,
                    value_suffix="%", show_title=True, bar_h=None):
    """items: list of (label, value, optional_color)"""
    out = []
    cur_y = y
    if show_title and title:
        out.append(text_box(
            idg, x, cur_y, w, emu_mm(7),
            [{"runs": [(title, dict(size=11, bold=True, color=COLOR_NAVY,
                                     font=FONT_HEAD))]}],
            margins=(0, 0, 0, 0)))
        cur_y += emu_mm(8)
    if label_w is None:
        label_w = int(w * 0.40)
    track_x = x + label_w + emu_mm(3)
    track_w = w - label_w - emu_mm(3) - emu_mm(18)  # leave room for value
    n = len(items)
    avail_h = h - (cur_y - y)
    row_h = bar_h if bar_h else int(avail_h / max(n, 1))
    bar_thickness = min(emu_mm(5), int(row_h * 0.55))
    for i, item in enumerate(items):
        label, value = item[0], item[1]
        col = item[2] if len(item) > 2 else bar_color
        row_y = cur_y + i * row_h
        bar_y = row_y + (row_h - bar_thickness) // 2
        # Label
        out.append(text_box(
            idg, x, row_y, label_w - emu_mm(2), row_h,
            [{"runs": [(label, dict(size=9, color=COLOR_INK,
                                     font=FONT_BODY))],
              "align": "r", "line_spc": 110}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        # Background track
        out.append(sp_rect(idg, track_x, bar_y, track_w, bar_thickness,
                           fill=COLOR_BG_SOFT))
        # Value bar
        v_w = int(track_w * (value / max_value))
        if v_w < emu_mm(0.6) and value > 0:
            v_w = emu_mm(0.6)
        out.append(sp_rect(idg, track_x, bar_y, v_w, bar_thickness, fill=col))
        # Value text
        out.append(text_box(
            idg, track_x + v_w + emu_mm(2), row_y,
            emu_mm(20), row_h,
            [{"runs": [(f"{value}{value_suffix}",
                         dict(size=9, bold=True, color=COLOR_NAVY,
                              font=FONT_HEAD))],
              "align": "l", "line_spc": 110}],
            anchor="ctr", margins=(0, 0, 0, 0)))
    return out

def kpi_card(idg, x, y, w, h, value, label, *, accent=COLOR_ACCENT,
             value_color=COLOR_NAVY, sub=None):
    out = []
    out.append(sp_rect(idg, x, y, w, h, fill="FFFFFF",
                       line=COLOR_GRAY_LT, line_w=6350))
    out.append(sp_rect(idg, x, y, emu_mm(1.2), h, fill=accent))
    out.append(text_box(
        idg, x + emu_mm(4), y + emu_mm(3), w - emu_mm(6), emu_mm(12),
        [{"runs": [(value, dict(size=22, bold=True, color=value_color,
                                 font=FONT_HEAD))]}],
        margins=(0, 0, 0, 0)))
    out.append(text_box(
        idg, x + emu_mm(4), y + emu_mm(15), w - emu_mm(6), h - emu_mm(17),
        [{"runs": [(label, dict(size=8.5, color=COLOR_GRAY_DK,
                                 font=FONT_BODY))],
          "line_spc": 125}],
        margins=(0, 0, 0, 0)))
    if sub:
        out.append(text_box(
            idg, x + emu_mm(4), y + h - emu_mm(7),
            w - emu_mm(6), emu_mm(5),
            [{"runs": [(sub, dict(size=7.5, color=COLOR_GRAY_MD,
                                   font=FONT_BODY, italic=True))]}],
            margins=(0, 0, 0, 0)))
    return out

# Two-tone strength / vulnerability split block
def two_col_panel(idg, x, y, w, h, left_title, left_items, right_title,
                  right_items, *, gap=emu_mm(4),
                  left_color=COLOR_GREEN, right_color=COLOR_RED):
    cw = (w - gap) // 2
    out = []
    # Left
    out.append(sp_rect(idg, x, y, cw, h, fill="FFFFFF",
                       line=COLOR_GRAY_LT, line_w=6350))
    out.append(sp_rect(idg, x, y, cw, emu_mm(7), fill=left_color))
    out.append(text_box(
        idg, x, y, cw, emu_mm(7),
        [{"runs": [(left_title, dict(size=10, bold=True, color="FFFFFF",
                                       font=FONT_HEAD, spc=200))],
          "align": "c"}],
        anchor="ctr", margins=(emu_mm(2), 0, emu_mm(2), 0)))
    out.append(bullet_block(
        idg, x + emu_mm(3), y + emu_mm(9), cw - emu_mm(6), h - emu_mm(11),
        left_items, size=9.5, line_spc=130, spc_after=200))
    # Right
    rx = x + cw + gap
    out.append(sp_rect(idg, rx, y, cw, h, fill="FFFFFF",
                       line=COLOR_GRAY_LT, line_w=6350))
    out.append(sp_rect(idg, rx, y, cw, emu_mm(7), fill=right_color))
    out.append(text_box(
        idg, rx, y, cw, emu_mm(7),
        [{"runs": [(right_title, dict(size=10, bold=True, color="FFFFFF",
                                        font=FONT_HEAD, spc=200))],
          "align": "c"}],
        anchor="ctr", margins=(emu_mm(2), 0, emu_mm(2), 0)))
    out.append(bullet_block(
        idg, rx + emu_mm(3), y + emu_mm(9), cw - emu_mm(6), h - emu_mm(11),
        right_items, size=9.5, line_spc=130, spc_after=200))
    return out

def page_number_pill(idg, x, y, page_no, label):
    out = []
    out.append(sp_rect(idg, x, y, emu_mm(20), emu_mm(7), fill=COLOR_NAVY))
    out.append(text_box(
        idg, x, y, emu_mm(20), emu_mm(7),
        [{"runs": [(f"PAGE {page_no:02d}",
                     dict(size=8, bold=True, color="FFFFFF",
                          font=FONT_HEAD, spc=300))],
          "align": "c"}],
        anchor="ctr", margins=(0, 0, 0, 0)))
    out.append(text_box(
        idg, x + emu_mm(22), y, CONTENT_W, emu_mm(7),
        [{"runs": [(label, dict(size=9, bold=True, color=COLOR_GRAY_DK,
                                  font=FONT_HEAD, spc=300))]}],
        anchor="ctr", margins=(0, 0, 0, 0)))
    return out
