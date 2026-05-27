#!/usr/bin/env python3
"""
Bridging the Pipeline — PPTX generator (pure stdlib).
Produces an editable A4-portrait PowerPoint deck (13 slides) matching the
HTML whitepaper. No external dependencies.
"""
import os, zipfile, html, datetime
from io import BytesIO

# ---------- units / colors / fonts ----------
EMU = 36000  # EMU per millimetre
W, H = 210 * EMU, 297 * EMU  # A4 portrait

INK       = "0A1F3D"
INK_SOFT  = "1B355E"
INK_MUTE  = "4A6385"
GOLD      = "C9A961"
GOLD_DK   = "9C7E36"
GOLD_PALE = "F6EFDC"
CREAM     = "FAF6EC"
WHITE     = "FFFFFF"
RUST      = "B8593A"
TEAL      = "2C7A6B"
LINE      = "E4DCC4"
LINE_SOFT = "EFE9D8"
MUTED     = "6E7A91"
TEXT      = "1A2A44"
DARK_BG   = "0A1F3D"

SERIF = "Playfair Display"
SANS  = "Inter"
MONO  = "JetBrains Mono"

def mm(v):  return int(round(v * EMU))
def pt100(v): return int(round(v * 100))  # font size hundredths
def pt_emu(v): return int(round(v * 12700))  # line weight EMU

def esc(s):
    return html.escape(str(s), quote=True)

# ---------- shape id ----------
_id_counter = [1000]
def nid():
    _id_counter[0] += 1
    return _id_counter[0]


# ---------- low-level shape builders ----------

def _solid(color, alpha=None):
    if alpha is None:
        return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
    return (f'<a:solidFill><a:srgbClr val="{color}">'
            f'<a:alpha val="{int(alpha*100000)}"/></a:srgbClr></a:solidFill>')

def _ln(color=None, w_pt=0, dash=None):
    if color is None or w_pt == 0:
        return '<a:ln><a:noFill/></a:ln>'
    parts = [f'<a:ln w="{pt_emu(w_pt)}">']
    parts.append(_solid(color))
    if dash:
        parts.append(f'<a:prstDash val="{dash}"/>')
    parts.append('</a:ln>')
    return "".join(parts)

def rect(x, y, w, h, fill=None, line_color=None, line_w=0, line_dash=None,
         prst="rect"):
    sid = nid()
    fill_xml = _solid(fill) if fill else '<a:noFill/>'
    line_xml = _ln(line_color, line_w, line_dash)
    return (
        f'<p:sp><p:nvSpPr>'
        f'<p:cNvPr id="{sid}" name="r{sid}"/><p:cNvSpPr/><p:nvPr/>'
        f'</p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
        f'{fill_xml}{line_xml}'
        f'</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>'
        f'</p:sp>'
    )

def line_shape(x1, y1, x2, y2, color=INK, w_pt=0.75):
    sid = nid()
    x = min(x1, x2); y = min(y1, y2)
    cx = abs(x2 - x1); cy = abs(y2 - y1)
    flipH = ' flipH="1"' if x2 < x1 else ''
    flipV = ' flipV="1"' if y2 < y1 else ''
    return (
        f'<p:cxnSp><p:nvCxnSpPr>'
        f'<p:cNvPr id="{sid}" name="l{sid}"/><p:cNvCxnSpPr/><p:nvPr/>'
        f'</p:nvCxnSpPr>'
        f'<p:spPr>'
        f'<a:xfrm{flipH}{flipV}>'
        f'<a:off x="{x}" y="{y}"/><a:ext cx="{cx if cx else 1}" cy="{cy if cy else 1}"/>'
        f'</a:xfrm>'
        f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        f'{_ln(color, w_pt)}'
        f'</p:spPr></p:cxnSp>'
    )


# ---------- text box ----------
# A run is a tuple: (text, font, size_pt, color, bold, italic, spc=None)
#   spc = letter spacing in 100ths of a point (positive widens)
# A paragraph is a list of runs plus alignment + spacing.
#   {"runs": [...], "align": "l|ctr|r", "spcBef": pt, "spcAft": pt, "lnSpc": 100}

def _para(p):
    align = p.get("align", "l")
    spc_bef = p.get("spcBef", 0)
    spc_aft = p.get("spcAft", 0)
    ln_spc = p.get("lnSpc", 100)  # percent
    indent = p.get("indent", 0)   # left indent in EMU
    bullet = p.get("bullet")       # None or "•" or "1."
    pPr_attrs = f' algn="{align}"'
    if indent:
        pPr_attrs += f' marL="{indent}" indent="-{indent}"'
    elements = []
    elements.append(f'<a:pPr{pPr_attrs}>')
    elements.append(f'<a:lnSpc><a:spcPct val="{ln_spc*1000}"/></a:lnSpc>')
    if spc_bef:
        elements.append(f'<a:spcBef><a:spcPts val="{int(spc_bef*100)}"/></a:spcBef>')
    if spc_aft:
        elements.append(f'<a:spcAft><a:spcPts val="{int(spc_aft*100)}"/></a:spcAft>')
    if bullet == "•":
        elements.append('<a:buFont typeface="Arial"/><a:buChar char="•"/>')
    elif bullet and bullet.endswith("."):
        elements.append('<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>')
    elif bullet == "none":
        elements.append('<a:buNone/>')
    else:
        elements.append('<a:buNone/>')
    elements.append('</a:pPr>')
    for run in p["runs"]:
        elements.append(_run(run))
    return "<a:p>" + "".join(elements) + "</a:p>"

def _run(run):
    text, font, size, color, bold, italic = run[:6]
    spc = run[6] if len(run) > 6 else None
    underline = run[7] if len(run) > 7 else False
    rPr_attrs = [f'lang="en-US"', f'sz="{pt100(size)}"']
    if bold:    rPr_attrs.append('b="1"')
    if italic:  rPr_attrs.append('i="1"')
    if underline: rPr_attrs.append('u="sng"')
    if spc is not None: rPr_attrs.append(f'spc="{spc}"')
    rPr_attrs.append('dirty="0"')
    rPr = (f'<a:rPr {" ".join(rPr_attrs)}>'
           f'{_solid(color)}'
           f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/>'
           f'<a:cs typeface="{font}"/></a:rPr>')
    return f'<a:r>{rPr}<a:t>{esc(text)}</a:t></a:r>'


def textbox(x, y, w, h, paragraphs, anchor="t", fill=None, line_color=None,
            line_w=0, margin_mm=(2, 2, 2, 2), wrap=True, rotate=0):
    """paragraphs: list of dicts (see _para)."""
    sid = nid()
    fill_xml = _solid(fill) if fill else '<a:noFill/>'
    line_xml = _ln(line_color, line_w)
    body_paras = "".join(_para(p) for p in paragraphs)
    mt, mr, mb, ml = margin_mm
    body_pr = (
        f'<a:bodyPr wrap="{"square" if wrap else "none"}" '
        f'lIns="{mm(ml)}" tIns="{mm(mt)}" rIns="{mm(mr)}" bIns="{mm(mb)}" '
        f'anchor="{anchor}" rtlCol="0">'
        f'<a:normAutofit/></a:bodyPr>'
    )
    rot_attr = f' rot="{rotate}"' if rotate else ''
    return (
        f'<p:sp><p:nvSpPr>'
        f'<p:cNvPr id="{sid}" name="t{sid}"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm{rot_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'{fill_xml}{line_xml}'
        f'</p:spPr>'
        f'<p:txBody>{body_pr}<a:lstStyle/>{body_paras}</p:txBody>'
        f'</p:sp>'
    )

# convenience: simple text
def t1(x, y, w, h, text, font, size, color, bold=False, italic=False,
       align="l", anchor="t", spc=None, lnSpc=120, fill=None, margin_mm=(1,2,1,2)):
    return textbox(x, y, w, h,
                   [{"runs": [(text, font, size, color, bold, italic, spc)],
                     "align": align, "lnSpc": lnSpc}],
                   anchor=anchor, fill=fill, margin_mm=margin_mm)

# multi-run single paragraph
def trun(x, y, w, h, runs, align="l", anchor="t", lnSpc=120, fill=None,
         margin_mm=(1,2,1,2)):
    return textbox(x, y, w, h,
                   [{"runs": runs, "align": align, "lnSpc": lnSpc}],
                   anchor=anchor, fill=fill, margin_mm=margin_mm)

# bullet list
def bullets(x, y, w, h, items, font=SANS, size=10, color=TEXT, bullet="•",
            lnSpc=130, spc_aft=4, indent=mm(4)):
    paras = []
    for it in items:
        if isinstance(it, str):
            runs = [(it, font, size, color, False, False)]
        else:
            runs = it  # caller-built runs
        paras.append({"runs": runs, "bullet": bullet, "lnSpc": lnSpc,
                      "spcAft": spc_aft, "indent": indent})
    return textbox(x, y, w, h, paras, anchor="t")


# ---------- table ----------

def table_shape(x, y, col_widths_mm, rows, header_fill=INK, header_color=WHITE,
                header_font=SANS, body_font=SANS, header_size=8.5, body_size=9,
                row_h_mm=8, header_h_mm=8, alt_fill=CREAM, body_color=TEXT,
                header_letter_spacing=200):
    """rows: first row is header. Each cell is either a string or a list of runs."""
    sid = nid()
    col_emus = [mm(c) for c in col_widths_mm]
    total_w = sum(col_emus)
    rows_xml = []
    for r_idx, row in enumerate(rows):
        is_header = (r_idx == 0)
        h_mm = header_h_mm if is_header else row_h_mm
        row_h_emu = mm(h_mm)
        cell_fill = header_fill if is_header else (
            alt_fill if (r_idx % 2 == 0 and alt_fill) else WHITE
        )
        cells = []
        for c_idx, cell in enumerate(row):
            if isinstance(cell, str):
                if is_header:
                    runs = [(cell, header_font, header_size, header_color, True,
                             False, header_letter_spacing)]
                else:
                    runs = [(cell, body_font, body_size, body_color, False, False)]
                paras = [{"runs": runs, "align": "l", "lnSpc": 120}]
            else:
                paras = cell  # caller-built paragraphs
            tcPr = (f'<a:tcPr marL="{mm(2)}" marR="{mm(2)}" marT="{mm(1.5)}" '
                    f'marB="{mm(1.5)}" anchor="ctr">{_solid(cell_fill)}</a:tcPr>')
            body_paras = "".join(_para(p) for p in paras)
            cells.append(
                f'<a:tc><a:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
                f'{body_paras}</a:txBody>{tcPr}</a:tc>'
            )
        rows_xml.append(f'<a:tr h="{row_h_emu}">' + "".join(cells) + "</a:tr>")
    grid = "".join(f'<a:gridCol w="{cw}"/>' for cw in col_emus)
    total_h = mm(header_h_mm) + mm(row_h_mm) * (len(rows) - 1)
    tbl = (
        f'<a:tbl><a:tblPr firstRow="1" bandRow="0">'
        f'<a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId>'
        f'</a:tblPr>'
        f'<a:tblGrid>{grid}</a:tblGrid>'
        + "".join(rows_xml) + "</a:tbl>"
    )
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr>'
        f'<p:cNvPr id="{sid}" name="tbl{sid}"/>'
        f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>'
        f'<p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{total_w}" cy="{total_h}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'{tbl}</a:graphicData></a:graphic></p:graphicFrame>'
    )


# ---------- composite components ----------

def runhead(section_label, page_n=None):
    """Top header bar for content pages."""
    parts = []
    parts.append(line_shape(mm(16), mm(22), mm(194), mm(22), LINE, 0.75))
    # gold dot
    parts.append(rect(mm(16), mm(18.5), mm(1.6), mm(1.6), GOLD, prst="ellipse"))
    # brand
    parts.append(t1(mm(19), mm(17), mm(60), mm(5),
                    "PEOPLE BUSINESS", SANS, 8, INK, bold=True,
                    spc=400, anchor="ctr", margin_mm=(0,0,0,0)))
    parts.append(t1(mm(120), mm(17), mm(74), mm(5),
                    section_label, SANS, 8, MUTED,
                    spc=300, align="r", anchor="ctr", margin_mm=(0,0,0,0)))
    return parts

def runfoot(page_n, total=13, label="People Business © 2026"):
    parts = []
    parts.append(line_shape(mm(16), mm(282), mm(194), mm(282), LINE, 0.75))
    parts.append(t1(mm(16), mm(284), mm(80), mm(6),
                    label, SANS, 8, MUTED, spc=300, anchor="ctr",
                    margin_mm=(0,0,0,0)))
    # pgnum on right with serif numbers
    parts.append(trun(mm(150), mm(283.5), mm(44), mm(7),
                      [(f"{page_n:02d}", SERIF, 11, INK, False, False),
                       (" / ", SERIF, 11, GOLD, False, True),
                       (f"{total:02d}", SERIF, 11, INK, False, False)],
                      align="r", anchor="ctr", margin_mm=(0,0,0,0)))
    return parts

def eyebrow(x, y, label):
    """Gold eyebrow label with leading dash."""
    parts = []
    parts.append(rect(x, y + mm(1.6), mm(7), mm(0.4), GOLD))
    parts.append(t1(x + mm(9), y, mm(80), mm(5),
                    label.upper(), SANS, 8, GOLD, bold=True, spc=600,
                    anchor="ctr", margin_mm=(0,0,0,0)))
    return parts

def gold_rule(x, y, length_mm=15):
    return [rect(x, y, mm(length_mm), mm(0.6), GOLD)]

def section_title(x, y, line1, line2_runs):
    """Big section title: black line1 + italic gold line2 (as runs)."""
    parts = []
    parts.append(t1(x, y, mm(160), mm(13),
                    line1, SERIF, 22, INK, bold=True, lnSpc=110,
                    margin_mm=(0,0,0,0)))
    parts.append(trun(x, y + mm(13), mm(160), mm(13),
                      line2_runs, lnSpc=110, margin_mm=(0,0,0,0)))
    return parts

def stat_card(x, y, w_mm, h_mm, value, unit, label_lines):
    parts = []
    parts.append(rect(x, y, mm(w_mm), mm(h_mm), CREAM))
    parts.append(rect(x, y, mm(0.9), mm(h_mm), GOLD))
    parts.append(trun(x + mm(2), y + mm(2), mm(w_mm - 3), mm(11),
                      [(value, SERIF, 26, INK, True, False),
                       (unit, SERIF, 14, GOLD, False, False)],
                      lnSpc=100, margin_mm=(0,0,0,0)))
    label_runs = [(label_lines, SANS, 7.5, MUTED, True, False, 240)]
    parts.append(trun(x + mm(2), y + mm(13.5), mm(w_mm - 3), mm(h_mm - 14),
                      label_runs, lnSpc=120, margin_mm=(0,0,0,0)))
    return parts


# ---------- slide assembly / OOXML scaffolding ----------

SLIDE_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:bg><p:bgPr>{BG_FILL}<a:effectLst/></p:bgPr></p:bg>'
    '<p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '{SHAPES}'
    '</p:spTree></p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
)

def render_slide(shapes, bg_color=WHITE):
    bg = _solid(bg_color)
    return (SLIDE_TEMPLATE
            .replace("{BG_FILL}", bg)
            .replace("{SHAPES}", "".join(shapes)))

# ---------- slide 1: cover ----------

def slide_1_cover():
    s = []
    # navy bg already via render_slide(...)
    # subtle gold radial vibe: large semi-transparent gold ellipse top-right
    s.append(rect(mm(120), mm(-50), mm(160), mm(160), GOLD, prst="ellipse"))
    # Cover the ellipse with semi-transparent dark to create soft glow effect — instead use a thin gold ring
    # (Simplified: keep one decorative element to avoid clutter)
    # Top brand row
    s.append(t1(mm(16), mm(16), mm(60), mm(6),
                "● PEOPLE BUSINESS", SANS, 8.5, GOLD, bold=True, spc=400,
                anchor="ctr", margin_mm=(0,0,0,0)))
    s.append(t1(mm(120), mm(16), mm(74), mm(6),
                "INDIA · LEADERSHIP RESEARCH", SANS, 8.5, "C5CCD8",
                spc=400, align="r", anchor="ctr", margin_mm=(0,0,0,0)))
    # Stat strip (3 stats)
    stats = [("8", "Industries Assessed"), ("3", "Leadership Levels"),
             ("10", "Core Competencies")]
    for i, (num, lbl) in enumerate(stats):
        sx = mm(16 + i * 60)
        s.append(t1(sx, mm(170), mm(60), mm(14),
                    num, SERIF, 30, GOLD, bold=True, lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(t1(sx, mm(186), mm(60), mm(6),
                    lbl.upper(), SANS, 8, "BFCAD9", spc=400,
                    margin_mm=(0,0,0,0)))
    # Italic gold subline
    s.append(t1(mm(16), mm(208), mm(178), mm(7),
                "India Leadership Pipeline Report", SERIF, 13, GOLD,
                italic=True, margin_mm=(0,0,0,0)))
    # Big title
    s.append(t1(mm(16), mm(217), mm(178), mm(20),
                "Bridging", SERIF, 56, WHITE, bold=True, lnSpc=98,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(237), mm(178), mm(20),
                  [("the ", SERIF, 56, WHITE, True, False),
                   ("Pipeline", SERIF, 56, GOLD, False, True)],
                  lnSpc=98, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(258), mm(160), mm(12),
                "What India's leadership data really reveals about succession, "
                "readiness and the gap that defines the next decade.",
                SERIF, 13, "DCE3EE", italic=True, lnSpc=130,
                margin_mm=(0,0,0,0)))
    # Bottom meta strip
    s.append(line_shape(mm(16), mm(282), mm(194), mm(282), "3A4E6E", 0.5))
    meta = [("Published", "May 2026", "l"),
            ("Format", "Research Whitepaper", "l"),
            ("Sample", "Cross-Industry · Pan India", "l"),
            ("© 2026", "People Business", "r")]
    for i, (k, v, al) in enumerate(meta):
        mx = mm(16 + i * 44.5)
        s.append(t1(mx, mm(285), mm(44), mm(3.5),
                    k.upper(), SANS, 7.5, "8FA0BC", spc=400,
                    align=al, margin_mm=(0,0,0,0)))
        s.append(t1(mx, mm(289), mm(44), mm(5),
                    v, SANS, 9.5, WHITE, bold=False, align=al,
                    spc=200, margin_mm=(0,0,0,0)))
    return render_slide(s, bg_color=DARK_BG)


# ---------- slide 2: TOC ----------

def slide_2_toc():
    s = []
    s.extend(runhead("Bridging the Pipeline · 2026"))
    s.extend(eyebrow(mm(16), mm(34), "Contents"))
    s.append(t1(mm(16), mm(42), mm(178), mm(13),
                "Inside this", SERIF, 30, INK, bold=True, lnSpc=100,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(55), mm(178), mm(13),
                "Whitepaper", SERIF, 30, GOLD, italic=True, lnSpc=100,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(72)))
    s.append(t1(mm(16), mm(76), mm(165), mm(12),
                "A structured, level-by-level and industry-by-industry view of "
                "India's leadership readiness — built on competency-level evidence "
                "rather than tenure or title.",
                SERIF, 12, INK_SOFT, italic=False, lnSpc=140,
                margin_mm=(0,0,0,0)))
    items = [
        ("01", "Executive Summary", "03"),
        ("02", "Introduction & Context", "04 — 05"),
        ("03", "Research Methodology & Framework", "06"),
        ("04", "Key Insights — Senior Level", "07"),
        ("05", "Key Insights — Middle Level", "08"),
        ("06", "Key Insights — Junior Level", "09"),
        ("07", "Industry × Competency Analysis", "10"),
        ("08", "Strategic Takeaways", "11 — 12"),
        ("09", "About People Business", "13"),
    ]
    y = mm(102)
    row_h = mm(16)
    s.append(line_shape(mm(16), y - mm(1), mm(194), y - mm(1), LINE, 0.5))
    for i, (num, title, page) in enumerate(items):
        cy = y + i * row_h
        s.append(t1(mm(16), cy + mm(2), mm(20), mm(12),
                    num, SERIF, 18, GOLD, italic=True, lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(t1(mm(36), cy + mm(3), mm(120), mm(12),
                    title, SERIF, 13.5, INK, lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(t1(mm(160), cy + mm(4.5), mm(34), mm(8),
                    page, SANS, 10, MUTED, spc=180, align="r", lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(line_shape(mm(16), cy + row_h - mm(1), mm(194),
                            cy + row_h - mm(1), LINE_SOFT, 0.4))
    s.extend(runfoot(2))
    return render_slide(s)


# ---------- slide 3: Executive Summary ----------

def slide_3_exec():
    s = []
    s.extend(runhead("Executive Summary"))
    s.extend(eyebrow(mm(16), mm(28), "Section 01"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Executive", SERIF, 22, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Summary", SERIF, 22, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    # Left: 4 stat cards
    cards = [
        ("6.5", "%", "Senior Leaders\nReady Now"),
        ("64.1", "%", "Stay in Current Role"),
        ("14", "pts", "Drop in High Potential\nJunior → Middle"),
        ("±4.0", "%", "Margin of Error · 95% CI"),
    ]
    for i, (v, u, lbl) in enumerate(cards):
        s.extend(stat_card(mm(16), mm(70 + i * 25), 56, 22, v, u, lbl))

    # Right column narrative
    rx = mm(78)
    s.append(t1(rx, mm(70), mm(116), mm(18),
                "India's leadership pipeline is strong at entry, fragile at "
                "the middle, and severely constrained at the top. The findings "
                "below are statistically validated at 95% confidence.",
                SERIF, 11, INK_SOFT, italic=False, lnSpc=140,
                margin_mm=(0,0,0,0)))
    bullets_data = [
        ("Senior succession is severely constrained",
         "Only 6.5% of Senior leaders are Ready Now. A combined 29.4% sit "
         "within a 2–3 year development window. 64.1% are flagged Stay in "
         "Current Role — most acutely in Manufacturing & Mobility (86.2%), "
         "Pharma & Healthcare (82.4%) and IT & Technology (74.5%)."),
        ("Leading Change & Digital Mindset are structural gaps",
         "Both rank at or near the bottom at every level — these are not "
         "entry-level shortfalls that resolve through tenure."),
        ("The pipeline narrows at the first managerial transition",
         "High Potential drops from 54.4% (Junior) to 40.0% (Middle); "
         "Low Potential rises from 8.6% to 28.7%."),
        ("Skill profiles invert with seniority",
         "Business Acumen declines (3.87 → 2.86 → 2.82) while People "
         "Leadership improves (2.53 → 2.79 → 3.11). Senior development must "
         "rebuild commercial orientation."),
        ("People Leadership remains underdeveloped pipeline-wide",
         "Even where it improves with seniority, scores remain below "
         "strength thresholds in Energy (2.57), Education (2.43) and BFSI (2.65)."),
    ]
    by = mm(94)
    bh = mm(28)
    for i, (head, body) in enumerate(bullets_data):
        cy = by + i * bh
        # gold square marker
        s.append(rect(rx, cy + mm(2), mm(1.6), mm(1.6), GOLD))
        s.append(t1(rx + mm(3), cy, mm(113), mm(5),
                    head, SANS, 10, INK, bold=True, lnSpc=110,
                    margin_mm=(0,0,0,0)))
        s.append(t1(rx + mm(3), cy + mm(5), mm(113), mm(20),
                    body, SANS, 8.5, INK_MUTE, lnSpc=135,
                    margin_mm=(0,0,0,0)))
        if i < len(bullets_data) - 1:
            s.append(line_shape(rx, cy + bh - mm(2), rx + mm(116),
                                cy + bh - mm(2), LINE_SOFT, 0.4))
    # Statistical confidence callout
    s.append(rect(mm(16), mm(245), mm(178), mm(34), INK))
    s.append(rect(mm(16), mm(245), mm(1.2), mm(34), GOLD))
    s.append(t1(mm(20), mm(248), mm(170), mm(6),
                "Statistical Confidence", SERIF, 13, WHITE, bold=True,
                lnSpc=100, margin_mm=(0,0,0,0)))
    s.append(trun(mm(20), mm(256), mm(170), mm(22),
                  [("Findings are validated at ", SANS, 9, "DCE3EE", False, False),
                   ("95% confidence", SANS, 9, GOLD, True, False),
                   (" with a margin of error of ", SANS, 9, "DCE3EE", False, False),
                   ("±4.0%", SANS, 9, GOLD, True, False),
                   (" — mathematically confirming the loss of High Potential "
                    "talent at middle level, the inversion from Business Acumen "
                    "to People Leadership at senior level, and the persistent gap "
                    "in Leading Change and Digital Mindset across all levels.",
                    SANS, 9, "DCE3EE", False, False)],
                  lnSpc=135, margin_mm=(0,0,0,0)))
    s.extend(runfoot(3))
    return render_slide(s)


# ---------- slide 4: Introduction Part 1 ----------

def slide_4_intro_1():
    s = []
    s.extend(runhead("Introduction & Context · Part 1 of 2"))
    s.extend(eyebrow(mm(16), mm(28), "Section 02"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Why Succession Planning",
                SERIF, 21, INK, bold=True, lnSpc=105, margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(46), mm(178), mm(13),
                  [("— and Why ", SERIF, 21, INK, True, False),
                   ("Now?", SERIF, 21, GOLD, False, True)],
                  lnSpc=105, margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    # Left column
    lx = mm(16); col_w = mm(86)
    s.append(t1(lx, mm(70), col_w, mm(40),
                "Every organisation depends on leadership continuity. Yet across "
                "the world — and acutely across India — the systems meant to "
                "ensure that continuity are either underdeveloped or absent. "
                "Roles change hands under pressure. Decisions get made reactively. "
                "Talent that could have been developed gets overlooked until it "
                "is too late.",
                SANS, 9.5, TEXT, lnSpc=145, margin_mm=(0,0,0,0)))
    s.append(t1(lx, mm(112), col_w, mm(36),
                "Succession planning exists to prevent exactly this. It is the "
                "practice of systematically identifying and developing talent to "
                "fill critical leadership roles — before the need becomes urgent. "
                "It is not a reactive measure. It is a strategic discipline that "
                "determines whether an organisation can sustain performance "
                "through leadership transitions.",
                SANS, 9.5, TEXT, lnSpc=145, margin_mm=(0,0,0,0)))
    s.append(t1(lx, mm(152), col_w, mm(6),
                "At the global level", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(t1(lx, mm(159), col_w, mm(34),
                "Research consistently shows that organisations without "
                "structured succession practices face higher leadership turnover "
                "costs, longer role vacancy periods, and measurable declines in "
                "performance during transitions. The World Economic Forum has "
                "identified leadership pipeline gaps as a primary risk to "
                "organisational resilience.",
                SANS, 9.5, TEXT, lnSpc=145, margin_mm=(0,0,0,0)))
    s.append(t1(lx, mm(196), col_w, mm(6),
                "At the India level", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(t1(lx, mm(203), col_w, mm(28),
                "India is in the midst of an unprecedented growth cycle, "
                "projected to become the world's third-largest economy by 2027. "
                "Yet the supply of experienced senior leaders has not kept "
                "pace with demand.",
                SANS, 9.5, TEXT, lnSpc=145, margin_mm=(0,0,0,0)))
    # Right column
    rx = mm(108); rcol_w = mm(86)
    # Indian Context callout
    s.append(rect(rx, mm(70), rcol_w, mm(38), INK))
    s.append(rect(rx, mm(70), mm(1.2), mm(38), GOLD))
    s.append(t1(rx + mm(4), mm(73), rcol_w - mm(4), mm(5),
                "INDIAN CONTEXT", SANS, 8, GOLD, bold=True, spc=600,
                margin_mm=(0,0,0,0)))
    s.append(trun(rx + mm(4), mm(81), rcol_w - mm(8), mm(26),
                  [("A 2023 SHRM India study found that ", SERIF, 10.5, WHITE, False, False),
                   ("over 60%", SERIF, 10.5, GOLD, True, False),
                   (" of Indian organisations do not have a formal succession "
                    "planning process in place — and among those that do, ",
                    SERIF, 10.5, WHITE, False, False),
                   ("fewer than a third", SERIF, 10.5, GOLD, True, False),
                   (" have extended it beyond the C-suite.", SERIF, 10.5, WHITE, False, False)],
                  lnSpc=140, margin_mm=(0,0,0,0)))
    # Build/Buy section
    s.append(t1(rx, mm(115), rcol_w, mm(6),
                "The build-or-buy question", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(t1(rx, mm(122), rcol_w, mm(20),
                "Most organisations face a recurring decision: develop leaders "
                "from within, or hire from outside. External hiring offers speed "
                "— but introduces compounding risks: cultural misalignment, "
                "longer effectiveness curves, and dependency on a constrained "
                "external supply.",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(rx, mm(146), rcol_w, mm(18),
                "Building from within demands time and deliberate investment. "
                "In return, it delivers long-term strategic alignment, talent "
                "continuity across transitions, and meaningful reduction in "
                "succession risk.",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    # Buy / Build cards
    cw = mm(41)
    s.append(rect(rx, mm(170), cw, mm(28), CREAM))
    s.append(rect(rx, mm(170), cw, mm(0.8), RUST))
    s.append(t1(rx + mm(2), mm(172), cw - mm(2), mm(5),
                "BUY", SANS, 7.5, RUST, bold=True, spc=600, margin_mm=(0,0,0,0)))
    s.append(t1(rx + mm(2), mm(177), cw - mm(2), mm(8),
                "Speed, with compounding risk", SERIF, 10.5, INK, bold=True,
                lnSpc=120, margin_mm=(0,0,0,0)))
    s.append(t1(rx + mm(2), mm(187), cw - mm(2), mm(11),
                "Cultural friction · longer effectiveness curves · external "
                "supply constraints",
                SANS, 7.5, MUTED, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(rect(rx + mm(45), mm(170), cw, mm(28), CREAM))
    s.append(rect(rx + mm(45), mm(170), cw, mm(0.8), TEAL))
    s.append(t1(rx + mm(47), mm(172), cw - mm(2), mm(5),
                "BUILD", SANS, 7.5, TEAL, bold=True, spc=600, margin_mm=(0,0,0,0)))
    s.append(t1(rx + mm(47), mm(177), cw - mm(2), mm(8),
                "Time, with strategic dividend", SERIF, 10.5, INK, bold=True,
                lnSpc=120, margin_mm=(0,0,0,0)))
    s.append(t1(rx + mm(47), mm(187), cw - mm(2), mm(11),
                "Alignment · continuity · institutional knowledge protection",
                SANS, 7.5, MUTED, lnSpc=140, margin_mm=(0,0,0,0)))
    # Closing italic with gold left bar
    s.append(rect(rx, mm(206), mm(0.6), mm(22), GOLD))
    s.append(t1(rx + mm(3), mm(207), rcol_w - mm(3), mm(22),
                "The data in the pages that follow makes the case for building "
                "— not in the abstract, but with specificity. Sector by sector. "
                "Level by level. Competency by competency.",
                SERIF, 10, INK_SOFT, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.extend(runfoot(4))
    return render_slide(s)


# ---------- slide 5: Introduction Part 2 ----------

def slide_5_intro_2():
    s = []
    s.extend(runhead("Introduction & Context · Part 2 of 2"))
    s.extend(eyebrow(mm(16), mm(28), "The Driving Question"))
    # Hero quote box
    s.append(rect(mm(16), mm(36), mm(178), mm(42), CREAM))
    s.append(rect(mm(16), mm(36), mm(1.3), mm(42), GOLD))
    s.append(t1(mm(20), mm(34), mm(20), mm(20),
                "“", SERIF, 60, GOLD, italic=True, lnSpc=80, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), mm(43), mm(150), mm(30),
                "How prepared are organisations in India to fill their "
                "leadership roles from within?",
                SERIF, 18, INK, italic=True, lnSpc=130, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(82), mm(178), mm(7),
                "People Business assessed professionals across eight industries "
                "and three organisational levels using a consistent assessment "
                "standard — ensuring findings are directly comparable.",
                SANS, 9, INK_MUTE, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    # Industries
    s.append(t1(mm(16), mm(99), mm(110), mm(5),
                "INDUSTRIES COVERED", SANS, 8, MUTED, bold=True, spc=400,
                margin_mm=(0,0,0,0)))
    industries = ["BFSI", "Consumer & Retail", "Education", "Energy",
                  "Infrastructure & EPC", "IT & Technology",
                  "Manufacturing & Mobility", "Pharmaceuticals & Healthcare"]
    for i, ind in enumerate(industries):
        col = i % 2
        row = i // 2
        ix = mm(16 + col * 56)
        iy = mm(106 + row * 9)
        s.append(rect(ix, iy, mm(54), mm(7.5), WHITE, line_color=LINE, line_w=0.5))
        s.append(rect(ix + mm(2), iy + mm(3.5), mm(0.8), mm(0.8), GOLD,
                      prst="ellipse"))
        s.append(t1(ix + mm(4), iy + mm(0.5), mm(50), mm(7), ind, SANS, 9.5, INK,
                    anchor="ctr", margin_mm=(0,0,0,0)))
    # Levels (right side)
    s.append(t1(mm(130), mm(99), mm(64), mm(5),
                "THREE LEVELS ASSESSED", SANS, 8, MUTED, bold=True, spc=400,
                margin_mm=(0,0,0,0)))
    levels = [("01", "Senior", "Strategic decision-makers"),
              ("02", "Middle", "Team managers"),
              ("03", "Junior", "Individual contributors")]
    for i, (n, name, desc) in enumerate(levels):
        ly = mm(106 + i * 12)
        s.append(rect(mm(130), ly, mm(64), mm(11), CREAM))
        s.append(rect(mm(130), ly, mm(0.8), mm(11), GOLD))
        s.append(t1(mm(132), ly + mm(2), mm(10), mm(7),
                    n, SERIF, 13, GOLD, italic=True, anchor="ctr",
                    margin_mm=(0,0,0,0)))
        s.append(t1(mm(143), ly + mm(2), mm(20), mm(7),
                    name, SERIF, 12, INK, bold=True, anchor="ctr",
                    margin_mm=(0,0,0,0)))
        s.append(t1(mm(165), ly + mm(2), mm(28), mm(7),
                    desc, SANS, 8.5, INK_MUTE, anchor="ctr",
                    margin_mm=(0,0,0,0)))
    # Methodology cards
    s.append(line_shape(mm(16), mm(150), mm(194), mm(150), LINE, 0.5))
    s.append(t1(mm(16), mm(154), mm(178), mm(7),
                "How We Approached This Study", SERIF, 13, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(rect(mm(16), mm(165), mm(86), mm(54), WHITE,
                  line_color=LINE, line_w=0.6))
    s.append(rect(mm(20), mm(170), mm(8), mm(8), INK, prst="ellipse"))
    s.append(t1(mm(20), mm(170), mm(8), mm(8), "A", SERIF, 13, GOLD,
                bold=True, italic=True, align="ctr", anchor="ctr",
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(32), mm(171), mm(60), mm(7),
                "Level Lens", SERIF, 12, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(20), mm(184), mm(78), mm(20),
                "Succession is most often associated with senior leadership — "
                "but the senior pipeline is built at junior and middle levels. "
                "All three were assessed with equal rigour.",
                SANS, 8.5, INK_MUTE, lnSpc=140, margin_mm=(0,0,0,0)))
    s.extend([
        rect(mm(20), mm(206), mm(0.6), mm(2), GOLD),
        t1(mm(22), mm(204), mm(78), mm(5),
           "Senior — Succession Readiness Model",
           SANS, 8.5, INK, bold=True, margin_mm=(0,0,0,0)),
        rect(mm(20), mm(214), mm(0.6), mm(2), GOLD),
        t1(mm(22), mm(212), mm(78), mm(5),
           "Middle & Junior — Potential Model",
           SANS, 8.5, INK, bold=True, margin_mm=(0,0,0,0)),
    ])
    # Card B
    s.append(rect(mm(108), mm(165), mm(86), mm(54), WHITE,
                  line_color=LINE, line_w=0.6))
    s.append(rect(mm(112), mm(170), mm(8), mm(8), INK, prst="ellipse"))
    s.append(t1(mm(112), mm(170), mm(8), mm(8), "B", SERIF, 13, GOLD,
                bold=True, italic=True, align="ctr", anchor="ctr",
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(124), mm(171), mm(70), mm(7),
                "Industry × Competency Mapping", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(112), mm(184), mm(78), mm(18),
                "What works in a tech firm differs from what works on a "
                "manufacturing floor. Each sector mapped across all 10 "
                "competencies to surface:",
                SANS, 8.5, INK_MUTE, lnSpc=140, margin_mm=(0,0,0,0)))
    s.extend([
        rect(mm(112), mm(206), mm(0.6), mm(2), GOLD),
        t1(mm(114), mm(204), mm(78), mm(5),
           "Primary Strengths — top-scoring competencies",
           SANS, 8.5, INK, bold=True, margin_mm=(0,0,0,0)),
        rect(mm(112), mm(214), mm(0.6), mm(2), GOLD),
        t1(mm(114), mm(212), mm(78), mm(5),
           "Critical Vulnerabilities — lowest-scoring gaps",
           SANS, 8.5, INK, bold=True, margin_mm=(0,0,0,0)),
    ])
    s.append(t1(mm(16), mm(228), mm(178), mm(28),
                "A standard, one-size-fits-all training approach rarely works. "
                "By targeting industry-specific gaps, leaders build the exact "
                "capabilities their business requires — without spending on "
                "skills their managers already possess.",
                SERIF, 10, INK_MUTE, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.extend(runfoot(5))
    return render_slide(s)


# ---------- slide 6: Methodology ----------

def slide_6_method():
    s = []
    s.extend(runhead("Methodology & Framework"))
    s.extend(eyebrow(mm(16), mm(28), "Section 03"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Research Methodology", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(46), mm(178), mm(13),
                  [("& ", SERIF, 21, INK, True, False),
                   ("Framework", SERIF, 21, GOLD, False, True)],
                  lnSpc=105, margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    s.append(t1(mm(16), mm(68), mm(178), mm(16),
                "Over years of working with organisations across industries and "
                "levels, ten competencies have consistently emerged as the most "
                "reliable indicators of leadership effectiveness. All participants "
                "were assessed on the same framework — making findings directly "
                "comparable across levels and industries.",
                SERIF, 11, INK_SOFT, lnSpc=145, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(92), mm(178), mm(7),
                "10 Core Competencies", SERIF, 13, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(101), mm(194), mm(101), LINE, 0.5))
    # 10 competency tiles 5x2
    comps = [
        ("01", "Customer Focus"),
        ("02", "Personal Effectiveness"),
        ("03", "Building Relationships"),
        ("04", "Execution Excellence"),
        ("05", "Digital Mindset & Innovation"),
        ("06", "Problem Solving & Decision Making"),
        ("07", "Business Acumen"),
        ("08", "People Leadership"),
        ("09", "Leading Change"),
        ("10", "Strategic Thinking"),
    ]
    tile_w = mm(35); tile_h = mm(28); gap = mm(1.5)
    for i, (n, name) in enumerate(comps):
        col = i % 5
        row = i // 5
        tx = mm(16) + col * (tile_w + gap)
        ty = mm(105) + row * (tile_h + gap)
        s.append(rect(tx, ty, tile_w, tile_h, CREAM))
        s.append(rect(tx, ty + tile_h - mm(0.6), tile_w, mm(0.6), GOLD))
        s.append(t1(tx + mm(2), ty + mm(2), tile_w - mm(4), mm(6),
                    n, SERIF, 11, GOLD, italic=True, margin_mm=(0,0,0,0)))
        s.append(t1(tx + mm(2), ty + mm(12), tile_w - mm(4), tile_h - mm(13),
                    name, SERIF, 10, INK, bold=True, lnSpc=120,
                    margin_mm=(0,0,0,0)))
    # Scoring scale
    s.append(t1(mm(16), mm(170), mm(70), mm(7),
                "Scoring Scale", SERIF, 12, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(177), mm(70), mm(5),
                "ALL COMPETENCIES ON A 1–5 SCALE",
                SANS, 8, MUTED, spc=300, margin_mm=(0,0,0,0)))
    # gradient strip approximated with 3 colored rects
    bar_x = mm(80); bar_w = mm(114); bar_y = mm(174); bar_h = mm(4)
    s.append(rect(bar_x, bar_y, mm(38), bar_h, RUST))
    s.append(rect(bar_x + mm(38), bar_y, mm(38), bar_h, "D4B968"))
    s.append(rect(bar_x + mm(76), bar_y, mm(38), bar_h, TEAL))
    s.append(t1(bar_x, bar_y + mm(5), mm(40), mm(4),
                "1.0 · At Development", SANS, 7.5, INK_MUTE, margin_mm=(0,0,0,0)))
    s.append(t1(bar_x + mm(38), bar_y + mm(5), mm(40), mm(4),
                "2.5 · Standard", SANS, 7.5, INK_MUTE, align="ctr",
                margin_mm=(0,0,0,0)))
    s.append(t1(bar_x + mm(74), bar_y + mm(5), mm(40), mm(4),
                "3.5+ · At Strength", SANS, 7.5, INK_MUTE, align="r",
                margin_mm=(0,0,0,0)))
    # Classification table
    s.append(t1(mm(16), mm(196), mm(178), mm(7),
                "How participants were classified",
                SERIF, 13, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(204), mm(194), mm(204), LINE, 0.5))
    rows = [
        ["Level", "Classification Model"],
        ["Senior", "Succession Readiness Model — Ready Now · Ready in 1–2 Years · "
                  "Ready in 2–3 Years · Stay in Current Role"],
        ["Middle", "Potential Model — High Potential · Medium Potential · Low Potential"],
        ["Junior", "Potential Model — High Potential · Medium Potential · Low Potential"],
    ]
    s.append(table_shape(mm(16), mm(207), [30, 148], rows,
                        header_h_mm=8, row_h_mm=14, body_size=9,
                        header_letter_spacing=300))
    s.extend(runfoot(6))
    return render_slide(s)


# ---------- helper: pill (colored capsule label) ----------

def pill(x, y, label, fg=INK, bg=GOLD_PALE):
    w = mm(40); h = mm(5.5)
    parts = [rect(x, y, w, h, bg, prst="roundRect")]
    parts.append(t1(x, y, w, h, label.upper(), SANS, 7.5, fg, bold=True,
                    spc=400, align="ctr", anchor="ctr", margin_mm=(0,0,0,0)))
    return parts

# ---------- helper: stacked horizontal bar ----------

def stacked_bar(x, y, w, h, segments):
    """segments: list of (pct, color, label_text)"""
    parts = []
    cursor = x
    total = sum(p for p, _, _ in segments)
    for pct, color, label in segments:
        seg_w = int(w * pct / total)
        parts.append(rect(cursor, y, seg_w, h, color))
        if seg_w > mm(15):
            parts.append(t1(cursor, y, seg_w, h, label, SANS, 10, WHITE,
                            bold=True, align="ctr", anchor="ctr",
                            margin_mm=(0,0,0,0)))
        cursor += seg_w
    return parts

# ---------- slide 7: Senior insights ----------

def slide_7_senior():
    s = []
    s.extend(runhead("Key Insights · Senior Level"))
    s.extend(eyebrow(mm(16), mm(28), "Section 04 · Senior"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Key Insights", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Senior Level", SERIF, 21, GOLD, italic=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    # Top / Bottom competency lists
    cy = mm(70)
    s.append(line_shape(mm(16), cy, mm(102), cy, TEAL, 1.5))
    s.append(line_shape(mm(108), cy, mm(194), cy, RUST, 1.5))
    s.extend(pill(mm(16), cy + mm(2), "Top Competencies", TEAL, "D9EAE4"))
    s.extend(pill(mm(108), cy + mm(2), "Bottom Competencies", RUST, "F4DDD4"))
    top = ["1.  People Leadership",
           "2.  Problem Solving & Decision Making",
           "3.  Personal Effectiveness"]
    bot = ["1.  Digital Mindset & Innovation",
           "2.  Customer Focus",
           "3.  Leading Change"]
    for i, item in enumerate(top):
        s.append(t1(mm(16), cy + mm(11) + i * mm(6), mm(90), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    for i, item in enumerate(bot):
        s.append(t1(mm(108), cy + mm(11) + i * mm(6), mm(86), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(101), mm(178), mm(7),
                "95% confidence · margin of error ±0.08 · senior leaders score "
                "highest in People Leadership and lowest in Digital Mindset & "
                "Innovation.",
                SANS, 8.5, MUTED, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(112), mm(194), mm(112), LINE, 0.5))
    # Readiness model table
    s.append(t1(mm(16), mm(116), mm(178), mm(6),
                "Succession Readiness Model", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    rows = [
        ["Readiness Category", "Criteria"],
        ["Ready Now",
         "≥25% of competencies At Strength (3.5–5.0); none At Development (0–2.49)"],
        ["Ready in 1–2 Years",
         "≥85% At Strength or Standard (2.5–3.49); ≤15% At Development"],
        ["Ready in 2–3 Years",
         "≥70% At Strength or Standard; ≤35% At Development"],
        ["Stay in Current Role",
         "≥35% At Development — further development needed before step-up "
         "is considered"],
    ]
    s.append(table_shape(mm(16), mm(125), [50, 128], rows,
                        header_h_mm=8, row_h_mm=10, body_size=8.5,
                        header_letter_spacing=300))
    # Readiness distribution stacked bar
    s.append(rect(mm(16), mm(184), mm(178), mm(50), CREAM))
    s.append(rect(mm(16), mm(184), mm(1.2), mm(50), GOLD))
    s.append(t1(mm(20), mm(187), mm(170), mm(5),
                "READINESS · SENIOR LEVEL", SANS, 8, MUTED, bold=True,
                spc=400, margin_mm=(0,0,0,0)))
    bar_segments = [
        (6.5, TEAL, "6.5%"),
        (17.2, GOLD, "17.2%"),
        (12.2, INK_MUTE, "12.2%"),
        (64.1, INK, "64.1%"),
    ]
    s.extend(stacked_bar(mm(20), mm(196), mm(170), mm(10), bar_segments))
    # legend
    leg = [(TEAL, "Ready Now · 6.5%"), (GOLD, "Ready in 1–2 Years · 17.2%"),
           (INK_MUTE, "Ready in 2–3 Years · 12.2%"), (INK, "Stay in Current Role · 64.1%")]
    for i, (col, lbl) in enumerate(leg):
        lx = mm(20) + (i % 2) * mm(85)
        ly = mm(212) + (i // 2) * mm(5)
        s.append(rect(lx, ly + mm(1), mm(2.5), mm(2.5), col))
        s.append(t1(lx + mm(4), ly, mm(80), mm(5), lbl,
                    SANS, 8.5, INK, margin_mm=(0,0,0,0)))
    s.append(t1(mm(20), mm(225), mm(170), mm(7),
                "Fewer than 1 in 4 senior leaders is positioned for "
                "near-term advancement.",
                SANS, 8.5, MUTED, italic=True, margin_mm=(0,0,0,0)))
    # Industry Comparison
    s.append(t1(mm(16), mm(240), mm(178), mm(6),
                "Industry Comparison", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(247), mm(178), mm(28),
                  [("Energy", SANS, 9.5, INK, True, False),
                   (" shows the most balanced readiness profile, with ", SANS, 9.5, TEXT, False, False),
                   ("26.2%", SANS, 9.5, TEAL, True, False),
                   (" Ready Now. ", SANS, 9.5, TEXT, False, False),
                   ("Manufacturing & Mobility", SANS, 9.5, INK, True, False),
                   (" (", SANS, 9.5, TEXT, False, False),
                   ("86.2%", SANS, 9.5, RUST, True, False),
                   (") and ", SANS, 9.5, TEXT, False, False),
                   ("Pharmaceuticals & Healthcare", SANS, 9.5, INK, True, False),
                   (" (", SANS, 9.5, TEXT, False, False),
                   ("82.4%", SANS, 9.5, RUST, True, False),
                   (") carry the largest \"Stay in Current Role\" cohorts.",
                    SANS, 9.5, TEXT, False, False)],
                  lnSpc=145, margin_mm=(0,0,0,0)))
    s.extend(runfoot(7))
    return render_slide(s)


# ---------- slide 8: Middle insights ----------

def slide_8_middle():
    s = []
    s.extend(runhead("Key Insights · Middle Level"))
    s.extend(eyebrow(mm(16), mm(28), "Section 05 · Middle"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Key Insights", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Middle Level", SERIF, 21, GOLD, italic=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    cy = mm(70)
    s.append(line_shape(mm(16), cy, mm(102), cy, TEAL, 1.5))
    s.append(line_shape(mm(108), cy, mm(194), cy, RUST, 1.5))
    s.extend(pill(mm(16), cy + mm(2), "Top Competencies", TEAL, "D9EAE4"))
    s.extend(pill(mm(108), cy + mm(2), "Bottom Competencies", RUST, "F4DDD4"))
    top = ["1.  Personal Effectiveness", "2.  Business Acumen", "3.  Execution Excellence"]
    bot = ["1.  Leading Change", "2.  Strategic Thinking", "3.  Building Relationships"]
    for i, item in enumerate(top):
        s.append(t1(mm(16), cy + mm(11) + i * mm(6), mm(90), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    for i, item in enumerate(bot):
        s.append(t1(mm(108), cy + mm(11) + i * mm(6), mm(86), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(101), mm(178), mm(7),
                "95% confidence · margin of error ±0.07 · middle managers excel "
                "at Personal Effectiveness but require significant support in "
                "Leading Change.",
                SANS, 8.5, MUTED, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(112), mm(194), mm(112), LINE, 0.5))
    # Potential model
    s.append(t1(mm(16), mm(116), mm(178), mm(6),
                "Potential Model · Middle Level", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    rows = [
        ["Category", "Score", "Interpretation"],
        ["High Potential", "≥ 3.0", "Strong capability; well-positioned to grow"],
        ["Medium Potential", "2.5 – 2.99", "Reasonable capability; some development needed"],
        ["Low Potential", "< 2.5", "Meaningful development needed"],
    ]
    s.append(table_shape(mm(16), mm(124), [38, 28, 112], rows,
                        header_h_mm=8, row_h_mm=10, body_size=9))
    # Junior vs Middle stacked bars
    s.append(rect(mm(16), mm(174), mm(178), mm(60), CREAM))
    s.append(rect(mm(16), mm(174), mm(1.2), mm(60), GOLD))
    s.append(t1(mm(20), mm(177), mm(170), mm(5),
                "HIGH POTENTIAL DISTRIBUTION · JUNIOR VS MIDDLE",
                SANS, 8, MUTED, bold=True, spc=400, margin_mm=(0,0,0,0)))
    s.append(t1(mm(20), mm(184), mm(50), mm(5),
                "Junior", SERIF, 11, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(70), mm(184), mm(120), mm(5),
                "n = 100% pipeline", SANS, 8, MUTED, align="r",
                margin_mm=(0,0,0,0)))
    junior_segs = [(54.4, TEAL, "54.4%"), (36.9, GOLD, "36.9%"),
                   (8.6, RUST, "8.6%")]
    s.extend(stacked_bar(mm(20), mm(190), mm(170), mm(7), junior_segs))
    s.append(t1(mm(20), mm(202), mm(50), mm(5),
                "Middle", SERIF, 11, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(70), mm(202), mm(120), mm(5),
                "↓ 14.4 pts High Potential · ↑ 20.1 pts Low Potential",
                SANS, 8, RUST, bold=True, align="r", margin_mm=(0,0,0,0)))
    middle_segs = [(40.0, TEAL, "40.0%"), (31.3, GOLD, "31.3%"),
                   (28.7, RUST, "28.7%")]
    s.extend(stacked_bar(mm(20), mm(208), mm(170), mm(7), middle_segs))
    # legend
    leg = [(TEAL, "High Potential"), (GOLD, "Medium Potential"),
           (RUST, "Low Potential")]
    for i, (col, lbl) in enumerate(leg):
        lx = mm(20) + i * mm(57)
        s.append(rect(lx, mm(220), mm(2.5), mm(2.5), col))
        s.append(t1(lx + mm(4), mm(219), mm(54), mm(5), lbl,
                    SANS, 8.5, INK_MUTE, margin_mm=(0,0,0,0)))
    # Industry comparison
    s.append(t1(mm(16), mm(240), mm(178), mm(6),
                "Industry Comparison", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(247), mm(178), mm(28),
                  [("Education", SANS, 9.5, INK, True, False),
                   (" (", SANS, 9.5, TEXT, False, False),
                   ("77.8%", SANS, 9.5, TEAL, True, False),
                   (") and ", SANS, 9.5, TEXT, False, False),
                   ("Manufacturing & Mobility", SANS, 9.5, INK, True, False),
                   (" (", SANS, 9.5, TEXT, False, False),
                   ("66.7%", SANS, 9.5, TEAL, True, False),
                   (") show strong High Potential concentrations. ",
                    SANS, 9.5, TEXT, False, False),
                   ("Infrastructure & EPC", SANS, 9.5, INK, True, False),
                   (" presents a polarised profile — 47.1% High Potential "
                    "coexisting with ", SANS, 9.5, TEXT, False, False),
                   ("51.0%", SANS, 9.5, RUST, True, False),
                   (" Low Potential. ", SANS, 9.5, TEXT, False, False),
                   ("Consumer & Retail", SANS, 9.5, INK, True, False),
                   (" sees a notable shift with ", SANS, 9.5, TEXT, False, False),
                   ("44.3%", SANS, 9.5, RUST, True, False),
                   (" in the Low Potential band.", SANS, 9.5, TEXT, False, False)],
                  lnSpc=145, margin_mm=(0,0,0,0)))
    s.extend(runfoot(8))
    return render_slide(s)


# ---------- slide 9: Junior insights ----------

def slide_9_junior():
    s = []
    s.extend(runhead("Key Insights · Junior Level"))
    s.extend(eyebrow(mm(16), mm(28), "Section 06 · Junior"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Key Insights", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Junior Level", SERIF, 21, GOLD, italic=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    cy = mm(70)
    s.append(line_shape(mm(16), cy, mm(102), cy, TEAL, 1.5))
    s.append(line_shape(mm(108), cy, mm(194), cy, RUST, 1.5))
    s.extend(pill(mm(16), cy + mm(2), "Top Competencies", TEAL, "D9EAE4"))
    s.extend(pill(mm(108), cy + mm(2), "Bottom Competencies", RUST, "F4DDD4"))
    top = ["1.  Business Acumen", "2.  Personal Effectiveness", "3.  Execution Excellence"]
    bot = ["1.  Leading Change", "2.  Digital Mindset & Innovation", "3.  People Leadership"]
    for i, item in enumerate(top):
        s.append(t1(mm(16), cy + mm(11) + i * mm(6), mm(90), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    for i, item in enumerate(bot):
        s.append(t1(mm(108), cy + mm(11) + i * mm(6), mm(86), mm(6),
                    item, SANS, 10, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(101), mm(178), mm(7),
                "95% confidence · margin of error ±0.06 · junior professionals "
                "show strong Business Acumen but score lowest in Leading Change.",
                SANS, 8.5, MUTED, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(112), mm(194), mm(112), LINE, 0.5))
    # Potential Model
    s.append(t1(mm(16), mm(116), mm(178), mm(6),
                "Potential Model · Junior Level", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    rows = [
        ["Category", "Score", "Interpretation"],
        ["High Potential", "≥ 3.0", "Strong capability; well-positioned to grow"],
        ["Medium Potential", "2.5 – 2.99", "Reasonable capability; some development needed"],
        ["Low Potential", "< 2.5", "Meaningful development needed"],
    ]
    s.append(table_shape(mm(16), mm(124), [38, 28, 112], rows,
                        header_h_mm=8, row_h_mm=10, body_size=9))
    # Junior potential bar
    s.append(rect(mm(16), mm(174), mm(178), mm(54), CREAM))
    s.append(rect(mm(16), mm(174), mm(1.2), mm(54), GOLD))
    s.append(t1(mm(20), mm(177), mm(170), mm(5),
                "POTENTIAL · JUNIOR LEVEL",
                SANS, 8, MUTED, bold=True, spc=400, margin_mm=(0,0,0,0)))
    junior_segs = [(54.4, TEAL, "54.4%"), (36.9, GOLD, "36.9%"),
                   (8.6, RUST, "8.6%")]
    s.extend(stacked_bar(mm(20), mm(186), mm(170), mm(12), junior_segs))
    # legend
    leg = [(TEAL, "High Potential · 54.4%"), (GOLD, "Medium Potential · 36.9%"),
           (RUST, "Low Potential · 8.6%")]
    for i, (col, lbl) in enumerate(leg):
        lx = mm(20) + i * mm(57)
        s.append(rect(lx, mm(204), mm(2.5), mm(2.5), col))
        s.append(t1(lx + mm(4), mm(203), mm(54), mm(5), lbl,
                    SANS, 8.5, INK, margin_mm=(0,0,0,0)))
    s.append(t1(mm(20), mm(214), mm(170), mm(7),
                "The majority of the junior pipeline shows a positive growth "
                "trajectory — but this strength erodes at the next transition.",
                SANS, 8.5, MUTED, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    # Industry Comparison
    s.append(t1(mm(16), mm(236), mm(178), mm(6),
                "Industry Comparison", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(243), mm(178), mm(30),
                  [("BFSI", SANS, 9.5, INK, True, False),
                   (" leads with ", SANS, 9.5, TEXT, False, False),
                   ("70.8%", SANS, 9.5, TEAL, True, False),
                   (" High Potential; ", SANS, 9.5, TEXT, False, False),
                   ("Consumer & Retail", SANS, 9.5, INK, True, False),
                   (" follows at ", SANS, 9.5, TEXT, False, False),
                   ("61.8%", SANS, 9.5, TEAL, True, False),
                   (". ", SANS, 9.5, TEXT, False, False),
                   ("Education", SANS, 9.5, INK, True, False),
                   (" shows a divergent pattern with the lowest High Potential "
                    "share (", SANS, 9.5, TEXT, False, False),
                   ("33.3%", SANS, 9.5, RUST, True, False),
                   (") and the highest Low Potential band (",
                    SANS, 9.5, TEXT, False, False),
                   ("22.8%", SANS, 9.5, RUST, True, False),
                   (").", SANS, 9.5, TEXT, False, False)],
                  lnSpc=145, margin_mm=(0,0,0,0)))
    s.extend(runfoot(9))
    return render_slide(s)


# ---------- slide 10: Industry × Competency ----------

def slide_10_industry():
    s = []
    s.extend(runhead("Industry × Competency Analysis"))
    s.extend(eyebrow(mm(16), mm(28), "Section 07"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Industry × Competency", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Analysis", SERIF, 21, GOLD, italic=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    # Big industry table
    rows = [
        ["Industry", "Primary Strengths", "Critical Vulnerabilities"],
        ["BFSI",
         "Business Acumen 2.96 · Customer Focus 2.94",
         "Execution Excellence 2.57 · People Leadership 2.65"],
        ["Consumer & Retail",
         "Building Relationships 2.99 · Personal Effectiveness 2.72",
         "Business Acumen 2.20 · Digital Mindset 2.20"],
        ["Education",
         "Business Acumen 2.81 · Leading Change 2.81",
         "Digital Mindset 2.32 · People Leadership 2.43"],
        ["Energy",
         "Execution Excellence 2.92 · Strategic Thinking 2.87",
         "People Leadership 2.57 · Personal Effectiveness 2.61"],
        ["Infrastructure & EPC",
         "Business Acumen 3.11 · Execution Excellence 2.89",
         "Strategic Thinking 2.19 · Leading Change 2.36"],
        ["IT & Technology",
         "Execution Excellence 2.68 · Personal Effectiveness 2.66",
         "Digital Mindset 2.33 · Leading Change 2.48"],
        ["Manufacturing & Mobility",
         "Execution Excellence 2.94 · Personal Effectiveness 2.70",
         "Digital Mindset 2.09 · Strategic Thinking 2.44"],
        ["Pharma & Healthcare",
         "Building Relationships 3.14 · Problem Solving & DM 2.86",
         "Leading Change 1.98 · Digital Mindset 2.25"],
    ]
    s.append(table_shape(mm(16), mm(68), [42, 70, 66], rows,
                        header_h_mm=8, row_h_mm=10, body_size=8.5,
                        header_letter_spacing=300))
    # Cross-industry themes
    s.append(t1(mm(16), mm(170), mm(178), mm(6),
                "Cross-Industry Themes", SERIF, 12, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(178), mm(194), mm(178), LINE, 0.5))
    themes = [
        ("01", "Personal Management is a relative strength",
         "Most sectors score consistently in Personal Effectiveness — a "
         "baseline strength, but not a differentiator."),
        ("02", "Digital Mindset & Innovation is a structural gap",
         "A critical vulnerability in 6 of 8 industries. Manufacturing & "
         "Mobility scores 2.09. Even IT & Technology sits at 2.33 — a "
         "leadership mindset problem, not a technology access problem."),
        ("03", "Leading Change is consistently underdeveloped",
         "Pharma & Healthcare's 1.98 is the single lowest score in the "
         "dataset. At a moment of regulatory and market disruption, this "
         "is a systemic risk."),
        ("04", "Execution does not translate to strategy",
         "Manufacturing, Energy and Infrastructure score well in Execution "
         "but poorly in Strategic Thinking — strong at delivering within "
         "parameters, weak at defining them."),
        ("05", "People Leadership is a persistent blind spot",
         "Low or vulnerable in BFSI (2.65), Energy (2.57) and Education "
         "(2.43). Senior leaders who cannot develop the talent beneath them "
         "constrain the very pipelines they are meant to build."),
    ]
    ty = mm(181)
    th = mm(18)
    for i, (n, head, body) in enumerate(themes):
        cy = ty + i * th
        s.append(t1(mm(16), cy, mm(14), mm(13),
                    n, SERIF, 13, GOLD, italic=True, lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(t1(mm(30), cy + mm(0.5), mm(165), mm(5),
                    head, SANS, 9.5, INK, bold=True, margin_mm=(0,0,0,0)))
        s.append(t1(mm(30), cy + mm(6), mm(165), mm(11),
                    body, SANS, 8.5, INK_MUTE, lnSpc=140, margin_mm=(0,0,0,0)))
        if i < len(themes) - 1:
            s.append(line_shape(mm(16), cy + th - mm(0.5), mm(194),
                                cy + th - mm(0.5), LINE_SOFT, 0.4))
    s.extend(runfoot(10))
    return render_slide(s)


# ---------- slide 11: Strategic Takeaways Part 1 ----------

def slide_11_takeaways_1():
    s = []
    s.extend(runhead("Strategic Takeaways · Part 1 of 2"))
    s.extend(eyebrow(mm(16), mm(28), "Section 08"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "Strategic", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(46), mm(178), mm(13),
                "Takeaways", SERIF, 21, GOLD, italic=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    s.append(t1(mm(16), mm(68), mm(178), mm(8),
                "Five priorities for organisations serious about converting "
                "succession from a reactive scramble into a strategic discipline.",
                SERIF, 11, INK_SOFT, lnSpc=140, margin_mm=(0,0,0,0)))
    # Takeaway 1
    ty = mm(82)
    s.append(t1(mm(16), ty, mm(20), mm(15),
                "01", SERIF, 36, GOLD, bold=True, italic=True, lnSpc=90,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty, mm(156), mm(7),
                "Address the senior succession gap", SERIF, 13, INK, bold=True,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(38), ty + mm(7), mm(156), mm(7),
                  [("Only ", SANS, 9.5, TEXT, False, False),
                   ("6.5%", SANS, 9.5, INK, True, False),
                   (" of Senior leaders are Ready Now. Most exposed sectors:",
                    SANS, 9.5, TEXT, False, False)],
                  lnSpc=140, margin_mm=(0,0,0,0)))
    risk_cells = [
        ("86.2%", "Manufacturing & Mobility", "Stay in role"),
        ("82.4%", "Pharma & Healthcare", "Stay in role"),
        ("74.5%", "IT & Technology", "Stay in role"),
        ("0.0%",  "Infrastructure & EPC", "Ready now"),
    ]
    rcy = ty + mm(16)
    rcw = mm(38)
    for i, (pct, lbl, meta) in enumerate(risk_cells):
        cx = mm(38) + i * mm(40)
        s.append(rect(cx, rcy, rcw, mm(20), CREAM))
        s.append(rect(cx, rcy + mm(20) - mm(0.6), rcw, mm(0.6), RUST))
        s.append(t1(cx + mm(2), rcy + mm(2), rcw - mm(2), mm(7),
                    pct, SERIF, 16, INK, bold=True, lnSpc=100,
                    margin_mm=(0,0,0,0)))
        s.append(t1(cx + mm(2), rcy + mm(10), rcw - mm(2), mm(6),
                    lbl, SANS, 8.5, INK, bold=True, lnSpc=120,
                    margin_mm=(0,0,0,0)))
        s.append(t1(cx + mm(2), rcy + mm(15), rcw - mm(2), mm(4),
                    meta.upper(), SANS, 7, MUTED, spc=300, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(38), mm(156), mm(8),
                "Design targeted acceleration pathways for the Ready in 1–2 "
                "Years cohort (17.2%). The Energy sector — Ready Now 26.2% — "
                "may serve as the reference model.",
                SANS, 8.5, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(132), mm(194), mm(132), LINE_SOFT, 0.4))
    # Takeaway 2
    ty = mm(135)
    s.append(t1(mm(16), ty, mm(20), mm(15),
                "02", SERIF, 36, GOLD, bold=True, italic=True, lnSpc=90,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty, mm(156), mm(7),
                "Prioritise Leading Change & Digital Mindset",
                SERIF, 13, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(7), mm(156), mm(6),
                "Both rank in the bottom three at every level. These gaps do "
                "not resolve through tenure.",
                SANS, 9.5, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    # Mini bar chart
    bars = [
        ("Leading Change · Junior", 2.25, RUST),
        ("Leading Change · Middle", 2.36, RUST),
        ("Leading Change · Senior", 2.67, RUST),
        ("Digital Mindset · Junior", 2.39, GOLD),
        ("Digital Mindset · Middle", 2.66, GOLD),
        ("Digital Mindset · Senior", 2.33, GOLD),
    ]
    bx = mm(38); by = ty + mm(15); bw_total = mm(110); bh = mm(3.5)
    for i, (lbl, val, col) in enumerate(bars):
        ry = by + i * mm(5)
        s.append(t1(bx, ry, mm(50), mm(4),
                    lbl, SANS, 8, INK_MUTE, margin_mm=(0,0,0,0)))
        s.append(rect(bx + mm(50), ry + mm(0.6), bw_total, mm(2.2),
                      LINE_SOFT))
        s.append(rect(bx + mm(50), ry + mm(0.6),
                      int(bw_total * val / 5.0), mm(2.2), col))
        s.append(t1(bx + mm(50) + bw_total + mm(2), ry, mm(15), mm(4),
                    f"{val:.2f}", MONO, 8, INK, bold=True,
                    margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(48), mm(156), mm(7),
                "Pharma & Healthcare — Leading Change 1.98 (lowest in dataset). "
                "Manufacturing & Mobility — Digital Mindset 2.09.",
                SANS, 8, MUTED, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(line_shape(mm(16), mm(208), mm(194), mm(208), LINE_SOFT, 0.4))
    # Takeaway 3
    ty = mm(212)
    s.append(t1(mm(16), ty, mm(20), mm(15),
                "03", SERIF, 36, GOLD, bold=True, italic=True, lnSpc=90,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty, mm(156), mm(7),
                "Intervene at the Junior-to-Middle transition",
                SERIF, 13, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(trun(mm(38), ty + mm(7), mm(156), mm(8),
                  [("High Potential drops ", SANS, 9.5, TEXT, False, False),
                   ("14 points", SANS, 9.5, INK, True, False),
                   ("; Low Potential rises ", SANS, 9.5, TEXT, False, False),
                   ("20 points", SANS, 9.5, INK, True, False),
                   (". Two industries demand immediate attention:",
                    SANS, 9.5, TEXT, False, False)],
                  lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(mm(40), ty + mm(20), mm(154), mm(7),
                "•  Consumer & Retail — 44.3% Low Potential at Middle level",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(mm(40), ty + mm(26), mm(154), mm(11),
                "•  Infrastructure & EPC — 51.0% Low Potential despite 47.1% "
                "High Potential, signalling polarisation rather than orderly "
                "progression",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.extend(runfoot(11))
    return render_slide(s)


# ---------- slide 12: Strategic Takeaways Part 2 ----------

def slide_12_takeaways_2():
    s = []
    s.extend(runhead("Strategic Takeaways · Part 2 of 2"))
    s.extend(eyebrow(mm(16), mm(28), "Section 08 · continued"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "From Insight", SERIF, 21, INK, bold=True, lnSpc=105,
                margin_mm=(0,0,0,0)))
    s.append(trun(mm(16), mm(46), mm(178), mm(13),
                  [("to ", SERIF, 21, INK, True, False),
                   ("Action", SERIF, 21, GOLD, False, True)],
                  lnSpc=105, margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(62)))
    # Takeaway 4
    ty = mm(68)
    s.append(t1(mm(16), ty, mm(20), mm(15),
                "04", SERIF, 36, GOLD, bold=True, italic=True, lnSpc=90,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty, mm(156), mm(7),
                "Refresh business strategy skills for senior leaders",
                SERIF, 13, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(7), mm(156), mm(10),
                "People Leadership rises with seniority — Business Acumen "
                "falls. Senior development must rebuild commercial orientation, "
                "not only people-management capability.",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    # Crossover chart (visual approximation)
    cx = mm(38); cy = ty + mm(20); cw = mm(156); ch = mm(58)
    s.append(rect(cx, cy, cw, ch, CREAM))
    s.append(rect(cx, cy, mm(1.2), ch, GOLD))
    s.append(t1(cx + mm(4), cy + mm(2), cw - mm(4), mm(5),
                "COMPETENCY INVERSION · JUNIOR → SENIOR",
                SANS, 8, MUTED, bold=True, spc=400, margin_mm=(0,0,0,0)))
    # gridlines
    plot_x = cx + mm(20); plot_y = cy + mm(10); plot_w = cw - mm(28)
    plot_h = mm(36)
    for i in range(4):
        gy = plot_y + i * plot_h // 3
        s.append(line_shape(plot_x, gy, plot_x + plot_w, gy, LINE, 0.3))
    # Y-axis labels
    for i, label in enumerate(["4.0", "3.5", "3.0", "2.5"]):
        s.append(t1(cx + mm(2), plot_y + i * plot_h // 3 - mm(2),
                    mm(15), mm(5), label, SANS, 7.5, MUTED,
                    align="r", margin_mm=(0,0,0,0)))
    # X-axis labels
    levels = [("JUNIOR", plot_x + plot_w // 6),
              ("MIDDLE", plot_x + plot_w // 2),
              ("SENIOR", plot_x + 5 * plot_w // 6)]
    for lbl, x in levels:
        s.append(t1(x - mm(15), plot_y + plot_h + mm(2), mm(30), mm(5),
                    lbl, SANS, 8, INK, bold=True, spc=300, align="ctr",
                    margin_mm=(0,0,0,0)))
    # Function: map score to y. 2.5..4.0 -> bottom..top
    def y_for(score):
        return int(plot_y + plot_h * (4.0 - score) / 1.5)
    pts_x = [plot_x + plot_w // 6, plot_x + plot_w // 2,
             plot_x + 5 * plot_w // 6]
    # Business Acumen line: navy. 3.87, 2.86, 2.82
    ba_pts = list(zip(pts_x, [y_for(3.87), y_for(2.86), y_for(2.82)]))
    for i in range(len(ba_pts) - 1):
        x1, y1 = ba_pts[i]; x2, y2 = ba_pts[i + 1]
        s.append(line_shape(x1, y1, x2, y2, INK, 1.6))
    for i, (px, py) in enumerate(ba_pts):
        s.append(rect(px - mm(1), py - mm(1), mm(2), mm(2), INK,
                      prst="ellipse"))
    ba_vals = ["3.87", "2.86", "2.82"]
    for i, ((px, py), v) in enumerate(zip(ba_pts, ba_vals)):
        offset_y = -mm(5) if i == 0 else (-mm(5) if v == "2.86" else -mm(5))
        s.append(t1(px - mm(8), py + offset_y, mm(16), mm(4),
                    v, SANS, 8, INK, bold=True, align="ctr",
                    margin_mm=(0,0,0,0)))
    # People Leadership line: gold. 2.53, 2.79, 3.11
    pl_pts = list(zip(pts_x, [y_for(2.53), y_for(2.79), y_for(3.11)]))
    for i in range(len(pl_pts) - 1):
        x1, y1 = pl_pts[i]; x2, y2 = pl_pts[i + 1]
        s.append(line_shape(x1, y1, x2, y2, GOLD, 1.6))
    for i, (px, py) in enumerate(pl_pts):
        s.append(rect(px - mm(1), py - mm(1), mm(2), mm(2), GOLD,
                      prst="ellipse"))
    pl_vals = ["2.53", "2.79", "3.11"]
    for (px, py), v in zip(pl_pts, pl_vals):
        s.append(t1(px - mm(8), py + mm(2), mm(16), mm(4),
                    v, SANS, 8, GOLD_DK, bold=True, align="ctr",
                    margin_mm=(0,0,0,0)))
    # Legend
    s.append(rect(cx + mm(4), cy + ch - mm(7), mm(5), mm(0.8), INK))
    s.append(t1(cx + mm(11), cy + ch - mm(8.5), mm(40), mm(4),
                "Business Acumen", SANS, 8, INK, margin_mm=(0,0,0,0)))
    s.append(rect(cx + mm(60), cy + ch - mm(7), mm(5), mm(0.8), GOLD))
    s.append(t1(cx + mm(67), cy + ch - mm(8.5), mm(45), mm(4),
                "People Leadership", SANS, 8, INK, margin_mm=(0,0,0,0)))
    # Takeaway 5
    ty = mm(154)
    s.append(t1(mm(16), ty, mm(20), mm(15),
                "05", SERIF, 36, GOLD, bold=True, italic=True, lnSpc=90,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty, mm(156), mm(7),
                "Treat People Leadership as a pipeline multiplier",
                SERIF, 13, INK, bold=True, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(7), mm(156), mm(20),
                "Across industries, People Leadership appears repeatedly as a "
                "critical vulnerability — at the bottom in BFSI, Energy and "
                "Education. The compounding effect is severe: senior leaders "
                "who cannot develop the talent beneath them actively constrain "
                "the pipeline they are meant to build.",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), ty + mm(28), mm(156), mm(16),
                "Development programmes across all three levels should "
                "explicitly address People Leadership as a structural enabler "
                "of succession readiness — not as a soft skill assumed to "
                "arrive with seniority.",
                SANS, 9, TEXT, lnSpc=140, margin_mm=(0,0,0,0)))
    # Bottom line callout
    s.append(rect(mm(16), mm(208), mm(178), mm(60), INK))
    s.append(rect(mm(16), mm(208), mm(1.2), mm(60), GOLD))
    s.append(t1(mm(20), mm(212), mm(170), mm(5),
                "THE BOTTOM LINE", SANS, 8, GOLD, bold=True, spc=600,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(20), mm(220), mm(170), mm(48),
                "India's leadership base manages upward well — delivering "
                "results, executing tasks. It is less equipped to lead "
                "downward, in the direction that builds pipelines. Until that "
                "shifts, succession risk will continue to grow with leadership "
                "tenure rather than reduce with it.",
                SERIF, 14, WHITE, italic=True, lnSpc=135, margin_mm=(0,0,0,0)))
    s.extend(runfoot(12))
    return render_slide(s)


# ---------- slide 13: About People Business ----------

def slide_13_about():
    s = []
    s.extend(runhead("About"))
    s.extend(eyebrow(mm(16), mm(28), "Section 09"))
    s.append(t1(mm(16), mm(34), mm(178), mm(13),
                "About", SERIF, 28, INK, bold=True, lnSpc=100,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(48), mm(178), mm(13),
                "People Business", SERIF, 28, GOLD, italic=True, lnSpc=100,
                margin_mm=(0,0,0,0)))
    s.extend(gold_rule(mm(16), mm(66)))
    s.append(t1(mm(16), mm(72), mm(170), mm(20),
                "People Business partners with organisations to identify, "
                "assess and develop leadership talent — building succession "
                "pipelines that withstand pressure rather than break under it.",
                SERIF, 12, INK_SOFT, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(96), mm(170), mm(20),
                "Our work spans cross-industry leadership assessment, "
                "competency-based development, and succession architecture. "
                "We believe leadership readiness is engineered — not "
                "inherited — and that the data in this whitepaper points to "
                "a clear, actionable path forward for Indian enterprises "
                "preparing for the next decade of growth.",
                SANS, 9.5, INK_MUTE, lnSpc=145, margin_mm=(0,0,0,0)))
    # 3 cards
    cards = [
        ("01", "Assess",
         "Cross-industry, competency-level diagnostics across all "
         "leadership levels."),
        ("02", "Develop",
         "Targeted programmes that close the specific gaps your sector "
         "and organisation face."),
        ("03", "Architect",
         "Structured succession pipelines built level-by-level — not just "
         "at the C-suite."),
    ]
    cy = mm(140)
    cw = mm(58)
    for i, (n, name, body) in enumerate(cards):
        cx = mm(16) + i * mm(60)
        s.append(rect(cx, cy, cw, mm(48), WHITE, line_color=LINE, line_w=0.5))
        s.append(rect(cx, cy, cw, mm(0.8), GOLD))
        s.append(t1(cx + mm(3), cy + mm(4), cw - mm(6), mm(7),
                    n, SERIF, 14, GOLD, italic=True, margin_mm=(0,0,0,0)))
        s.append(t1(cx + mm(3), cy + mm(13), cw - mm(6), mm(8),
                    name, SERIF, 14, INK, bold=True, margin_mm=(0,0,0,0)))
        s.append(t1(cx + mm(3), cy + mm(22), cw - mm(6), mm(24),
                    body, SANS, 9, INK_MUTE, lnSpc=145, margin_mm=(0,0,0,0)))
    # Quote band
    qy = mm(196)
    s.append(rect(mm(16), qy, mm(178), mm(50), INK))
    s.append(t1(mm(20), qy - mm(5), mm(20), mm(20),
                "“", SERIF, 80, GOLD, italic=True, lnSpc=80,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), qy + mm(8), mm(150), mm(28),
                "Build the pipeline before the pressure arrives. Every senior "
                "succession crisis is a junior development decision that was "
                "deferred.",
                SERIF, 14, WHITE, italic=True, lnSpc=140, margin_mm=(0,0,0,0)))
    s.append(t1(mm(38), qy + mm(38), mm(150), mm(6),
                "— PEOPLE BUSINESS · RESEARCH PRACTICE",
                SANS, 8, GOLD, bold=True, spc=400, margin_mm=(0,0,0,0)))
    # Bottom band
    s.append(line_shape(mm(16), mm(255), mm(194), mm(255), LINE, 0.5))
    s.append(t1(mm(16), mm(258), mm(110), mm(5),
                "● PEOPLE BUSINESS", SANS, 9, INK, bold=True, spc=500,
                margin_mm=(0,0,0,0)))
    s.append(t1(mm(16), mm(265), mm(110), mm(5),
                "India Leadership Pipeline Report · Edition 01 · May 2026",
                SANS, 8, MUTED, margin_mm=(0,0,0,0)))
    s.append(t1(mm(140), mm(258), mm(54), mm(5),
                "CONFIDENTIAL", SANS, 8, RUST, bold=True, spc=400,
                align="r", margin_mm=(0,0,0,0)))
    s.append(t1(mm(140), mm(265), mm(54), mm(5),
                "© 2026 People Business · For internal use only",
                SANS, 8, MUTED, align="r", margin_mm=(0,0,0,0)))
    s.extend(runfoot(13))
    return render_slide(s)


# ============================================================
# OOXML SCAFFOLDING TEMPLATES
# ============================================================

CONTENT_TYPES_TPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>'
    '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>'
    '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    '{SLIDE_OVERRIDES}'
    '</Types>'
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    '</Relationships>'
)

CORE_XML_TPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    'xmlns:dcterms="http://purl.org/dc/terms/" '
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    '<dc:title>Bridging the Pipeline</dc:title>'
    '<dc:creator>People Business</dc:creator>'
    '<cp:lastModifiedBy>People Business</cp:lastModifiedBy>'
    '<dcterms:created xsi:type="dcterms:W3CDTF">{CREATED}</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">{CREATED}</dcterms:modified>'
    '</cp:coreProperties>'
)

APP_XML_TPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<TotalTime>0</TotalTime><Words>0</Words><Application>People Business Generator</Application>'
    '<PresentationFormat>A4 Portrait</PresentationFormat>'
    '<Slides>{N}</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides>'
    '<MMClips>0</MMClips><ScaleCrop>false</ScaleCrop>'
    '<Company>People Business</Company>'
    '<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion>'
    '</Properties>'
)


# ---------- theme (minimal but valid) ----------
THEME_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="People Business">'
    '<a:themeElements>'
    '<a:clrScheme name="People Business">'
    '<a:dk1><a:srgbClr val="0A1F3D"/></a:dk1>'
    '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="1B355E"/></a:dk2>'
    '<a:lt2><a:srgbClr val="FAF6EC"/></a:lt2>'
    '<a:accent1><a:srgbClr val="C9A961"/></a:accent1>'
    '<a:accent2><a:srgbClr val="2C7A6B"/></a:accent2>'
    '<a:accent3><a:srgbClr val="B8593A"/></a:accent3>'
    '<a:accent4><a:srgbClr val="4A6385"/></a:accent4>'
    '<a:accent5><a:srgbClr val="6E7A91"/></a:accent5>'
    '<a:accent6><a:srgbClr val="E4DCC4"/></a:accent6>'
    '<a:hlink><a:srgbClr val="0A1F3D"/></a:hlink>'
    '<a:folHlink><a:srgbClr val="6E7A91"/></a:folHlink>'
    '</a:clrScheme>'
    '<a:fontScheme name="People Business">'
    '<a:majorFont><a:latin typeface="Playfair Display"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Inter"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
    '</a:fontScheme>'
    '<a:fmtScheme name="Office">'
    '<a:fillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="35000"><a:schemeClr val="phClr"><a:tint val="37000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/><a:satMod val="350000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="51000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="80000"><a:schemeClr val="phClr"><a:shade val="93000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="94000"/><a:satMod val="135000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill>'
    '</a:fillStyleLst>'
    '<a:lnStyleLst>'
    '<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '<a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '<a:ln w="38100" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
    '</a:lnStyleLst>'
    '<a:effectStyleLst>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>'
    '</a:effectStyleLst>'
    '<a:bgFillStyleLst>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>'
    '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'
    '</a:bgFillStyleLst>'
    '</a:fmtScheme>'
    '</a:themeElements>'
    '<a:objectDefaults/><a:extraClrSchemeLst/>'
    '</a:theme>'
)


# ---------- slide master / layout ----------

SLIDE_MASTER_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
    '<p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '</p:spTree></p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
    'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
    'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    '<p:txStyles>'
    '<p:titleStyle><a:lvl1pPr><a:defRPr sz="4000"><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
    '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle>'
    '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle>'
    '</p:txStyles>'
    '</p:sldMaster>'
)

SLIDE_MASTER_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    '</Relationships>'
)

SLIDE_LAYOUT_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'type="blank" preserve="1">'
    '<p:cSld name="Blank">'
    '<p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    '</p:spTree></p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    '</p:sldLayout>'
)

SLIDE_LAYOUT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    '</Relationships>'
)

SLIDE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '</Relationships>'
)


# ---------- presentation, presProps, viewProps, tableStyles ----------

PRESENTATION_XML_TPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'saveSubsetFonts="1">'
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
    '<p:sldIdLst>{SLIDE_IDS}</p:sldIdLst>'
    f'<p:sldSz cx="{W}" cy="{H}" type="A4"/>'
    f'<p:notesSz cx="{H}" cy="{W}"/>'
    '<p:defaultTextStyle>'
    '<a:defPPr><a:defRPr lang="en-US"/></a:defPPr>'
    '</p:defaultTextStyle>'
    '</p:presentation>'
)

PRESENTATION_RELS_TPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    '{SLIDE_RELS}'
    '<Relationship Id="rId{IDX_THEME}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
    '<Relationship Id="rId{IDX_PRESPROPS}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>'
    '<Relationship Id="rId{IDX_VIEWPROPS}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>'
    '<Relationship Id="rId{IDX_TBLSTYLES}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>'
    '</Relationships>'
)

PRES_PROPS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
)

VIEW_PROPS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>'
    '<p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1">'
    '<p:scale><a:sx n="50" d="100"/><a:sy n="50" d="100"/></p:scale>'
    '<p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>'
    '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>'
)

TABLE_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
)


# ============================================================
# MAIN — assemble everything into PPTX zip
# ============================================================

def build_pptx(out_path="Bridging_the_Pipeline.pptx"):
    builders = [
        slide_1_cover, slide_2_toc, slide_3_exec, slide_4_intro_1,
        slide_5_intro_2, slide_6_method, slide_7_senior, slide_8_middle,
        slide_9_junior, slide_10_industry, slide_11_takeaways_1,
        slide_12_takeaways_2, slide_13_about,
    ]
    n = len(builders)

    slide_overrides = "".join(
        f'<Override PartName="/ppt/slides/slide{i}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.'
        f'presentationml.slide+xml"/>'
        for i in range(1, n + 1)
    )
    content_types = CONTENT_TYPES_TPL.replace("{SLIDE_OVERRIDES}", slide_overrides)

    slide_ids = "".join(
        f'<p:sldId id="{256 + i}" r:id="rId{i + 1}"/>'
        for i in range(n)
    )
    presentation_xml = PRESENTATION_XML_TPL.replace("{SLIDE_IDS}", slide_ids)

    slide_rels_xml = "".join(
        f'<Relationship Id="rId{i + 2}" '
        f'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        f'relationships/slide" Target="slides/slide{i + 1}.xml"/>'
        for i in range(n)
    )
    pres_rels = (PRESENTATION_RELS_TPL
                 .replace("{SLIDE_RELS}", slide_rels_xml)
                 .replace("{IDX_THEME}", str(n + 2))
                 .replace("{IDX_PRESPROPS}", str(n + 3))
                 .replace("{IDX_VIEWPROPS}", str(n + 4))
                 .replace("{IDX_TBLSTYLES}", str(n + 5)))

    now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    core_xml = CORE_XML_TPL.replace("{CREATED}", now)
    app_xml = APP_XML_TPL.replace("{N}", str(n))

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("docProps/core.xml", core_xml)
        z.writestr("docProps/app.xml", app_xml)
        z.writestr("ppt/presentation.xml", presentation_xml)
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        z.writestr("ppt/theme/theme1.xml", THEME_XML)
        z.writestr("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER_XML)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", SLIDE_MASTER_RELS)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT_XML)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", SLIDE_LAYOUT_RELS)
        z.writestr("ppt/presProps.xml", PRES_PROPS_XML)
        z.writestr("ppt/viewProps.xml", VIEW_PROPS_XML)
        z.writestr("ppt/tableStyles.xml", TABLE_STYLES_XML)
        for i, build in enumerate(builders, 1):
            z.writestr(f"ppt/slides/slide{i}.xml", build())
            z.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", SLIDE_RELS)

    size = os.path.getsize(out_path)
    print(f"Wrote {out_path} ({size:,} bytes, {n} slides)")

if __name__ == "__main__":
    build_pptx()
