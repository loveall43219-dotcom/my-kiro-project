#!/usr/bin/env python3
"""Author all slides for the whitepaper presentation."""
from build_whitepaper import (
    IdGen, build_slide, chrome, title_block, section_heading,
    body_paragraph, bullet_block, horizontal_bars, kpi_card,
    two_col_panel, page_number_pill, table, sp_rect, sp_line, text_box,
    emu_mm, MARGIN_L, MARGIN_R, MARGIN_T, MARGIN_B, PAGE_W, PAGE_H,
    CONTENT_W, CONTENT_H, COLOR_NAVY, COLOR_INK, COLOR_ACCENT,
    COLOR_ACCENT2, COLOR_GRAY_DK, COLOR_GRAY_MD, COLOR_GRAY_LT,
    COLOR_BG_SOFT, COLOR_DIVIDER, COLOR_RED, COLOR_AMBER, COLOR_GREEN,
    FONT_HEAD, FONT_BODY,
)

# ---------------------------------------------------------------------------
# Slide 1 - Cover
# ---------------------------------------------------------------------------
def slide_cover():
    idg = IdGen()
    s = []
    # Full navy background
    s.append(sp_rect(idg, 0, 0, PAGE_W, PAGE_H, fill=COLOR_NAVY))
    # Diagonal-ish accent: a thin vertical bar on the left + horizontal bars
    s.append(sp_rect(idg, 0, 0, emu_mm(8), PAGE_H, fill=COLOR_ACCENT))
    s.append(sp_rect(idg, emu_mm(8), 0, emu_mm(2), PAGE_H, fill=COLOR_ACCENT2))
    # Top brand strip
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), emu_mm(20), CONTENT_W - emu_mm(6),
        emu_mm(8),
        [{"runs": [("PEOPLE BUSINESS",
                    dict(size=10, bold=True, color="FFFFFF",
                         font=FONT_HEAD, spc=600))]}],
        margins=(0, 0, 0, 0)))
    s.append(sp_rect(idg, MARGIN_L + emu_mm(6), emu_mm(28),
                     emu_mm(20), emu_mm(0.6), fill=COLOR_ACCENT))
    # Whitepaper kicker
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), emu_mm(32), CONTENT_W - emu_mm(6),
        emu_mm(7),
        [{"runs": [("INDIA  |  LEADERSHIP RESEARCH  |  MAY 2026",
                    dict(size=9, bold=True, color=COLOR_ACCENT2,
                         font=FONT_HEAD, spc=500))]}],
        margins=(0, 0, 0, 0)))
    # Big title
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), emu_mm(95), CONTENT_W - emu_mm(6),
        emu_mm(48),
        [{"runs": [("Bridging the\nPipeline.",
                    dict(size=44, bold=True, color="FFFFFF",
                         font=FONT_HEAD))],
          "line_spc": 105}],
        margins=(0, 0, 0, 0)))
    s.append(sp_rect(idg, MARGIN_L + emu_mm(6), emu_mm(150),
                     emu_mm(30), emu_mm(0.8), fill=COLOR_ACCENT))
    # Subtitle
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), emu_mm(155), CONTENT_W - emu_mm(6),
        emu_mm(20),
        [{"runs": [("What India\u2019s leadership data really reveals.",
                    dict(size=16, color="FFFFFF",
                         font=FONT_HEAD, italic=True))],
          "line_spc": 130}],
        margins=(0, 0, 0, 0)))
    # Description card
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), emu_mm(180), CONTENT_W - emu_mm(20),
        emu_mm(40),
        [{"runs": [("A cross-industry view of succession readiness, "
                    "competency gaps, and pipeline risk \u2014 across "
                    "eight sectors and three organisational levels.",
                    dict(size=12, color="D9DDE3",
                         font=FONT_BODY))],
          "line_spc": 145}],
        margins=(0, 0, 0, 0)))
    # Bottom band
    s.append(sp_rect(idg, 0, PAGE_H - emu_mm(28), PAGE_W,
                     emu_mm(28), fill="0A2336"))
    s.append(sp_rect(idg, 0, PAGE_H - emu_mm(28), emu_mm(8),
                     emu_mm(28), fill=COLOR_ACCENT))
    s.append(sp_rect(idg, emu_mm(8), PAGE_H - emu_mm(28), emu_mm(2),
                     emu_mm(28), fill=COLOR_ACCENT2))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), PAGE_H - emu_mm(22),
        CONTENT_W - emu_mm(6), emu_mm(8),
        [{"runs": [("MAY 2026",
                    dict(size=10, bold=True, color="FFFFFF",
                         font=FONT_HEAD, spc=500))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), PAGE_H - emu_mm(15),
        CONTENT_W - emu_mm(6), emu_mm(8),
        [{"runs": [("\u00A9 2026 People Business  \u2022  All rights reserved",
                    dict(size=9, color="A8B3BF", font=FONT_BODY))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L, PAGE_H - emu_mm(22),
        CONTENT_W, emu_mm(8),
        [{"runs": [("WHITEPAPER  \u2014  ISSUE 01",
                    dict(size=9, bold=True, color=COLOR_ACCENT2,
                         font=FONT_HEAD, spc=400))],
          "align": "r"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 2 - Table of Contents
# ---------------------------------------------------------------------------
def slide_toc(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 2, total_pages, "Table of Contents",
                    kicker="Whitepaper"))
    blocks, y = title_block(
        idg, "01  /  Contents", "Table of Contents",
        subtitle="A guided reading path through the data, framework, "
                 "industry insights, and strategic implications.",
        y=emu_mm(20))
    s.extend(blocks)
    # TOC entries
    toc = [
        ("01", "Executive Summary", "03"),
        ("02", "Introduction & Context", "04 \u2013 05"),
        ("03", "Research Methodology & Framework", "06"),
        ("04", "Key Insights: Senior Level", "07"),
        ("05", "Key Insights: Middle Level", "08"),
        ("06", "Key Insights: Junior Level", "09"),
        ("07", "Industry \u00D7 Competency Analysis", "10"),
        ("08", "Strategic Takeaways", "11 \u2013 12"),
        ("09", "About People Business", "13"),
    ]
    cur_y = y + emu_mm(6)
    row_h = emu_mm(13)
    # Top divider
    s.append(sp_line(idg, MARGIN_L, cur_y, PAGE_W - MARGIN_R, cur_y,
                     color=COLOR_NAVY, weight=12700))
    cur_y += emu_mm(2)
    for num, title, pg in toc:
        # number
        s.append(text_box(
            idg, MARGIN_L, cur_y, emu_mm(15), row_h,
            [{"runs": [(num, dict(size=14, bold=True, color=COLOR_ACCENT,
                                   font=FONT_HEAD))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        # title
        s.append(text_box(
            idg, MARGIN_L + emu_mm(15), cur_y,
            CONTENT_W - emu_mm(35), row_h,
            [{"runs": [(title, dict(size=12, bold=True, color=COLOR_NAVY,
                                     font=FONT_HEAD))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        # page
        s.append(text_box(
            idg, MARGIN_L + CONTENT_W - emu_mm(20), cur_y,
            emu_mm(20), row_h,
            [{"runs": [(pg, dict(size=11, color=COLOR_GRAY_DK,
                                  font=FONT_HEAD))],
              "align": "r"}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        # Divider
        s.append(sp_line(idg, MARGIN_L, cur_y + row_h,
                         PAGE_W - MARGIN_R, cur_y + row_h,
                         color=COLOR_GRAY_LT, weight=6350))
        cur_y += row_h
    # Bottom note
    s.append(text_box(
        idg, MARGIN_L, cur_y + emu_mm(8), CONTENT_W, emu_mm(20),
        [{"runs": [("How to read this paper.",
                    dict(size=10, bold=True, color=COLOR_NAVY,
                         font=FONT_HEAD))]},
         {"runs": [("Each section is self-contained. Executives short on "
                    "time can move directly from the Executive Summary "
                    "to the Strategic Takeaways. Practitioners will find "
                    "the methodology, level-specific insights, and "
                    "industry analysis deepen as the paper progresses.",
                    dict(size=9.5, color=COLOR_GRAY_DK, font=FONT_BODY))],
          "line_spc": 135, "spc_before": 200}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 3 - Executive Summary
# ---------------------------------------------------------------------------
def slide_exec_summary(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 3, total_pages, "Executive Summary",
                    kicker="Section 01"))
    blocks, y = title_block(
        idg, "Executive Summary",
        "Five findings define India\u2019s leadership pipeline today.",
        subtitle="A constrained senior cohort, structural competency gaps "
                 "in change and digital, and a sharp drop in potential at "
                 "the first managerial transition.",
        y=emu_mm(20))
    s.extend(blocks)

    # KPI strip
    kpi_y = y + emu_mm(8)
    kpi_h = emu_mm(28)
    gap = emu_mm(4)
    kw = (CONTENT_W - 3 * gap) // 4
    s.extend(kpi_card(idg, MARGIN_L, kpi_y, kw, kpi_h,
                      "6.5%", "Senior leaders Ready Now",
                      accent=COLOR_RED))
    s.extend(kpi_card(idg, MARGIN_L + (kw + gap), kpi_y, kw, kpi_h,
                      "64.1%", "Senior leaders \u201CStay in Current Role\u201D",
                      accent=COLOR_RED))
    s.extend(kpi_card(idg, MARGIN_L + 2 * (kw + gap), kpi_y, kw, kpi_h,
                      "54.4 \u2192 40.0%",
                      "High Potential drops Junior \u2192 Middle",
                      accent=COLOR_AMBER))
    s.extend(kpi_card(idg, MARGIN_L + 3 * (kw + gap), kpi_y, kw, kpi_h,
                      "8 \u00D7 3",
                      "Industries \u00D7 levels assessed",
                      accent=COLOR_ACCENT))

    # Findings list (5 numbered)
    cur_y = kpi_y + kpi_h + emu_mm(8)
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Five headline findings"))
    cur_y += emu_mm(10)

    findings = [
        ("01",
         "The senior succession pipeline is severely constrained.",
         "Only 6.5% of Senior leaders are Ready Now. A combined 29.4% "
         "are within a 2\u20133 year development window. The remaining "
         "64.1% are Stay in Current Role. The risk is most visible in "
         "Manufacturing & Mobility (86.2% Stay), Pharmaceuticals & "
         "Healthcare (82.4%), and IT & Technology (74.5%)."),
        ("02",
         "Leading Change and Digital Mindset & Innovation are persistent "
         "gaps across all three levels.",
         "Both rank at or near the bottom at every level. These are "
         "structural gaps, not entry-level shortfalls that resolve "
         "through tenure."),
        ("03",
         "The junior pipeline is strong, but narrows sharply at the "
         "middle level.",
         "High Potential drops from 54.4% (Junior) to 40.0% (Middle). "
         "Low Potential rises from 8.6% to 28.7%, a significant shift at "
         "the first managerial transition. Talent strength declines as "
         "individuals move from individual contributor to management "
         "roles."),
        ("04",
         "People Leadership remains underdeveloped across the pipeline "
         "despite improving with seniority.",
         "Even as People Leadership scores rise across levels, they "
         "remain below the threshold of demonstrated strength across "
         "most industries. Industries such as Energy (2.57), Education "
         "(2.43), and BFSI (2.65) show People Leadership as a critical "
         "vulnerability \u2014 the competency most associated with "
         "leading others is still not reliably present in the majority "
         "of assessed professionals."),
    ]
    row_h = emu_mm(28)
    for i, (num, head, body) in enumerate(findings):
        ry = cur_y + i * row_h
        # number circle / square
        s.append(sp_rect(idg, MARGIN_L, ry, emu_mm(10), emu_mm(10),
                         fill=COLOR_NAVY))
        s.append(text_box(
            idg, MARGIN_L, ry, emu_mm(10), emu_mm(10),
            [{"runs": [(num, dict(size=11, bold=True, color="FFFFFF",
                                   font=FONT_HEAD))],
              "align": "c"}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        # title
        s.append(text_box(
            idg, MARGIN_L + emu_mm(13), ry,
            CONTENT_W - emu_mm(13), emu_mm(8),
            [{"runs": [(head, dict(size=10.5, bold=True, color=COLOR_NAVY,
                                    font=FONT_HEAD))],
              "line_spc": 120}],
            margins=(0, 0, 0, 0)))
        # body
        s.append(text_box(
            idg, MARGIN_L + emu_mm(13), ry + emu_mm(8),
            CONTENT_W - emu_mm(13), emu_mm(20),
            [{"runs": [(body, dict(size=9, color=COLOR_GRAY_DK,
                                    font=FONT_BODY))],
              "line_spc": 130, "align": "j"}],
            margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slides 4 + 5 - Introduction & Context
# ---------------------------------------------------------------------------
def slide_intro_part1(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 4, total_pages, "Introduction & Context",
                    kicker="Section 02 \u2014 Part 1 of 2"))
    blocks, y = title_block(
        idg, "Introduction & Context",
        "Why succession planning \u2014 and why now?",
        subtitle="Leadership continuity is a discipline. India\u2019s "
                 "growth cycle is exposing where that discipline is "
                 "missing.",
        y=emu_mm(20))
    s.extend(blocks)

    cur_y = y + emu_mm(10)
    body_w = CONTENT_W
    # Para 1
    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, body_w, emu_mm(22),
        "Every organisation depends on leadership continuity. Yet across "
        "the world, and particularly in India, the systems designed to "
        "ensure that continuity are often underdeveloped or missing "
        "altogether. Roles change hands under pressure. Decisions get "
        "made reactively. Talent that could have been developed gets "
        "overlooked until it is too late.",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(24)

    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, body_w, emu_mm(22),
        "Succession planning exists to prevent exactly this. It is the "
        "practice of systematically identifying and developing talent to "
        "fill critical leadership roles before the need becomes urgent. "
        "It is not a reactive measure. It is a strategic discipline that "
        "determines whether an organisation can sustain performance "
        "through leadership transitions.",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(24)

    # Two-column callouts: Global vs India
    cw = (body_w - emu_mm(4)) // 2
    panel_h = emu_mm(58)
    # Global
    s.append(sp_rect(idg, MARGIN_L, cur_y, cw, panel_h,
                     fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(1.2), panel_h,
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(4),
        cw - emu_mm(8), emu_mm(8),
        [{"runs": [("THE GLOBAL VIEW",
                    dict(size=8.5, bold=True, color=COLOR_ACCENT,
                         font=FONT_HEAD, spc=400))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(10),
        cw - emu_mm(8), panel_h - emu_mm(12),
        [{"runs": [("Research consistently shows that organisations "
                    "without structured succession practices face "
                    "higher leadership turnover costs, longer role "
                    "vacancy periods, and measurable declines in "
                    "performance during transitions. The World "
                    "Economic Forum has identified leadership pipeline "
                    "gaps as one of the primary risks to long-term "
                    "organisational resilience. McKinsey research "
                    "suggests that companies with strong internal "
                    "development outperform peers in shareholder "
                    "returns over sustained periods \u2014 because of "
                    "the compounding effect of leadership continuity.",
                    dict(size=9, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 135, "align": "j"}],
        margins=(0, 0, 0, 0)))
    # India
    rx = MARGIN_L + cw + emu_mm(4)
    s.append(sp_rect(idg, rx, cur_y, cw, panel_h, fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, rx, cur_y, emu_mm(1.2), panel_h,
                     fill=COLOR_RED))
    s.append(text_box(
        idg, rx + emu_mm(4), cur_y + emu_mm(4),
        cw - emu_mm(8), emu_mm(8),
        [{"runs": [("THE INDIA VIEW",
                    dict(size=8.5, bold=True, color=COLOR_RED,
                         font=FONT_HEAD, spc=400))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, rx + emu_mm(4), cur_y + emu_mm(10),
        cw - emu_mm(8), panel_h - emu_mm(12),
        [{"runs": [("India is in the midst of an unprecedented growth "
                    "cycle, projected to become the world\u2019s "
                    "third-largest economy by 2027. Sectors from "
                    "financial services to manufacturing, "
                    "pharmaceuticals to infrastructure, are scaling "
                    "rapidly \u2014 and all of them require capable, "
                    "ready leadership to sustain that growth. Yet the "
                    "supply of experienced senior leaders has not kept "
                    "pace with demand. Senior roles are opening faster "
                    "than internal pipelines can fill them, and "
                    "pressure-driven decisions carry disproportionate "
                    "risk.",
                    dict(size=9, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 135, "align": "j"}],
        margins=(0, 0, 0, 0)))
    cur_y += panel_h + emu_mm(8)

    # Continuation banner
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(10),
                     fill=COLOR_NAVY))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y, CONTENT_W - emu_mm(8),
        emu_mm(10),
        [{"runs": [("CONTINUED ON THE NEXT PAGE  \u2192   "
                    "What People Business does, why this paper exists, "
                    "and the build-or-buy question.",
                    dict(size=9, bold=True, color="FFFFFF",
                         font=FONT_HEAD, spc=200))]}],
        anchor="ctr", margins=(0, 0, 0, 0)))
    return build_slide(s)


def slide_intro_part2(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 5, total_pages, "Introduction & Context",
                    kicker="Section 02 \u2014 Part 2 of 2"))
    blocks, y = title_block(
        idg, "Introduction & Context",
        "What People Business does \u2014 and the build-or-buy question.",
        subtitle="Most organisations cannot answer with precision how "
                 "ready their internal pipeline is. This paper provides "
                 "the evidence base.",
        y=emu_mm(20))
    s.extend(blocks)

    cur_y = y + emu_mm(8)

    # Section A: People Business + paper rationale
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "What People Business does \u2014 "
                             "and why this paper exists"))
    cur_y += emu_mm(10)
    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(20),
        "People Business works with organisations to identify, assess, "
        "and develop leadership talent. Over years of engagements across "
        "industries, one question has surfaced consistently: how well do "
        "organisations actually know their internal pipeline?",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(20)
    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(20),
        "Most do not know with precision. They have performance data. "
        "They have tenure records. What they often lack is a systematic, "
        "competency-level view of who is ready, who is nearly ready, and "
        "where the critical gaps are.",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(20)
    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(22),
        "This paper is built on that conviction. It presents findings "
        "from one of the most comprehensive cross-industry leadership "
        "assessments conducted in India, covering professionals across "
        "eight sectors and three organisational levels. The data is "
        "designed to give leadership teams a precise, evidence-based "
        "view of where their internal pipeline stands today.",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(24)

    # Section B: build or buy
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "The build-or-buy question"))
    cur_y += emu_mm(10)
    s.append(body_paragraph(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(14),
        "Most organisations face a recurring decision at the heart of "
        "succession planning: develop leaders from within, or hire from "
        "outside.",
        size=10, line_spc=140, align="j"))
    cur_y += emu_mm(14)

    # Two-tone panel: build vs buy
    panel_h = emu_mm(54)
    s.extend(two_col_panel(
        idg, MARGIN_L, cur_y, CONTENT_W, panel_h,
        "BUY  \u2014  Hire from outside",
        ["Offers speed when roles open unexpectedly.",
         "Risks: cultural misalignment and longer effectiveness curves.",
         "Dependency on a constrained external supply of senior talent.",
         "In a market where senior talent is scarce, the assumption that "
         "the right person can always be found externally is "
         "increasingly difficult to sustain."],
        "BUILD  \u2014  Develop from within",
        ["Demands time and deliberate investment.",
         "Delivers long-term strategic alignment and talent continuity.",
         "Meaningful reduction in succession risk across leadership "
         "transitions.",
         "Protects institutional knowledge and sustains strategic "
         "momentum."],
        left_color=COLOR_RED, right_color=COLOR_GREEN))
    cur_y += panel_h + emu_mm(6)

    # Closing line
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(14),
        [{"runs": [("\u201C", dict(size=24, bold=True, color=COLOR_ACCENT,
                                    font=FONT_HEAD))]},
         {"runs": [("The data in the pages that follow makes the case "
                    "with specificity. Sector by sector. Level by level. "
                    "Competency by competency.",
                    dict(size=11, color=COLOR_NAVY, font=FONT_HEAD,
                         italic=True, bold=True))],
          "line_spc": 135}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 6 - Methodology & Framework
# ---------------------------------------------------------------------------
def slide_methodology(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 6, total_pages, "Research Methodology & Framework",
                    kicker="Section 03"))
    blocks, y = title_block(
        idg, "Research Methodology & Framework",
        "One assessment standard. Ten core competencies. Two readiness "
        "models.",
        subtitle="Findings are directly comparable across industries and "
                 "levels because every participant was measured on the "
                 "same scale.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    # Industries strip (8 chips)
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Industries covered  \u2014  Eight sectors"))
    cur_y += emu_mm(10)
    industries = [
        "BFSI", "Consumer & Retail", "Education", "Energy",
        "Infrastructure & EPC", "IT & Technology",
        "Manufacturing & Mobility", "Pharmaceuticals & Healthcare",
    ]
    cols = 4
    cw_chip = (CONTENT_W - 3 * emu_mm(3)) // cols
    chip_h = emu_mm(11)
    for i, name in enumerate(industries):
        cx = MARGIN_L + (i % cols) * (cw_chip + emu_mm(3))
        cy = cur_y + (i // cols) * (chip_h + emu_mm(3))
        s.append(sp_rect(idg, cx, cy, cw_chip, chip_h, fill="FFFFFF",
                         line=COLOR_NAVY, line_w=12700))
        s.append(sp_rect(idg, cx, cy, emu_mm(1.2), chip_h,
                         fill=COLOR_ACCENT))
        s.append(text_box(
            idg, cx + emu_mm(4), cy, cw_chip - emu_mm(6), chip_h,
            [{"runs": [(name, dict(size=9.5, bold=True, color=COLOR_NAVY,
                                     font=FONT_HEAD))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
    cur_y += 2 * (chip_h + emu_mm(3)) + emu_mm(4)

    # 10 Competencies
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "10 core competencies"))
    cur_y += emu_mm(10)
    competencies = [
        "Customer Focus", "Personal Effectiveness", "Building Relationships",
        "Execution Excellence", "Digital Mindset & Innovation",
        "Problem Solving & Decision Making", "Business Acumen",
        "People Leadership", "Leading Change", "Strategic Thinking",
    ]
    cols = 5
    cw_c = (CONTENT_W - 4 * emu_mm(3)) // cols
    ch_c = emu_mm(11)
    for i, name in enumerate(competencies):
        cx = MARGIN_L + (i % cols) * (cw_c + emu_mm(3))
        cy = cur_y + (i // cols) * (ch_c + emu_mm(3))
        s.append(sp_rect(idg, cx, cy, cw_c, ch_c, fill=COLOR_BG_SOFT))
        s.append(text_box(
            idg, cx + emu_mm(2), cy, emu_mm(7), ch_c,
            [{"runs": [(f"{i+1:02d}", dict(size=9, bold=True,
                                            color=COLOR_ACCENT,
                                            font=FONT_HEAD))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, cx + emu_mm(8), cy, cw_c - emu_mm(10), ch_c,
            [{"runs": [(name, dict(size=8.5, bold=True, color=COLOR_NAVY,
                                     font=FONT_HEAD))],
              "line_spc": 110}],
            anchor="ctr", margins=(0, 0, 0, 0)))
    cur_y += 2 * (ch_c + emu_mm(3)) + emu_mm(4)

    # Why these 10
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(26),
        [{"runs": [("Why these 10? ",
                    dict(size=10, bold=True, color=COLOR_NAVY,
                         font=FONT_HEAD))]},
         {"runs": [("Over years of working with organisations across "
                    "industries and leadership levels, these 10 "
                    "consistently emerged as the most reliable "
                    "indicators of leadership effectiveness and "
                    "readiness. They cover both execution-oriented "
                    "skills and future-facing capabilities \u2014 "
                    "precisely what a succession planning assessment "
                    "requires. All participants were assessed on the "
                    "same 10 competencies, on a 1\u20135 scale, ensuring "
                    "findings are directly comparable across levels and "
                    "industries.",
                    dict(size=9.5, color=COLOR_GRAY_DK, font=FONT_BODY))],
          "line_spc": 135, "align": "j", "spc_before": 100}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(28)

    # Classification table
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "How participants were classified"))
    cur_y += emu_mm(10)
    rows = [
        ["Level", "Classification model"],
        ["Senior",
         "Succession Readiness Model: Ready Now / Ready in 1\u20132 Years "
         "/ Ready in 2\u20133 Years / Stay in Current Role"],
        ["Middle",
         "Potential Model: High Potential / Medium Potential / "
         "Low Potential"],
        ["Junior",
         "Potential Model: High Potential / Medium Potential / "
         "Low Potential"],
    ]
    col_w = [emu_mm(35), CONTENT_W - emu_mm(35)]
    tbl, th = table(idg, MARGIN_L, cur_y, CONTENT_W, col_w, rows,
                    row_h=emu_mm(11), header_h=emu_mm(8),
                    body_size=9, header_size=9, first_col_bold=True)
    s.append(tbl)
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 7 - Senior level insights
# ---------------------------------------------------------------------------
def slide_senior(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 7, total_pages, "Key Insights: Senior Level",
                    kicker="Section 04"))
    blocks, y = title_block(
        idg, "Key Insights  \u2014  Senior Level",
        "A constrained pipeline. Fewer than one in four senior leaders "
        "is positioned for near-term advancement.",
        subtitle="Succession Readiness Model classification across "
                 "all senior participants.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    # Top vs bottom competencies panel
    panel_h = emu_mm(38)
    s.extend(two_col_panel(
        idg, MARGIN_L, cur_y, CONTENT_W, panel_h,
        "TOP COMPETENCIES",
        ["People Leadership", "Problem Solving & Decision Making",
         "Personal Effectiveness"],
        "BOTTOM COMPETENCIES",
        ["Digital Mindset & Innovation", "Customer Focus",
         "Leading Change"],
        left_color=COLOR_GREEN, right_color=COLOR_RED))
    cur_y += panel_h + emu_mm(6)

    # Readiness distribution chart
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Readiness distribution \u2014 Senior level"))
    cur_y += emu_mm(10)
    chart_h = emu_mm(40)
    items = [
        ("Ready Now", 6.5, COLOR_GREEN),
        ("Ready in 1\u20132 Years", 17.2, COLOR_ACCENT),
        ("Ready in 2\u20133 Years", 12.2, COLOR_AMBER),
        ("Stay in Current Role", 64.1, COLOR_RED),
    ]
    s.extend(horizontal_bars(
        idg, MARGIN_L, cur_y, CONTENT_W, chart_h, None, items,
        max_value=100, show_title=False, label_w=emu_mm(50)))
    cur_y += chart_h + emu_mm(2)

    # Caption under chart
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(10),
        [{"runs": [("Only 6.5% are Ready Now, while 64.1% are Stay in "
                    "Current Role. Fewer than one in four senior leaders "
                    "is positioned for near-term advancement.",
                    dict(size=9, color=COLOR_GRAY_DK, font=FONT_BODY,
                         italic=True))],
          "line_spc": 130, "align": "l"}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(12)

    # Readiness model criteria table
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Succession Readiness Model \u2014 criteria"))
    cur_y += emu_mm(10)
    rows = [
        ["Readiness category", "Criteria"],
        ["Ready Now",
         "\u226525% of competencies At Strength (3.5\u20135.0); none At "
         "Development (0\u20132.49)"],
        ["Ready in 1\u20132 Years",
         "\u226585% At Strength or Standard (2.5\u20133.49); \u226415% "
         "At Development"],
        ["Ready in 2\u20133 Years",
         "\u226570% At Strength or Standard; \u226435% At Development"],
        ["Stay in Current Role",
         "\u226535% At Development \u2014 further development needed "
         "before step-up is considered"],
    ]
    col_w = [emu_mm(45), CONTENT_W - emu_mm(45)]
    tbl, th = table(idg, MARGIN_L, cur_y, CONTENT_W, col_w, rows,
                    row_h=emu_mm(10), header_h=emu_mm(8),
                    body_size=9, header_size=9, first_col_bold=True)
    s.append(tbl)
    cur_y += th + emu_mm(4)

    # Industry comparison takeaway
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(22),
                     fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(1.2), emu_mm(22),
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(2),
        CONTENT_W - emu_mm(6), emu_mm(6),
        [{"runs": [("INDUSTRY COMPARISON",
                    dict(size=8.5, bold=True, color=COLOR_ACCENT,
                         font=FONT_HEAD, spc=400))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(7),
        CONTENT_W - emu_mm(8), emu_mm(14),
        [{"runs": [("At the Senior level, the Energy sector has the most "
                    "balanced readiness profile, including 26.2% of "
                    "leaders who are \u2018Ready Now\u2019. Manufacturing "
                    "& Mobility and Pharmaceuticals & Healthcare have "
                    "the largest groups designated to \u2018Stay in "
                    "Current Role\u2019, at 86.2% and 82.4% "
                    "respectively.",
                    dict(size=9.5, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 135, "align": "j"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 8 - Middle level
# ---------------------------------------------------------------------------
def slide_middle(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 8, total_pages, "Key Insights: Middle Level",
                    kicker="Section 05"))
    blocks, y = title_block(
        idg, "Key Insights  \u2014  Middle Level",
        "A noticeable shift at the first managerial transition.",
        subtitle="Potential Model classification across all middle-level "
                 "participants.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    panel_h = emu_mm(38)
    s.extend(two_col_panel(
        idg, MARGIN_L, cur_y, CONTENT_W, panel_h,
        "TOP COMPETENCIES",
        ["Personal Effectiveness", "Business Acumen",
         "Execution Excellence"],
        "BOTTOM COMPETENCIES",
        ["Leading Change", "Strategic Thinking",
         "Building Relationships"],
        left_color=COLOR_GREEN, right_color=COLOR_RED))
    cur_y += panel_h + emu_mm(6)

    # Distribution chart
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Potential distribution \u2014 Middle level"))
    cur_y += emu_mm(10)
    chart_h = emu_mm(30)
    items = [
        ("High Potential", 40.0, COLOR_GREEN),
        ("Medium Potential", 31.3, COLOR_ACCENT),
        ("Low Potential", 28.7, COLOR_RED),
    ]
    s.extend(horizontal_bars(
        idg, MARGIN_L, cur_y, CONTENT_W, chart_h, None, items,
        max_value=100, show_title=False, label_w=emu_mm(50)))
    cur_y += chart_h + emu_mm(2)
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(12),
        [{"runs": [("40.0% are High Potential, 31.3% Medium Potential, "
                    "and 28.7% Low Potential \u2014 a notable decline "
                    "from the Junior level, where High Potential stood "
                    "at 54.4% and Low Potential at 8.6%.",
                    dict(size=9, color=COLOR_GRAY_DK, font=FONT_BODY,
                         italic=True))],
          "line_spc": 130}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(14)

    # Potential Model table
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Potential Model \u2014 criteria"))
    cur_y += emu_mm(10)
    rows = [
        ["Category", "Score", "Interpretation"],
        ["High Potential", "\u2265 3.0",
         "Strong capability; well-positioned to grow"],
        ["Medium Potential", "2.5 \u2013 2.99",
         "Reasonable capability; some development needed"],
        ["Low Potential", "< 2.5", "Meaningful development needed"],
    ]
    col_w = [emu_mm(40), emu_mm(25), CONTENT_W - emu_mm(65)]
    tbl, th = table(idg, MARGIN_L, cur_y, CONTENT_W, col_w, rows,
                    row_h=emu_mm(10), header_h=emu_mm(8),
                    body_size=9, header_size=9, first_col_bold=True)
    s.append(tbl)
    cur_y += th + emu_mm(4)

    # Industry comparison
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(28),
                     fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(1.2), emu_mm(28),
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(2),
        CONTENT_W - emu_mm(6), emu_mm(6),
        [{"runs": [("INDUSTRY COMPARISON",
                    dict(size=8.5, bold=True, color=COLOR_ACCENT,
                         font=FONT_HEAD, spc=400))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(7),
        CONTENT_W - emu_mm(8), emu_mm(20),
        [{"runs": [("Moving to the Middle level, Education and "
                    "Manufacturing & Mobility show strong High Potential "
                    "concentrations at 77.8% and 66.7%, respectively. "
                    "Infrastructure & EPC presents a mixed profile, "
                    "split between High Potential (47.1%) and Low "
                    "Potential (51.0%). Consumer & Retail also sees a "
                    "shift at this stage, with 44.3% of participants in "
                    "the Low Potential category.",
                    dict(size=9.5, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 135, "align": "j"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 9 - Junior level
# ---------------------------------------------------------------------------
def slide_junior(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 9, total_pages, "Key Insights: Junior Level",
                    kicker="Section 06"))
    blocks, y = title_block(
        idg, "Key Insights  \u2014  Junior Level",
        "A strong base. The majority of the junior pipeline shows a "
        "positive growth trajectory.",
        subtitle="Potential Model classification across all junior-level "
                 "participants.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    panel_h = emu_mm(38)
    s.extend(two_col_panel(
        idg, MARGIN_L, cur_y, CONTENT_W, panel_h,
        "TOP COMPETENCIES",
        ["Business Acumen", "Personal Effectiveness",
         "Execution Excellence"],
        "BOTTOM COMPETENCIES",
        ["Leading Change", "Digital Mindset & Innovation",
         "People Leadership"],
        left_color=COLOR_GREEN, right_color=COLOR_RED))
    cur_y += panel_h + emu_mm(6)

    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Potential distribution \u2014 Junior level"))
    cur_y += emu_mm(10)
    chart_h = emu_mm(30)
    items = [
        ("High Potential", 54.4, COLOR_GREEN),
        ("Medium Potential", 36.9, COLOR_ACCENT),
        ("Low Potential", 8.6, COLOR_RED),
    ]
    s.extend(horizontal_bars(
        idg, MARGIN_L, cur_y, CONTENT_W, chart_h, None, items,
        max_value=100, show_title=False, label_w=emu_mm(50)))
    cur_y += chart_h + emu_mm(2)
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(12),
        [{"runs": [("54.4% are High Potential, 36.9% Medium Potential, "
                    "and 8.6% Low Potential. The majority of the junior "
                    "pipeline shows a positive growth trajectory.",
                    dict(size=9, color=COLOR_GRAY_DK, font=FONT_BODY,
                         italic=True))],
          "line_spc": 130}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(14)

    # Potential Model table
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Potential Model \u2014 criteria"))
    cur_y += emu_mm(10)
    rows = [
        ["Category", "Score", "Interpretation"],
        ["High Potential", "\u2265 3.0",
         "Strong capability; well-positioned to grow"],
        ["Medium Potential", "2.5 \u2013 2.99",
         "Reasonable capability; some development needed"],
        ["Low Potential", "< 2.5", "Meaningful development needed"],
    ]
    col_w = [emu_mm(40), emu_mm(25), CONTENT_W - emu_mm(65)]
    tbl, th = table(idg, MARGIN_L, cur_y, CONTENT_W, col_w, rows,
                    row_h=emu_mm(10), header_h=emu_mm(8),
                    body_size=9, header_size=9, first_col_bold=True)
    s.append(tbl)
    cur_y += th + emu_mm(4)

    # Industry comparison
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(26),
                     fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(1.2), emu_mm(26),
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(2),
        CONTENT_W - emu_mm(6), emu_mm(6),
        [{"runs": [("INDUSTRY COMPARISON",
                    dict(size=8.5, bold=True, color=COLOR_ACCENT,
                         font=FONT_HEAD, spc=400))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(7),
        CONTENT_W - emu_mm(8), emu_mm(18),
        [{"runs": [("At the Junior level, the BFSI sector has the "
                    "largest share of High Potential participants at "
                    "70.8%. Consumer & Retail follows with 61.8%. "
                    "Education shows a different pattern, with the "
                    "lowest High Potential share at 33.3% and the "
                    "highest Low Potential group at 22.8%.",
                    dict(size=9.5, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 135, "align": "j"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 10 - Industry x Competency analysis
# ---------------------------------------------------------------------------
def slide_industry_matrix(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 10, total_pages,
                    "Industry \u00D7 Competency Analysis",
                    kicker="Section 07"))
    blocks, y = title_block(
        idg, "Industry \u00D7 Competency Analysis",
        "Where each sector excels \u2014 and where it currently struggles.",
        subtitle="Competency scores on a 1\u20135 scale across eight "
                 "Indian industries.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(6)

    rows = [
        ["Industry", "Primary strengths", "Critical vulnerabilities"],
        ["BFSI",
         "Business Acumen (2.96), Customer Focus (2.94)",
         "Execution Excellence (2.57), People Leadership (2.65)"],
        ["Consumer & Retail",
         "Building Relationships (2.99), Personal Effectiveness (2.72)",
         "Business Acumen (2.20), Digital Mindset & Innovation (2.20)"],
        ["Education",
         "Business Acumen (2.81), Leading Change (2.81)",
         "Digital Mindset & Innovation (2.32), People Leadership (2.43)"],
        ["Energy",
         "Execution Excellence (2.92), Strategic Thinking (2.87)",
         "People Leadership (2.57), Personal Effectiveness (2.61)"],
        ["Infrastructure & EPC",
         "Business Acumen (3.11), Execution Excellence (2.89)",
         "Strategic Thinking (2.19), Leading Change (2.36)"],
        ["IT & Technology",
         "Execution Excellence (2.68), Personal Effectiveness (2.66)",
         "Digital Mindset & Innovation (2.33), Leading Change (2.48)"],
        ["Manufacturing & Mobility",
         "Execution Excellence (2.94), Personal Effectiveness (2.70)",
         "Digital Mindset & Innovation (2.09), Strategic Thinking (2.44)"],
        ["Pharmaceuticals & Healthcare",
         "Building Relationships (3.14), Problem Solving & Decision "
         "Making (2.86)",
         "Leading Change (1.98), Digital Mindset & Innovation (2.25)"],
    ]
    col_w = [emu_mm(45), emu_mm(75), CONTENT_W - emu_mm(120)]
    tbl, th = table(idg, MARGIN_L, cur_y, CONTENT_W, col_w, rows,
                    row_h=emu_mm(13), header_h=emu_mm(8),
                    body_size=8.5, header_size=9, first_col_bold=True)
    s.append(tbl)
    cur_y += th + emu_mm(6)

    # Source caption
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(6),
        [{"runs": [("Scores on a 1\u20135 scale; values shown reflect "
                    "average competency strength across all assessed "
                    "professionals in each sector.",
                    dict(size=8, color=COLOR_GRAY_MD, font=FONT_BODY,
                         italic=True))]}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(8)

    # Cross-industry themes call-out: 5 themes split across this slide + next
    s.extend(section_heading(idg, MARGIN_L, cur_y, CONTENT_W,
                             "Cross-industry themes  \u2014  Themes 1\u20132"))
    cur_y += emu_mm(10)
    themes_now = [
        ("Theme 1",
         "Personal Management is a relative strength.",
         "Most sectors score consistently in Personal Effectiveness, "
         "indicating that professionals across India\u2019s industries "
         "have a reasonable command of individual-level discipline, "
         "self-regulation, and task ownership. This is a baseline "
         "strength, but not a differentiator."),
        ("Theme 2",
         "Digital Mindset & Innovation is a structural gap.",
         "Digital Mindset & Innovation appears as a critical vulnerability "
         "in six of eight industries. The lowest score, 2.09 in "
         "Manufacturing & Mobility, points to a sector-wide gap in "
         "integrating digital thinking into leadership practice. Even in "
         "IT & Technology, the score sits at 2.33. This is not a "
         "technology access problem \u2014 it is a leadership mindset "
         "problem."),
    ]
    panel_w = (CONTENT_W - emu_mm(4)) // 2
    for i, (label, head, body) in enumerate(themes_now):
        x = MARGIN_L + i * (panel_w + emu_mm(4))
        h = emu_mm(50)
        s.append(sp_rect(idg, x, cur_y, panel_w, h, fill="FFFFFF",
                         line=COLOR_GRAY_LT, line_w=6350))
        s.append(sp_rect(idg, x, cur_y, panel_w, emu_mm(8),
                         fill=COLOR_NAVY))
        s.append(text_box(
            idg, x + emu_mm(3), cur_y, panel_w - emu_mm(6), emu_mm(8),
            [{"runs": [(label.upper(),
                         dict(size=8.5, bold=True, color="FFFFFF",
                              font=FONT_HEAD, spc=400))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, x + emu_mm(3), cur_y + emu_mm(10),
            panel_w - emu_mm(6), emu_mm(10),
            [{"runs": [(head, dict(size=10, bold=True, color=COLOR_NAVY,
                                    font=FONT_HEAD))],
              "line_spc": 120}],
            margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, x + emu_mm(3), cur_y + emu_mm(20),
            panel_w - emu_mm(6), emu_mm(28),
            [{"runs": [(body, dict(size=8.5, color=COLOR_GRAY_DK,
                                    font=FONT_BODY))],
              "line_spc": 130, "align": "j"}],
            margins=(0, 0, 0, 0)))
    return build_slide(s)


# Slide 11 - Cross-industry themes 3-5
def slide_industry_themes_2(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 11, total_pages,
                    "Industry \u00D7 Competency \u2014 Cross-Industry Themes",
                    kicker="Section 07 \u2014 Continued"))
    blocks, y = title_block(
        idg, "Cross-Industry Themes",
        "Three structural patterns that shape India\u2019s leadership "
        "pipeline.",
        subtitle="Themes 3\u20135 \u2014 the gaps that compound across "
                 "sectors and levels.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    themes = [
        ("Theme 3",
         "Leading Change is consistently underdeveloped.",
         "Leading Change surfaces as a critical vulnerability across the "
         "majority of industries. In Pharmaceuticals & Healthcare, the "
         "score of 1.98 is the lowest competency score in the entire "
         "cross-industry dataset. At a time when every sector in India "
         "faces regulatory shifts, market disruption, and structural "
         "transformation, a persistent gap in leading through change "
         "represents a significant systemic risk.",
         COLOR_RED),
        ("Theme 4",
         "Execution strength does not translate to strategic capability.",
         "Several industries \u2014 including Manufacturing & Mobility, "
         "Energy, and Infrastructure & EPC \u2014 score well in "
         "Execution Excellence but poorly in Strategic Thinking. This "
         "reflects a pipeline of professionals who are strong at "
         "delivering within defined parameters, but less prepared to set "
         "those parameters themselves. As these professionals move into "
         "senior roles, this gap becomes a direct constraint on "
         "organisational strategy.",
         COLOR_AMBER),
        ("Theme 5",
         "People Leadership remains a persistent blind spot across "
         "industries.",
         "Despite being one of the most critical competencies for "
         "leadership effectiveness, People Leadership scores remain low "
         "or appear as a critical vulnerability in multiple industries, "
         "including BFSI (2.65), Energy (2.57), and Education (2.43). "
         "Even at the Senior level, where scores improve relative to "
         "Junior and Middle levels, People Leadership does not "
         "consistently reach the threshold of demonstrated strength.",
         COLOR_NAVY),
    ]
    panel_h = emu_mm(48)
    for i, (label, head, body, col) in enumerate(themes):
        ty = cur_y + i * (panel_h + emu_mm(4))
        s.append(sp_rect(idg, MARGIN_L, ty, CONTENT_W, panel_h,
                         fill="FFFFFF", line=COLOR_GRAY_LT, line_w=6350))
        s.append(sp_rect(idg, MARGIN_L, ty, emu_mm(2.4), panel_h, fill=col))
        s.append(text_box(
            idg, MARGIN_L + emu_mm(6), ty + emu_mm(3),
            CONTENT_W - emu_mm(10), emu_mm(7),
            [{"runs": [(label.upper(),
                         dict(size=9, bold=True, color=col,
                              font=FONT_HEAD, spc=500))]}],
            margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, MARGIN_L + emu_mm(6), ty + emu_mm(10),
            CONTENT_W - emu_mm(10), emu_mm(10),
            [{"runs": [(head, dict(size=11, bold=True, color=COLOR_NAVY,
                                     font=FONT_HEAD))],
              "line_spc": 120}],
            margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, MARGIN_L + emu_mm(6), ty + emu_mm(20),
            CONTENT_W - emu_mm(10), panel_h - emu_mm(22),
            [{"runs": [(body, dict(size=9, color=COLOR_GRAY_DK,
                                    font=FONT_BODY))],
              "line_spc": 135, "align": "j"}],
            margins=(0, 0, 0, 0)))
    cur_y += 3 * (panel_h + emu_mm(4)) + emu_mm(2)

    # Synthesis bar
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(28),
                     fill=COLOR_NAVY))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(2.4), emu_mm(28),
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), cur_y + emu_mm(3),
        CONTENT_W - emu_mm(10), emu_mm(6),
        [{"runs": [("WHAT THIS MEANS FOR SUCCESSION",
                    dict(size=8.5, bold=True, color=COLOR_ACCENT2,
                         font=FONT_HEAD, spc=500))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), cur_y + emu_mm(9),
        CONTENT_W - emu_mm(10), emu_mm(18),
        [{"runs": [("India\u2019s corporate leadership base is strong at "
                    "managing upward, delivering results and executing "
                    "tasks, but less equipped to lead downward in the "
                    "direction that builds pipelines. Until People "
                    "Leadership is treated as a strategic development "
                    "priority rather than an assumed byproduct of "
                    "seniority, this gap will continue to constrain "
                    "succession readiness across the board.",
                    dict(size=9.5, color="FFFFFF", font=FONT_BODY))],
          "line_spc": 140, "align": "j"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slides 12-13 - Strategic Takeaways (5 takeaways)
# ---------------------------------------------------------------------------
def slide_takeaways_part1(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 12, total_pages,
                    "Strategic Takeaways",
                    kicker="Section 08 \u2014 Part 1 of 2"))
    blocks, y = title_block(
        idg, "Strategic Takeaways",
        "Five priorities for leaders building India\u2019s succession "
        "pipeline.",
        subtitle="Takeaways 1\u20133 \u2014 senior risk, structural "
                 "competency gaps, and the junior-to-middle drop.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    # Takeaway 1
    cur_y = render_takeaway(s, idg, cur_y,
        num="01",
        title="Address the senior succession gap.",
        body="Only 6.5% of Senior leaders are Ready Now. The most exposed "
             "sectors are:",
        bullets=[
            "Manufacturing & Mobility \u2014 86.2% Stay in Current Role",
            "Pharmaceuticals & Healthcare \u2014 82.4% Stay in Current Role",
            "IT & Technology \u2014 74.5% Stay in Current Role",
            "Infrastructure & EPC \u2014 0.0% Ready Now",
        ],
        footer="Design targeted acceleration pathways and stretch "
               "assignments for the Ready in 1\u20132 Years cohort "
               "(currently 17.2% of Senior participants) to protect the "
               "near-term succession pool. For senior leaders with "
               "specific competency gaps identified through assessment, "
               "Executive Coaching provides a focused, one-on-one "
               "development track that structured programmes alone "
               "cannot replicate. The Energy sector (Ready Now: 26.2%, "
               "balanced across all four categories) is the only "
               "industry with a healthy readiness spread and may serve "
               "as a reference model.",
    )

    # Takeaway 2
    cur_y = render_takeaway(s, idg, cur_y,
        num="02",
        title="Prioritise Leading Change and Digital Mindset & Innovation.",
        body="Both competencies rank in the bottom three at every "
             "leadership level assessed. These gaps do not resolve "
             "through tenure \u2014 structured development must be "
             "embedded across the entire pipeline.",
        table_rows=[
            ["Competency", "Junior", "Middle", "Senior"],
            ["Leading Change", "2.25", "2.36", "2.67"],
            ["Digital Mindset & Innovation", "2.39", "2.66", "2.33"],
        ],
        footer="Pharmaceuticals & Healthcare requires immediate focus "
               "(Leading Change: 1.98, lowest across all industries). "
               "Manufacturing & Mobility requires immediate focus "
               "(Digital Mindset & Innovation: 2.09, lowest in the "
               "cross-industry table). Programmes are most effective "
               "when built around the specific competencies the data "
               "flags, not a broad general curriculum.",
    )

    return build_slide(s)


def render_takeaway(s, idg, cur_y, *, num, title, body, bullets=None,
                    table_rows=None, footer=None):
    h = emu_mm(75) if (bullets or table_rows) else emu_mm(60)
    # Container
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, h,
                     fill="FFFFFF", line=COLOR_GRAY_LT, line_w=6350))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(2.4), h, fill=COLOR_ACCENT))
    # Number
    s.append(text_box(
        idg, MARGIN_L + emu_mm(5), cur_y + emu_mm(4),
        emu_mm(15), emu_mm(15),
        [{"runs": [(num, dict(size=28, bold=True, color=COLOR_ACCENT,
                                font=FONT_HEAD))]}],
        margins=(0, 0, 0, 0)))
    # Title
    s.append(text_box(
        idg, MARGIN_L + emu_mm(22), cur_y + emu_mm(4),
        CONTENT_W - emu_mm(26), emu_mm(10),
        [{"runs": [(title, dict(size=13, bold=True, color=COLOR_NAVY,
                                  font=FONT_HEAD))],
          "line_spc": 115}],
        margins=(0, 0, 0, 0)))
    # Body
    s.append(text_box(
        idg, MARGIN_L + emu_mm(22), cur_y + emu_mm(15),
        CONTENT_W - emu_mm(26), emu_mm(14),
        [{"runs": [(body, dict(size=9.5, color=COLOR_GRAY_DK,
                                font=FONT_BODY))],
          "line_spc": 140, "align": "j"}],
        margins=(0, 0, 0, 0)))
    inner_y = cur_y + emu_mm(30)
    if bullets:
        s.append(bullet_block(
            idg, MARGIN_L + emu_mm(22), inner_y,
            CONTENT_W - emu_mm(26), emu_mm(24),
            bullets, size=9, line_spc=130, spc_after=200))
        inner_y += emu_mm(24)
    if table_rows:
        col_w = [CONTENT_W - emu_mm(26) - 3 * emu_mm(20),
                 emu_mm(20), emu_mm(20), emu_mm(20)]
        tbl, th = table(
            idg, MARGIN_L + emu_mm(22), inner_y,
            sum(col_w), col_w, table_rows,
            row_h=emu_mm(8), header_h=emu_mm(7),
            body_size=9, header_size=9, first_col_bold=True)
        s.append(tbl)
        inner_y += th + emu_mm(2)
    if footer:
        s.append(text_box(
            idg, MARGIN_L + emu_mm(22), inner_y,
            CONTENT_W - emu_mm(26), cur_y + h - inner_y - emu_mm(2),
            [{"runs": [(footer, dict(size=9, color=COLOR_INK,
                                       font=FONT_BODY, italic=False))],
              "line_spc": 135, "align": "j"}],
            margins=(0, 0, 0, 0)))
    return cur_y + h + emu_mm(4)


def slide_takeaways_part2(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 13, total_pages,
                    "Strategic Takeaways",
                    kicker="Section 08 \u2014 Part 2 of 2"))
    blocks, y = title_block(
        idg, "Strategic Takeaways",
        "Three more priorities \u2014 the manager transition, business "
        "skills, and People Leadership.",
        subtitle="Takeaways 3\u20135 \u2014 where targeted intervention "
                 "delivers the largest pipeline return.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    cur_y = render_takeaway(s, idg, cur_y,
        num="03",
        title="Intervene at the Junior-to-Middle leadership transition.",
        body="High Potential drops by 14 percentage points during this "
             "shift, while Low Potential rises by 20 percentage points. "
             "This indicates a meaningful decline in leadership readiness "
             "as professionals take on their first management roles. "
             "Organisations should offer specific assessments and "
             "targeted development at this stage to retain and "
             "strengthen the talent entering management.",
        bullets=[
            "Consumer & Retail \u2014 44.3% Low Potential at Middle level",
            "Infrastructure & EPC \u2014 51.0% Low Potential at Middle "
            "level, despite 47.1% High Potential, pointing to "
            "polarisation rather than orderly progression",
        ],
        footer="Structured first-time manager programmes, designed "
               "specifically for the individual-contributor-to-manager "
               "transition, are one of the most direct ways to address "
               "the capability drop this data consistently shows.",
    )

    cur_y = render_takeaway(s, idg, cur_y,
        num="04",
        title="Refresh business strategy skills for senior leaders.",
        body="The data shows an unexpected shift in skills as leaders "
             "move up. People Leadership scores naturally improve from "
             "2.53 (Junior) to 3.11 (Senior). However, Business Acumen "
             "drops significantly from 3.87 (Junior) to 2.82 (Senior).",
        footer="This indicates that commercial and strategic skills can "
               "fade as leaders take on more people-management "
               "responsibilities. Senior development programmes should "
               "not focus exclusively on team management; they must also "
               "include targeted interventions to rebuild business "
               "strategy and commercial orientation. Where Business "
               "Acumen gaps are specific to an individual\u2019s role or "
               "sector context, executive coaching is often more "
               "effective than a group programme at closing them.",
    )
    return build_slide(s)


def slide_takeaways_part3(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 14, total_pages,
                    "Strategic Takeaways",
                    kicker="Section 08 \u2014 Continued"))
    blocks, y = title_block(
        idg, "Strategic Takeaways  \u2014  Closing Priority",
        "Treat People Leadership as a pipeline multiplier \u2014 not a "
        "given.",
        subtitle="The competency that compounds across levels and "
                 "determines whether your future leaders build their own "
                 "pipelines.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(8)

    cur_y = render_takeaway(s, idg, cur_y,
        num="05",
        title="Treat People Leadership as a pipeline multiplier "
              "\u2014 not a given.",
        body="Across industries, People Leadership is one of the most "
             "frequently cited critical vulnerabilities, appearing at "
             "the bottom in BFSI, Energy, and Education, and remaining "
             "below strength thresholds across most sectors even at "
             "senior levels.",
        footer="The consequence of weak People Leadership compounds "
               "across levels. Senior leaders who cannot develop, "
               "stretch, or engage the talent beneath them actively "
               "constrain the pipeline they are meant to build. "
               "Organisations that treat People Leadership as an "
               "assumed outcome of seniority, rather than a deliberate "
               "development investment, will find their succession risk "
               "grows even as their leadership tenure does.",
    )

    # Strong synthesis card
    h = emu_mm(60)
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, h, fill=COLOR_NAVY))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(2.4), h, fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), cur_y + emu_mm(3),
        CONTENT_W - emu_mm(10), emu_mm(7),
        [{"runs": [("THE INTEGRATED RESPONSE",
                    dict(size=9, bold=True, color=COLOR_ACCENT2,
                         font=FONT_HEAD, spc=500))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), cur_y + emu_mm(11),
        CONTENT_W - emu_mm(10), emu_mm(10),
        [{"runs": [("Two parallel tracks, designed in tandem.",
                    dict(size=14, bold=True, color="FFFFFF",
                         font=FONT_HEAD))],
          "line_spc": 120}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(6), cur_y + emu_mm(22),
        CONTENT_W - emu_mm(10), h - emu_mm(24),
        [{"runs": [("Development programmes across all three levels "
                    "should explicitly address People Leadership as a "
                    "core focus, not as a soft skill, but as a "
                    "structural enabler of succession readiness. "
                    "Organisations that see the strongest pipeline "
                    "outcomes tend to approach this through two parallel "
                    "tracks: leadership development journeys that build "
                    "People Leadership as a practised skill across "
                    "levels, and succession planning work that connects "
                    "individual growth to pipeline outcomes. The two are "
                    "most effective when designed in tandem.",
                    dict(size=10, color="D9DDE3", font=FONT_BODY))],
          "line_spc": 145, "align": "j"}],
        margins=(0, 0, 0, 0)))
    return build_slide(s)

# ---------------------------------------------------------------------------
# Slide 15 - About People Business / closing
# ---------------------------------------------------------------------------
def slide_about(total_pages):
    idg = IdGen()
    s = []
    s.extend(chrome(idg, 15, total_pages, "About People Business",
                    kicker="Section 09"))
    blocks, y = title_block(
        idg, "About People Business",
        "Identify, assess and develop leadership talent \u2014 with "
        "evidence, not assumption.",
        subtitle="A partner to organisations building durable, "
                 "data-grounded succession pipelines.",
        y=emu_mm(20))
    s.extend(blocks)
    cur_y = y + emu_mm(10)

    # Three pillars
    cards = [
        ("Identify", "Surface the talent already inside the organisation, "
                     "with a precise, competency-level view of who is "
                     "ready, who is nearly ready, and where the critical "
                     "gaps are."),
        ("Assess", "Evaluate leadership capability against a consistent, "
                    "industry-comparable standard \u2014 the 10 core "
                    "competencies and the readiness models that "
                    "underpin this paper."),
        ("Develop", "Design targeted development pathways, executive "
                     "coaching, and first-time manager programmes that "
                     "address the specific gaps the data flags \u2014 "
                     "not a generic curriculum."),
    ]
    cw = (CONTENT_W - 2 * emu_mm(4)) // 3
    ch = emu_mm(60)
    for i, (h, body) in enumerate(cards):
        cx = MARGIN_L + i * (cw + emu_mm(4))
        s.append(sp_rect(idg, cx, cur_y, cw, ch, fill="FFFFFF",
                         line=COLOR_GRAY_LT, line_w=6350))
        s.append(sp_rect(idg, cx, cur_y, cw, emu_mm(8),
                         fill=COLOR_NAVY))
        s.append(sp_rect(idg, cx, cur_y, emu_mm(8), emu_mm(8),
                         fill=COLOR_ACCENT))
        s.append(text_box(
            idg, cx + emu_mm(3), cur_y, cw - emu_mm(6), emu_mm(8),
            [{"runs": [(h.upper(),
                         dict(size=10, bold=True, color="FFFFFF",
                              font=FONT_HEAD, spc=500))]}],
            anchor="ctr", margins=(0, 0, 0, 0)))
        s.append(text_box(
            idg, cx + emu_mm(4), cur_y + emu_mm(11),
            cw - emu_mm(8), ch - emu_mm(13),
            [{"runs": [(body, dict(size=9.5, color=COLOR_INK,
                                     font=FONT_BODY))],
              "line_spc": 140, "align": "l"}],
            margins=(0, 0, 0, 0)))
    cur_y += ch + emu_mm(8)

    # Methodology recap strip
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(28),
                     fill=COLOR_BG_SOFT))
    s.append(sp_rect(idg, MARGIN_L, cur_y, emu_mm(1.6), emu_mm(28),
                     fill=COLOR_ACCENT))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(3),
        CONTENT_W - emu_mm(8), emu_mm(8),
        [{"runs": [("THE STUDY BEHIND THIS PAPER",
                    dict(size=9, bold=True, color=COLOR_ACCENT,
                         font=FONT_HEAD, spc=500))]}],
        margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L + emu_mm(4), cur_y + emu_mm(10),
        CONTENT_W - emu_mm(8), emu_mm(18),
        [{"runs": [("Findings draw on one of the most comprehensive "
                    "cross-industry leadership assessments conducted in "
                    "India \u2014 covering professionals across eight "
                    "sectors and three organisational levels, evaluated "
                    "on a single, comparable competency standard.",
                    dict(size=10, color=COLOR_INK, font=FONT_BODY))],
          "line_spc": 140, "align": "j"}],
        margins=(0, 0, 0, 0)))
    cur_y += emu_mm(34)

    # Confidential / closing band
    s.append(sp_rect(idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(20),
                     fill=COLOR_NAVY))
    s.append(text_box(
        idg, MARGIN_L, cur_y, CONTENT_W, emu_mm(10),
        [{"runs": [("CONFIDENTIAL \u2014 FOR INTERNAL USE ONLY",
                    dict(size=10, bold=True, color="FFFFFF",
                         font=FONT_HEAD, spc=500))],
          "align": "c"}],
        anchor="ctr", margins=(0, 0, 0, 0)))
    s.append(text_box(
        idg, MARGIN_L, cur_y + emu_mm(10), CONTENT_W, emu_mm(10),
        [{"runs": [("\u00A9 2026 People Business",
                    dict(size=9, color=COLOR_ACCENT2,
                         font=FONT_BODY))],
          "align": "c"}],
        anchor="ctr", margins=(0, 0, 0, 0)))
    return build_slide(s)


# ---------------------------------------------------------------------------
# Slide order
# ---------------------------------------------------------------------------
def all_slides():
    """Returns ordered list of slide XML strings."""
    total = 15
    slides = [
        slide_cover(),                          # 1
        slide_toc(total),                       # 2
        slide_exec_summary(total),              # 3
        slide_intro_part1(total),               # 4
        slide_intro_part2(total),               # 5
        slide_methodology(total),               # 6
        slide_senior(total),                    # 7
        slide_middle(total),                    # 8
        slide_junior(total),                    # 9
        slide_industry_matrix(total),           # 10
        slide_industry_themes_2(total),         # 11
        slide_takeaways_part1(total),           # 12
        slide_takeaways_part2(total),           # 13
        slide_takeaways_part3(total),           # 14
        slide_about(total),                     # 15
    ]
    return slides
