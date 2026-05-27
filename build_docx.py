"""
Build whitepaper.docx from scratch using only Python stdlib.
A .docx is a ZIP of XML files. We create a minimal but valid Word document
with Times New Roman throughout, headings, tables, and paragraphs.
"""
import zipfile
from xml.sax.saxutils import escape as xml_escape

# ---------- helpers ----------
def esc(text):
    return xml_escape(str(text), {'"': "&quot;", "'": "&apos;"})

def run(text, bold=False, italic=False, size=22, color="1A2B45"):
    rpr_parts = ['<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>']
    if bold:
        rpr_parts.append('<w:b/>')
    if italic:
        rpr_parts.append('<w:i/>')
    rpr_parts.append(f'<w:color w:val="{color}"/>')
    rpr_parts.append(f'<w:sz w:val="{size}"/>')
    rpr_parts.append(f'<w:szCs w:val="{size}"/>')
    rpr = '<w:rPr>' + ''.join(rpr_parts) + '</w:rPr>'
    return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>'

def para(*runs, align="left", spacing_before=0, spacing_after=120, indent=0, keep_with_next=False):
    ppr = ['<w:pPr>']
    if align != "left":
        ppr.append(f'<w:jc w:val="{align}"/>')
    spacing = f'<w:spacing w:before="{spacing_before}" w:after="{spacing_after}" w:line="280" w:lineRule="auto"/>'
    ppr.append(spacing)
    if indent:
        ppr.append(f'<w:ind w:left="{indent}"/>')
    if keep_with_next:
        ppr.append('<w:keepNext/>')
    ppr.append('</w:pPr>')
    return '<w:p>' + ''.join(ppr) + ''.join(runs) + '</w:p>'

def heading(text, level=1):
    sizes = {0: 56, 1: 36, 2: 28, 3: 24}
    size = sizes.get(level, 22)
    spacing_before = {0: 0, 1: 360, 2: 280, 3: 200}.get(level, 120)
    spacing_after = {0: 240, 1: 160, 2: 120, 3: 100}.get(level, 120)
    return para(
        run(text, bold=True, size=size, color="0A1F3D"),
        spacing_before=spacing_before, spacing_after=spacing_after,
        keep_with_next=True
    )

def page_break():
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'

def horizontal_rule():
    return ('<w:p><w:pPr><w:pBdr>'
            '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="C9A961"/>'
            '</w:pBdr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>')

def bullet(text, bold_prefix=None):
    runs = []
    if bold_prefix:
        runs.append(run(bold_prefix + ": ", bold=True))
        runs.append(run(text))
    else:
        runs.append(run(text))
    ppr = ('<w:pPr>'
           '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
           '<w:spacing w:before="40" w:after="40" w:line="280" w:lineRule="auto"/>'
           '<w:ind w:left="720" w:hanging="360"/>'
           '</w:pPr>')
    return '<w:p>' + ppr + ''.join(runs) + '</w:p>'

def cell(text_or_runs, bold=False, shade=None, width=2880):
    if isinstance(text_or_runs, str):
        content_runs = run(text_or_runs, bold=bold)
    else:
        content_runs = text_or_runs
    shade_xml = f'<w:shd w:val="clear" w:color="auto" w:fill="{shade}"/>' if shade else ''
    return (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
            f'{shade_xml}'
            '<w:tcBorders>'
            '<w:top w:val="single" w:sz="4" w:color="C9A961"/>'
            '<w:bottom w:val="single" w:sz="4" w:color="C9A961"/>'
            '<w:left w:val="single" w:sz="4" w:color="C9A961"/>'
            '<w:right w:val="single" w:sz="4" w:color="C9A961"/>'
            '</w:tcBorders>'
            '</w:tcPr>'
            f'<w:p><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr>{content_runs}</w:p></w:tc>')

def header_cell(text, width=2880):
    content = run(text, bold=True, color="FAF6EC", size=20)
    return cell(content, shade="0A1F3D", width=width)

def make_table(rows, widths=None, header=True):
    if widths is None:
        widths = [9000 // len(rows[0])] * len(rows[0])
    parts = ['<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/>'
             '<w:tblLayout w:type="fixed"/>'
             '<w:tblBorders>'
             '<w:top w:val="single" w:sz="4" w:color="C9A961"/>'
             '<w:bottom w:val="single" w:sz="4" w:color="C9A961"/>'
             '<w:left w:val="single" w:sz="4" w:color="C9A961"/>'
             '<w:right w:val="single" w:sz="4" w:color="C9A961"/>'
             '<w:insideH w:val="single" w:sz="4" w:color="C9A961"/>'
             '<w:insideV w:val="single" w:sz="4" w:color="C9A961"/>'
             '</w:tblBorders></w:tblPr>']
    parts.append('<w:tblGrid>' + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    for i, r in enumerate(rows):
        parts.append('<w:tr>')
        for j, c in enumerate(r):
            if header and i == 0:
                parts.append(header_cell(c, width=widths[j]))
            else:
                shade = "FAF6EC" if i % 2 == 0 else None
                parts.append(cell(c, width=widths[j], shade=shade))
        parts.append('</w:tr>')
    parts.append('</w:tbl>')
    parts.append('<w:p><w:pPr><w:spacing w:after="120"/></w:pPr></w:p>')
    return ''.join(parts)



# ==================== BUILD CONTENT ====================
body_parts = []

# ---------- PAGE 1: COVER ----------
body_parts.append(para(run("", size=22), spacing_before=2400))  # vertical space
body_parts.append(para(
    run("WHITEPAPER  |  2026", bold=True, size=20, color="C9A961"),
    align="center", spacing_after=400
))
body_parts.append(para(
    run("Bridging the Pipeline", bold=True, size=72, color="0A1F3D"),
    align="center", spacing_after=200
))
body_parts.append(horizontal_rule())
body_parts.append(para(
    run("What India's Leadership Data Really Reveals", italic=True, size=32, color="C9A961"),
    align="center", spacing_after=400
))
body_parts.append(para(run("", size=22), spacing_before=2000))
body_parts.append(para(
    run("MAY 2026", bold=True, size=22, color="0A1F3D"),
    align="center", spacing_after=80
))
body_parts.append(para(
    run("© 2026, People Business", size=20, color="5A6378"),
    align="center"
))
body_parts.append(page_break())

# ---------- PAGE 2: TABLE OF CONTENTS ----------
body_parts.append(para(
    run("INSIDE THIS REPORT", bold=True, size=18, color="C9A961"),
    spacing_after=80
))
body_parts.append(heading("Table of Contents", level=1))
body_parts.append(horizontal_rule())
body_parts.append(para(
    run("A nine-section examination of India's corporate leadership pipeline, drawn from one of the largest cross-industry assessments conducted in the country.",
        italic=True, size=22, color="0A1F3D"),
    spacing_after=240
))

toc_rows = [
    ["Section", "Page"],
    ["Executive Summary", "3"],
    ["Introduction & Context", "4-5"],
    ["Research Methodology & Framework", "6"],
    ["Key Insights: Senior Level", "7"],
    ["Key Insights: Middle Level", "8"],
    ["Key Insights: Junior Level", "9"],
    ["Industry x Competency Analysis", "10"],
    ["Strategic Takeaways", "11-12"],
    ["About People Business", "13"],
]
body_parts.append(make_table(toc_rows, widths=[7000, 2000]))
body_parts.append(page_break())

# ---------- PAGE 3: EXECUTIVE SUMMARY ----------
body_parts.append(para(run("SECTION ONE", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Executive Summary", level=1))
body_parts.append(horizontal_rule())

body_parts.append(para(run("The senior pipeline is thin, and the pressure is concentrated in a few sectors.", bold=True, size=24, color="0A1F3D"), spacing_after=120))
body_parts.append(para(run("Only 6.5% of senior leaders qualify as Ready Now. A further 29.4% sit within a two- to three-year development window, which leaves 64.1% who must stay in their current role. That shortage is not spread evenly across the economy. It is concentrated in three sectors:")))
body_parts.append(bullet("86.2% Stay in Current Role", bold_prefix="Manufacturing & Mobility"))
body_parts.append(bullet("82.4% Stay in Current Role", bold_prefix="Pharmaceuticals & Healthcare"))
body_parts.append(bullet("74.5% Stay in Current Role", bold_prefix="IT & Technology"))

body_parts.append(para(run("Leading Change and Digital Mindset & Innovation are persistent gaps, not signs of inexperience.", bold=True, size=24, color="0A1F3D"), spacing_before=200, spacing_after=120))
body_parts.append(para(run("Both competencies sit at or near the bottom at every level we assessed: Junior, Middle, and Senior. That consistency matters. A gap that holds steady from entry level to the top is not something tenure or on-the-job exposure will close on its own. It is an embedded capability shortfall, and closing it will need deliberate, sustained investment.")))

body_parts.append(para(run("The junior base is strong, but it weakens sharply at the first move into management.", bold=True, size=24, color="0A1F3D"), spacing_before=200, spacing_after=120))
body_parts.append(para(run("High Potential representation falls from 54.4% at the Junior level to 40.0% at the Middle level. Low Potential rises from 8.6% to 28.7% in the same step. That is a 20-percentage-point swing at exactly the stage where companies most need continuity. The pipeline thins at the move from individual contributor into manager, a transition most companies treat as routine. The data suggests it is one of the highest-risk moments in a career.")))

body_parts.append(para(run("People Leadership improves with seniority, but it still falls short of where it needs to be.", bold=True, size=24, color="0A1F3D"), spacing_before=200, spacing_after=120))
body_parts.append(para(run("Scores rise as leaders progress, but in most industries they do not reach the level that signals reliable strength. In Energy (2.57), Education (2.43), and BFSI (2.65), the very capability that builds talent in others remains weak. For any company hoping to grow its next generation of leaders from within, this is a serious problem.")))
body_parts.append(page_break())


# ---------- PAGE 4: INTRODUCTION & CONTEXT (PART 1) ----------
body_parts.append(para(run("SECTION TWO  ·  PART ONE", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Introduction & Context", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("Why Succession Planning Matters", level=2))
body_parts.append(para(run("Every company depends on a steady supply of leaders. When that supply runs short, important decisions get made in a hurry, the wrong people get promoted, and senior roles stay empty for too long. Succession planning is built to prevent exactly this.")))
body_parts.append(para(run("In simple terms, succession planning is the practice of identifying and developing the right people for senior roles long before those roles fall vacant. It is not a backup plan. It is a core part of how a well-run company maintains performance through the natural changes that happen at the top.")))
body_parts.append(para(run("Globally, the case for it is well established. Companies that take succession seriously spend less on leadership turnover, fill key roles faster, and perform more consistently through transitions. Research from the World Economic Forum and McKinsey shows that firms with strong internal pipelines outperform their peers over the long run, not because of any single appointment, but because consistent leadership produces consistent results.")))
body_parts.append(para(run("In India, the case is even stronger. The country is on track to become the world's third-largest economy by 2027. Financial services, manufacturing, pharmaceuticals, and infrastructure are all growing quickly, and each one needs leaders ready to step up. But senior roles are opening faster than companies can fill them from within. When a company does not have a clear view of who is ready for the next level, it ends up making important appointments under pressure. Decisions made under pressure are rarely the right ones.")))

body_parts.append(heading("Why This Paper Exists", level=2))
body_parts.append(para(run("People Business helps companies identify, assess, and develop their leaders. Across years of work with clients in eight industries, one question has come up again and again: "), run("how well does the company actually understand its own pipeline?", italic=True)))
body_parts.append(para(run("The honest answer, in most cases, is "), run("not well enough.", italic=True), run(" Companies have performance reviews and tenure records, but they rarely have a clear, competency-level picture of who is ready, who is close, and where the real gaps lie. Performance ratings tell you what someone has delivered. They do not tell you whether that person can lead at the next level.")))
body_parts.append(para(run("This paper is built to fill that gap. It draws on one of the largest cross-industry leadership studies conducted in India, covering professionals across eight sectors and three levels. It gives leadership teams a clear, evidence-based view of where their pipeline stands today.")))

body_parts.append(heading("Build From Within, or Hire From Outside", level=2))
body_parts.append(para(run("Every succession decision eventually comes down to one question: do we develop our own leaders, or do we hire them from outside?")))
body_parts.append(para(run("Hiring from outside is faster, but it carries real costs. New hires take time to settle in, take longer to become fully effective, and the pool of experienced senior talent in the market is shrinking. The assumption that the right candidate is always available outside is becoming harder to defend.")))
body_parts.append(para(run("Building from within takes time and investment. In return, it produces leaders who already understand the business, fit the culture, and are far less likely to fail. Companies that invest in their own people are not just filling roles. They are protecting the knowledge and momentum that an outside hire cannot easily replace.")))
body_parts.append(para(run("The findings in this paper make that case clearly: sector by sector, level by level, and competency by competency.")))
body_parts.append(page_break())

# ---------- PAGE 5: INTRODUCTION & CONTEXT (PART 2) ----------
body_parts.append(para(run("SECTION TWO  ·  PART TWO", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("The Question This Study Sets Out to Answer", level=1))
body_parts.append(horizontal_rule())

body_parts.append(para(
    run('"How ready are companies in India to fill their leadership roles from within?"',
        italic=True, size=28, color="0A1F3D"),
    indent=400, spacing_before=120, spacing_after=200
))
body_parts.append(para(run("To answer this properly, People Business assessed professionals across eight industries and three organisational levels using the same standard. This means the findings can be compared directly across every sector and every group.")))

body_parts.append(heading("Industries Covered", level=3))
industries = ["BFSI", "Consumer & Retail", "Education", "Energy",
              "Infrastructure & EPC", "IT & Technology",
              "Manufacturing & Mobility", "Pharmaceuticals & Healthcare"]
for ind in industries:
    body_parts.append(bullet(ind))

body_parts.append(heading("Levels Assessed", level=3))
body_parts.append(make_table([
    ["Senior", "Middle", "Junior"],
    ["Strategic decision-makers", "Team managers", "Individual contributors"]
], widths=[3000, 3000, 3000]))
body_parts.append(para(run('What "ready" looks like is different at each level, and the assessment is designed to reflect that.')))

body_parts.append(heading("How We Looked at the Data", level=2))
body_parts.append(para(run("The study uses two clear lenses.")))
body_parts.append(para(run("A) By Level", bold=True)))
body_parts.append(para(run("Succession planning is usually associated with senior leaders. That is correct, but it is not the full picture. The pipeline that fills senior roles is built much earlier, at the junior and middle stages. Most gaps that appear at the top were already present years before. They were simply not noticed. For this reason, all three levels were assessed with the same level of detail.")))
body_parts.append(bullet("the Succession Readiness Model, which shows how close a leader is to taking on the next role, based on their strengths and gaps.", bold_prefix="Senior leaders were measured using"))
body_parts.append(bullet("the Potential Model, which captures both current capability and growth trajectory, not just present performance.", bold_prefix="Middle and Junior professionals were measured using"))
body_parts.append(para(run("B) By Industry and Competency", bold=True)))
body_parts.append(para(run("The skills that make a strong leader in a technology firm are not always the same as those that make a strong leader on a manufacturing floor. Each industry has its own challenges, and the capabilities needed to lead through them are different. To bring this out clearly, the study compared the 10 core competencies against all eight industries. For each sector, two things are highlighted:")))
body_parts.append(bullet("the highest-scoring competencies, where the industry already performs well.", bold_prefix="Primary Strengths"))
body_parts.append(bullet("the lowest-scoring competencies, where the industry has the most ground to cover.", bold_prefix="Key Vulnerabilities"))

body_parts.append(heading("How Leaders Can Use This Data", level=2))
body_parts.append(para(run("Many companies use one standard leadership development programme for everyone, regardless of role, level, or sector. The findings in this paper show why that approach rarely delivers strong results.")))
body_parts.append(para(run("When leaders study the competency profile of their own industry, they can direct their development spend with much greater precision. Instead of training across skills their teams already have, they can focus on the areas the data shows are weak.")))
body_parts.append(para(run("That kind of decision-making depends on having a clear, honest picture of where the team stands today. Without one, development spending tends to follow opinion rather than evidence. A well-designed assessment provides exactly that picture, so what gets built is shaped by what the data shows, not by what habit suggests.")))
body_parts.append(page_break())


# ---------- PAGE 6: METHODOLOGY ----------
body_parts.append(para(run("SECTION THREE", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Research Methodology & Framework", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("The 10 Core Competencies", level=2))
body_parts.append(para(
    run("Customer Focus, Personal Effectiveness, Building Relationships, Execution Excellence, Digital Mindset & Innovation, Problem Solving & Decision Making, Business Acumen, People Leadership, Leading Change, Strategic Thinking",
        bold=True, color="0A1F3D")
))

body_parts.append(heading("Why These Ten?", level=2))
body_parts.append(para(run("Across years of work with companies in many industries and at every leadership level, these ten competencies have proved to be the most reliable indicators of leadership effectiveness and readiness for the next role. They cover two things at once. The first is execution, the skills needed to deliver results today. The second is what comes next, the skills needed to lead through complexity and change. Strong succession planning calls for both.")))
body_parts.append(para(run("Every participant was assessed against the same ten competencies, on the same 1 to 5 scale. This ensures that findings can be compared directly across levels, industries, and groups.")))

body_parts.append(heading("Classification by Level", level=2))
body_parts.append(make_table([
    ["Level", "Classification Model"],
    ["Senior", "Succession Readiness Model: Ready Now / Ready in 1-2 Years / Ready in 2-3 Years / Stay in Current Role"],
    ["Middle", "Potential Model: High Potential / Medium Potential / Low Potential"],
    ["Junior", "Potential Model: High Potential / Medium Potential / Low Potential"],
], widths=[1800, 7200]))
body_parts.append(page_break())

# ---------- PAGE 7: SENIOR LEVEL ----------
body_parts.append(para(run("SECTION FOUR", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Senior Level: A Pipeline Under Pressure", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("Competency Profile: Where Senior Leaders Lead and Where They Lag", level=2))
body_parts.append(make_table([
    ["Top Competencies", "Bottom Competencies"],
    ["People Leadership", "Digital Mindset & Innovation"],
    ["Problem Solving & Decision Making", "Customer Focus"],
    ["Personal Effectiveness", "Leading Change"],
], widths=[4500, 4500]))

body_parts.append(heading("The Succession Readiness Framework", level=2))
body_parts.append(make_table([
    ["Readiness Category", "Criteria"],
    ["Ready Now", "At least 25% of competencies At Strength (3.5 to 5.0); none At Development (0 to 2.49)"],
    ["Ready in 1-2 Years", "At least 85% At Strength or Standard (2.5 to 3.49); no more than 15% At Development"],
    ["Ready in 2-3 Years", "At least 70% At Strength or Standard; no more than 35% At Development"],
    ["Stay in Current Role", "At least 35% At Development. Further development is needed before advancement is appropriate."],
], widths=[2400, 6600]))

body_parts.append(heading("A Severely Constrained Readiness Pool", level=2))
body_parts.append(para(run("At the Senior level, the data is clear and urgent. Only 6.5% of leaders qualify as Ready Now. A further 17.2% are Ready in 1-2 Years, and 12.2% are Ready in 2-3 Years. Together, that means 29.4% sit within a multi-year development window. The remaining 64.1% are classified as Stay in Current Role. Put simply, fewer than one in four senior leaders is in a position to take on a bigger role any time soon.")))

body_parts.append(heading("Energy Leads; Manufacturing and Pharma Lag the Furthest Behind", level=2))
body_parts.append(para(run("Across sectors, Energy has the most balanced readiness profile at the Senior level. 26.2% of its leaders are Ready Now, and the remaining leaders are spread reasonably across all four categories. Manufacturing & Mobility and Pharmaceuticals & Healthcare sit at the other end. 86.2% of senior leaders in Manufacturing & Mobility, and 82.4% in Pharmaceuticals & Healthcare, are classified as Stay in Current Role. These are the highest concentrations of unreadiness in the dataset. Infrastructure & EPC records 0.0% Ready Now, which means there is currently no senior leader in that sector ready for an immediate move up.")))
body_parts.append(page_break())

# ---------- PAGE 8: MIDDLE LEVEL ----------
body_parts.append(para(run("SECTION FIVE", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Middle Level: Strong on Execution, Weak on Strategy", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("Competency Profile: Operational Confidence, Pipeline Concerns", level=2))
body_parts.append(make_table([
    ["Top Competencies", "Bottom Competencies"],
    ["Personal Effectiveness", "Leading Change"],
    ["Business Acumen", "Strategic Thinking"],
    ["Execution Excellence", "Building Relationships"],
], widths=[4500, 4500]))

body_parts.append(heading("The Potential Framework: Middle Level", level=2))
body_parts.append(make_table([
    ["Category", "Score", "Interpretation"],
    ["High Potential", "3.0 and above", "Strong capability; well-positioned to grow"],
    ["Medium Potential", "2.5 to 2.99", "Reasonable capability; targeted development needed"],
    ["Low Potential", "Below 2.5", "Meaningful development required"],
], widths=[2400, 2000, 4600]))

body_parts.append(heading("Where the Pipeline Narrows", level=2))
body_parts.append(para(run("At the Middle level, 40.0% of assessed professionals are classified as High Potential, 31.3% as Medium Potential, and 28.7% as Low Potential. This is a sharp drop from the Junior level, where High Potential stood at 54.4% and Low Potential at just 8.6%. High Potential has fallen by 14 percentage points, and Low Potential has nearly tripled. The pattern points to a real capability problem at the move from individual contributor into manager.")))

body_parts.append(heading("Education and Manufacturing Show Strength; Consumer and Infrastructure Raise Concern", level=2))
body_parts.append(para(run("At the Middle level, Education and Manufacturing & Mobility have the strongest High Potential pools, at 77.8% and 66.7% respectively. Infrastructure & EPC presents a more concerning picture. The sector shows a near-even split between High Potential (47.1%) and Low Potential (51.0%), which suggests a divided talent pool rather than steady development. Consumer & Retail raises a similar concern: 44.3% of its Middle-level participants fall into Low Potential, well above the cross-industry average.")))
body_parts.append(page_break())

# ---------- PAGE 9: JUNIOR LEVEL ----------
body_parts.append(para(run("SECTION SIX", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Junior Level: A Strong Foundation That Must Be Protected", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("Competency Profile: Commercial Strengths Lead, Future-Facing Skills Lag", level=2))
body_parts.append(make_table([
    ["Top Competencies", "Bottom Competencies"],
    ["Business Acumen", "Leading Change"],
    ["Personal Effectiveness", "Digital Mindset & Innovation"],
    ["Execution Excellence", "People Leadership"],
], widths=[4500, 4500]))

body_parts.append(heading("The Potential Framework: Junior Level", level=2))
body_parts.append(make_table([
    ["Category", "Score", "Interpretation"],
    ["High Potential", "3.0 and above", "Strong capability; well-positioned to grow"],
    ["Medium Potential", "2.5 to 2.99", "Reasonable capability; targeted development needed"],
    ["Low Potential", "Below 2.5", "Meaningful development required"],
], widths=[2400, 2000, 4600]))

body_parts.append(heading("A Strong Entry Point, With One Clear Warning", level=2))
body_parts.append(para(run("At the Junior level, 54.4% of assessed professionals are High Potential, 36.9% are Medium Potential, and just 8.6% are Low Potential. Most of the junior pipeline is on a positive growth trajectory. This makes the drop at the Middle level all the more important to address. The junior base is a real asset, but only if companies invest in development before attrition and the demands of first-time management start to erode it.")))

body_parts.append(heading("BFSI and Consumer & Retail Lead; Education Tells a Different Story", level=2))
body_parts.append(para(run("At the Junior level, BFSI has the highest share of High Potential professionals at 70.8%, with Consumer & Retail close behind at 61.8%. Education tells a very different story. It has the lowest High Potential share in the cohort at 33.3%, and the highest Low Potential share at 22.8%. This is worth paying attention to, because the education sector shapes leadership capacity in the country at a foundational level.")))
body_parts.append(page_break())


# ---------- PAGE 10: INDUSTRY x COMPETENCY ----------
body_parts.append(para(run("SECTION SEVEN", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Industry x Competency Analysis", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("Sector-by-Sector Capability Mapping", level=2))
body_parts.append(make_table([
    ["Industry", "Primary Strengths", "Key Vulnerabilities"],
    ["BFSI", "Business Acumen (2.96), Customer Focus (2.94)", "Execution Excellence (2.57), People Leadership (2.65)"],
    ["Consumer & Retail", "Building Relationships (2.99), Personal Effectiveness (2.72)", "Business Acumen (2.20), Digital Mindset & Innovation (2.20)"],
    ["Education", "Business Acumen (2.81), Leading Change (2.81)", "Digital Mindset & Innovation (2.32), People Leadership (2.43)"],
    ["Energy", "Execution Excellence (2.92), Strategic Thinking (2.87)", "People Leadership (2.57), Personal Effectiveness (2.61)"],
    ["Infrastructure & EPC", "Business Acumen (3.11), Execution Excellence (2.89)", "Strategic Thinking (2.19), Leading Change (2.36)"],
    ["IT & Technology", "Execution Excellence (2.68), Personal Effectiveness (2.66)", "Digital Mindset & Innovation (2.33), Leading Change (2.48)"],
    ["Manufacturing & Mobility", "Execution Excellence (2.94), Personal Effectiveness (2.70)", "Digital Mindset & Innovation (2.09), Strategic Thinking (2.44)"],
    ["Pharmaceuticals & Healthcare", "Building Relationships (3.14), Problem Solving (2.86)", "Leading Change (1.98), Digital Mindset & Innovation (2.25)"],
], widths=[2400, 3300, 3300]))

body_parts.append(heading("Five Patterns That Define the Cross-Industry Landscape", level=2))

body_parts.append(para(run("Theme 1: Personal Effectiveness Is a Baseline, Not a Differentiator", bold=True, size=24, color="0A1F3D")))
body_parts.append(para(run("Personal Effectiveness scores hold steady across sectors. This shows that professionals across India's corporate base have a basic command of self-discipline and task ownership. It is a stable foundation, but it offers no competitive advantage. It is the floor of performance, not the ceiling.")))

body_parts.append(para(run("Theme 2: Digital Mindset & Innovation Is a Leadership Problem, Not a Technology One", bold=True, size=24, color="0A1F3D"), spacing_before=160))
body_parts.append(para(run("Digital Mindset & Innovation is a primary vulnerability in six of the eight industries assessed. The lowest score is 2.09, in Manufacturing & Mobility, which points to a deep, sector-wide weakness in bringing digital thinking into leadership practice. Notably, even IT & Technology, an industry that lives in a digital environment by definition, records a score of just 2.33. The problem is not infrastructure or access to tools. It is a leadership mindset problem. Treating it as anything else will lead to the wrong interventions.")))

body_parts.append(para(run("Theme 3: Leading Change Is the Most Common Gap Across Industries", bold=True, size=24, color="0A1F3D"), spacing_before=160))
body_parts.append(para(run("Leading Change is a key vulnerability across most sectors. In Pharmaceuticals & Healthcare, the score of 1.98 is the lowest single competency score in the entire study. At a time when every sector in India is dealing with regulatory shifts, market disruption, and structural change, a broad weakness in leading change carries serious risk. The risk is greatest at the Senior level, where the ability to guide a company through uncertainty matters most.")))

body_parts.append(para(run("Theme 4: Strong Execution Does Not Automatically Produce Strong Strategy", bold=True, size=24, color="0A1F3D"), spacing_before=160))
body_parts.append(para(run("Manufacturing & Mobility, Energy, and Infrastructure & EPC all score strongly on Execution Excellence, but score much lower on Strategic Thinking. This reflects a generation of professionals who are very good at delivering within a defined plan, but less equipped to set that plan themselves. As they move into senior roles, the gap between operational ability and strategic ability becomes a real constraint on the direction of the company.")))

body_parts.append(para(run("Theme 5: People Leadership Is the Pipeline's Quietest Liability", bold=True, size=24, color="0A1F3D"), spacing_before=160))
body_parts.append(para(run("Despite how important it is, People Leadership stays either a key vulnerability or below the level of reliable strength in most industries, including BFSI (2.65), Energy (2.57), and Education (2.43). Even at the Senior level, where scores do improve, the competency rarely clears the bar of reliable strength.")))
body_parts.append(para(run("The effect on succession is serious. Senior leaders who cannot develop, stretch, and engage the people beneath them will not build the pipelines their companies need. Leadership readiness is not just about an individual's own ability. It also depends on whether the people at the top can build that ability in others. Where People Leadership is weak, the risk does not just add up. It multiplies, because the people responsible for growing the next generation are not equipped to do so themselves.")))
body_parts.append(para(run("The overall pattern is clear. India's corporate leadership base is strong at managing upward and delivering results, but less reliably equipped to lead downward in a way that builds functional pipelines. Until People Leadership is treated as a deliberate investment rather than something that develops on its own with seniority, this risk will keep compounding at every level of the organisation.")))
body_parts.append(page_break())

# ---------- PAGES 11-12: STRATEGIC TAKEAWAYS ----------
body_parts.append(para(run("SECTION EIGHT", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("Strategic Takeaways", level=1))
body_parts.append(horizontal_rule())

body_parts.append(heading("1. Accelerate the Senior Readiness Cohort Before Vacancies Force the Issue", level=2))
body_parts.append(para(run("With only 6.5% of senior leaders qualifying as Ready Now, the succession pipeline at the top is dangerously thin. The sectors with the greatest immediate exposure are:")))
body_parts.append(bullet("86.2% Stay in Current Role", bold_prefix="Manufacturing & Mobility"))
body_parts.append(bullet("82.4% Stay in Current Role", bold_prefix="Pharmaceuticals & Healthcare"))
body_parts.append(bullet("74.5% Stay in Current Role", bold_prefix="IT & Technology"))
body_parts.append(bullet("0.0% Ready Now", bold_prefix="Infrastructure & EPC"))
body_parts.append(para(run("The most useful short-term intervention sits with the Ready in 1-2 Years group, currently 17.2% of senior participants. This is the most realistic pool for accelerated readiness. Targeted stretch assignments, cross-functional exposure, and clearly defined criteria for advancement can shorten the development timeline for this group and protect the senior pool from further erosion.")))
body_parts.append(para(run("For senior leaders with specific, assessment-based competency gaps, Executive Coaching offers a focused, one-on-one development path that group programmes cannot match. It works best when it is anchored to the actual evidence from the assessment, rather than rolled out as a generic leadership intervention.")))
body_parts.append(para(run("Energy is worth a closer look as a reference point. With 26.2% Ready Now and meaningful representation across all four readiness categories, it is the only industry in the study with a balanced readiness profile.")))

body_parts.append(heading("2. Treat Leading Change and Digital Mindset & Innovation as Enterprise-Wide Priorities", level=2))
body_parts.append(para(run("Both competencies rank in the bottom three at every leadership level assessed. The scores across the pipeline are:")))
body_parts.append(make_table([
    ["Competency", "Junior", "Middle", "Senior"],
    ["Leading Change", "2.25", "2.36", "2.67"],
    ["Digital Mindset & Innovation", "2.39", "2.66", "2.33"],
], widths=[3600, 1800, 1800, 1800]))
body_parts.append(para(run("These gaps do not close on their own. There is no meaningful improvement with seniority in the data, which confirms that they are deep-rooted capability gaps. They will not be fixed by experience alone. They need active, structured intervention. Development programmes that address them are most effective when they are built around the specific competency evidence, rather than drawn from a general leadership curriculum.")))
body_parts.append(para(run("Two sectors need particularly urgent attention:")))
body_parts.append(bullet("Leading Change scores 1.98, the lowest single competency score in the entire study.", bold_prefix="Pharmaceuticals & Healthcare"))
body_parts.append(bullet("Digital Mindset & Innovation scores 2.09, the lowest in the cross-industry table. This is a notable gap in a sector that is going through significant technological change.", bold_prefix="Manufacturing & Mobility"))

body_parts.append(heading("3. Intervene Deliberately at the First Managerial Transition", level=2))
body_parts.append(para(run("The data shows a clear drop in pipeline quality at the move from individual contributor into manager. High Potential representation falls by 14 percentage points between the Junior and Middle levels, while Low Potential rises by 20 percentage points. This shift is too consistent and too sharp to be explained by natural selection alone. It mostly reflects the absence of deliberate support at the moment professionals take on their first management role.")))
body_parts.append(para(run("Companies should run targeted assessment and development at this exact transition, before the loss of capability becomes locked in. Strong first-time manager programmes, designed around the specific competency shifts this level demands, are one of the most direct and evidence-supported ways to halt the decline the data records.")))
body_parts.append(para(run("Two sectors need immediate attention:")))
body_parts.append(bullet("44.3% Low Potential at the Middle level", bold_prefix="Consumer & Retail"))
body_parts.append(bullet("51.0% Low Potential at the Middle level, even as 47.1% remain High Potential. This points to a divided talent pool rather than steady development.", bold_prefix="Infrastructure & EPC"))

body_parts.append(heading("4. Rebuild Commercial and Strategic Orientation at the Senior Level", level=2))
body_parts.append(para(run("As leaders move up the ladder, People Leadership scores improve, rising from 2.53 at the Junior level to 3.11 at the Senior level. Business Acumen, however, moves in the opposite direction. It falls from 3.87 at the Junior level to 2.82 at the Senior level. This inversion matters. The competency most directly tied to commercial judgement and strategic orientation gets weaker exactly at the level where those qualities matter most.")))
body_parts.append(para(run("This pattern suggests that the demands of people management, which grow with seniority, can crowd out attention to commercial and strategic thinking. Senior development programmes should not be designed around team management alone. They must include focused work that rebuilds commercial orientation, so that strategic ability keeps pace with the demands of the role.")))
body_parts.append(para(run("Where Business Acumen gaps are specific to an individual's sector context or functional background, executive coaching tends to work better than group programmes. It can be tailored to the specific commercial environment the individual has to navigate.")))

body_parts.append(heading("5. Treat People Leadership as a Strategic Investment, Not an Assumed Outcome", level=2))
body_parts.append(para(run("Across the dataset, People Leadership is one of the most common vulnerabilities. It sits at the bottom of the competency table in BFSI, Energy, and Education, and stays below the level of reliable strength in most sectors even at the Senior level.")))
body_parts.append(para(run("The downstream effect goes well beyond any individual's scorecard. Senior leaders who cannot develop, engage, and challenge the people beneath them actively constrain the pipeline they are meant to be building. Where People Leadership is treated as something that comes naturally with seniority, rather than a capability that must be deliberately built, succession risk grows quietly until a vacancy makes it visible.")))
body_parts.append(para(run("Development programmes at all three levels should treat People Leadership as a structural enabler of succession readiness, not as a side topic. The companies that consistently produce the strongest pipeline outcomes tend to use two parallel tracks. The first is leadership development journeys that build People Leadership as a practised, measurable capability across the hierarchy. The second is succession planning processes that explicitly link individual growth to pipeline outcomes. The two reinforce each other most powerfully when they are designed together, rather than run in isolation.")))
body_parts.append(page_break())

# ---------- PAGE 13: ABOUT ----------
body_parts.append(para(run("SECTION NINE", bold=True, size=18, color="C9A961"), spacing_after=80))
body_parts.append(heading("About People Business", level=1))
body_parts.append(horizontal_rule())
body_parts.append(para(run("People Business partners with organisations to identify, assess, and develop leadership talent across industries and levels.", italic=True, size=24, color="0A1F3D"), spacing_after=240))
body_parts.append(para(run("[Insert existing About People Business content from your master PDF here.]", italic=True, color="5A6378")))
body_parts.append(para(run(""), spacing_before=400))
body_parts.append(horizontal_rule())
body_parts.append(para(
    run("CONFIDENTIAL  ·  © 2026, People Business", bold=True, size=18, color="5A6378"),
    align="center"
))



# ==================== ASSEMBLE DOCX ====================
body_xml = ''.join(body_parts)

document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
{body_xml}
<w:sectPr>
<w:pgSz w:w="11906" w:h="16838"/>
<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>
<w:cols w:space="708"/>
<w:docGrid w:linePitch="360"/>
</w:sectPr>
</w:body>
</w:document>"""

styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults>
<w:rPrDefault><w:rPr>
<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
<w:sz w:val="22"/><w:szCs w:val="22"/>
</w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="280" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal">
<w:name w:val="Normal"/><w:qFormat/>
</w:style>
</w:styles>"""

numbering_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="0">
<w:lvl w:ilvl="0">
<w:start w:val="1"/>
<w:numFmt w:val="bullet"/>
<w:lvlText w:val="\u2022"/>
<w:lvlJc w:val="left"/>
<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>
</w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>"""

content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>"""

main_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

doc_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>"""

# Write the .docx file
with zipfile.ZipFile('whitepaper.docx', 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', content_types_xml)
    z.writestr('_rels/.rels', main_rels_xml)
    z.writestr('word/_rels/document.xml.rels', doc_rels_xml)
    z.writestr('word/document.xml', document_xml)
    z.writestr('word/styles.xml', styles_xml)
    z.writestr('word/numbering.xml', numbering_xml)

print("whitepaper.docx created successfully.")
print(f"  Document XML size: {len(document_xml):,} chars")
