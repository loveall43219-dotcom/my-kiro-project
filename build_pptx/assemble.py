#!/usr/bin/env python3
"""Assemble the PPTX package from authored slides."""
import os, io, zipfile, datetime
from slides import all_slides
from build_whitepaper import PAGE_W, PAGE_H

CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  __SLIDE_OVERRIDES__
</Types>
'''

ROOT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
'''

CORE_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Bridging the Pipeline - People Business Whitepaper</dc:title>
  <dc:creator>People Business</dc:creator>
  <cp:lastModifiedBy>People Business</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">__NOW__</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">__NOW__</dcterms:modified>
</cp:coreProperties>
'''

APP_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>People Business Whitepaper Builder</Application>
  <Slides>__N__</Slides>
  <PresentationFormat>A4 Portrait</PresentationFormat>
</Properties>
'''

PRES_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>
'''

VIEW_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>
  <p:slideViewPr><p:cSldViewPr><p:cViewPr><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>
  <p:gridSpacing cx="76200" cy="76200"/>
</p:viewPr>
'''

TABLE_STYLES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
               def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>
'''

THEME_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="People Business">
  <a:themeElements>
    <a:clrScheme name="People Business">
      <a:dk1><a:srgbClr val="051C2C"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1A1A1A"/></a:dk2>
      <a:lt2><a:srgbClr val="F4F5F7"/></a:lt2>
      <a:accent1><a:srgbClr val="2251FF"/></a:accent1>
      <a:accent2><a:srgbClr val="00A9E0"/></a:accent2>
      <a:accent3><a:srgbClr val="C8102E"/></a:accent3>
      <a:accent4><a:srgbClr val="1F8A4C"/></a:accent4>
      <a:accent5><a:srgbClr val="E89B0A"/></a:accent5>
      <a:accent6><a:srgbClr val="595959"/></a:accent6>
      <a:hlink><a:srgbClr val="2251FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="00A9E0"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="People Business">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>
'''

SLIDE_MASTER = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle>
      <a:lvl1pPr algn="l"><a:defRPr sz="2200" b="1"><a:solidFill><a:srgbClr val="051C2C"/></a:solidFill><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>
    </p:titleStyle>
    <p:bodyStyle>
      <a:lvl1pPr><a:defRPr sz="1000"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="Calibri"/></a:defRPr></a:lvl1pPr>
    </p:bodyStyle>
    <p:otherStyle>
      <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
    </p:otherStyle>
  </p:txStyles>
</p:sldMaster>
'''

SLIDE_MASTER_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
'''

SLIDE_LAYOUT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
'''

SLIDE_LAYOUT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
'''

PRESENTATION_TMPL = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                saveSubsetFonts="1">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
__SLIDE_IDS__
  </p:sldIdLst>
  <p:sldSz cx="__W__" cy="__H__"/>
  <p:notesSz cx="__H__" cy="__W__"/>
  <p:defaultTextStyle>
    <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
  </p:defaultTextStyle>
</p:presentation>
'''

def build():
    slides = all_slides()
    n = len(slides)
    out = io.BytesIO()
    z = zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED)
    now = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

    # Content types
    overrides = "\n  ".join(
        f'<Override PartName="/ppt/slides/slide{i+1}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.'
        f'presentationml.slide+xml"/>' for i in range(n))
    z.writestr('[Content_Types].xml',
               CONTENT_TYPES.replace('__SLIDE_OVERRIDES__', overrides))
    z.writestr('_rels/.rels', ROOT_RELS)
    z.writestr('docProps/core.xml', CORE_PROPS.replace('__NOW__', now))
    z.writestr('docProps/app.xml', APP_PROPS.replace('__N__', str(n)))

    # Presentation
    slide_ids = "\n".join(
        f'    <p:sldId id="{256 + i}" r:id="rId{10 + i}"/>'
        for i in range(n))
    pres = (PRESENTATION_TMPL
            .replace('__SLIDE_IDS__', slide_ids)
            .replace('__W__', str(PAGE_W))
            .replace('__H__', str(PAGE_H)))
    z.writestr('ppt/presentation.xml', pres)

    pres_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 '<Relationships xmlns="http://schemas.openxmlformats.org/'
                 'package/2006/relationships">',
                 '  <Relationship Id="rId1" Type="http://schemas.openxmlformats'
                 '.org/officeDocument/2006/relationships/slideMaster" '
                 'Target="slideMasters/slideMaster1.xml"/>',
                 '  <Relationship Id="rId2" Type="http://schemas.openxmlformats'
                 '.org/officeDocument/2006/relationships/theme" '
                 'Target="theme/theme1.xml"/>',
                 '  <Relationship Id="rId3" Type="http://schemas.openxmlformats'
                 '.org/officeDocument/2006/relationships/presProps" '
                 'Target="presProps.xml"/>',
                 '  <Relationship Id="rId4" Type="http://schemas.openxmlformats'
                 '.org/officeDocument/2006/relationships/viewProps" '
                 'Target="viewProps.xml"/>',
                 '  <Relationship Id="rId5" Type="http://schemas.openxmlformats'
                 '.org/officeDocument/2006/relationships/tableStyles" '
                 'Target="tableStyles.xml"/>']
    for i in range(n):
        pres_rels.append(
            f'  <Relationship Id="rId{10 + i}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            f'relationships/slide" Target="slides/slide{i+1}.xml"/>')
    pres_rels.append('</Relationships>')
    z.writestr('ppt/_rels/presentation.xml.rels', "\n".join(pres_rels))

    # Master / layout / theme / table styles / props
    z.writestr('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER)
    z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels',
               SLIDE_MASTER_RELS)
    z.writestr('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT)
    z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels',
               SLIDE_LAYOUT_RELS)
    z.writestr('ppt/theme/theme1.xml', THEME_XML)
    z.writestr('ppt/presProps.xml', PRES_PROPS)
    z.writestr('ppt/viewProps.xml', VIEW_PROPS)
    z.writestr('ppt/tableStyles.xml', TABLE_STYLES)

    # Slides
    for i, s in enumerate(slides):
        z.writestr(f'ppt/slides/slide{i+1}.xml', s)
        # Each slide needs a rels file pointing to layout
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/'
                'package/2006/relationships">\n'
                '  <Relationship Id="rId1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/slideLayout" Target="../slideLayouts/'
                'slideLayout1.xml"/>\n'
                '</Relationships>\n')
        z.writestr(f'ppt/slides/_rels/slide{i+1}.xml.rels', rels)

    z.close()
    return out.getvalue()


if __name__ == '__main__':
    data = build()
    out_path = os.path.join(os.path.dirname(__file__), '..',
                            'Bridging-the-Pipeline-Whitepaper.pptx')
    out_path = os.path.abspath(out_path)
    with open(out_path, 'wb') as f:
        f.write(data)
    print(f"Wrote {out_path} ({len(data):,} bytes)")
