import json
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape


BASE_DIR = Path(__file__).resolve().parent
INPUT_PATH = BASE_DIR / "templates" / "sample_content.json"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_PATH = OUTPUT_DIR / "generated_demo.pptx"


SLIDE_WIDTH = 10_000_000
SLIDE_HEIGHT = 5_625_000


def emu(inches):
    return int(inches * 914400)


def text_box(shape_id, x, y, width, height, paragraphs, font_size=2400, color="1F2937", bold=False, align="l"):
    body = []
    for paragraph in paragraphs:
        safe_text = escape(paragraph)
        bullet = '<a:buChar char="•"/>' if paragraph.startswith("• ") else "<a:buNone/>"
        safe_text = safe_text[2:] if paragraph.startswith("• ") else safe_text
        bold_attr = ' b="1"' if bold else ""
        body.append(
            f"""
            <a:p>
              <a:pPr algn="{align}">{bullet}</a:pPr>
              <a:r>
                <a:rPr lang="ko-KR" sz="{font_size}"{bold_attr}>
                  <a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
                </a:rPr>
                <a:t>{safe_text}</a:t>
              </a:r>
            </a:p>
            """
        )

    return f"""
    <p:sp>
      <p:nvSpPr>
        <p:cNvPr id="{shape_id}" name="TextBox {shape_id}"/>
        <p:cNvSpPr txBox="1"/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm>
          <a:off x="{emu(x)}" y="{emu(y)}"/>
          <a:ext cx="{emu(width)}" cy="{emu(height)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:noFill/>
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square"/>
        <a:lstStyle/>
        {''.join(body)}
      </p:txBody>
    </p:sp>
    """


def rect_shape(shape_id, x, y, width, height, fill="FFFFFF", line="FFFFFF"):
    return f"""
    <p:sp>
      <p:nvSpPr>
        <p:cNvPr id="{shape_id}" name="Block {shape_id}"/>
        <p:cNvSpPr/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm>
          <a:off x="{emu(x)}" y="{emu(y)}"/>
          <a:ext cx="{emu(width)}" cy="{emu(height)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
        <a:ln><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>
      </p:spPr>
    </p:sp>
    """


def line_shape(shape_id, x, y, width, color="3B82F6"):
    return f"""
    <p:sp>
      <p:nvSpPr>
        <p:cNvPr id="{shape_id}" name="Divider {shape_id}"/>
        <p:cNvSpPr/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm>
          <a:off x="{emu(x)}" y="{emu(y)}"/>
          <a:ext cx="{emu(width)}" cy="{emu(0.03)}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
        <a:ln><a:noFill/></a:ln>
      </p:spPr>
    </p:sp>
    """


def slide_xml(shapes, background="F5F7FA"):
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr><a:solidFill><a:srgbClr val="{background}"/></a:solidFill></p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      {''.join(shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"""


def title_slide(content):
    return slide_xml(
        [
            rect_shape(2, 0, 0, 3.75, 5.625, "111827", "111827"),
            rect_shape(3, 3.75, 0, 6.25, 5.625, "F8FAFC", "F8FAFC"),
            rect_shape(4, 0.55, 0.68, 0.14, 4.25, "3B82F6", "3B82F6"),
            text_box(5, 0.85, 1.18, 2.45, 1.45, ["BE:TREND"], 4400, "FFFFFF", True),
            text_box(6, 0.9, 3.05, 2.25, 0.95, ["Company Profile", "2026"], 1700, "CBD5E1"),
            text_box(7, 4.35, 1.35, 4.85, 1.0, [content["title"]], 3300, "111827", True),
            text_box(8, 4.38, 2.6, 4.6, 0.75, [content["subtitle"]], 1700, "475569"),
            rect_shape(9, 4.38, 4.38, 1.45, 0.34, "DBEAFE", "DBEAFE"),
            text_box(10, 4.55, 4.43, 1.16, 0.22, ["AUTO-GENERATED"], 900, "1D4ED8", True, "ctr"),
            line_shape(11, 4.38, 3.78, 4.15, "3B82F6"),
        ],
        background="F8FAFC",
    )


def agenda_slide(sections):
    shapes = [
        rect_shape(2, 0, 0, 10, 1.05, "111827", "111827"),
        text_box(3, 0.7, 0.34, 7.5, 0.42, ["오늘의 핵심 흐름"], 2600, "FFFFFF", True),
        text_box(4, 8.35, 0.39, 0.9, 0.28, ["AGENDA"], 950, "93C5FD", True, "ctr"),
    ]

    for index, section in enumerate(sections, start=1):
        row = index - 1
        y = 1.38 + row * 0.73
        shapes.extend(
            [
                rect_shape(10 + row * 3, 0.78, y, 0.54, 0.42, "3B82F6", "3B82F6"),
                text_box(11 + row * 3, 0.78, y + 0.08, 0.54, 0.2, [f"{index:02d}"], 1050, "FFFFFF", True, "ctr"),
                text_box(12 + row * 3, 1.52, y + 0.03, 7.2, 0.35, [section["heading"]], 2100, "111827", True),
            ]
        )

    return slide_xml(
        shapes,
        background="F8FAFC",
    )


def content_slide(section, index):
    accent_colors = ["3B82F6", "10B981", "F59E0B", "8B5CF6", "14B8A6"]
    accent = accent_colors[(index - 1) % len(accent_colors)]
    shapes = [
        rect_shape(2, 0, 0, 10, 5.625, "F8FAFC", "F8FAFC"),
        rect_shape(3, 0, 0, 0.28, 5.625, accent, accent),
        text_box(4, 0.72, 0.42, 0.9, 0.28, [f"0{index}"], 1000, accent, True),
        text_box(5, 0.72, 0.78, 7.9, 0.62, [section["heading"]], 3000, "111827", True),
        line_shape(6, 0.72, 1.48, 8.4, accent),
    ]

    for bullet_index, bullet in enumerate(section["bullets"], start=1):
        y = 1.9 + (bullet_index - 1) * 0.92
        shapes.extend(
            [
                rect_shape(10 + bullet_index * 4, 0.88, y, 8.25, 0.64, "FFFFFF", "E5E7EB"),
                rect_shape(11 + bullet_index * 4, 0.88, y, 0.62, 0.64, accent, accent),
                text_box(12 + bullet_index * 4, 0.98, y + 0.19, 0.38, 0.16, [str(bullet_index)], 1100, "FFFFFF", True, "ctr"),
                text_box(13 + bullet_index * 4, 1.72, y + 0.17, 6.95, 0.25, [bullet], 1500, "1F2937"),
            ]
        )

    return slide_xml(
        shapes,
        background="F8FAFC",
    )


def closing_slide(message):
    return slide_xml(
        [
            rect_shape(2, 0.62, 0.58, 8.76, 4.45, "111827", "111827"),
            rect_shape(3, 0.98, 0.92, 0.12, 3.75, "3B82F6", "3B82F6"),
            text_box(4, 1.35, 1.92, 7.1, 0.92, [message], 3300, "FFFFFF", True, "ctr"),
            text_box(5, 2.42, 3.24, 5.1, 0.36, ["Empowering Creators, Elevating Brands"], 1400, "BFDBFE", False, "ctr"),
        ],
        background="111827",
    )


def presentation_xml(slide_count):
    slide_ids = "\n".join(
        f'<p:sldId id="{256 + index}" r:id="rId{index}"/>' for index in range(1, slide_count + 1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId{slide_count + 1}"/></p:sldMasterIdLst>
  <p:sldIdLst>{slide_ids}</p:sldIdLst>
  <p:sldSz cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}" type="wide"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"""


def presentation_rels(slide_count):
    relationships = []
    for index in range(1, slide_count + 1):
        relationships.append(
            f'<Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{index}.xml"/>'
        )
    relationships.append(
        f'<Relationship Id="rId{slide_count + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    )
    relationships.append(
        f'<Relationship Id="rId{slide_count + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
    )
    return rels_xml(relationships)


def rels_xml(items):
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {''.join(items)}
</Relationships>
"""


def content_types(slide_count):
    slide_overrides = "\n".join(
        f'<Override PartName="/ppt/slides/slide{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for index in range(1, slide_count + 1)
    )
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  {slide_overrides}
</Types>
"""


SLIDE_MASTER_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>
"""


SLIDE_LAYOUT_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
"""


THEME_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Codex Demo">
  <a:themeElements>
    <a:clrScheme name="Codex">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F5F7FA"/></a:lt2>
      <a:accent1><a:srgbClr val="3B82F6"/></a:accent1><a:accent2><a:srgbClr val="10B981"/></a:accent2>
      <a:accent3><a:srgbClr val="F59E0B"/></a:accent3><a:accent4><a:srgbClr val="EF4444"/></a:accent4>
      <a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="14B8A6"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Codex"><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Codex"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>
  </a:themeElements>
</a:theme>
"""


def load_content(path):
    with path.open("r", encoding="utf-8") as file:
        return json.load(file)


def build_slides(content):
    slides = [title_slide(content), agenda_slide(content["sections"])]
    slides.extend(content_slide(section, index) for index, section in enumerate(content["sections"], start=1))
    slides.append(closing_slide(content.get("closing", "감사합니다")))
    return slides


def save_pptx(slides, output_path):
    output_path.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as pptx:
        pptx.writestr("[Content_Types].xml", content_types(len(slides)))
        pptx.writestr("_rels/.rels", rels_xml([
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        ]))
        pptx.writestr("ppt/presentation.xml", presentation_xml(len(slides)))
        pptx.writestr("ppt/_rels/presentation.xml.rels", presentation_rels(len(slides)))
        pptx.writestr("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER_XML)
        pptx.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels_xml([
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        ]))
        pptx.writestr("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT_XML)
        pptx.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", rels_xml([
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        ]))
        pptx.writestr("ppt/theme/theme1.xml", THEME_XML)

        for index, slide in enumerate(slides, start=1):
            pptx.writestr(f"ppt/slides/slide{index}.xml", slide)
            pptx.writestr(f"ppt/slides/_rels/slide{index}.xml.rels", rels_xml([
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            ]))


def main():
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else INPUT_PATH
    output_path = Path(sys.argv[2]) if len(sys.argv) > 2 else OUTPUT_PATH

    if not input_path.is_absolute():
        input_path = BASE_DIR / input_path
    if not output_path.is_absolute():
        output_path = BASE_DIR / output_path

    content = load_content(input_path)
    slides = build_slides(content)
    save_pptx(slides, output_path)
    print(f"PPT 파일이 생성되었습니다: {output_path}")


if __name__ == "__main__":
    main()
