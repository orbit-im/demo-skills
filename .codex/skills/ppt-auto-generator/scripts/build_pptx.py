#!/usr/bin/env python3
"""Build a minimal .pptx deck from a JSON spec or from topic/audience/duration."""

from __future__ import annotations

import argparse
import json
import textwrap
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable, Optional
from xml.sax.saxutils import escape

EMU_PER_INCH = 914400
SLIDE_WIDTH = int(13.333 * EMU_PER_INCH)
SLIDE_HEIGHT = int(7.5 * EMU_PER_INCH)


@dataclass
class SlideSpec:
    title: str
    message: str
    visual: str
    bullets: list[str] = field(default_factory=list)


@dataclass
class DeckSpec:
    title: str
    subtitle: str
    topic: str
    audience: str
    minutes: int
    slides: list[SlideSpec]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--spec", type=Path, help="Path to deck spec JSON")
    parser.add_argument("--topic", help="Presentation topic for automatic outline mode")
    parser.add_argument("--audience", help="Target audience for automatic outline mode")
    parser.add_argument("--minutes", type=int, help="Presentation duration in minutes")
    parser.add_argument("--title", help="Optional deck title override")
    parser.add_argument("--subtitle", default="", help="Optional deck subtitle override")
    parser.add_argument("--output", type=Path, required=True, help="Output .pptx path")
    parser.add_argument(
        "--check-report",
        type=Path,
        help="Optional markdown path for the validation checklist report",
    )
    return parser.parse_args()


def load_spec(path: Path) -> DeckSpec:
    raw = json.loads(path.read_text())
    slides = [
        SlideSpec(
            title=item["title"].strip(),
            message=item["message"].strip(),
            visual=item["visual"].strip(),
            bullets=[bullet.strip() for bullet in item.get("bullets", []) if bullet.strip()],
        )
        for item in raw["slides"]
    ]
    return DeckSpec(
        title=raw["title"].strip(),
        subtitle=raw.get("subtitle", "").strip(),
        topic=raw.get("topic", raw["title"]).strip(),
        audience=raw.get("audience", "").strip(),
        minutes=int(raw.get("minutes", max(len(slides), 5))),
        slides=slides,
    )


def build_auto_spec(topic: str, audience: str, minutes: int, title: Optional[str], subtitle: str) -> DeckSpec:
    content_count = recommended_content_slide_count(minutes)
    deck_title = title.strip() if title else topic.strip()
    deck_subtitle = subtitle.strip() or f"{audience.strip()} 대상 {minutes}분 발표"
    stages = [
        ("왜 지금 중요한가", f"{topic}는 지금 우선순위로 다뤄야 할 과제다.", f"{audience} 관점의 배경과 긴급도를 보여주는 3단계 흐름도"),
        ("현재 상태와 문제", f"{audience}가 현재 겪는 핵심 장애를 명확히 정의해야 한다.", "현재 프로세스 병목 지점을 강조한 before 구조도"),
        ("목표 상태", f"{topic}를 통해 도달하려는 결과를 한 문장으로 정렬해야 한다.", "현재 상태와 목표 상태를 대비한 2열 비교표"),
        ("핵심 접근법", f"{topic}는 한 번에 전면 도입보다 단계별 실행이 효과적이다.", "3단계 실행 로드맵"),
        ("대표 사례", f"{audience}가 바로 이해할 수 있는 사례가 설득력을 만든다.", "사례 전후 변화를 보여주는 카드형 비교"),
        ("리스크와 대응", f"{topic}의 주요 리스크는 사전에 구조화하면 통제 가능하다.", "리스크-대응 매트릭스"),
        ("실행 우선순위", f"가장 큰 효과를 주는 2~3개 실행 항목부터 착수해야 한다.", "우선순위 임팩트/난이도 매트릭스"),
        ("결론과 요청", f"{audience}는 발표 직후 무엇을 결정하거나 실행할지 분명해야 한다.", "결정사항과 다음 단계 체크리스트"),
    ]
    selected = stages[:content_count]
    slides = [
        SlideSpec(
            title=slide_title,
            message=message,
            visual=visual,
            bullets=[
                f"Audience: {audience}",
                f"Topic detail: {topic}",
            ]
            if idx in {0, len(selected) - 1}
            else [],
        )
        for idx, (slide_title, message, visual) in enumerate(selected)
    ]
    return DeckSpec(
        title=deck_title,
        subtitle=deck_subtitle,
        topic=topic.strip(),
        audience=audience.strip(),
        minutes=minutes,
        slides=slides,
    )


def recommended_content_slide_count(minutes: int) -> int:
    if minutes <= 4:
        return 4
    if minutes <= 10:
        return 6
    if minutes <= 20:
        return 8
    return 10


def validate_spec(spec: DeckSpec) -> list[str]:
    warnings: list[str] = []
    if not spec.topic:
        warnings.append("Topic is empty.")
    if not spec.audience:
        warnings.append("Audience is empty.")
    if spec.minutes <= 0:
        warnings.append("Minutes must be greater than 0.")
    if not spec.slides:
        warnings.append("Deck has no content slides.")

    expected = recommended_content_slide_count(max(spec.minutes, 1))
    if spec.slides and abs(len(spec.slides) - expected) > 2:
        warnings.append(
            f"Slide count {len(spec.slides)} may not fit a {spec.minutes}-minute talk; expected about {expected} content slides."
        )

    for index, slide in enumerate(spec.slides, start=1):
        if not slide.title:
            warnings.append(f"Slide {index} is missing a title.")
        if not slide.message:
            warnings.append(f"Slide {index} is missing a key message.")
        if not slide.visual:
            warnings.append(f"Slide {index} is missing a visual direction.")
        if len(slide.title) > 80:
            warnings.append(f"Slide {index} title is long ({len(slide.title)} chars).")
        if len(slide.message) > 220:
            warnings.append(f"Slide {index} message is long ({len(slide.message)} chars).")
        if len(slide.bullets) > 5:
            warnings.append(f"Slide {index} has more than 5 bullets.")
    return warnings


def write_check_report(path: Path, spec: DeckSpec, warnings: list[str]) -> None:
    lines = [
        "# PPT Self-Check",
        "",
        f"- Title: {spec.title}",
        f"- Topic: {spec.topic}",
        f"- Audience: {spec.audience or '(missing)'}",
        f"- Minutes: {spec.minutes}",
        f"- Content slides: {len(spec.slides)}",
        "",
        "## Result",
        "",
    ]
    if warnings:
        lines.extend(f"- Warning: {warning}" for warning in warnings)
    else:
        lines.append("- Passed all built-in checks.")
    path.write_text("\n".join(lines) + "\n")


def xml_text_paragraphs(lines: Iterable[str], font_size: int) -> str:
    paragraphs = []
    for line in lines:
        paragraphs.append(
            "<a:p>"
            f"<a:r><a:rPr lang=\"en-US\" sz=\"{font_size}\"/><a:t>{escape(line)}</a:t></a:r>"
            "<a:endParaRPr lang=\"en-US\" sz=\"{font_size}\"/>"
            "</a:p>".replace("{font_size}", str(font_size))
        )
    return "".join(paragraphs)


def textbox(shape_id: int, name: str, x: int, y: int, cx: int, cy: int, lines: list[str], font_size: int) -> str:
    return f"""
    <p:sp>
      <p:nvSpPr>
        <p:cNvPr id="{shape_id}" name="{escape(name)}"/>
        <p:cNvSpPr txBox="1"/>
        <p:nvPr/>
      </p:nvSpPr>
      <p:spPr>
        <a:xfrm>
          <a:off x="{x}" y="{y}"/>
          <a:ext cx="{cx}" cy="{cy}"/>
        </a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:noFill/>
        <a:ln><a:noFill/></a:ln>
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square"/>
        <a:lstStyle/>
        {xml_text_paragraphs(lines, font_size)}
      </p:txBody>
    </p:sp>
    """.strip()


def title_slide_xml(spec: DeckSpec) -> str:
    title_box = textbox(
        2,
        "Title",
        900000,
        1200000,
        10400000,
        1600000,
        [spec.title],
        2800,
    )
    subtitle_lines = [spec.subtitle or f"{spec.audience} | {spec.minutes} minutes", spec.topic]
    subtitle_box = textbox(
        3,
        "Subtitle",
        900000,
        3100000,
        9800000,
        1200000,
        subtitle_lines,
        1600,
    )
    return slide_xml([title_box, subtitle_box])


def content_slide_xml(slide: SlideSpec) -> str:
    body_lines = [f"Key message: {slide.message}", f"Visual direction: {slide.visual}"]
    body_lines.extend(f"Support: {bullet}" for bullet in slide.bullets)
    title_box = textbox(2, "Title", 700000, 450000, 10600000, 900000, [slide.title], 2200)
    body_box = textbox(3, "Body", 700000, 1700000, 10600000, 3600000, body_lines, 1400)
    return slide_xml([title_box, body_box])


def slide_xml(shapes: list[str]) -> str:
    shape_xml = "\n".join(shapes)
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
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
      {shape_xml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"""


def package_files(spec: DeckSpec) -> dict[str, str]:
    created = datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    slide_count = len(spec.slides) + 1
    slide_overrides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, slide_count + 1)
    )
    slide_rel_entries = "\n".join(
        f'    <Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
        for i in range(1, slide_count + 1)
    )
    slide_id_entries = "\n".join(
        f'    <p:sldId id="{255 + i}" r:id="rId{i + 1}"/>'
        for i in range(1, slide_count + 1)
    )
    app_titles_vector = "".join(
        f"<vt:lpstr>{escape(slide.title)}</vt:lpstr>" for slide in [SlideSpec(spec.title, "", "", [])] + spec.slides
    )
    files = {
        "[Content_Types].xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
{slide_overrides}
</Types>
""",
        "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
""",
        "docProps/app.xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Codex PPT Auto Generator</Application>
  <Slides>{slide_count}</Slides>
  <Notes>0</Notes>
  <PresentationFormat>Widescreen</PresentationFormat>
  <TitlesOfParts>
    <vt:vector size="{slide_count}" baseType="lpstr">{app_titles_vector}</vt:vector>
  </TitlesOfParts>
</Properties>
""",
        "docProps/core.xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:dcmitype="http://purl.org/dc/dcmitype/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>{escape(spec.title)}</dc:title>
  <dc:subject>{escape(spec.topic)}</dc:subject>
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{created}</dcterms:modified>
</cp:coreProperties>
""",
        "ppt/presentation.xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
{slide_id_entries}
  </p:sldIdLst>
  <p:sldSz cx="{SLIDE_WIDTH}" cy="{SLIDE_HEIGHT}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
""",
        "ppt/_rels/presentation.xml.rels": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
{slide_rel_entries}
</Relationships>
""",
        "ppt/presProps.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>
""",
        "ppt/viewProps.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:normalViewPr/>
  <p:slideViewPr/>
  <p:notesTextViewPr/>
</p:viewPr>
""",
        "ppt/tableStyles.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>
""",
        "ppt/slideMasters/slideMaster1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="F7F4EC"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="1" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle/>
    <p:bodyStyle/>
    <p:otherStyle/>
  </p:txStyles>
</p:sldMaster>
""",
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
""",
        "ppt/slideLayouts/slideLayout1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             type="titleAndContent" preserve="1">
  <p:cSld name="Layout">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
""",
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
""",
        "ppt/theme/theme1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Codex Theme">
  <a:themeElements>
    <a:clrScheme name="Codex">
      <a:dk1><a:srgbClr val="1F2933"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="39424E"/></a:dk2>
      <a:lt2><a:srgbClr val="F7F4EC"/></a:lt2>
      <a:accent1><a:srgbClr val="D97706"/></a:accent1>
      <a:accent2><a:srgbClr val="0F766E"/></a:accent2>
      <a:accent3><a:srgbClr val="1D4ED8"/></a:accent3>
      <a:accent4><a:srgbClr val="B45309"/></a:accent4>
      <a:accent5><a:srgbClr val="047857"/></a:accent5>
      <a:accent6><a:srgbClr val="475569"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Codex">
      <a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont>
      <a:minorFont><a:latin typeface="Aptos"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Codex"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/>
  <a:extraClrSchemeLst/>
</a:theme>
""",
    }
    files["ppt/slides/slide1.xml"] = title_slide_xml(spec)
    files["ppt/slides/_rels/slide1.xml.rels"] = slide_rel_xml()
    for idx, slide in enumerate(spec.slides, start=2):
        files[f"ppt/slides/slide{idx}.xml"] = content_slide_xml(slide)
        files[f"ppt/slides/_rels/slide{idx}.xml.rels"] = slide_rel_xml()
    return files


def slide_rel_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"""


def build_pptx(spec: DeckSpec, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    files = package_files(spec)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for relative_path, content in files.items():
            archive.writestr(relative_path, content)


def main() -> int:
    args = parse_args()
    if args.spec:
        spec = load_spec(args.spec)
    else:
        missing = [name for name in ("topic", "audience", "minutes") if getattr(args, name) in (None, "")]
        if missing:
            raise SystemExit(f"Missing required arguments for automatic outline mode: {', '.join(missing)}")
        spec = build_auto_spec(args.topic, args.audience, args.minutes, args.title, args.subtitle)

    warnings = validate_spec(spec)
    build_pptx(spec, args.output)

    if args.check_report:
        write_check_report(args.check_report, spec, warnings)

    print(f"Generated {args.output}")
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(textwrap.indent(f"- {warning}", "  "))
    else:
        print("All built-in checks passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
