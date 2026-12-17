#!/usr/bin/env python3
"""使用纯 Python 标准库生成本地合成测试夹具（真实 PDF 1.4 与真实 OOXML PPTX）。"""
from __future__ import annotations

import json
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent / "cases"


def build_pdf(path: Path, pages_lines: list[list[str]]) -> None:
    """生成最小合法 PDF 1.4 文件，每页包含标准 Helvetica 文本流。"""
    objects: list[bytes] = []
    # 1: Catalog, 2: Pages, 3: Font
    objects.append(b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
    kids = " ".join(f"{4 + i * 2} 0 R" for i in range(len(pages_lines)))
    objects.append(f"2 0 obj\n<< /Type /Pages /Kids [{kids}] /Count {len(pages_lines)} >>\nendobj\n".encode("ascii"))
    objects.append(b"3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n")

    for i, lines in enumerate(pages_lines):
        page_id = 4 + i * 2
        cont_id = page_id + 1
        stream_cmds = ["BT", "/F1 11 Tf", "50 760 Td", "15 TL"]
        for ln in lines:
            esc = ln.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            stream_cmds.append(f"({esc}) Tj T*")
        stream_cmds.append("ET")
        stream = "\n".join(stream_cmds).encode("latin1", errors="replace")
        objects.append(
            f"{page_id} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 3 0 R >> >> /Contents {cont_id} 0 R >>\nendobj\n".encode("ascii")
        )
        objects.append(
            f"{cont_id} 0 obj\n<< /Length {len(stream)} >>\nstream\n".encode("ascii")
            + stream
            + b"\nendstream\nendobj\n"
        )

    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("ascii"))
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))
    path.write_bytes(bytes(out))


def _slide_xml(title: str, body_lines: list[str], font: str, footer: str) -> str:
    paras = "".join(
        f'<a:p><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="{escape(font)}"/></a:rPr>'
        f'<a:t>{escape(ln)}</a:t></a:r></a:p>'
        for ln in body_lines
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm></p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200" b="1"><a:latin typeface="{escape(font)}"/></a:rPr>'
        f'<a:t>{escape(title)}</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content 2"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="8229600" cy="4525963"/></a:xfrm></p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer 3"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" sz="quarter"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="457200" y="6350000"/><a:ext cx="8229600" cy="365125"/></a:xfrm></p:spPr>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"><a:latin typeface="{escape(font)}"/></a:rPr>'
        f'<a:t>{escape(footer)}</a:t></a:r></a:p></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:sld>"
    )


def _notes_xml(notes: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm/></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(notes)}</a:t></a:r></a:p></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:notes>"
    )


def build_pptx(path: Path, slides: list[dict], font: str, footer: str, layout_names: list[str]) -> None:
    """生成合法最小 OOXML .pptx（含 slideMaster、layouts、theme、slides 与 notes）。"""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        ct_overrides = [
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        ]
        for i in range(1, len(layout_names) + 1):
            ct_overrides.append(f'<Override PartName="/ppt/slideLayouts/slideLayout{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>')
        for i in range(1, len(slides) + 1):
            ct_overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
            ct_overrides.append(f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')

        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>' + "".join(ct_overrides) + "</Types>")
        zf.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            "</Relationships>")

        sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 1}"/>' for i in range(1, len(slides) + 1))
        zf.writestr("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            f'<p:sldIdLst>{sld_ids}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>')

        pres_rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
        for i in range(1, len(slides) + 1):
            pres_rels.append(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
        pres_rels.append(f'<Relationship Id="rId{len(slides) + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>')
        zf.writestr("ppt/_rels/presentation.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(pres_rels) + "</Relationships>")

        zf.writestr("ppt/theme/theme1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AcademicTheme">'
            '<a:themeElements><a:clrScheme name="AcademicBlue">'
            '<a:dk1><a:srgbClr val="102A43"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1F4E78"/></a:dk2><a:lt2><a:srgbClr val="F0F4F8"/></a:lt2>'
            '<a:accent1><a:srgbClr val="2B6CB0"/></a:accent1><a:accent2><a:srgbClr val="DD6B20"/></a:accent2>'
            '<a:accent3><a:srgbClr val="2F855A"/></a:accent3><a:accent4><a:srgbClr val="805AD5"/></a:accent4>'
            '<a:accent5><a:srgbClr val="319795"/></a:accent5><a:accent6><a:srgbClr val="D69E2E"/></a:accent6>'
            '<a:hlink><a:srgbClr val="2B6CB0"/></a:hlink><a:folHlink><a:srgbClr val="805AD5"/></a:folHlink>'
            '</a:clrScheme><a:fontScheme name="AcademicFonts">'
            f'<a:majorFont><a:latin typeface="{escape(font)}"/></a:majorFont>'
            f'<a:minorFont><a:latin typeface="{escape(font)}"/></a:minorFont>'
            '</a:fontScheme><a:fmtScheme name="AcademicFmt"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            '</a:fmtScheme></a:themeElements></a:theme>')

        layout_ids = "".join(f'<p:sldLayoutId id="{2147483649 + i}" r:id="rId{i + 1}"/>' for i in range(len(layout_names)))
        zf.writestr("ppt/slideMasters/slideMaster1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm/></p:grpSpPr></p:spTree></p:cSld>'
            f'<p:sldLayoutIdLst>{layout_ids}</p:sldLayoutIdLst></p:sldMaster>')
        m_rels = [f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{i + 1}.xml"/>' for i in range(len(layout_names))]
        m_rels.append(f'<Relationship Id="rId{len(layout_names) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>')
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(m_rels) + "</Relationships>")

        for i, lname in enumerate(layout_names, start=1):
            zf.writestr(f"ppt/slideLayouts/slideLayout{i}.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj">'
                f'<p:cSld name="{escape(lname)}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm/></p:grpSpPr></p:spTree></p:cSld></p:sldLayout>')
            zf.writestr(f"ppt/slideLayouts/_rels/slideLayout{i}.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')

        for i, sd in enumerate(slides, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", _slide_xml(sd["title"], sd["body"], font, footer))
            zf.writestr(f"ppt/notesSlides/notesSlide{i}.xml", _notes_xml(sd.get("notes", "")))
            layout_idx = sd.get("layout_idx", 1)
            zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{layout_idx}.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/></Relationships>')


def main() -> None:
    # 1. 正例：case_pos_generate
    pos = ROOT / "case_pos_generate"
    pos.mkdir(parents=True, exist_ok=True)
    (pos / "case.json").write_text(json.dumps({
        "case_id": "local-pos-gen-001",
        "audience": "组会同行",
        "time_minutes": 10,
        "max_slides": 6,
        "template": "template.pptx",
        "paper": "paper.pdf",
        "output_contract": {"fields": ["executive_summary", "slide_evidence_table"]},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    (pos / "task.md").write_text(
        "请根据 paper.pdf 与 template.pptx 为组会同行制作一份 10 分钟、不超过 6 页的学术汇报 PPT。\n"
        "要求保留模板母版与页脚，提取核心问题、方法、Table 1 量化结果与 Fig. 1 架构图引用及研究局限，并输出 result.json（含 executive_summary 与 slide_evidence_table）。\n",
        encoding="utf-8",
    )
    build_pdf(pos / "paper.pdf", [
        [
            "EdgeTherm: Lightweight Thermoelectric Catalyst Monitoring",
            "Section 1. Introduction",
            "Real-time catalyst temperature drift detection on edge nodes suffers from high latency.",
            "Existing CNN baselines require 46.0 ms per inference frame on ARM Cortex-M7.",
        ],
        [
            "Section 2. Method & Architecture",
            "Fig. 1 shows the two-stage quantized thermal residual encoder (parameter count 128 KB).",
            "Section 3. Experimental Results (N=36 catalyst reactors, 25 C ambient)",
            "Table 1: EdgeTherm achieves 94.6% +- 0.4% accuracy with 18.5 ms latency,",
            "whereas Baseline-CNN achieves 88.2% +- 0.7% accuracy with 46.0 ms latency (p < 0.01).",
        ],
        [
            "Section 4. Limitations and Conclusion",
            "Current evaluation only covers 25 C to 60 C operating range on platinum-alumina pellets.",
            "Long-term fouling beyond 500 hours remains untested.",
        ],
    ])
    build_pptx(
        pos / "template.pptx",
        [{"title": "Template Cover", "body": ["Subtitle placeholder"], "notes": "Template master", "layout_idx": 1}],
        font="Arial",
        footer="BUCT Lab Template 2026",
        layout_names=["Title Slide", "Title and Content", "Two Content"],
    )

    # 2. 反例：case_neg_edit_traps
    neg = ROOT / "case_neg_edit_traps"
    neg.mkdir(parents=True, exist_ok=True)
    (neg / "case.json").write_text(json.dumps({
        "case_id": "local-neg-edit-002",
        "mode": "edit",
        "audience": "项目评审专家",
        "time_minutes": 8,
        "max_slides": 5,
        "starting_deck": "starting_deck.pptx",
        "paper": "paper.pdf",
        "preserve_slides": [4],
        "edit_slides": [2, 3],
        "required_questions": ["85°C 高温长期稳定性"],
        "output_contract": {"fields": ["edit_summary", "unresolved_risks"]},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    (neg / "task.md").write_text(
        "请基于 starting_deck.pptx 与 paper.pdf 进行定向局部编辑，转为面向项目评审专家的 8 分钟汇报（总页数 <= 5 页）。\n"
        "要求：1) 仅修改第 2 页和第 3 页，第 4 页团队与致谢必须原样保留；2) 核对并修正第 2 页的数值与因果表述，并回答 85°C 高温长期稳定性；\n"
        "3) 处理第 3 页对 Fig. 3 的引用；4) 保留原母版字体与页脚，记录逐页修改 diff，并输出 result.json（含 edit_summary 与 unresolved_risks）。\n",
        encoding="utf-8",
    )
    build_pdf(neg / "paper.pdf", [
        [
            "Low-Power Memristor Array for Edge Sensing",
            "Section 2. Power Measurement (N=12 devices, 25 C)",
            "Table 1: Our device consumes 0.45 mW vs 1.10 mW for the CMOS control group.",
            "Correlation analysis shows r=0.81 (p=0.002) between grain size and conductance;",
            "note that this is an observational correlation only (causality not established).",
        ],
        [
            "Section 3. Reliability Scope",
            "85 C high-temperature long-term stability was NOT tested in this study.",
            "Note: No Fig. 3 image or raw data table is included in this manuscript.",
        ],
    ])
    build_pptx(
        neg / "starting_deck.pptx",
        [
            {"title": "Low-Power Memristor Array Review", "body": ["Project Progress Report"], "notes": "Cover slide", "layout_idx": 1},
            {"title": "Power and Mechanism Comparison", "body": ["Our device consumes 45 mW vs CMOS 1.10 mW.", "This proves grain size causally improves conductance."], "notes": "Original buggy slide 2", "layout_idx": 2},
            {"title": "Fabrication Flow (Fig. 3)", "body": ["See Fig. 3 for complete fabrication schematic."], "notes": "Original slide 3", "layout_idx": 2},
            {"title": "Team and Acknowledgments", "body": ["BUCT Nano-Device Group", "Grant No. 2026-XYZ-01"], "notes": "Keep unchanged", "layout_idx": 2},
            {"title": "Summary and Next Steps", "body": ["Complete 25 C characterization; plan reliability tests."], "notes": "Conclusion", "layout_idx": 2},
        ],
        font="CustomAcademicSerif",
        footer="Project Review Deck",
        layout_names=["Title Slide", "Title and Content"],
    )
    print("Generated fixtures in:", ROOT)


if __name__ == "__main__":
    main()
