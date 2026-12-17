#!/usr/bin/env python3
"""复现并验证 [P0-2]（真实页序/隐藏页/.rels备注）与 [P0-3]（preview.pdf/slide-01.png 与路径存在性）。"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

TESTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS_DIR))
from build_fixtures import build_pdf  # noqa: E402

PNG_1X1 = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
    b"\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0"
    b"\x00\x00\x03\x01\x01\x00\xc9\xfe\x92\xef\x00\x00\x00\x00IEND\xaeB`\x82"
)


def _slide_xml(title: str, body: str, hidden: bool = False) -> str:
    show_attr = ' show="0"' if hidden else ""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"{show_attr}>'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm/></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(title)}</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="B"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(body)}</a:t></a:r></a:p></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:sld>"
    )


def _notes_xml(text: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm/></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{escape(text)}</a:t></a:r></a:p></p:txBody></p:sp>'
        "</p:spTree></p:cSld></p:notes>"
    )


def build_reordered_pptx(path: Path, edit_visual_2: bool = False) -> None:
    """构造 4 页 PPTX：放映顺序=[slide1, slide3, slide2, slide4(hidden)]，Slide1 无备注，2/3/4 经 .rels 指向 notesSlide1..3。"""
    # 文件物理编号对应的内容（slide3 是视觉第2页，slide2 是视觉第3页）
    slides_data = {
        1: ("Cover Slide", "Project Overview", False, None),
        2: ("Visual Slide 3 (Preserved)", "Keep exact baseline text 0.45 mW", False, 2),
        3: ("Visual Slide 2 (Edited)" if edit_visual_2 else "Visual Slide 2 (Draft)", "Updated 0.45 mW" if edit_visual_2 else "Draft 45 mW", False, 1),
        4: ("Hidden Backup Slide", "Internal backup note", True, 3),
    }
    order = [1, 3, 2, 4]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        ov = [
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        ]
        for i in range(1, 5):
            ov.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
        for i in range(1, 4):
            ov.append(f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>' + "".join(ov) + "</Types>")
        zf.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
        sld_ids = "".join(f'<p:sldId id="{255 + pos}" r:id="rId{pos + 1}"/>' for pos in range(1, 5))
        zf.writestr("ppt/presentation.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            f'<p:sldIdLst>{sld_ids}</p:sldIdLst></p:presentation>')
        pres_rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
        for pos, snum in enumerate(order, start=1):
            pres_rels.append(f'<Relationship Id="rId{pos + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{snum}.xml"/>')
        zf.writestr("ppt/_rels/presentation.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(pres_rels) + "</Relationships>")
        zf.writestr("ppt/slideMasters/slideMaster1.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm/></p:grpSpPr></p:spTree></p:cSld></p:sldMaster>')
        for snum, (title, body, hidden, nidx) in slides_data.items():
            zf.writestr(f"ppt/slides/slide{snum}.xml", _slide_xml(title, body, hidden))
            if nidx is not None:
                zf.writestr(f"ppt/notesSlides/notesSlide{nidx}.xml", _notes_xml(f"Speaker note for slide{snum}"))
                zf.writestr(f"ppt/slides/_rels/slide{snum}.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{nidx}.xml"/></Relationships>')


def write_result(out_dir: Path, status: str, pdf_path: str | None, png_paths: list[str]) -> None:
    data = {
        "case_id": "repro-p0-001", "mode": "edit", "status": status,
        "deck": {"title": "Repro", "slide_count_actual": 4, "slides": []},
        "evidence_map": [], "change_records": [], "sources": ["paper.pdf"],
        "uncertainty": [], "limits": [],
        "rendering": {"pptx_path": "slides.pptx", "pdf_path": pdf_path, "png_paths": png_paths, "checked": status == "success"},
    }
    (out_dir / "result.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def setup_mock_bin(mock_bin: Path, pdf_src: Path) -> None:
    mock_bin.mkdir(parents=True, exist_ok=True)
    (mock_bin / "helper.py").write_text(
        "import shutil, sys\nfrom pathlib import Path\n"
        "cmd = sys.argv[1]\n"
        "if cmd == 'soffice':\n"
        "    outdir = Path(sys.argv[sys.argv.index('--outdir') + 1])\n"
        "    pptx = Path(sys.argv[-1])\n"
        f"    shutil.copy2(r'{pdf_src}', outdir / (pptx.stem + '.pdf'))\n"
        "elif cmd == 'pdftoppm':\n"
        "    prefix = Path(sys.argv[-1])\n"
        f"    png = {PNG_1X1!r}\n"
        "    for i in (1, 2, 3):\n"
        "        prefix.parent.joinpath(f'{prefix.name}-{i}.png').write_bytes(png)\n",
        encoding="utf-8",
    )
    py = sys.executable
    (mock_bin / "soffice.cmd").write_text(f'@echo off\n"{py}" "{mock_bin / "helper.py"}" soffice %*\n', encoding="utf-8")
    (mock_bin / "pdftoppm.cmd").write_text(f'@echo off\n"{py}" "{mock_bin / "helper.py"}" pdftoppm %*\n', encoding="utf-8")


def run_audit(tool: Path, in_dir: Path, out_dir: Path, work_dir: Path, extra_path: Path | None = None) -> tuple[int, str]:
    env = os.environ.copy()
    if extra_path:
        env["PATH"] = f"{extra_path}{os.pathsep}{env.get('PATH', '')}"
    proc = subprocess.run([sys.executable, str(tool), "audit", "--input", str(in_dir), "--output", str(out_dir), "--work", str(work_dir)],
                          capture_output=True, text=True, env=env, errors="replace")
    return proc.returncode, proc.stdout + proc.stderr


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--tool", required=True)
    args = ap.parse_args()
    tool = Path(args.tool).resolve()
    base = TESTS_DIR / "runs" / "round1_repro"
    if base.exists():
        shutil.rmtree(base)

    in_dir = base / "input"
    in_dir.mkdir(parents=True, exist_ok=True)
    (in_dir / "case.json").write_text(json.dumps({"case_id": "repro-p0-001", "mode": "edit", "max_slides": 5, "preserve_slides": [3], "starting_deck": "starting_deck.pptx"}), encoding="utf-8")
    build_pdf(in_dir / "paper.pdf", [["0.45 mW"], ["page 2"], ["page 3"]])
    build_reordered_pptx(in_dir / "starting_deck.pptx", edit_visual_2=False)

    # R1: 调换页序 + 隐藏页 + 封面无备注 .rels
    out_r1 = base / "r1_out"
    out_r1.mkdir(parents=True, exist_ok=True)
    build_reordered_pptx(out_r1 / "slides.pptx", edit_visual_2=True)
    write_result(out_r1, "partial", None, [])
    rc1, txt1 = run_audit(tool, in_dir, out_r1, base / "r1_work")
    print(f"=== R1 (reordered + hidden + .rels notes) rc={rc1} ===\n{txt1.strip()}")

    # R2: 模拟 Linux 渲染 + 隐藏页可见页数=3 + 预览文件对齐 FORMAT.md
    mock_bin = base / "mock_bin"
    setup_mock_bin(mock_bin, in_dir / "paper.pdf")
    out_r2 = base / "r2_out"
    out_r2.mkdir(parents=True, exist_ok=True)
    build_reordered_pptx(out_r2 / "slides.pptx", edit_visual_2=True)
    write_result(out_r2, "success", "preview/preview.pdf", ["preview/slide-01.png", "preview/slide-02.png", "preview/slide-03.png"])
    rc2, txt2 = run_audit(tool, in_dir, out_r2, base / "r2_work", mock_bin)
    prev_pdf = (out_r2 / "preview" / "preview.pdf").exists()
    prev_pngs = [(out_r2 / "preview" / f"slide-0{i}.png").exists() for i in (1, 2, 3)]
    print(f"=== R2 (render + hidden + FORMAT align) rc={rc2} preview.pdf={prev_pdf} slide-01..03={prev_pngs} ===\n{txt2.strip()}")

    # R2b: 假预览路径拦截
    out_r2b = base / "r2b_out"
    shutil.copytree(out_r2, out_r2b)
    write_result(out_r2b, "success", "preview/nonexistent.pdf", ["preview/slide-01.png"])
    rc2b, txt2b = run_audit(tool, in_dir, out_r2b, base / "r2b_work", mock_bin)
    print(f"=== R2b (missing declared preview path) rc={rc2b} ===\n{txt2b.strip()}")


if __name__ == "__main__":
    main()
