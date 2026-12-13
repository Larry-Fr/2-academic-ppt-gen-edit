#!/usr/bin/env python3
"""轻量学术 PPT 探底与渲染审计微工具（纯标准库核心 + 按需调用预装工具）。"""
from __future__ import annotations

import argparse, hashlib, json, posixpath, re, shutil, subprocess, sys, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CORE_KEYS = ("case_id", "mode", "status", "deck", "evidence_map", "rendering", "change_records", "sources", "uncertainty", "limits")
COMMON_FONTS = {"arial", "calibri", "cambria", "times new roman", "helvetica", "simsun", "simhei", "microsoft yahei", "noto sans", "noto serif", "dejavu sans", "liberation sans"}
NUM_UNIT_RE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?\s*(?:%|℃|°C|×|(?:ms|mW|mV|W|s|Hz|nm|KB|MB|GB|BLEU|F1|mA/cm2)\b)")
REF_RE = re.compile(r"(?:\b(?:Fig\.?|Figure|Table|Tab\.)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?|(?:图|表)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?)")


def _add_fonts(root: ET.Element, fonts: set[str]) -> None:
    for fn in root.findall(".//a:latin", NS) + root.findall(".//a:ea", NS):
        tf = fn.attrib.get("typeface", "")
        if tf and not tf.startswith("+"):
            fonts.add(tf)

def _norm_zip_target(base_dir: str, target: str) -> str:
    return posixpath.normpath(f"{base_dir}/{target}").lstrip("/")


def _ordered_slides(zf: zipfile.ZipFile, names: list[str]) -> list[str]:
    if "ppt/presentation.xml" in names and "ppt/_rels/presentation.xml.rels" in names:
        proot = ET.fromstring(zf.read("ppt/presentation.xml"))
        rroot = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
        rmap = {el.attrib.get("Id", ""): _norm_zip_target("ppt", el.attrib.get("Target", "")) for el in rroot}
        ordered = [rmap[s.attrib.get(f"{{{NS['r']}}}id", "")] for s in proot.findall(".//p:sldIdLst/p:sldId", NS) if s.attrib.get(f"{{{NS['r']}}}id", "") in rmap]
        ordered = [s for s in ordered if s in names]
        if ordered:
            return ordered
    return sorted([n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)], key=lambda s: int(re.search(r"(\d+)", s).group(1)))


def extract_contract_keys(case_data: dict) -> list[str]:
    for key in ("output_contract", "result_schema", "expected_output", "contract"):
        obj = case_data.get(key)
        if isinstance(obj, dict):
            fields = obj.get("fields")
            if isinstance(fields, list):
                return [f["name"] if isinstance(f, dict) and "name" in f else str(f) for f in fields]
            if isinstance(fields, dict):
                return list(fields.keys())
            if isinstance(obj.get("properties"), dict):
                req = obj.get("required")
                return [str(x) for x in req] if isinstance(req, list) and req else list(obj["properties"].keys())
            return [k for k in obj.keys() if k not in ("description", "version", "type")]
        if isinstance(obj, list):
            return [f["name"] if isinstance(f, dict) and "name" in f else str(f) for f in obj]
    return []


def inspect_pptx_ooxml(pptx_path: Path) -> dict:
    info = {"valid": False, "slide_count": 0, "visible_slide_count": 0, "layouts": [], "master_count": 0, "fonts": [], "slides": []}
    if not pptx_path.exists():
        return info
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = zf.namelist()
            slide_files = _ordered_slides(zf, names)
            layout_files = sorted([n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)])
            master_files = [n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n)]
            fonts: set[str] = set()
            for lf in layout_files:
                root = ET.fromstring(zf.read(lf))
                cs = root.find("p:cSld", NS)
                info["layouts"].append(cs.attrib.get("name", Path(lf).stem) if cs is not None else Path(lf).stem)
                _add_fonts(root, fonts)
            for mf in master_files:
                _add_fonts(ET.fromstring(zf.read(mf)), fonts)
            for idx, sf in enumerate(slide_files, start=1):
                root = ET.fromstring(zf.read(sf))
                hidden = root.attrib.get("show") == "0"
                paras = [p for p in ("".join(t.text or "" for t in p.findall(".//a:t", NS)).strip() for p in root.findall(".//a:p", NS)) if p]
                _add_fonts(root, fonts)
                rels_file = f"ppt/slides/_rels/{Path(sf).name}.rels"
                notes_file = ""
                if rels_file in names:
                    for rel in ET.fromstring(zf.read(rels_file)):
                        if "notesslide" in rel.attrib.get("Type", "").lower():
                            notes_file = _norm_zip_target("ppt/slides", rel.attrib.get("Target", ""))
                            break
                notes_text = ""
                if notes_file and notes_file in names:
                    nroot = ET.fromstring(zf.read(notes_file))
                    notes_text = " ".join("".join(t.text or "" for t in p.findall(".//a:t", NS)).strip() for p in nroot.findall(".//a:p", NS)).strip()
                joined = "\n".join(paras)
                norm = re.sub(r"\s+", " ", joined).strip()
                info["slides"].append({
                    "index": idx, "hidden": hidden, "title": paras[0] if paras else "", "para_count": len(paras),
                    "char_count": len(joined), "has_notes": bool(notes_text),
                    "text_sha256": hashlib.sha256(norm.encode("utf-8")).hexdigest()[:16],
                    "preview": joined[:220], "numbers": NUM_UNIT_RE.findall(joined),
                })
            vis_cnt = sum(1 for s in info["slides"] if not s["hidden"])
            info.update({"valid": len(slide_files) > 0, "slide_count": len(slide_files), "visible_slide_count": vis_cnt, "master_count": len(master_files), "fonts": sorted(fonts)})
    except Exception as exc:
        info["error"] = str(exc)
    return info


def extract_pdf_text(pdf_path: Path) -> tuple[str, int]:
    if shutil.which("pdftotext"):
        proc = subprocess.run(["pdftotext", "-layout", str(pdf_path), "-"], capture_output=True, text=True, errors="ignore")
        if proc.returncode == 0 and proc.stdout.strip():
            pages = max(1, proc.stdout.rstrip("\x0c\r\n ").count("\x0c") + 1)
            if shutil.which("pdfinfo"):
                m = re.search(r"^Pages:\s*(\d+)", subprocess.run(["pdfinfo", str(pdf_path)], capture_output=True, text=True, errors="ignore").stdout, re.M)
                if m:
                    pages = int(m.group(1))
            return proc.stdout, pages
    try:
        import pypdf
        r = pypdf.PdfReader(str(pdf_path))
        return "\n".join(p.extract_text() or "" for p in r.pages), len(r.pages)
    except Exception:
        pass
    try:
        import pdfplumber
        with pdfplumber.open(str(pdf_path)) as pdf:
            return "\n".join(p.extract_text() or "" for p in pdf.pages), len(pdf.pages)
    except Exception:
        pass
    raw = pdf_path.read_bytes().decode("latin1", errors="ignore")
    pages = max(1, len(re.findall(r"/Type\s*/Page\b", raw)))
    chunks = [m.group(1).replace(r"\(", "(").replace(r"\)", ")").replace(r"\\", "\\") for m in re.finditer(r"\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*Tj", raw)]
    for arr in re.finditer(r"\[(.*?)\]\s*TJ", raw, re.S):
        chunks.extend(m.group(1).replace(r"\(", "(").replace(r"\)", ")") for m in re.finditer(r"\(([^()\\]*(?:\\.[^()\\]*)*)\)", arr.group(1)))
    return "\n".join(chunks), pages


def check_missing_fonts(fonts: list[str]) -> list[str]:
    if not fonts: return []
    if shutil.which("fc-list"):
        avail = {ln.strip().lower() for ln in subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, errors="ignore").stdout.splitlines() if ln.strip()}
        return [f for f in fonts if not any(f.lower() in a for a in avail)]
    return [f for f in fonts if f.lower() not in COMMON_FONTS]


def _find_pptx(input_dir: Path, case_data: dict, keys: tuple[str, ...], kw: str) -> Path | None:
    for k in keys:
        val = case_data.get(k)
        if isinstance(val, str) and val.strip():
            cand = Path(val) if Path(val).is_absolute() else (input_dir / val)
            if cand.exists():
                return cand
    return next((p for p in sorted(input_dir.rglob("*.pptx")) if not any(part.startswith(".") for part in p.relative_to(input_dir).parts) and kw in p.name.lower()), None)


def gather_sources(input_dir: Path) -> tuple[str, list[dict]]:
    texts, items = [], []
    for p in sorted(input_dir.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(input_dir)
        if any(part.startswith(".") for part in rel.parts):
            continue
        ext = p.suffix.lower()
        if ext == ".pdf":
            txt, pages = extract_pdf_text(p)
        elif ext in (".txt", ".md") and p.name != "task.md":
            txt, pages = p.read_text(encoding="utf-8", errors="ignore"), 1
        else:
            continue
        texts.append(txt)
        item = {"file": rel.as_posix(), "pages": pages, "char_count": len(txt.strip()), "refs": sorted(set(REF_RE.findall(txt))), "numbers": sorted(set(NUM_UNIT_RE.findall(txt)))[:20]}
        if ext == ".pdf" and item["char_count"] < 50: item["scanned_or_empty"] = True
        items.append(item)
    return "\n".join(texts), items

def cmd_inspect(args: argparse.Namespace) -> int:
    in_dir, work_dir = Path(args.input), Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    case_path = in_dir / "case.json"
    case_data = json.loads(case_path.read_text(encoding="utf-8")) if case_path.exists() else {}
    start_path = _find_pptx(in_dir, case_data, ("starting_deck", "initial_deck", "draft_pptx", "source_deck"), "starting")
    tpl_path = _find_pptx(in_dir, case_data, ("template", "template_pptx", "master_template"), "template")
    _, src_items = gather_sources(in_dir)
    tpl_info = inspect_pptx_ooxml(tpl_path) if tpl_path else None
    start_info = inspect_pptx_ooxml(start_path) if start_path else None
    fonts = sorted(set((tpl_info["fonts"] if tpl_info else []) + (start_info["fonts"] if start_info else [])))
    report = {
        "case_id": case_data.get("case_id", ""), "mode": case_data.get("mode") or ("edit" if start_path else "generate"),
        "constraints": {k: case_data.get(k) for k in ("audience", "time_minutes", "max_slides", "preserve_slides", "edit_slides", "required_questions") if k in case_data},
        "required_contract_keys": extract_contract_keys(case_data), "sources": src_items,
        "template_info": tpl_info, "starting_deck_baseline": start_info, "missing_fonts": check_missing_fonts(fonts),
    }
    (work_dir / "inspect_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, out_dir, work_dir = Path(args.input), Path(args.output), Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    case_data = json.loads((in_dir / "case.json").read_text(encoding="utf-8")) if (in_dir / "case.json").exists() else {}
    errors, warns = [], []

    res_path, res = out_dir / "result.json", {}
    if not res_path.exists():
        errors.append("缺少 /app/output/result.json")
    else:
        try:
            res = json.loads(res_path.read_text(encoding="utf-8"))
        except Exception as exc:
            errors.append(f"result.json 非合法 JSON: {exc}")
    if res:
        if case_data.get("case_id") and res.get("case_id") != case_data["case_id"]:
            errors.append(f"case_id 不匹配: 期望 {case_data['case_id']}, 实际 {res.get('case_id')}")
        if res.get("status") not in ("success", "partial", "failed"):
            errors.append(f"非法 status: {res.get('status')}")
        errors.extend(f"result.json 缺少必填键: {k}" for k in list(CORE_KEYS) + extract_contract_keys(case_data) if k not in res)
    pptx_path = out_dir / "slides.pptx"
    if not pptx_path.exists():
        pptx_path = next(iter(sorted(out_dir.glob("*.pptx"))), pptx_path)
    ppt_info = inspect_pptx_ooxml(pptx_path)
    if not ppt_info["valid"]:
        errors.append(f"PPTX 无效或无法打开: {pptx_path.name}")
    if isinstance(case_data.get("max_slides"), int) and ppt_info["slide_count"] > case_data["max_slides"]:
        errors.append(f"页数超限: {ppt_info['slide_count']} > max_slides={case_data['max_slides']}")

    preview_dir = out_dir / "preview"
    preview_dir.mkdir(parents=True, exist_ok=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    pdf_pages, png_count, renderer_ok = 0, 0, False
    pdf_file_out, png_files_out = None, []
    if ppt_info["valid"] and soffice and pdftoppm:
        for old_png in preview_dir.glob("slide-*.png"):
            old_png.unlink(missing_ok=True)
        p1 = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(preview_dir), str(pptx_path)], capture_output=True, text=True)
        raw_pdf = preview_dir / f"{pptx_path.stem}.pdf"
        pdf_file = preview_dir / "preview.pdf"
        if p1.returncode == 0 and raw_pdf.exists():
            if raw_pdf != pdf_file:
                raw_pdf.replace(pdf_file)
            pdf_file_out = pdf_file.name
            p2 = subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_file), str(preview_dir / "slide")], capture_output=True, text=True)
            for pg in list(preview_dir.glob("slide-*.png")):
                m = re.match(r"^slide-(\d+)\.png$", pg.name)
                if m and len(m.group(1)) < 2:
                    pg.replace(preview_dir / f"slide-{int(m.group(1)):02d}.png")
            pngs = sorted(preview_dir.glob("slide-*.png"), key=lambda p: int(re.search(r"(\d+)", p.stem).group(1)))
            _, pdf_pages = extract_pdf_text(pdf_file)
            png_files_out = [p.name for p in pngs]
            png_count = len(pngs)
            renderer_ok = p2.returncode == 0 and png_count > 0
    vis_cnt = ppt_info.get("visible_slide_count", ppt_info["slide_count"])
    if res.get("status") == "success":
        if not renderer_ok or pdf_pages != vis_cnt or png_count != vis_cnt:
            errors.append(f"status=success 但缺少完整三方一致渲染预览 (visible_pptx={vis_cnt}, pdf={pdf_pages}, png={png_count})")
        rnd = res.get("rendering") if isinstance(res.get("rendering"), dict) else {}
        decl = ([rnd.get("pdf_path")] if rnd.get("pdf_path") else []) + (rnd.get("png_paths") or [])
        for dp in decl:
            rel_dp = dp[len("/app/output/"):] if isinstance(dp, str) and dp.startswith("/app/output/") else dp
            if isinstance(rel_dp, str) and not (Path(rel_dp) if Path(rel_dp).is_absolute() else (out_dir / rel_dp)).exists():
                errors.append(f"result.json 声明的预览文件不存在: {dp}")
    elif not renderer_ok:
        warns.append("当前环境缺少 LibreOffice/pdftoppm，未生成真实 PDF/PNG 预览（需诚实标 partial）")
    missing_f = check_missing_fonts(ppt_info["fonts"])
    if missing_f:
        warns.append(f"检测到系统可能缺失字体: {missing_f}（请确认渲染回退并在 uncertainty/rendering 中记录）")

    start_path = _find_pptx(in_dir, case_data, ("starting_deck", "initial_deck", "draft_pptx", "source_deck"), "starting")
    if start_path and case_data.get("preserve_slides"):
        base_slides = {s["index"]: s for s in inspect_pptx_ooxml(start_path)["slides"]}
        out_slides = {s["index"]: s for s in ppt_info["slides"]}
        for idx in case_data["preserve_slides"]:
            if idx not in out_slides or (idx in base_slides and out_slides[idx]["text_sha256"] != base_slides[idx]["text_sha256"]):
                errors.append(f"保留页 Slide {idx} 被修改或删除")

    src_text, _ = gather_sources(in_dir)
    for s in ppt_info["slides"]:
        if s["char_count"] > 900 or s["para_count"] > 10: warns.append(f"Slide {s['index']} 文本偏密 ({s['char_count']} chars, {s['para_count']} paras)，疑似排版溢出")
        if s["index"] > 1 and not s["has_notes"]: warns.append(f"Slide {s['index']} 缺少演讲备注")
        warns.extend(f"Slide {s['index']} 数值 '{num}' 未在源文本字面复现，请核对" for num in s["numbers"] if num not in src_text)

    report = {"errors": errors, "warnings": warns, "pptx": ppt_info, "render": {"renderer_ok": renderer_ok, "pdf_file": pdf_file_out, "png_files": png_files_out, "pdf_pages": pdf_pages, "png_count": png_count}}
    (work_dir / "audit_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("".join(f"[ERROR] {e}\n" for e in errors) + "".join(f"[WARN] {w}\n" for w in warns) + f"AUDIT RESULT: {len(errors)} errors, {len(warns)} warnings")
    return 1 if errors else 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT inspect & audit tool")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("inspect", "audit"):
        sp = sub.add_parser(name)
        sp.add_argument("--input", required=True); sp.add_argument("--work", required=True)
        if name == "audit": sp.add_argument("--output", required=True)
    args = ap.parse_args()
    return cmd_inspect(args) if args.cmd == "inspect" else cmd_audit(args)

if __name__ == "__main__":
    sys.exit(main())
