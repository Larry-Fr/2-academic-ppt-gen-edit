#!/usr/bin/env python3
"""轻量学术 PPT 探底与渲染审计微工具（纯标准库核心 + 按需调用预装工具）。"""
from __future__ import annotations

import tempfile, argparse, hashlib, json, posixpath, re, shutil, subprocess, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
CORE_KEYS = ("case_id", "mode", "status", "deck", "evidence_map", "rendering", "change_records", "sources", "uncertainty", "limits")

NUM_UNIT_RE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?\s*(?:%|℃|°C|×|(?:ms|mW|mV|W|s|Hz|nm|KB|MB|GB|BLEU|F1|mA/cm2)\b)")
REF_RE = re.compile(r"(?:\b(?:Fig\.?|Figure|Table|Tab\.)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?|(?:图|表)\s*[A-Za-z]?\d+(?:\.\d+)?[a-zA-Z]?)")

def _add_fonts(root, fonts):
    fonts.update(e.get("typeface") for tag in ("latin","ea") for e in root.findall(".//a:"+tag,NS) if e.get("typeface") and not e.get("typeface").startswith("+"))

def relations(zf, path):
    folder, _, name = path.rpartition("/")
    rels = folder+"/_rels/"+name+".rels"
    if rels not in zf.namelist(): return {}
    return {r.get("Id"):posixpath.normpath(posixpath.join(folder,r.get("Target"))).lstrip("/") for r in ET.fromstring(zf.read(rels)) if r.get("TargetMode")!="External"}

def ordered(zf,path,tag):
    rel = relations(zf,path)
    return [rel[e.get("{"+NS["r"]+"}id")] for e in ET.fromstring(zf.read(path)).findall(".//p:"+tag,NS)]

def contract(case):
    return next((case[k] for k in ("output_contract","result_schema","expected_output","contract") if isinstance(case.get(k),(list,dict))), None)

def extract_contract_keys(case_data):
    obj = contract(case_data)
    def required(o, seen=()):
        if isinstance(o, list):
            return [x["name"] if isinstance(x,dict) else x for x in o if isinstance(x,str) or isinstance(x,dict) and "name" in x and x.get("required") is not False]
        if not isinstance(o,dict) or id(o) in seen: return []
        if isinstance(o.get("fields"),(list,dict)): return required(o["fields"]) if isinstance(o["fields"],list) else list(o["fields"])
        if not set(o).intersection(("properties","required","allOf","oneOf","anyOf","$ref","additionalProperties","$schema","if")):
            return [k for k in o if k not in ("description","version","type")]
        keys = list(o["required"]) if isinstance(o.get("required"),list) else []
        target = obj
        for part in o.get("$ref","").split("/")[1:]:
            target = target.get(part) if isinstance(target,dict) else None
        for child in list(o.get("allOf",[])) + ([target] if o.get("$ref","").startswith("#/") else []):
            keys.extend(required(child,seen+(id(o),)))
        return keys
    return list(dict.fromkeys(required(obj)))

def inspect_pptx_ooxml(pptx_path: Path) -> dict:
    info = {"valid": False, "slide_count": 0, "visible_slide_count": 0, "layouts": [], "master_count": 0, "fonts": [], "slides": []}
    if not pptx_path.is_file(): return info
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = set(zf.namelist())
            doc = "ppt/presentation.xml"
            slide_files = ordered(zf,doc,"sldId")
            master_files = ordered(zf,doc,"sldMasterId") if doc in names else []
            fonts, info["layout_index"] = set(), []
            for m,mf in enumerate(master_files):
                _add_fonts(ET.fromstring(zf.read(mf)),fonts)
                for l,lf in enumerate(ordered(zf,mf,"sldLayoutId")):
                    root = ET.fromstring(zf.read(lf))
                    _add_fonts(root,fonts)
                    name = root.find("p:cSld",NS).get("name",Path(lf).stem)
                    info["layouts"].append(name)
                    slots = [dict(idx=int(ph.get("idx",0)),type=ph.get("type","obj")) for ph in root.findall(".//p:ph",NS)]
                    info["layout_index"].append(dict(master=m,layout=l,name=name,placeholders=slots))
            for idx, sf in enumerate(slide_files, start=1):
                root = ET.fromstring(zf.read(sf))
                hidden = root.get("show") in ("0","false")
                paras = [p for p in ("".join(t.text or "" for t in p.findall(".//a:t", NS)).strip() for p in root.findall(".//a:p", NS)) if p]
                _add_fonts(root, fonts)
                rel = relations(zf,sf)
                notes_file = next((v for v in rel.values() if "/notesSlides/" in v),"")
                pics = [hashlib.sha256(zf.read(rel[r])).hexdigest() for e in root.findall(".//a:blip",NS) if (r:=e.get("{"+NS["r"]+"}embed")) in rel]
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
                    "protected": hashlib.sha256(repr((norm,notes_text,hidden,pics)).encode()).hexdigest()[:16],
                    "tables": len(root.findall(".//a:tbl",NS)), "images":len(pics), "notes":notes_text[:150], "preview": joined[:220], "numbers": NUM_UNIT_RE.findall(joined),
                })
            vis_cnt = sum(1 for s in info["slides"] if not s["hidden"])
            info.update({"valid": len(slide_files) > 0, "slide_count": len(slide_files), "visible_slide_count": vis_cnt, "master_count": len(master_files), "fonts": sorted(fonts)})
    except Exception as exc:
        info["error"] = str(exc)
    return info

def extract_pdf_text(pdf_path: Path) -> tuple[str, int]:
    if shutil.which("pdftotext"):
        proc = subprocess.run(["pdftotext", "-layout", str(pdf_path), "-"], capture_output=True, text=True, encoding="utf8", errors="ignore", timeout=60)
        if proc.returncode == 0 and proc.stdout.strip():
            return proc.stdout, proc.stdout.count("\x0c") + bool(proc.stdout.split("\x0c")[-1].strip())
    try:
        import pypdf
        r = pypdf.PdfReader(str(pdf_path))
        return "\f".join(p.extract_text() or "" for p in r.pages), len(r.pages)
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
        avail = {ln.strip().lower() for ln in subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, encoding="utf8", errors="ignore", timeout=60).stdout.splitlines() if ln.strip()}
        return [f for f in fonts if not any(f.lower() in a for a in avail)]
    return None  # unknown without fontconfig

def _find_pptx(input_dir: Path, case_data: dict, keys: tuple[str, ...], kw: str) -> Path | None:
    for val in map(case_data.get,keys):
        if isinstance(val,str) and val.strip() and (input_dir / val).is_file(): return input_dir / val
    return next((p for p in sorted(input_dir.rglob("*.pptx")) if not any(part.startswith(".") for part in p.relative_to(input_dir).parts) and kw in p.name.lower()), None)

def source_pdf(path, work):
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    cache = work / f".source-v1-{digest}.json"
    try:
        text, pages = json.loads(cache.read_text(encoding="utf8"))
        if isinstance(text,str) and isinstance(pages,int) and pages>0: return text, pages, cache.name
    except (OSError, ValueError, TypeError):
        pass
    text, pages = extract_pdf_text(path)
    if not text.strip(): return text, pages, None
    try:
        cache.write_text(json.dumps([text,pages],ensure_ascii=False),encoding="utf8")
        return text, pages, cache.name
    except OSError:
        return text, pages, None

def gather_sources(input_dir, work, inspect=False):
    tokens, items = set(), []
    for p in sorted(input_dir.rglob("*")):
        rel, ext = p.relative_to(input_dir), p.suffix.lower()
        if p.name=="task.md" or ext not in (".pdf",".txt",".md") or not p.is_file() or any(x.startswith(".") for x in rel.parts): continue
        txt, pages, cache = source_pdf(p,work) if ext==".pdf" else (p.read_text(encoding="utf8",errors="ignore"),1,None)
        nums = set(NUM_UNIT_RE.findall(txt))
        if not inspect:
            tokens.update("".join(n.split()) for n in nums)
            continue
        item = dict(file=rel.as_posix(),pages=pages,char_count=len(txt.strip()),refs=sorted(set(REF_RE.findall(txt))),numbers=sorted(nums)[:20])
        if cache: item["text_cache"] = cache
        if ext==".pdf" and item["char_count"] < 50: item["scanned_or_empty"] = True
        items.append(item)
    return items if inspect else tokens

def read_case(folder):
    path = folder / "case.json"
    return json.loads(path.read_text(encoding="utf-8-sig")) if path.exists() else {}

def cmd_inspect(args: argparse.Namespace) -> int:
    in_dir, work_dir = Path(args.input), Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    case_data = read_case(in_dir)
    start_path = _find_pptx(in_dir, case_data, ("starting_deck", "initial_deck", "draft_pptx", "source_deck"), "starting")
    tpl_path = _find_pptx(in_dir, case_data, ("template", "template_pptx", "master_template"), "template")
    src_items = gather_sources(in_dir,work_dir,inspect=True)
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
    print(json.dumps({k:v for k,v in report.items() if k not in ("template_info","starting_deck_baseline","sources")},ensure_ascii=False), "See inspect_report.json for sources, layouts and slides")
    return 0

def cmd_audit(args: argparse.Namespace) -> int:
    in_dir, out_dir, work_dir = Path(args.input), Path(args.output), Path(args.work)
    work_dir.mkdir(parents=True, exist_ok=True)
    case_data = read_case(in_dir)
    errors, warns = [], []

    res_path, res = out_dir / "result.json", {}
    try:
        res = json.loads(res_path.read_text(encoding="utf-8-sig"))
    except (OSError,ValueError) as exc:
        errors.append(f"无法读取 result.json: {exc}")
    custom = bool(contract(case_data))
    if not isinstance(res,dict): res = {}
    if not res or case_data.get("case_id") and res.get("case_id") != case_data["case_id"]: errors.append("case_id missing or mismatched")
    if not custom and res.get("status") not in ("success","partial","failed"): errors.append("invalid status")
    keys = extract_contract_keys(case_data) if custom else CORE_KEYS
    errors.extend(f"result.json 缺少必填键: {k}" for k in keys if k not in res)
    name = next((case_data[k] for k in ("output_filename","output_pptx","pptx_path","output_file") if str(case_data.get(k)).lower().endswith(".pptx")),None)
    pptx_path = out_dir / (name or "slides.pptx").removeprefix("/app/output/")
    if not name and not pptx_path.exists() and len(list(out_dir.glob("*.pptx"))) == 1: pptx_path = next(out_dir.glob("*.pptx"))
    if not pptx_path.resolve().is_relative_to(out_dir.resolve()): return 1
    ppt_info = inspect_pptx_ooxml(pptx_path)
    if not ppt_info["valid"]: errors.append(f"PPTX 无效或无法打开: {pptx_path.name}")
    if str(case_data.get("max_slides")).isdigit() and ppt_info["slide_count"] > int(case_data["max_slides"]):
        errors.append(f"页数超限: {ppt_info['slide_count']} > max_slides={case_data['max_slides']}")

    dest = out_dir / "preview"
    def archive_previews():
        previous = [f for f in dest.glob("*") if f.is_file() and re.fullmatch(r"preview\.pdf|slide-\d+\.png",f.name)]
        if previous:
            backup = Path(tempfile.mkdtemp(dir=work_dir,prefix="previous-"))
            for f in previous: shutil.move(f,backup/f.name)
    vis_cnt = ppt_info["visible_slide_count"]
    soffice, ppm = shutil.which("soffice") or shutil.which("libreoffice"), shutil.which("pdftoppm")
    renderer_ok, pdf_pages, png_count, pdf_file_out, png_files_out = False, 0, 0, None, []
    if dest.is_symlink(): return 1
    if ppt_info["valid"] and soffice and ppm:
        with tempfile.TemporaryDirectory(dir=work_dir) as temp:
            folder = Path(temp).resolve()
            pdf = folder / (pptx_path.stem+".pdf")
            def run(cmd):
                subprocess.run(cmd, capture_output=True, check=True, timeout=90)
            try:
                run([soffice,"-env:UserInstallation="+(folder/"profile").as_uri(),"--headless","--convert-to","pdf","--outdir",str(folder),str(pptx_path)])
                run([ppm,"-png","-r","150",str(pdf),str(folder/"slide")])
                text, pdf_pages = extract_pdf_text(pdf)
                imgs = sorted(folder.glob("slide-*.png"),key=lambda f:int(f.stem.split("-")[-1]))
                png_count = len(imgs)
                if not vis_cnt or vis_cnt != png_count or pdf_pages != vis_cnt: raise ValueError("preview page count mismatch")
                for i,img in enumerate(imgs,1):
                    data = img.read_bytes()
                    if int(img.stem[6:]) != i or not data.startswith(b"\x89PNG\r\n\x1a\n") or not data.endswith(b"IEND\xaeB\x60\x82"): raise ValueError("bad PNG")
                    try:
                        from PIL import Image
                        with Image.open(img) as im: im.load()
                    except ImportError: pass
                dest.mkdir(exist_ok=True)
                archive_previews()
                shutil.copyfile(pdf,dest/"preview.pdf")
                for i,img in enumerate(imgs,1): shutil.copyfile(img,dest/f"slide-{i:02}.png")
                renderer_ok, pdf_file_out, png_files_out = True, "preview.pdf", [f"slide-{i:02}.png" for i in range(1,vis_cnt+1)]
                for slide in ppt_info["slides"]:
                    if not slide["hidden"] and "".join(slide["title"].split()) not in "".join(text.split()): warns.append(f"Slide {slide['index']} PDF title unconfirmed")
            except (OSError,ValueError,subprocess.SubprocessError) as exc: warns.append(f"render failed: {exc}")
    else: warns.append("No current preview: check deck, LibreOffice and pdftoppm")
    if not renderer_ok and args.sync_rendering: archive_previews()
    measured = dict(pptx_path=pptx_path.relative_to(out_dir).as_posix(),checked=renderer_ok,page_counts=dict(pptx=vis_cnt,pdf=pdf_pages,png=png_count),
                    pdf_path="preview/preview.pdf" if renderer_ok else None,png_paths=["preview/"+n for n in png_files_out])
    if args.sync_rendering and not custom and not errors:
        if not isinstance(res.get("rendering"),dict): errors.append("rendering must be an object")
        else:
            res["rendering"].update(measured)
            with tempfile.NamedTemporaryFile(mode="w",encoding="utf8",dir=out_dir,delete=False) as tmp: json.dump(res,tmp,ensure_ascii=False,indent=2)
            Path(tmp.name).replace(res_path)
    if res.get("status") == "success":
        if not renderer_ok: errors.append("success requires current complete previews")
        rnd = res.get("rendering")
        if renderer_ok and (not custom or isinstance(rnd,dict) and rnd.get("checked") is True):
            for k in ("pdf_path","png_paths"):
                if custom and k not in rnd: continue
                paths = rnd.get(k) if isinstance(rnd,dict) else None
                values = paths if k=="png_paths" else [paths]
                expected = measured[k] if k=="png_paths" else [measured[k]]
                if not isinstance(values,list) or [str(v).removeprefix("/app/output/") for v in values] != expected: errors.append(f"invalid rendering.{k}")
    missing_f = check_missing_fonts(ppt_info["fonts"])
    if missing_f: warns.append(f"检测到系统可能缺失字体: {missing_f}（请确认渲染回退并在 uncertainty/rendering 中记录）")

    start_path = _find_pptx(in_dir, case_data, ("starting_deck", "initial_deck", "draft_pptx", "source_deck"), "starting")
    if case_data.get("preserve_slides") and not start_path: errors.append("missing starting deck for preservation")
    if start_path and case_data.get("preserve_slides"):
        base_slides = {s["index"]: s for s in inspect_pptx_ooxml(start_path)["slides"]}
        out_slides = {s["index"]: s for s in ppt_info["slides"]}
        for idx in case_data["preserve_slides"]:
            if idx not in out_slides or idx not in base_slides or out_slides[idx]["protected"] != base_slides[idx]["protected"]:
                errors.append(f"保留页 Slide {idx} 被修改或删除")

    tokens = gather_sources(in_dir,work_dir)
    for s in ppt_info["slides"]:
        if s["char_count"] > 900 or s["para_count"] > 10 and not s.get("tables"): warns.append(f"Slide {s['index']} 文本偏密 ({s['char_count']} chars, {s['para_count']} paras)，疑似排版溢出")
        if s["index"] > 1 and not s["has_notes"]: warns.append(f"Slide {s['index']} 缺少演讲备注")
        warns.extend(f"Slide {s['index']} 数值 '{num}' 未在源文本字面复现，请核对" for num in dict.fromkeys(s["numbers"]) if "".join(num.split()) not in tokens)

    report = {"errors": errors, "warnings": warns, "pptx": ppt_info, "render": {**measured, "renderer_ok": renderer_ok, "pdf_file": pdf_file_out, "png_files": png_files_out, "pdf_pages": pdf_pages, "png_count": png_count}}
    (work_dir / "audit_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print("".join(f"[ERROR] {e}\n" for e in errors) + "".join(f"[WARN] {w}\n" for w in list(dict.fromkeys(warns))[:6]) + f"AUDIT RESULT: {len(errors)} errors, {len(warns)} warnings")
    return 1 if errors else 0

def main() -> int:
    ap = argparse.ArgumentParser(description="Academic PPT inspect & audit tool")
    sub = ap.add_subparsers(dest="cmd", required=True)
    for name in ("inspect", "audit"):
        sp = sub.add_parser(name)
        sp.add_argument("--input", required=True); sp.add_argument("--work", required=True)
        if name == "audit":
            sp.add_argument("--output", required=True)
            sp.add_argument("--sync-rendering",action="store_true")
    args = ap.parse_args()
    return cmd_inspect(args) if args.cmd == "inspect" else cmd_audit(args)

if __name__ == "__main__": raise SystemExit(main())
