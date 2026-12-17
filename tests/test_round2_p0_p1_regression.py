#!/usr/bin/env python3
"""复现并验证 [P0-4]（JSON Schema output_contract）与 [P1-1]（数值/中文图表正则 + 扫描件 char_count）。"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

TESTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS_DIR))
from build_fixtures import build_pdf, build_pptx  # noqa: E402


def run_cmd(tool: Path, args: list[str]) -> tuple[int, str]:
    proc = subprocess.run([sys.executable, str(tool), *args], capture_output=True, text=True, errors="replace")
    return proc.returncode, proc.stdout + proc.stderr


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--tool", required=True)
    args = ap.parse_args()
    tool = Path(args.tool).resolve()

    base = TESTS_DIR / "runs" / "round2_repro"
    if base.exists():
        shutil.rmtree(base)
    in_dir, out_dir, work_dir = base / "input", base / "output", base / "work"
    in_dir.mkdir(parents=True)
    out_dir.mkdir(parents=True)
    work_dir.mkdir(parents=True)

    # 1. JSON Schema output_contract + 含 %/℃/BLEU/F1/中文数字/图表的合成 PDF 与 PPTX
    (in_dir / "case.json").write_text(json.dumps({
        "case_id": "repro-r2-001",
        "max_slides": 4,
        "output_contract": {
            "type": "object",
            "required": ["executive_summary", "key_metrics"],
            "properties": {
                "executive_summary": {"type": "string"},
                "key_metrics": {"type": "array"},
                "optional_notes": {"type": "string"},
            },
        },
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    # 源文本：含真实指标（注意 .txt 含 UTF-8 中文图/表与 ℃；.pdf 含 0 字符扫描件测试）
    (in_dir / "notes.txt").write_text(
        "实验结果如 图 1 与 表 2 所示：准确率 94.6%，在 120℃ 下能耗降低 18.5ms，翻译指标 28.4 BLEU，F1 为 91.3 F1。\n",
        encoding="utf-8",
    )
    build_pdf(in_dir / "scanned.pdf", [[]])  # 0 字符空白扫描件模拟

    build_pptx(
        out_dir / "slides.pptx",
        [
            {"title": "Cover", "body": ["Overview"], "notes": "Cover", "layout_idx": 1},
            {"title": "Results", "body": ["耗时18.5ms，准确率94.6%，温度120℃，28.4 BLEU，91.3 F1，捏造88.8%"], "notes": "Slide 2", "layout_idx": 2},
        ],
        font="Arial",
        footer="Test Footer",
        layout_names=["Title Slide", "Title and Content"],
    )
    (out_dir / "result.json").write_text(json.dumps({
        "case_id": "repro-r2-001", "mode": "generate", "status": "partial",
        "deck": {"title": "Test", "slide_count_actual": 2, "slides": []},
        "evidence_map": [], "rendering": {"checked": False}, "change_records": [],
        "sources": ["notes.txt", "scanned.pdf"], "uncertainty": [], "limits": [],
        "executive_summary": "Summary", "key_metrics": ["94.6%"],
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    rc_i, out_i = run_cmd(tool, ["inspect", "--input", str(in_dir), "--work", str(work_dir)])
    rc_a, out_a = run_cmd(tool, ["audit", "--input", str(in_dir), "--output", str(out_dir), "--work", str(work_dir)])

    insp = json.loads((work_dir / "inspect_report.json").read_text(encoding="utf-8"))
    aud = json.loads((work_dir / "audit_report.json").read_text(encoding="utf-8"))
    notes_src = next(s for s in insp["sources"] if s["file"] == "notes.txt")
    scan_src = next(s for s in insp["sources"] if s["file"] == "scanned.pdf")
    slide2_nums = aud["pptx"]["slides"][1]["numbers"]

    print(f"inspect rc={rc_i} required_keys={insp['required_contract_keys']}")
    print(f"notes refs={notes_src['refs']} nums={notes_src['numbers']}")
    print(f"scanned keys={sorted(scan_src.keys())} char_count={scan_src.get('char_count')} scanned_or_empty={scan_src.get('scanned_or_empty')}")
    print(f"audit rc={rc_a} slide2_nums={slide2_nums}")
    print(f"audit errors={aud['errors']}")
    print(f"audit warnings={aud['warnings']}")

    # 严格断言（供 ws verify 作为验收门禁）
    ok = (
        rc_a == 0
        and insp["required_contract_keys"] == ["executive_summary", "key_metrics"]
        and "图 1" in notes_src["refs"] and "表 2" in notes_src["refs"]
        and "94.6%" in slide2_nums and "18.5ms" in slide2_nums and "120℃" in slide2_nums
        and "5ms" not in slide2_nums
        and any("88.8%" in w for w in aud["warnings"])
        and scan_src.get("char_count") == 0 and scan_src.get("scanned_or_empty") is True
    )
    print(f"ROUND2_ASSERT_PASS={ok}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
