"""Optional PDF lookup. Import beside ppt_tool. Page numbers are one-based PDF positions."""
import re
import subprocess
from pathlib import Path

from ppt_tool import source_pdf

TABLE = r"(?:Table|Tab\.?|表)"
FIGURE = r"(?:Figure|Fig\.?|图)"
NUMBER = r"[A-Za-z]?\d+(?:\.\d+)?[A-Za-z]?"


def _grid(page, tag, raw):
    """Read ruled tables beside this caption. Leave uncertain cells for manual review."""
    mid = (tag["top"] + tag["bottom"]) / 2
    edges = [e for e in page.edges if e["height"] < 2 and e["width"] > 65]
    near = [e for e in edges if -70 < tag["x0"] - e["x0"] < e["width"]
            and -24 < e["top"] - tag["top"] < 40]
    if not near:
        return
    anchor = min(near, key=lambda e: abs(e["top"] - tag["top"]))
    left, right = anchor["x0"], anchor["x1"]
    rails = sorted({e["top"] for e in edges if abs(e["x0"] - left) < 1
                    and abs(e["x1"] - right) < 1 and
                    (e["top"] < mid) == (anchor["top"] < mid)})
    if len(rails) < 3:
        return
    words = [w for w in page.extract_words(x_tolerance=1, y_tolerance=2)
             if left <= w["x0"] and w["x1"] <= right and rails[0] < (w["top"]+w["bottom"])/2 < rails[-1]]
    # Column gaps must remain clear across the entire table, including sparse rows.
    ends = []
    for w in sorted(words, key=lambda w: w["x0"]):
        if not ends or w["x0"] - ends[-1] > 5:
            ends.append(w["x1"])
        else:
            ends[-1] = max(ends[-1], w["x1"])
    lines = []
    for w in sorted(words, key=lambda w: w["top"]):
        if not lines or w["top"] - lines[-1][0]["top"] > 3:
            lines.append([])
        lines[-1].append(w)
    if len(ends) < 2 or len(lines) < 2:
        return
    divider = next((y for y in rails if y > rails[0] + 3), None)
    if not divider or sum((line[0]["top"]+line[0]["bottom"])/2 < divider for line in lines) != 1:
        return
    cells = []
    for line in lines:
        row = [""] * len(ends)
        for word in sorted(line, key=lambda w: w["x0"]):
            col = next(i for i, x in enumerate(ends) if word["x1"] <= x)
            row[col] = (row[col] + " " + word["text"]).strip()
        if any("(cid:" in v for v in row):
            # Use the independent text layer only when the entire nonblank row agrees.
            trial = [re.sub(r"\(cid:\d+\)", "✓", v) for v in row]
            literal = " " + " ".join(filter(None, trial)) + " "
            if not any(literal in " " + " ".join(s.split()) + " " for s in raw.splitlines()):
                return
            row = trial
        if (sum(map(bool, row)) < 2 or cells and row == cells[0] or
                re.match(fr"{TABLE}\s*{NUMBER}[.:：。]", " ".join(row).strip(), re.I)):
            return
        cells.append(row)
    if not any(re.search(r"\d", v) for row in cells[1:] for v in row):
        return
    return dict(header=cells[0], rows=cells[1:], bbox=[left, rails[0], right, rails[-1]])


def lookup(pdf, ref, *, work, page=None):
    """Return source, ref, status and candidates. Only unique ruled tables expose usable rows."""
    path, folder = Path(pdf), Path(work)
    out = dict(source=str(path), ref=ref, status="unavailable", candidates=[])
    key = re.fullmatch(fr"({TABLE}|{FIGURE})\s*({NUMBER})", ref.strip(), re.I)
    if not key or page is not None and (type(page) is not int or page < 1):
        return dict(out, reason="invalid reference or PDF page")
    table = bool(re.fullmatch(TABLE, key[1], re.I))
    pattern = fr"(?<![A-Za-z]){TABLE if table else FIGURE}\s*{re.escape(key[2])}(?![A-Za-z0-9]|\.\d)"
    marker = re.compile(pattern, re.I)
    try:
        folder.mkdir(parents=True, exist_ok=True)
        text, count, _ = source_pdf(path, folder)
    except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as exc:
        return dict(out, reason=type(exc).__name__)
    pages = text.split("\f")
    if not text.strip() or len(pages) < count or page and page > count:
        return dict(out, reason="no reliable text or PDF page")
    refs, captions, grids = [], [], []
    for n, raw in enumerate(pages[:count], 1):
        if page and n != page:
            continue
        lines = raw.splitlines()
        for i, line in enumerate(lines):
            for hit in marker.finditer(line):
                item = dict(page=n, caption=line[hit.start():].strip()[:220],
                            context="\n".join(lines[max(0, i-10):i+12])[:2000])
                refs.append(item)
                start = line[:hit.start()]
                if (not start.strip() or start.endswith("  ")) and re.match(r"\s*[.:：。]", line[hit.end():]):
                    captions.append(item)
    if not refs:
        return dict(out, reason="reference not located in text")
    if table:
        try:
            import pdfplumber
            with pdfplumber.open(path) as doc:
                for n in sorted({it["page"] for it in captions}):
                    p = doc.pages[n-1]
                    items = [it for it in captions if it["page"] == n]
                    for tag in p.search(pattern + r"\s*[.:：。]", case=False, x_tolerance=1):
                        data = _grid(p, tag, pages[n-1])
                        if not data:
                            continue
                        title = " ".join(w["text"] for w in p.extract_words(x_tolerance=1)
                                         if abs(w["top"] - tag["top"]) < 3 and w["x0"] >= tag["x0"]-1)
                        compact = lambda s: re.sub(r"\s+", "", s).casefold()
                        matched = [it for it in items if compact(it["caption"])[:14] == compact(title)[:14]]
                        if len(matched) == 1:
                            grids.append(dict(matched[0], **data))
        except Exception as exc:
            return dict(out, status="review", candidates=captions or refs, reason=type(exc).__name__)
    if len(grids) == 1 and len({i["page"] for i in captions}) == 1:
        return dict(out, status="located", candidates=grids)
    if not table and len(captions) == 1:
        return dict(out, status="located", candidates=captions)
    return dict(out, status="review", candidates=captions or refs,
                reason="check the original page for ambiguous references, symbols or geometry")
