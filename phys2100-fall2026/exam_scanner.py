#!/usr/bin/env python3
"""PHYS2100: make and grade answer sheets for exams made of problem sets.

Each row on the sheet is one entry: problem (1-10), question (1-5) and answer
(A-E). A student may submit several sheets, one per test ID. Rows are counted in
order across all of a student's sheets, and counting stops at the exam total.
Everything runs on this computer.

SETUP (once):
    pip install opencv-python numpy pymupdf reportlab openpyxl

1. MAKE A SHEET
    python exam_scanner.py make --total 40 --tests 10
   --total is the number of questions on each exam (up to 50).
   Creates answer_sheet.pdf, layout.json and answer_key.csv.
   answer_sheet.pdf has one page per test, with the test ID already filled in.
   Insert each page behind the cover of the matching exam. To use your own test
   IDs, change them in answer_key.csv and run "make" again.
   Add --blank-test-id for one sheet where students fill in the test ID.
   Scan only the bubble side.
   Print at 100% ("actual size"), not "fit to page".

2. FILL IN answer_key.csv
   One line per test ID. Column P3Q2 is problem 3, question 2. Leave a column
   empty if that question does not exist. "A|C" accepts either answer.
   Every test must have exactly the total number of questions.

3. SCAN, keeping each student's sheets in the order they were used, then
    python exam_scanner.py grade scans.pdf
   Accepts PDFs, images or a folder (files are read in name order).
   Creates a "graded" folder with:
     results.xlsx  scores, every row that was read, and question statistics
     review.xlsx   everything the program was not sure about
     marked/       a picture of each sheet showing what was read

4. REVIEW
   Fill in "Your decision" in review.xlsx, save, close it, and run the same
   grade command again. Decisions for a row:
     3-2C    problem 3, question 2, answer C
     WRONG   the row counts toward the limit but earns nothing
     BLANK   the row was not used and does not count
   For ID or TEST, type the full number.

Unclear rows count toward the limit and earn 0 until you decide, and the student
is marked "NEEDS REVIEW". Always hand-check a sample before using scores.
"""
import argparse
import csv
import json
import re
import sys
from pathlib import Path

import cv2
import numpy as np

W, H = 612.0, 792.0          # US Letter, in points
MARK = 20.0                  # corner square size
INSET = 28.0                 # page edge to square
R = 5.3                      # bubble radius
DPI = 200
S = DPI / 72.0
CORNERS = [(INSET + MARK / 2, INSET + MARK / 2),
           (W - INSET - MARK / 2, INSET + MARK / 2),
           (W - INSET - MARK / 2, H - INSET - MARK / 2),
           (INSET + MARK / 2, H - INSET - MARK / 2)]
ORIENT = (INSET + MARK + 16, INSET + MARK / 2, 10.0)   # extra square, top left

# Darkness of a bubble: 0 = empty, 1 = solid black.
FILLED = 0.30    # at least this dark: a mark
EMPTY = 0.10     # below this: empty. In between: doubtful
TRACE = 0.05     # an "empty" bubble with a trace this dark gets checked
ALIGNED = 0.08   # below this the page did not line up and is rejected
GAP = 0.25       # an answer must beat the runner-up by this much


def build_layout(a):
    for name, v, lo, hi in (("problems", a.problems, 2, 10), ("questions", a.questions, 2, 5),
                            ("choices", a.choices, 2, 5), ("id-digits", a.id_digits, 1, 10),
                            ("test-digits", a.test_digits, 1, 3), ("total", a.total, 2, 50)):
        if not lo <= v <= hi:
            sys.exit(f"--{name} must be from {lo} to {hi}.")
    if a.total > a.problems * a.questions:
        sys.exit("--total is more than problems x questions.")
    lay = dict(problems=a.problems, questions=a.questions, choices=a.choices,
               id_digits=a.id_digits, test_digits=a.test_digits, total=a.total, rows=[])
    grid = lambda x, n: [[[x + d * 16, 88.0 + v * 11.3] for v in range(10)] for d in range(n)]
    lay["id"] = grid(62.0, a.id_digits)
    lay["test"] = grid(62.0 + a.id_digits * 16 + 24, a.test_digits)
    half = (a.total + 1) // 2
    step = min(24.0, 500.0 / half)
    for n in range(a.total):
        col, row = divmod(n, half)
        x, y = 58.0 + col * 272, 236.0 + row * step
        lay["rows"].append({"p": [[x + k * 11.6, y] for k in range(a.problems)],
                            "q": [[x + 122 + k * 11.6, y] for k in range(a.questions)],
                            "a": [[x + 185 + k * 11.6, y] for k in range(a.choices)]})
    return lay


def names(lay):
    return [f"P{p}Q{q}" for p in range(1, lay["problems"] + 1)
            for q in range(1, lay["questions"] + 1)]


def cmd_make(a):
    from reportlab.pdfgen import canvas
    lay = build_layout(a)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(out / "answer_sheet.pdf"), pagesize=(W, H))
    c.setTitle("Answer sheet")
    key = out / "answer_key.csv"
    ids = [str(t).zfill(a.test_digits) for t in range(1, a.tests + 1)]
    if key.exists():
        with open(key, newline="", encoding="utf-8-sig") as f:
            ids = [t.zfill(a.test_digits) for t in
                   ((x.get("test_id") or "").strip() for x in csv.DictReader(f)) if t]
    if not ids or len(set(ids)) < len(ids) or any(
            not t.isdigit() or len(t) != a.test_digits for t in ids):
        sys.exit(f"Test IDs must be different numbers of up to {a.test_digits} digits.")
    tests, ids = ids, ([""] if a.blank_test_id else ids)

    def text(x, y, s, size=8.5, font="Helvetica", grey=0.0, align="l"):
        c.setFont(font, size)
        c.setFillGray(grey)
        {"l": c.drawString, "c": c.drawCentredString, "r": c.drawRightString}[align](x, H - y, s)

    def bubble(p, s):
        c.setStrokeGray(0.45)
        c.setLineWidth(0.6)
        c.circle(p[0], H - p[1], R, stroke=1, fill=0)
        text(p[0], p[1] + 2.0, s, 5.6, grey=0.55, align="c")

    for tid in ids:
        c.setFillGray(0)
        for x, y in CORNERS:
            c.rect(x - MARK / 2, H - y - MARK / 2, MARK, MARK, stroke=0, fill=1)
        ox, oy, os_ = ORIENT
        text(W / 2, 43, a.title, 13, "Helvetica-Bold", align="c")
        c.setFillGray(0)
        c.rect(ox - os_ / 2, H - oy - os_ / 2, os_, os_, stroke=0, fill=1)

        for label, cols in (("Student ID", lay["id"]), ("Test ID", lay["test"])):
            text(cols[0][0][0] - 7, 60, label, 9, "Helvetica-Bold")
            for col in cols:
                c.setStrokeGray(0.3)
                c.setLineWidth(0.7)
                c.rect(col[0][0] - 7, H - 79, 14, 15, stroke=1, fill=0)
                for v, p in enumerate(col):
                    if tid and cols is lay["test"]:
                        if int(tid[lay["test"].index(col)]) == v:
                            c.setFillGray(0)
                            c.circle(p[0], H - p[1], R, stroke=0, fill=1)
                        continue
                    bubble(p, str(v))
                if tid and cols is lay["test"]:
                    text(col[0][0], 76, tid[cols.index(col)], 12, "Helvetica-Bold", align="c")
        tx = lay["test"][-1][0][0] + 28
        for i, s in enumerate(["Fill the rows in order from row 1. Do not skip rows.",
                               "In each row, fill ONE problem, ONE question and ONE answer.",
                               "You may answer in any order.",
                               "Fill bubbles completely. Erase changes fully.",
                               f"Only your first {a.total} rows are graded, across all your sheets."]):
            text(tx, 84 + i * 14, s, 8.5, "Helvetica-Bold" if i in (0, 4) else "Helvetica")
        half = (a.total + 1) // 2
        for n, row in enumerate(lay["rows"], 1):
            x, y = row["p"][0]
            text(x - 10, y + 2.8, str(n), 8, "Helvetica-Bold", align="r")
            if n in (1, half + 1):
                for g, label in (("p", "Problem"), ("q", "Question"), ("a", "Answer")):
                    text((row[g][0][0] + row[g][-1][0]) / 2, y - 14, label, 8.5,
                         "Helvetica-Bold", align="c")
            for g in "pqa":
                for k, p in enumerate(row[g], 1):
                    bubble(p, "ABCDE"[k - 1] if g == "a" else str(k))
            if ((n - 1) % half + 1) % 5 == 0 and n not in (half, a.total):
                c.setStrokeGray(0.35)
                c.setLineWidth(0.5)
                m = y + (lay["rows"][1]["p"][0][1] - lay["rows"][0]["p"][0][1]) / 2
                c.line(x - 20, H - m, row["a"][-1][0] + 7, H - m)
        c.setStrokeGray(0.6)
        c.line(302, H - 216, 302, H - 742)
        if tid:
            text(tx, 160, "The test ID is already filled in. Do not mark it.", 8.5)
        c.showPage()
    c.save()
    (out / "layout.json").write_text(json.dumps(lay))
    if key.exists():
        print("Kept your existing answer_key.csv. Check that it matches this sheet.")
    else:
        with open(key, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["test_id"] + names(lay))
            for t in tests:
                w.writerow([t] + [""] * (a.problems * a.questions))
    print(f"Created answer_sheet.pdf, layout.json and answer_key.csv in {out.resolve()}")


# ---------------------------------------------------------------- reading
def pages(paths):
    """Yield (file name, page number, grey image or None)."""
    files = []
    for p in map(Path, paths):
        if p.is_dir():
            files += sorted(x for x in p.iterdir() if x.is_file())
        elif p.exists():
            files.append(p)
        else:
            sys.exit(f"Not found: {p}")
    for f in files:
        ext = f.suffix.lower()
        if ext == ".pdf":
            import pymupdf
            with pymupdf.open(f) as doc:
                for i, pg in enumerate(doc, 1):
                    px = pg.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY, alpha=False)
                    im = np.frombuffer(px.samples, np.uint8).reshape(px.height, px.stride)
                    yield f.name, i, im[:, :px.width].copy()
        elif ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"):
            ok, ims = cv2.imreadmulti(str(f), flags=cv2.IMREAD_GRAYSCALE)
            if not ok or not ims:
                yield f.name, 1, None
            for i, im in enumerate(ims or [], 1):
                yield f.name, i, im


def flatten(g):
    """Remove shadows and uneven lighting; paper becomes white."""
    small = cv2.resize(g, None, fx=0.25, fy=0.25, interpolation=cv2.INTER_AREA)
    bg = cv2.morphologyEx(small, cv2.MORPH_CLOSE, np.ones((25, 25), np.uint8))
    bg = cv2.GaussianBlur(bg, (0, 0), 6)
    bg = cv2.resize(bg, (g.shape[1], g.shape[0]), interpolation=cv2.INTER_LINEAR)
    return cv2.divide(g, bg, scale=255)


def straighten(g):
    """Find the four corner squares and return the page in standard position."""
    scale = 2200.0 / max(g.shape)
    if abs(scale - 1) > 0.05:
        g = cv2.resize(g, None, fx=scale, fy=scale,
                       interpolation=cv2.INTER_AREA if scale < 1 else cv2.INTER_CUBIC)
    flat = flatten(g)
    bw = (flat < 130).astype(np.uint8)
    bw = cv2.morphologyEx(bw, cv2.MORPH_OPEN, np.ones((9, 9), np.uint8))
    cs, _ = cv2.findContours(bw, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
    cand = []
    for c in cs:
        (x, y), (w, h), _ = cv2.minAreaRect(c)
        if min(w, h) < 18 or max(w, h) > 90 or max(w, h) / min(w, h) > 1.5:
            continue
        if cv2.contourArea(c) / (w * h) < 0.80:
            continue
        cand.append((x, y, w * h))
    if len(cand) < 4:
        return None
    # Corner squares are the biggest squares; the orientation square is 1/4 the area.
    big = max(a for _, _, a in sorted(cand, key=lambda t: -t[2])[:4])
    pts = np.array([(x, y) for x, y, a in cand if a > 0.45 * big], np.float32)
    if len(pts) < 4:
        return None
    s, d = pts.sum(1), pts[:, 0] - pts[:, 1]
    quad = [pts[s.argmin()], pts[d.argmax()], pts[s.argmax()], pts[d.argmin()]]
    if len({tuple(p) for p in quad}) < 4:
        return None
    dst = np.array(CORNERS, np.float32) * S
    best = None
    for r in range(4):
        src = np.array(quad[r:] + quad[:r], np.float32)
        top = np.linalg.norm(src[0] - src[1])
        side = np.linalg.norm(src[1] - src[2])
        if not 1.0 < side / max(top, 1) < 1.8:
            continue
        m = cv2.getPerspectiveTransform(src, dst)
        im = cv2.warpPerspective(flat, m, (int(W * S), int(H * S)),
                                 flags=cv2.INTER_AREA, borderValue=255)
        dark = 1 - disc(im, ORIENT[0], ORIENT[1], 3.5) / 255
        if dark > 0.5 and (best is None or dark > best[0]):
            best = (dark, im)
    return None if best is None else best[1]


def disc(im, x, y, r):
    cx, cy, rr = x * S, y * S, r * S
    n = int(rr) + 1
    yy, xx = np.ogrid[-n:n + 1, -n:n + 1]
    ix, iy = int(round(cx)), int(round(cy))
    patch = im[iy - n:iy + n + 1, ix - n:ix + n + 1]
    return float(patch[(xx * xx + yy * yy) <= rr * rr].mean())


def darkness(im, groups):
    """Darkness of each bubble, with the printed letter's own ink taken off."""
    raw = [[1 - disc(im, x, y, R * 0.78) / 255 for x, y in g] for g in groups]
    width = max(map(len, raw))
    base = []
    for k in range(width):
        col = [r[k] for r in raw if len(r) > k]
        # The lightest bubbles for this letter are empty ones.
        base.append(min(float(np.percentile(col, 20)), 0.16))
    return [[max(0.0, v - base[k]) for k, v in enumerate(r)] for r in raw]


def decide(vals):
    """Return (index or None, reason or '')."""
    order = sorted(range(len(vals)), key=lambda i: -vals[i])
    a = vals[order[0]]
    b = vals[order[1]] if len(vals) > 1 else 0.0
    if a < EMPTY:
        return None, "looks blank, but has a small mark" if a >= TRACE else ""
    if a < FILLED:
        return order[0], "faint or partial mark"
    if b >= EMPTY and a - b < GAP:
        return order[0], "more than one mark"
    if b >= FILLED:
        return order[0], "second mark or poor erasure"
    return order[0], ""


def alignment(im, lay):
    """Check the printed bubble outlines sit where they should, in 12 zones.

    Returns the weakest zone: outline darkness minus the darkness just inside.
    """
    zones = {}
    t = np.linspace(0, 2 * np.pi, 24, endpoint=False)
    cx, cy = np.cos(t), np.sin(t)
    pts = [p for row in lay["rows"] for g in "pqa" for p in row[g]]
    top, bottom = min(y for _, y in pts) - 1, max(y for _, y in pts) + 1
    for x, y in pts:
        ring, inner = (im[np.rint((y + rr * cy) * S).astype(int),
                          np.rint((x + rr * cx) * S).astype(int)].mean() for rr in (R, R - 1.5))
        zones.setdefault((int(3 * (y - top) / (bottom - top)), int(4 * x / W)), []).append(
            float(inner) - float(ring))
    return min(float(np.median(z)) for z in zones.values()) / 255


def read_number(im, cols):
    digits, unsure = "", []
    for n, vals in enumerate(darkness(im, cols), 1):
        i, why = decide(vals)
        digits += "?" if i is None else str(i)
        if i is None or why:
            unsure.append(f"digit {n}: {why or 'blank'}")
    return digits, "; ".join(unsure)


def read_sheet(im, lay):
    out = {"flags": {}, "rows": {}}
    out["id"], why = read_number(im, lay["id"])
    if why:
        out["flags"]["ID"] = (out["id"], why)
    out["test"], why = read_number(im, lay["test"])
    if why:
        out["flags"]["TEST"] = (out["test"], why)
    dark = {g: darkness(im, [r[g] for r in lay["rows"]]) for g in "pqa"}
    for n in range(1, len(lay["rows"]) + 1):
        vals = {g: dark[g][n - 1] for g in "pqa"}
        got = {g: decide(v) for g, v in vals.items()}
        if all(i is None and not why for i, why in got.values()):
            continue                                  # unused row
        why = []
        for g, label in (("p", "problem"), ("q", "question"), ("a", "answer")):
            if got[g][1]:
                why.append(f"{label}: {got[g][1]}")
            elif got[g][0] is None:
                why.append(f"no {label}")
        p, q, k = (got[g][0] for g in "pqa")
        out["rows"][n] = ((p + 1, q + 1) if p is not None and q is not None else None,
                          "" if k is None else "ABCDE"[k])
        if why:
            seen = " ".join(label + ("/".join("ABCDE"[i] if g == "a" else str(i + 1)
                                              for i, v in enumerate(vals[g]) if v >= TRACE) or "?")
                            for g, label in (("p", "P"), ("q", "Q"), ("a", "")))
            out["flags"][f"Row {n}"] = (seen, "; ".join(why))
    used = {}
    for n, (q, _) in out["rows"].items():
        if q:
            used.setdefault(q, []).append(n)
    for q, ns in used.items():
        for n in ns if len(ns) > 1 else []:
            also = ", ".join(str(m) for m in ns if m != n)
            flag(out, n, f"{tag(q)} is also on row {also}")
    return out


def tag(q):
    return f"P{q[0]}Q{q[1]}" if q else "?"


def flag(sh, n, reason):
    q, ans = sh["rows"][n]
    seen, why = sh["flags"].get(f"Row {n}", (f"{tag(q)} {ans or '?'}", ""))
    sh["flags"][f"Row {n}"] = (seen, (why + "; " if why else "") + reason)


# ---------------------------------------------------------------- grading
def load_key(path, lay):
    if not Path(path).exists():
        sys.exit(f"Answer key not found: {path}")
    letters, key, bad = set("ABCDE"[:lay["choices"]]), {}, []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            t = (row.get("test_id") or "").strip().zfill(lay["test_digits"])
            cells = [(row.get(name) or "") for name in names(lay)]
            if not any(x.strip() for x in cells):
                continue                              # unused line
            if t in key:
                sys.exit(f"Test {t} appears twice in {path}.")
            key[t] = {}
            for name, cell in zip(names(lay), cells):
                if not cell.strip():
                    continue                          # question does not exist
                good = {x.strip().upper() for x in cell.split("|") if x.strip()}
                if not good or not good <= letters:
                    bad.append(f"test {t} {name}")
                p, q = map(int, name[1:].split("Q"))
                if q > 1 and (p, q - 1) not in key[t]:
                    bad.append(f"test {t} P{p}Q{q - 1}")
                key[t][(p, q)] = good
    if not key:
        sys.exit(f"{path} has no answers in it yet.")
    if bad:
        sys.exit("Answer key is missing or has invalid answers for: " + ", ".join(bad[:15])
                 + (" ..." if len(bad) > 15 else ""))
    for t, k in key.items():
        if len(k) != lay["total"]:
            sys.exit(f"Test {t} has {len(k)} answers in the key, but the exam total is "
                     f"{lay['total']}. Fix the key, or make sheets with the right --total.")
    return key


def load_decisions(path):
    from openpyxl import load_workbook
    d = {}
    if path.exists():
        for r in load_workbook(path).active.iter_rows(min_row=2, values_only=True):
            if r and len(r) >= 6 and r[5] not in (None, ""):
                d[(str(r[0]), int(r[1]), str(r[2]))] = str(r[5]).strip().upper()
    return d


def apply_decision(sh, item, ans, lay):
    """Apply the instructor's decision. Returns True if it was usable."""
    if item in ("ID", "TEST"):
        n = lay["id_digits"] if item == "ID" else lay["test_digits"]
        ans = ans.zfill(n) if ans else ""             # Excel may drop leading zeros
        if ans.isdigit() and len(ans) == n:
            sh["id" if item == "ID" else "test"] = ans
            return True
        return False
    n = int(item.split()[1])
    if ans == "BLANK":
        sh["rows"].pop(n, None)
        return True
    if ans == "WRONG":
        sh["rows"][n] = (sh["rows"][n][0], "")
        return True
    m = re.fullmatch(r"P?(\d{1,2})\s*[-.Q ]\s*(\d)\s*-?\s*([A-E])", ans)
    if m and 1 <= int(m[1]) <= lay["problems"] and 1 <= int(m[2]) <= lay["questions"] \
            and m[3] in "ABCDE"[:lay["choices"]]:
        sh["rows"][n] = ((int(m[1]), int(m[2])), m[3])
        return True
    return False


def draw_marked(sh, lay, path):
    col = cv2.cvtColor(sh["im"], cv2.COLOR_GRAY2BGR)
    for n, row in enumerate(lay["rows"], 1):
        st = sh["status"].get(n)
        if not st:
            continue
        colour = {"right": (0, 150, 0), "wrong": (0, 0, 220), "review": (0, 140, 255),
                  "extra": (150, 150, 150)}[st]
        q, a = sh["rows"][n]
        if st == "review":
            y = row["p"][0][1]
            cv2.rectangle(col, (round((row["p"][0][0] - 7) * S), round((y - 6) * S)),
                          (round((row["a"][-1][0] + 7) * S), round((y + 6) * S)), colour, 2)
            continue
        for p in ([row["p"][q[0] - 1], row["q"][q[1] - 1]] if q else []) + ([row["a"]["ABCDE".index(a)]] if a else []):
            cv2.circle(col, (round(p[0] * S), round(p[1] * S)), round(R * S) + 3, colour, 2,
                       cv2.LINE_AA)
    cv2.imwrite(str(path), col)


def cmd_grade(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    if not Path(a.layout).exists():
        sys.exit(f"{a.layout} not found. Use the layout.json made with your sheet.")
    lay = json.loads(Path(a.layout).read_text())
    key = load_key(a.key, lay)
    limit = lay["total"]
    out = Path(a.out)
    (out / "marked").mkdir(parents=True, exist_ok=True)
    decided = load_decisions(out / "review.xlsx")
    review, students, failed = [], {}, 0

    for name, pno, g in pages(a.scans):
        im = None if g is None else straighten(g)
        if im is not None and alignment(im, lay) < ALIGNED:
            im = None
        if im is None:
            failed += 1
            review.append([name, pno, "PAGE", "", "page could not be lined up; "
                           "rescan it or grade by hand", decided.get((name, pno, "PAGE"), "")])
            continue
        sh = read_sheet(im, lay)
        sh.update(file=name, page=pno, im=im, status={})
        test = sh["test"]
        if "TEST" in sh["flags"]:
            test = decided.get((name, pno, "TEST"), "").zfill(lay["test_digits"])
        for n, (q, _) in sh["rows"].items():
            if q and test in key and q not in key[test]:
                flag(sh, n, f"test {test} has no {tag(q)}")
        # A test number with no key is a problem even if it was read clearly.
        if "TEST" not in sh["flags"] and sh["test"] not in key:
            sh["flags"]["TEST"] = (sh["test"], "no answer key for this test ID")
        for item, (seen, why) in list(sh["flags"].items()):
            ans = decided.get((name, pno, item), "")
            review.append([name, pno, item, seen, why, ans])
            if apply_decision(sh, item, ans, lay) and (item != "TEST" or sh["test"] in key):
                del sh["flags"][item]
        who = sh["id"] if "ID" not in sh["flags"] else f"UNCLEAR {sh['id']} ({name} p{pno})"
        students.setdefault(who, []).append(sh)

    bold, amber = Font(bold=True), PatternFill("solid", fgColor="FFE0A3")
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    ws.append(["Student ID", "Score", "Out of", "Percent", "Rows graded", "Extra rows ignored",
               "Tests used (in order)", "Status", "Notes"])
    wr = wb.create_sheet("Rows")
    wr.append(["Student ID", "Count", "Test ID", "Sheet row", "Problem", "Question", "Answer", "Key",
               "Result", "File", "Page"])
    stats = {}
    for who, sheets in sorted(students.items()):
        count = extra = score = 0
        todo, notes, seen = [], [], {}
        for sh in sheets:
            label = f"{sh['file']} p{sh['page']}"
            todo += [f"{k} ({label})" for k in ("ID", "TEST") if k in sh["flags"]]
            rows = sorted(sh["rows"])
            if rows and len(rows) < rows[-1]:
                notes.append(f"skipped rows on {label}")
            for n in rows:
                q, ans = sh["rows"][n]
                if count >= limit:
                    extra += 1
                    sh["status"][n] = "extra"
                    wr.append([who, None, sh["test"], n, *(q or (None, None)), ans, "", "ignored: over limit",
                               sh["file"], sh["page"]])
                    continue
                count += 1
                good = set()
                if f"Row {n}" in sh["flags"] or "TEST" in sh["flags"]:
                    st = "review"
                    if f"Row {n}" in sh["flags"]:
                        todo.append(f"Row {n} ({label})")
                else:
                    good = key[sh["test"]].get(q, set())
                    prior = seen.setdefault((sh["test"], q), [])
                    if q and prior:
                        # Same question twice on one test: never pay twice.
                        st = "wrong"
                        notes.append(f"{tag(q)} of test {sh['test']} answered twice; "
                                     "only the first counts")
                    else:
                        st = "right" if ans in good else "wrong"
                        if q:
                            s = stats.setdefault((sh["test"], q),
                                                 [0, 0, dict.fromkeys("ABCDE"[:lay["choices"]], 0)])
                            s[0] += 1
                            s[1] += st == "right"
                            if ans:
                                s[2][ans] += 1
                    prior.append(n)
                score += st == "right"
                sh["status"][n] = st
                wr.append([who, count, sh["test"], n, *(q or (None, None)), ans, "|".join(sorted(good)), st,
                           sh["file"], sh["page"]])
            draw_marked(sh, lay, out / "marked" / f"{Path(sh['file']).stem}_p{sh['page']}.png")
        tests = [sh["test"] for sh in sheets]
        by_q = {}
        for t, q in seen:
            by_q.setdefault(q, set()).add(t)
        again = sorted(q for q, t in by_q.items() if q and len(t) > 1)
        if again:
            notes.append("same question used on different tests: "
                         + ", ".join(map(tag, again)))
        if len(set(tests)) < len(tests):
            notes.append("two sheets have the same test ID")
        if count < limit:
            notes.append(f"only {count} of {limit} rows used")
        if extra and len(sheets) > 1:
            notes.append("over the limit: check the sheets were scanned in the order used")
        ws.append([who, score, limit, round(100 * score / limit, 1), count, extra,
                   ", ".join(tests), "NEEDS REVIEW: " + "; ".join(todo) if todo else
                   "CHECK: a page may be missing" if failed and count < limit else "OK",
                   "; ".join(notes)])
        if ws.cell(ws.max_row, 8).value != "OK":
            ws.cell(ws.max_row, 8).fill = amber
    for r in review:
        if r[2] == "PAGE":
            ws.append([f"UNREADABLE: {r[0]} p{r[1]}"] + [None] * 6
                      + ["NOT GRADED: rescan or grade by hand"])
            ws.cell(ws.max_row, 8).fill = amber
    w2 = wb.create_sheet("Questions")
    w2.append(["Test ID", "Problem", "Question", "Key", "Times answered", "% correct"]
              + list("ABCDE"[:lay["choices"]]))
    for (t, q), (n, right, picks) in sorted(stats.items()):
        w2.append([t, *q, "|".join(sorted(key[t][q])), n, round(100 * right / n, 1)]
                  + list(picks.values()))
    wv = Workbook()
    rv = wv.active
    rv.title = "Review"
    rv.append(["File", "Page", "Item", "What was read", "Why it is flagged", "Your decision"])
    for r in review:
        rv.append(r)
    for w_, widths in ((ws, dict(A=16, E=12, F=18, G=22, H=44, I=60)), (wr, dict(A=16, I=20, J=20)),
                       (rv, dict(A=22, D=18, E=56, F=16))):
        for k, v in widths.items():
            w_.column_dimensions[k].width = v
    for w_ in (ws, wr, w2, rv):
        w_.freeze_panes = "A2"
        for cell in w_[1]:
            cell.font = bold
    for row in rv.iter_rows(min_row=2, min_col=6, max_col=6):
        row[0].number_format = "@"
    try:
        wb.save(out / "results.xlsx")
        wv.save(out / "review.xlsx")
    except PermissionError:
        sys.exit("Close results.xlsx and review.xlsx, then run this again.")
    waiting = sum(len(s["flags"]) for ss in students.values() for s in ss)
    print(f"Read {sum(map(len, students.values()))} sheets from {len(students)} students. "
          f"{waiting} items need review. {failed} pages could not be read. See {out.resolve()}")


def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("make", help="make a printable sheet")
    m.add_argument("--total", type=int, default=40, help="questions on each exam")
    m.add_argument("--problems", type=int, default=10)
    m.add_argument("--questions", type=int, default=5, help="most questions in one problem")
    m.add_argument("--choices", type=int, default=5)
    m.add_argument("--id-digits", type=int, default=9)
    m.add_argument("--test-digits", type=int, default=2)
    m.add_argument("--title", default="PHYS2100 Fall 2026")
    m.add_argument("--tests", type=int, default=10, help="lines in the blank answer key")
    m.add_argument("--blank-test-id", action="store_true",
                   help="one sheet; students fill in the test ID")
    m.add_argument("--out", default=".")
    m.set_defaults(func=cmd_make)
    g = sub.add_parser("grade", help="grade scanned sheets")
    g.add_argument("scans", nargs="+")
    g.add_argument("--key", default="answer_key.csv")
    g.add_argument("--layout", default="layout.json")
    g.add_argument("--out", default="graded")
    g.set_defaults(func=cmd_grade)
    a = p.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
