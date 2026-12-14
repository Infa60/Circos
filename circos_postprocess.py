"""
CIRCOS SVG POST-PROCESSING
==========================

Applies to the raw `circos.svg` produced by Circos the finishing steps that were
previously done by hand in Inkscape for Figure 3:

  1. Removes the white background rectangle (transparent figure).
  2. Makes the ribbons (link tracks) semi-transparent (opacity 0.7).
  3. Renames the "unspecified" segment labels ("GMFCS Unspecified",
     "Type Unspecified", "Unspecified Topography") to "Unspecified".
  4. Adds one curved title per category ("Articles", "GMFCS level", ...),
     centred on its block, on a white ring between the ribbons and the segments.
     Titles in the lower half of the circle run along the outer side of the ring,
     titles in the upper half along the inner side, so that all read left to right.
  5. Moves each count (number of articles) to the centre of its segment, turned
     so that it reads outwards (flipped on the left half), in white on dark
     segments and black on light ones.

Writes `circos_final.svg` next to the input; `run_pipeline.py` then exports it to PDF.

Usage: python circos_postprocess.py <output_dir>
"""

import math
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

SVG_NS = "http://www.w3.org/2000/svg"
XLINK_NS = "http://www.w3.org/1999/xlink"
ET.register_namespace("", SVG_NS)
ET.register_namespace("xlink", XLINK_NS)


def q(tag):
    return f"{{{SVG_NS}}}{tag}"


# Karyotype file prefix -> (title, colour). Order and colours as in Figure 3.
TITLES = {
    "articles": ("Articles", "#000000"),
    "gmfcs_level": ("GMFCS level", "#c82828"),
    "cp_type": ("CP subtype", "#d25500"),
    "cp_topography": ("Topography", "#c8a000"),
    "assessment_tools": ("Assessment tools", "#469646"),
    "assessment_type": ("Outcome type", "#4a77cb"),
    "tasks_type": ("Tasks", "#7d379b"),
}

RIBBON_OPACITY = 0.7
RING_RADIUS = 648.0  # white ring behind the titles
RING_WIDTH = 68.0
TITLE_RADIUS_LOWER = 662.4  # baseline radius, titles in the lower half
TITLE_RADIUS_UPPER = 633.6  # baseline radius, titles in the upper half
TITLE_HALF_SPAN = 80.0  # degrees on each side of the block centre (text is centred)
TITLE_FONT = "font-family:Arial;font-weight:900;font-size:40.0px"
NUMBER_WHITE_BELOW = 158  # perceived brightness (0.299 R + 0.587 G + 0.114 B) under which counts are white
NUMBER_BASELINE = 0.35  # vertical centring of the count, as a fraction of its font size


def decode_label(label: str) -> str:
    """Same decoding as label_format in circos.conf: '-' -> space, '~' -> '-'."""
    return label.translate(str.maketrans("-~", " -"))


def label_categories(out_dir: Path) -> dict:
    """Displayed label -> category (karyotype file prefix)."""
    cats = {}
    for f in out_dir.glob("*.data.txt"):
        cat = f.name.replace(".data.txt", "")
        for line in f.read_text(encoding="utf-8").splitlines():
            parts = line.split()
            if len(parts) >= 7 and parts[0] == "chr":
                cats[decode_label(parts[3])] = cat
    return cats


def label_counts(out_dir: Path) -> dict:
    """Displayed label -> count written in the *.numbers.txt files."""
    names = {}
    for f in out_dir.glob("*.data.txt"):
        for line in f.read_text(encoding="utf-8").splitlines():
            parts = line.split()
            if len(parts) >= 7 and parts[0] == "chr":
                names[parts[2]] = decode_label(parts[3])
    counts = {}
    for f in out_dir.glob("*.numbers.txt"):
        for line in f.read_text(encoding="utf-8").splitlines():
            parts = line.split()
            if len(parts) >= 4 and parts[0] in names:
                counts[names[parts[0]]] = parts[3]
    return counts


def angle(x, y, c):
    return math.degrees(math.atan2(y - c, x - c)) % 360


def point(a, r, c):
    t = math.radians(a)
    return c + r * math.cos(t), c + r * math.sin(t)


def ideogram_segments(ideograms, c):
    """(label, start angle, end angle, inner radius, outer radius, (r, g, b)) per segment."""
    kids = list(ideograms)
    segs = []
    for path, text in zip(kids, kids[1:]):
        if path.tag != q("path") or text.tag != q("text"):
            continue
        d = path.get("d", "")
        m = re.match(r"M([\d.]+),([\d.]+) A([\d.]+),[\d.]+ [\d.]+ \d,\d ([\d.]+),([\d.]+)", d)
        radii = [float(r) for r in re.findall(r"A([\d.]+),", d)]
        col = re.search(r"fill:rgb\(([^)]*)\)", path.get("style", ""))
        if not m or len(radii) < 2 or not col:
            continue
        x1, y1, _, x2, y2 = map(float, m.groups())
        rgb = tuple(int(float(v)) for v in col.group(1).split(","))
        segs.append(("".join(text.itertext()).strip(), angle(x1, y1, c), angle(x2, y2, c),
                     min(radii), max(radii), rgb))
    return segs


def category_centres(segs, cats):
    """Angular centre of each category block, from the ideogram segments."""
    blocks = {}
    for label, a1, a2, *_ in segs:
        cat = cats.get(label)
        if cat:
            blocks.setdefault(cat, []).append((a1, a2))
    centres = {}
    for cat, segs in blocks.items():
        # segments are drawn with decreasing angles; each one spans (a1 -> a2)
        start = segs[0][1]
        end = segs[-1][0]
        span = (start - end) % 360
        centres[cat] = (end + span / 2) % 360
    return centres


def postprocess(out_dir: Path) -> Path:
    src = out_dir / "circos.svg"
    dst = out_dir / "circos_final.svg"
    tree = ET.parse(src)
    root = tree.getroot()
    c = float(re.sub(r"[^\d.]", "", root.get("width"))) / 2

    # 1. background
    for g in list(root):
        if g.tag == q("g") and g.get("id") == "bg":
            root.remove(g)

    # 2. ribbons
    for g in root:
        if g.tag == q("g") and re.fullmatch(r"track_\d+", g.get("id") or ""):
            g.set("style", f"opacity:{RIBBON_OPACITY}")

    # 4a. title positions (computed before renaming, labels must match the karyotype)
    ideograms = next(g for g in root if g.tag == q("g") and g.get("id") == "ideograms")
    segs = ideogram_segments(ideograms, c)
    centres = category_centres(segs, label_categories(out_dir))

    # 5. counts, centred in their segment
    counts = label_counts(out_dir)
    for g in root:
        if not (g.tag == q("g") and re.fullmatch(r"plot\d+", g.get("id") or "")):
            continue
        for t in g.iter(q("text")):
            value = (t.text or "").strip()
            x, y = float(t.get("x")), float(t.get("y"))
            a_txt = angle(x, y, c)
            candidates = [s for s in segs if counts.get(s[0]) == value]
            if not candidates:
                print(f"[WARN] no segment found for count '{value}', left unchanged")
                continue

            def mid(s):
                return (s[1] + ((s[2] - s[1]) % 360) / 2) % 360

            seg = min(candidates, key=lambda s: min(abs(mid(s) - a_txt), 360 - abs(mid(s) - a_txt)))
            a = mid(seg)
            px, py = point(a, (seg[3] + seg[4]) / 2, c)
            rot = a + 180 if 90 < a < 270 else a
            red, green, blue = seg[5]
            white = 0.299 * red + 0.587 * green + 0.114 * blue < NUMBER_WHITE_BELOW
            size = float(re.sub(r"[^\d.]", "", t.get("font-size", "26")))
            t.set("x", "0")
            t.set("y", f"{NUMBER_BASELINE * size:.1f}")
            t.set("transform", f"translate({px:.1f},{py:.1f}) rotate({rot % 360:.2f})")
            t.set("style", "text-anchor:middle;fill:rgb(255,255,255);" if white
                  else "text-anchor:middle;fill:rgb(0,0,0);")

    # 3. "unspecified" labels
    for t in ideograms.iter(q("text")):
        if "Unspecified" in (t.text or ""):
            t.text = "Unspecified"

    # 4b. titles
    defs = ET.SubElement(root, q("defs"))
    group = ET.SubElement(root, q("g"), {"id": "group_titles"})
    ET.SubElement(group, q("circle"), {
        "id": "title_ring", "cx": f"{c:.1f}", "cy": f"{c:.1f}", "r": f"{RING_RADIUS:.1f}",
        "style": f"fill:none;stroke:#ffffff;stroke-width:{RING_WIDTH:.1f}",
    })
    for cat, (title, colour) in TITLES.items():
        if cat not in centres:
            print(f"[WARN] no segment found for '{cat}', title '{title}' skipped")
            continue
        mid = centres[cat]
        slug = re.sub(r"\W+", "_", title.lower())
        if 0 < mid < 180:  # lower half (SVG y axis points down)
            r, sweep, a1, a2 = TITLE_RADIUS_LOWER, 0, mid + TITLE_HALF_SPAN, mid - TITLE_HALF_SPAN
        else:
            r, sweep, a1, a2 = TITLE_RADIUS_UPPER, 1, mid - TITLE_HALF_SPAN, mid + TITLE_HALF_SPAN
        (x1, y1), (x2, y2) = point(a1, r, c), point(a2, r, c)
        ET.SubElement(defs, q("path"), {
            "id": f"title_path_{slug}",
            "d": f"M {x1:.2f},{y1:.2f} A {r:.2f},{r:.2f} 0 0,{sweep} {x2:.2f},{y2:.2f}",
        })
        text = ET.SubElement(group, q("text"), {"id": f"title_{slug}", "style": f"{TITLE_FONT};fill:{colour}"})
        tp = ET.SubElement(text, q("textPath"), {
            f"{{{XLINK_NS}}}href": f"#title_path_{slug}", "startOffset": "50%",
            "text-anchor": "middle", "style": "text-anchor:middle",
        })
        tp.text = title

    tree.write(dst, encoding="utf-8", xml_declaration=True)
    print(f"✅ Post-processed SVG: {dst}")
    return dst


if __name__ == "__main__":
    postprocess(Path(sys.argv[1]))
