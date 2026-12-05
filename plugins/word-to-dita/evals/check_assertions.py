"""Programmatic grading for the word-to-dita eval (eval id 1).

Usage: python -I check_assertions.py <input.docx> <output_dir>
Prints one PASS/FAIL line per expectation, then a JSON summary on the last line.
"""
import glob
import html
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
docx, out = sys.argv[1], sys.argv[2]
results = []


def check(name, ok, evidence=""):
    results.append({"text": name, "passed": bool(ok), "evidence": str(evidence)})


# ---- read the source docx -------------------------------------------------
root = ET.fromstring(zipfile.ZipFile(docx).read("word/document.xml"))
paras = []  # (style, numId, text, in_toc)
in_toc = False
for el in root.find(W + "body"):
    if el.tag != W + "p":
        continue
    ps = el.find(f"{W}pPr/{W}pStyle")
    ni = el.find(f"{W}pPr/{W}numPr/{W}numId")
    style = ps.get(W + "val") if ps is not None else ""
    num = ni.get(W + "val") if ni is not None else None
    text = "".join(t.text or "" for t in el.iter(W + "t")).strip()
    if style == "Heading1" and text.lower() == "contents":
        in_toc = True
        continue
    if style == "Heading1" and in_toc:
        in_toc = False
    if in_toc or not text:
        continue
    paras.append((style, num, text))

headings = [(s, t) for s, _, t in paras if s in ("Heading1", "Heading2")]

# ---- read the output ------------------------------------------------------
topic_files = sorted(glob.glob(os.path.join(out, "topics", "*.dita")))
map_files = glob.glob(os.path.join(out, "maps", "*.ditamap"))
topics = {f: open(f, encoding="utf-8").read() for f in topic_files}
blob = "".join(topics.values())
map_text = "".join(open(m, encoding="utf-8").read() for m in map_files)
flat = re.sub(r"\s+", " ", html.unescape(blob + map_text))

# 1. topic count
check("One topic per Heading 1/2 in the body",
      len(topic_files) == len(headings),
      f"{len(topic_files)} topics vs {len(headings)} body headings")

# 2. nothing invented for section 9
check("No topic for '9. Warranty and Support' (TOC-only)",
      not any("warranty" in os.path.basename(f).lower() for f in topic_files))

# 3. warnings wrapped in caution
warns = [t for _, _, t in paras if re.match(r"^(WARNING|CAUTION)\b", t, re.I)]
unwrapped = [w for w in warns
             if f"<caution><p>{html.escape(w, quote=False)}</p></caution>" not in blob]
check("Every WARNING paragraph is inside <caution>",
      warns and not unwrapped,
      f"{len(warns)} warnings; unwrapped: {unwrapped[:2]}")

# 4. verbatim body text
missing = [t for s, _, t in paras
           if s not in ("Heading1", "Heading2")
           and re.sub(r"\s+", " ", t) not in flat
           and not t.startswith(("N67", "Model:"))]
check("Body text appears verbatim in output", not missing,
      f"missing: {missing[:3]}")

# 5. placeholders kept
check("Bracketed placeholders [XX] and [CONTROL] kept verbatim",
      "[XX]" in blob and "[CONTROL]" in blob)

# 6. numbered steps are <ol>
step_topic = next((f for f, c in topics.items() if "Confirm the unit is on a stable surface" in c), None)
ol_ok = False
if step_topic:
    c = topics[step_topic]
    start = c.find("Confirm the unit is on a stable surface")
    ol_open = c.rfind("<ol>", 0, start)
    ul_open = c.rfind("<ul>", 0, start)
    ol_ok = ol_open > ul_open
check("Numbered steps in 5.2 Basic Operation are <ol>", ol_ok)

# 7. nesting: each H2 topic is a topicref under its H1 chapter
ok_nest, evidence = False, ""
if map_files:
    mroot = ET.parse(map_files[0]).getroot()
    expected = {}
    current_h1 = None
    for s, t in headings:
        slug = re.sub(r"[^a-z0-9]+", "_", t.lower()).strip("_") + ".dita"
        if s == "Heading1":
            current_h1 = slug
            expected[slug] = []
        else:
            expected[current_h1].append(slug)
    actual = {}
    for ch in mroot.findall("chapter"):
        href = os.path.basename(ch.get("href"))
        actual[href] = [os.path.basename(t.get("href")) for t in ch.findall("topicref")]
    ok_nest = all(actual.get(h1) == h2s for h1, h2s in expected.items()
                  if h2s) and all(h1 in actual for h1 in expected)
    evidence = f"expected {sum(len(v) for v in expected.values())} nested topicrefs"
check("Heading 2 topics nested under their Heading 1 chapter", ok_nest, evidence)

# 8. map hrefs resolve
unresolved = []
if map_files:
    for el in ET.parse(map_files[0]).getroot().iter():
        href = el.get("href")
        if href and not os.path.exists(os.path.normpath(os.path.join(os.path.dirname(map_files[0]), href))):
            unresolved.append(href)
check("All map hrefs resolve to existing files", map_files and not unresolved,
      f"unresolved: {unresolved}")

# 9. well-formed XML
bad_xml = []
for f in topic_files + map_files:
    try:
        ET.parse(f)
    except ET.ParseError as e:
        bad_xml.append(f"{os.path.basename(f)}: {e}")
check("All .dita and .ditamap files are well-formed XML", not bad_xml, bad_xml[:2])

for r in results:
    print(("PASS " if r["passed"] else "FAIL ") + r["text"] + "  -- " + r["evidence"])
print(json.dumps({"passed": sum(r["passed"] for r in results),
                  "total": len(results), "expectations": results}))
