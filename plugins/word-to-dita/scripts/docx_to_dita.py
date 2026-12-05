"""Convert a Word (.docx) document into DITA topics and a bookmap.

Usage:
    python -I docx_to_dita.py <input.docx> <output_dir> [main_book_title]

Creates:
    <output_dir>/topics/*.dita   one topic per Heading 1 / Heading 2 / Heading 3
    <output_dir>/maps/<name>.ditamap

Text is copied from the document verbatim. The script never rewrites or
invents content; it only maps structure (headings, paragraphs, lists,
tables, embedded images, figure placeholders, WARNING/CAUTION paragraphs)
to DITA elements. Embedded images are copied to <output_dir>/images/ and
referenced from <fig><image href="../images/..."/></fig>.
Standard library only.
"""

import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
CAPTION_RE = re.compile(r"^Table \d+\.")
FIGURE_RE = re.compile(r"^\[Figure \d+:.*\]$")
CAUTION_RE = re.compile(r"^(WARNING|CAUTION)\b", re.IGNORECASE)
HEADING_LEVELS = {"Heading1": 1, "Heading2": 2, "Heading3": 3}


def para_text(el):
    return "".join(t.text or "" for t in el.iter(W + "t")).strip()


def list_formats(root):
    """Map numId -> 'bullet' or 'decimal' using numbering.xml."""
    absfmt = {}
    for an in root.findall(W + "abstractNum"):
        fmt = "bullet"
        for lvl in an.findall(W + "lvl"):
            if lvl.get(W + "ilvl") == "0":
                nf = lvl.find(W + "numFmt")
                if nf is not None:
                    fmt = nf.get(W + "val")
        absfmt[an.get(W + "abstractNumId")] = fmt
    result = {}
    for n in root.findall(W + "num"):
        a = n.find(W + "abstractNumId")
        if a is not None:
            result[n.get(W + "numId")] = absfmt.get(a.get(W + "val"), "bullet")
    return result


def load_blocks(docx_path):
    zf = zipfile.ZipFile(docx_path)
    doc = ET.fromstring(zf.read("word/document.xml"))
    fmts = {}
    if "word/numbering.xml" in zf.namelist():
        fmts = list_formats(ET.fromstring(zf.read("word/numbering.xml")))

    # Relationship id -> media file name (e.g. "rId5" -> "image1.png").
    rels = {}
    if "word/_rels/document.xml.rels" in zf.namelist():
        rroot = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
        for rel in rroot:
            target = rel.get("Target", "")
            if target.startswith("media/"):
                rels[rel.get("Id")] = os.path.basename(target)

    blocks = []
    for el in doc.find(W + "body"):
        if el.tag == W + "p":
            style, num = "", None
            ppr = el.find(W + "pPr")
            if ppr is not None:
                ps = ppr.find(W + "pStyle")
                if ps is not None:
                    style = ps.get(W + "val")
                ni = ppr.find(W + "numPr/" + W + "numId")
                if ni is not None:
                    num = ni.get(W + "val")
            images = [rels[b.get(R_EMBED)] for b in el.iter(A_BLIP)
                      if b.get(R_EMBED) in rels]
            blocks.append({"kind": "p", "style": style, "num": num,
                           "text": para_text(el), "images": images})
        elif el.tag == W + "tbl":
            rows = [[para_text(tc) for tc in tr.findall(W + "tc")]
                    for tr in el.findall(W + "tr")]
            blocks.append({"kind": "tbl", "rows": rows, "title": ""})
    return blocks, fmts


def attach_captions(blocks):
    """Table captions in the source sit directly after the table; use them as <title>."""
    for i, b in enumerate(blocks[:-1]):
        nxt = blocks[i + 1]
        if b["kind"] == "tbl" and nxt["kind"] == "p" and CAPTION_RE.match(nxt["text"]):
            b["title"] = nxt["text"]
            nxt["skip"] = True


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def render_table(b, tid):
    rows = b["rows"]
    cols = max(len(r) for r in rows)
    rows = [r + [""] * (cols - len(r)) for r in rows]
    out = [f"<table frame='all' id='{tid}'>",
           f"<title>{escape(b['title'])}</title>",
           f"<tgroup cols='{cols}'>"]
    for c in range(1, cols + 1):
        out.append(f"<colspec colname='c{c}' colnum='{c}' align='left' />")
    out.append("<thead><row>")
    out += [f"<entry>{escape(x)}</entry>" for x in rows[0]]
    out.append("</row></thead>")
    out.append("<tbody>")
    for r in rows[1:]:
        out.append("<row>")
        out += [f"<entry>{escape(x)}</entry>" for x in r]
        out.append("</row>")
    out.append("</tbody></tgroup></table>")
    return out


def render_body(blocks, fmts, topic_slug):
    out, i, tcount = [], 0, 0
    while i < len(blocks):
        b = blocks[i]
        if b.get("skip"):
            i += 1
            continue
        if b["kind"] == "tbl":
            tcount += 1
            out += render_table(b, f"tbl-{topic_slug}-{tcount}")
            i += 1
            continue
        for name in b.get("images", []):
            out.append(f'<fig><image href="../images/{name}"/></fig>')
        t = b["text"]
        if not t:
            i += 1
            continue
        if b["style"] == "ListParagraph" and b["num"]:
            tag = "ul" if fmts.get(b["num"], "bullet") == "bullet" else "ol"
            items = []
            while (i < len(blocks) and blocks[i]["kind"] == "p"
                   and blocks[i]["style"] == "ListParagraph"
                   and blocks[i]["num"] == b["num"]):
                items.append(blocks[i]["text"])
                i += 1
            out.append(f"<{tag}>")
            out += [f"  <li><p>{escape(x)}</p></li>" for x in items]
            out.append(f"</{tag}>")
            continue
        if CAUTION_RE.match(t):
            out.append(f"<caution><p>{escape(t)}</p></caution>")
        elif FIGURE_RE.match(t):
            out.append(f"<fig><title>{escape(t)}</title></fig>")
        else:
            out.append(f"<p>{escape(t)}</p>")
        i += 1
    return out


def build_sections(blocks):
    """Split blocks into a tree of sections on Heading1 / Heading2 / Heading3.

    Each heading opens a topic. A Heading 2 nests under the nearest Heading 1,
    and a Heading 3 nests under the nearest Heading 2 (or Heading 1 if the
    document has no Heading 2 in that chapter). Returns a list of top-level
    dicts; each dict has "children" holding its nested sections.
    """
    sections, stack, current = [], [], None
    for b in blocks:
        if b["kind"] == "p" and b["style"] in HEADING_LEVELS:
            if b["text"].lower() == "contents":  # TOC heading, generated by the map
                stack, current = [], None
                continue
            level = HEADING_LEVELS[b["style"]]
            node = {"level": level, "title": b["text"], "blocks": [], "children": []}
            del stack[level - 1:]  # close any open section at this level or deeper
            if level == 1:
                sections.append(node)
            else:
                if not stack:
                    raise SystemExit(f"{b['style']} '{b['text']}' has no heading above it")
                stack[-1]["children"].append(node)
            stack.append(node)
            current = node
        elif b["kind"] == "p" and b["style"].startswith("Heading"):
            raise SystemExit(f"Unsupported heading style {b['style']}: '{b['text']}'")
        elif current is not None:
            current["blocks"].append(b)
    return sections


def all_nodes(nodes):
    """Yield every section in the tree, parents before children."""
    for node in nodes:
        yield node
        yield from all_nodes(node["children"])


def write_topic(sec, fmts, topics_dir):
    slug = slugify(sec["title"])
    lines = ['<?xml version="1.0" encoding="utf-8"?>',
             '<!DOCTYPE topic PUBLIC "-//OASIS//DTD DITA Topic//EN" "topic.dtd">',
             f'<topic id="id-{slug}">',
             f"<title>{escape(sec['title'])}</title>",
             "<body>"]
    lines += render_body(sec["blocks"], fmts, slug)
    lines += ["</body>", "</topic>"]
    path = os.path.join(topics_dir, slug + ".dita")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return slug


def map_entries(nodes, indent):
    """topicref lines for nested sections; a section with children gets a closing tag."""
    out = []
    for node in nodes:
        href = f"../topics/{slugify(node['title'])}.dita"
        if node["children"]:
            out.append(f'{indent}<topicref href="{href}" locktitle="no">')
            out += map_entries(node["children"], indent + "    ")
            out.append(f"{indent}</topicref>")
        else:
            out.append(f'{indent}<topicref href="{href}" locktitle="no"/>')
    return out


def write_map(sections, main_title, maps_dir, map_name):
    lines = ['<?xml version="1.0" encoding="utf-8"?>',
             '<!DOCTYPE bookmap PUBLIC "-//OASIS//DTD DITA BookMap//EN" "bookmap.dtd">',
             f'<bookmap id="{map_name}" xml:lang="en-us">',
             "    <booktitle>",
             f"        <mainbooktitle>{escape(main_title)}</mainbooktitle>",
             "    </booktitle>",
             "    <frontmatter>",
             "        <booklists>",
             '            <toc navtitle="Contents"/>',
             "        </booklists>",
             "    </frontmatter>"]
    for sec in sections:
        href = f"../topics/{slugify(sec['title'])}.dita"
        lines += [f'    <chapter format="dita" href="{href}">',
                  "        <topicmeta>",
                  f"            <navtitle>{escape(sec['title'])}</navtitle>",
                  "        </topicmeta>"]
        lines += map_entries(sec["children"], "        ")
        lines.append("    </chapter>")
    lines.append("</bookmap>")
    path = os.path.join(maps_dir, map_name + ".ditamap")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return path


def copy_images(docx_path, blocks, images_dir):
    """Copy only the embedded images that the body actually references."""
    needed = {name for b in blocks for name in b.get("images", [])}
    if not needed:
        return 0
    os.makedirs(images_dir, exist_ok=True)
    zf = zipfile.ZipFile(docx_path)
    for name in sorted(needed):
        with open(os.path.join(images_dir, name), "wb") as f:
            f.write(zf.read("word/media/" + name))
    return len(needed)


def main():
    if len(sys.argv) not in (3, 4):
        raise SystemExit(__doc__)
    docx_path, out_dir = sys.argv[1], sys.argv[2]
    main_title = sys.argv[3] if len(sys.argv) == 4 else "User Manual"
    topics_dir = os.path.join(out_dir, "topics")
    maps_dir = os.path.join(out_dir, "maps")
    images_dir = os.path.join(out_dir, "images")
    os.makedirs(topics_dir, exist_ok=True)
    os.makedirs(maps_dir, exist_ok=True)

    blocks, fmts = load_blocks(docx_path)
    attach_captions(blocks)
    sections = build_sections(blocks)
    n_images = copy_images(docx_path, blocks, images_dir)

    written = []
    for node in all_nodes(sections):
        written.append(write_topic(node, fmts, topics_dir))

    map_name = slugify(os.path.splitext(os.path.basename(docx_path))[0])
    map_path = write_map(sections, main_title, maps_dir, map_name)

    # Well-formedness check on every file written.
    for name in os.listdir(topics_dir):
        ET.parse(os.path.join(topics_dir, name))
    ET.parse(map_path)
    print(f"Wrote {len(written)} topics to {topics_dir}")
    print(f"Copied {n_images} images to {images_dir}")
    print(f"Wrote map {map_path}")


if __name__ == "__main__":
    main()
