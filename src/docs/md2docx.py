"""Convert the report Markdown into a .docx formatted to ITMO rules (stdlib only).

usage: python3 -I md2docx.py <profile: vkr|thesis> <in.md> <out.docx> [title.json] [pages.json]

pages.json maps heading text to its page number for the contents; without it the contents
get unique placeholders @@01, @@02, ... that tocpages.py resolves from a rendered PDF.

Markdown subset:
  # 1 Section / # ВВЕДЕНИЕ        H1 (numbered section or unnumbered structural element)
  ## 1.1 Subsection, ### 1.1.1     H2, H3
  [[TOC]]                          table of contents field
  - item / 1. item                 list items: "– item" / "1) item"
  Таблица N – Name + pipe table    table with its caption
  ![Рисунок N – Name](path.png)    centred picture with the caption below
  **bold**, `code`, [text](url)    inline; links keep only their text
"""
import json
import os
import re
import struct
import sys
import zipfile
from xml.sax.saxutils import escape

PROFILE, SRC, OUT = sys.argv[1:4]
TITLE = json.load(open(sys.argv[4], encoding="utf-8")) if len(sys.argv) > 4 else None
PAGES = json.load(open(sys.argv[5], encoding="utf-8")) if len(sys.argv) > 5 else {}
BASE = os.path.dirname(os.path.abspath(SRC))

P = {
    "vkr": dict(size=28, line=360, first=709, margins=(1134, 850, 1134, 1701), table_size=24, numbers=True),
    "thesis": dict(size=24, line=240, first=567, margins=(1134, 1133, 1276, 1134), table_size=22, numbers=False),
}[PROFILE]
TEXT_W_EMU = int((11906 - P["margins"][1] - P["margins"][3]) / 1440 * 914400)

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
NS = (f'{W} {R} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')

images = []  # (rid, target, path)


def runs(text, base_rpr=""):
    """Inline markdown to runs: **bold**, `code`, [text](url)."""
    text = re.sub(r"\[([^\]]+)\]\((?:https?://|\.\./|\./|#)[^)]*\)", r"\1", text)
    out = []
    for part in re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", text):
        if not part:
            continue
        rpr = base_rpr
        if part.startswith("**") and part.endswith("**"):
            part, rpr = part[2:-2], rpr + "<w:b/>"
        elif part.startswith("`") and part.endswith("`"):
            part, rpr = part[1:-1], rpr + '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>'
        rp = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
        out.append(f'<w:r>{rp}<w:t xml:space="preserve">{escape(part)}</w:t></w:r>')
    return "".join(out)


def para(text, style=None, jc=None, ind=None, keep=False, rpr="", spacing=None, page_break=False):
    ppr = ""
    if style:
        ppr += f'<w:pStyle w:val="{style}"/>'
    if keep:
        ppr += "<w:keepNext/>"
    if page_break:
        ppr += "<w:pageBreakBefore/>"
    if spacing:
        ppr += spacing
    if ind is not None:
        ppr += ind
    if jc:
        ppr += f'<w:jc w:val="{jc}"/>'
    return f"<w:p><w:pPr>{ppr}</w:pPr>{runs(text, rpr)}</w:p>"


def png_size(path):
    with open(path, "rb") as f:
        head = f.read(24)
    return struct.unpack(">II", head[16:24])


def picture(path, caption):
    full = os.path.normpath(os.path.join(BASE, path))
    w, h = png_size(full)
    cx = min(TEXT_W_EMU, int(w / 150 * 914400))  # diagrams are rendered at 150 dpi
    cy = int(cx * h / w)
    max_h = int(8.6 * 914400)
    if cy > max_h:
        cy, cx = max_h, int(max_h * w / h)
    rid = f"rIdImg{len(images) + 1}"
    images.append((rid, f"media/image{len(images) + 1}.png", full))
    n = len(images)
    drawing = (
        f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:docPr id="{n}" name="Picture {n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/>'
        '</wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{n}" name="image{n}.png"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
    return (f'<w:p><w:pPr><w:pStyle w:val="Picture"/><w:keepNext/></w:pPr>{drawing}</w:p>'
            + para(caption, "FigureCaption"))


def em(word):
    """Rough Times New Roman width of a word in em."""
    w = 0.0
    for c in word:
        if c.isupper():
            w += 0.7
        elif "а" <= c.lower() <= "я" or c in "ёЁ":
            w += 0.52
        elif c in ",.;:()«»-–'\"":
            w += 0.3
        else:
            w += 0.46
    return w


def col_widths(rows, width):
    """Every column gets room for its longest word, the rest goes to columns with more text."""
    pt = P["table_size"] / 2
    mins, want = [], []
    for j in range(len(rows[0])):
        cells = [r[j].strip() for r in rows if j < len(r)]
        longest = max((em(w) for c in cells for w in c.split()), default=1)
        mins.append((longest * pt + 9) * 20)  # cell margins and a little slack, in twips
        want.append(sum(len(c) for c in cells) / len(cells))
    if sum(mins) >= width:
        return [int(width * m / sum(mins)) for m in mins]
    extra = width - sum(mins)
    return [int(m + extra * w / sum(want)) for m, w in zip(mins, want)]


def table(rows):
    ncol = len(rows[0])
    width = 11906 - P["margins"][1] - P["margins"][3]
    cols = col_widths(rows, width)
    border = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                     for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    out = [f'<w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/><w:tblBorders>{border}</w:tblBorders>'
           '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/>'
           '</w:tblCellMar></w:tblPr><w:tblGrid>' + "".join(f'<w:gridCol w:w="{c}"/>' for c in cols) + "</w:tblGrid>"]
    small = len(rows) <= 9  # keep a short table on one page together with its caption
    for i, row in enumerate(rows):
        cells = []
        keep = small and i < len(rows) - 1
        for j, cell in enumerate(row):
            head = i == 0
            short = re.fullmatch(r"[+−-]|\d+", cell.strip())
            jc = "center" if head or short else "left"
            style = "TableHead" if head else "TableText"
            cells.append(f'<w:tc><w:tcPr><w:tcW w:w="{cols[j]}" w:type="dxa"/>'
                         f'<w:vAlign w:val="{"center" if head else "top"}"/></w:tcPr>'
                         + para(cell.strip(), style, jc=jc, keep=keep) + "</w:tc>")
        hdr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" if i == 0 else "<w:trPr><w:cantSplit/></w:trPr>"
        out.append(f"<w:tr>{hdr}{''.join(cells)}</w:tr>")
    out.append("</w:tbl>")
    return "".join(out) + para("", "TableAfter")


def toc_entries(md):
    """Level 1 and 2 headings after the contents heading, in order."""
    out = []
    for ln in md.splitlines():
        m = re.match(r"^(#{1,2}) (.+)$", ln.rstrip())
        if m and m.group(2).strip() != "СОДЕРЖАНИЕ":
            out.append((len(m.group(1)), m.group(2).strip()))
    return out


def toc(entries):
    """Contents as a TOC field whose result is already filled, so viewers that do not update fields show it."""
    paras = []
    for n, (level, text) in enumerate(entries, start=1):
        page = str(PAGES.get(text, f"@@{n:02d}"))
        head = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>') if n == 1 else ""
        tail = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if n == len(entries) else ""
        paras.append(f'<w:p><w:pPr><w:pStyle w:val="TOC{level}"/></w:pPr>{head}{runs(text)}'
                     f'<w:r><w:tab/></w:r><w:r><w:t>{page}</w:t></w:r>{tail}</w:p>')
    return "".join(paras)


def title_page(t):
    out = []
    for line in t.get("top", []):
        out.append(para(line, "TitleLine"))
    out += [para("", "TitleLine")] * t.get("gap1", 6)
    kind = t["kind"] if isinstance(t["kind"], list) else [t["kind"]]
    for n, line in enumerate(kind):
        out.append(para(line, "TitleLine", rpr="<w:b/>" if n == 0 else ""))
    out.append(para("", "TitleLine"))
    out.append(para(t["theme"], "TitleLine", rpr="<w:b/>"))
    out += [para("", "TitleLine")] * t.get("gap2", 5)
    for line in t.get("people", []):
        out.append(para(line, "TitleRight"))
    out += [para("", "TitleLine")] * t.get("gap3", 6)
    out.append(para(t["city"], "TitleLine"))
    return "".join(out)


def convert(md):
    body, lines, i = [], md.splitlines(), 0
    first_h1 = TITLE is None
    in_refs = False  # the reference list keeps "1." numbering, other lists use "1)"
    no_indent = False  # abbreviations and terms are written without a paragraph indent
    after_appendix = False  # the line after "ПРИЛОЖЕНИЕ X" is the appendix title
    while i < len(lines):
        ln = lines[i].rstrip()
        if not ln.strip() or ln.strip().startswith("<!--"):
            i += 1
            continue
        if ln.strip() == "[[TOC]]":
            body.append(toc(toc_entries(md)))
            i += 1
            continue
        m = re.match(r"^(#{1,3}) (.+)$", ln)
        if m:
            level, text = len(m.group(1)), m.group(2).strip()
            in_refs = "источник" in text.lower()
            no_indent = "СОКРАЩЕНИЙ" in text.upper() or "ТЕРМИНЫ" in text.upper()
            after_appendix = text.upper().startswith("ПРИЛОЖЕНИЕ")
            if PROFILE == "thesis":
                body.append(para(text, "ThesisTitle"))
            elif level == 1:
                numbered = bool(re.match(r"^\d", text))
                body.append(para(text, "Heading1" if numbered else "StructHeading", page_break=not first_h1))
                first_h1 = False
            else:
                body.append(para(text, f"Heading{level}"))
            i += 1
            continue
        img = re.match(r"^!\[([^\]]+)\]\(([^)]+)\)$", ln.strip())
        if img:
            body.append(picture(img.group(2), img.group(1)))
            i += 1
            continue
        nxt = i + 1
        while nxt < len(lines) and not lines[nxt].strip():
            nxt += 1
        if re.match(r"^Таблица [\dА-Я]+(\.\d+)? – ", ln) and nxt < len(lines) and lines[nxt].startswith("|"):
            body.append(para(ln.strip(), "TableCaption", keep=True))
            i = nxt
            rows = []
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r"\s*:?-{3,}:?\s*", c) for c in cells):
                    rows.append([c.replace("\\|", "|") for c in cells])
                i += 1
            body.append(table(rows))
            continue
        li = re.match(r"^(\s*)(- |\d+\. )(.+)$", ln)
        if li:
            marker = "– " if li.group(2) == "- " else (li.group(2) if in_refs else li.group(2).replace(".", ")"))
            text = li.group(3)
            i += 1
            while i < len(lines) and lines[i].startswith("  ") and lines[i].strip() and not re.match(r"^\s*(- |\d+\. )", lines[i]):
                text += " " + lines[i].strip()
                i += 1
            body.append(para(marker + text, "ListItem"))
            continue
        text = ln.strip()
        in_refs = in_refs or "Список использованных источников" in text
        i += 1
        while i < len(lines) and lines[i].strip() and not re.match(r"^(#|!\[|- |\d+\. |\||\[\[)", lines[i]):
            text += " " + lines[i].strip()
            i += 1
        style = "NoIndent" if no_indent else "Plain"
        if after_appendix:
            style, after_appendix = "AppendixTitle", False
        if PROFILE == "thesis":
            if text.startswith("УДК"):
                style = "ThesisUdk"
            elif text.startswith("**") and text.endswith("**") or text.startswith("Научный руководитель") or text == "(ИТМО)":
                style = "ThesisCenter"
        body.append(para(text, style))
    return "".join(body)


def styles():
    sz, line, first = P["size"], P["line"], P["first"]
    tsz = P["table_size"]

    def st(sid, name, ppr="", rpr="", based="Normal", outline=None):
        ol = f'<w:outlineLvl w:val="{outline}"/>' if outline is not None else ""
        return (f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="{sid}"><w:name w:val="{name}"/>'
                f'<w:basedOn w:val="{based}"/><w:qFormat/><w:pPr>{ppr}{ol}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')

    single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
    noind = '<w:ind w:firstLine="0"/>'
    parts = [
        f'<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
        f'w:eastAsia="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        '<w:lang w:val="ru-RU"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>'
        f'<w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>',
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>'
        f'<w:pPr><w:ind w:firstLine="{first}"/><w:jc w:val="both"/></w:pPr></w:style>',
        st("Plain", "Body Text ITMO"),
        st("ListItem", "List ITMO"),
        st("NoIndent", "No indent ITMO", f'{noind}<w:jc w:val="left"/>'),
        st("AppendixTitle", "Appendix title ITMO", f'<w:keepNext/>{noind}<w:jc w:val="center"/>', "<w:b/>"),
        st("Heading1", "heading 1", f'<w:keepNext/><w:ind w:firstLine="{first}"/><w:jc w:val="left"/>',
           "<w:b/><w:caps/>", outline=0),
        st("StructHeading", "Structural heading", f'<w:keepNext/>{noind}<w:jc w:val="center"/>', "<w:b/><w:caps/>", outline=0),
        st("Heading2", "heading 2", f'<w:keepNext/><w:ind w:firstLine="{first}"/><w:jc w:val="left"/>', "<w:b/>", outline=1),
        st("Heading3", "heading 3", f'<w:keepNext/><w:ind w:firstLine="{first}"/><w:jc w:val="left"/>', "", outline=2),
        st("Picture", "Picture ITMO", f'{noind}<w:jc w:val="center"/>'),
        st("FigureCaption", "Figure caption ITMO", f'{single}{noind}<w:jc w:val="center"/>'
           '<w:spacing w:before="0" w:after="240" w:line="240" w:lineRule="auto"/>'),
        st("TableCaption", "Table caption ITMO", f'{single}{noind}<w:jc w:val="left"/>'),
        st("TableHead", "Table head ITMO", f'{single}{noind}', f'<w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/>'),
        st("TableText", "Table text ITMO", f'{single}{noind}', f'<w:sz w:val="{tsz}"/><w:szCs w:val="{tsz}"/>'),
        st("TableAfter", "After table ITMO", single, '<w:sz w:val="12"/>'),
        st("TOC1", "toc 1", f'{noind}<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9355"/></w:tabs>'),
        st("TOC2", "toc 2", '<w:ind w:left="284" w:firstLine="0"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9355"/></w:tabs>'),
        st("TitleLine", "Title line", f'{single}{noind}<w:jc w:val="center"/>'),
        st("TitleRight", "Title right", f'{single}<w:ind w:left="4536" w:firstLine="0"/><w:jc w:val="left"/>'),
        st("ThesisTitle", "Thesis title", f'{noind}<w:jc w:val="center"/><w:spacing w:before="120" w:after="120"/>', "<w:b/>"),
        st("ThesisUdk", "Thesis UDK", f'{noind}<w:jc w:val="left"/>'),
        st("ThesisCenter", "Thesis centre", f'{noind}<w:jc w:val="center"/>'),
    ]
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles {W}>{"".join(parts)}</w:styles>'


def main():
    md = open(SRC, encoding="utf-8").read()
    body = (title_page(TITLE) if TITLE else "") + convert(md)
    top, right, bottom, left = P["margins"]
    footer_ref = '<w:footerReference w:type="default" r:id="rIdFooter"/>' if P["numbers"] else ""
    title_pg = "<w:titlePg/>" if P["numbers"] and TITLE else ""
    sect = (f'<w:sectPr>{footer_ref}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="{top}" w:right="{right}" '
            f'w:bottom="{bottom}" w:left="{left}" w:header="709" w:footer="709" w:gutter="0"/>{title_pg}</w:sectPr>')
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {NS}><w:body>{body}{sect}'
                '</w:body></w:document>')
    footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr {W}><w:p><w:pPr><w:ind w:firstLine="0"/>'
              '<w:jc w:val="center"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">'
              ' PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r>'
              '<w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
    settings = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings {W}>'
                + ('<w:updateFields w:val="true"/>' if "[[TOC]]" in md else "")
                + '<w:defaultTabStop w:val="709"/><w:characterSpacingControl w:val="doNotCompress"/></w:settings>')
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    doc_rels = [("rIdStyles", "styles", "styles.xml"), ("rIdSettings", "settings", "settings.xml")]
    if P["numbers"]:
        doc_rels.append(("rIdFooter", "footer", "footer1.xml"))
    doc_rels += [(rid, "image", target) for rid, target, _ in images]
    rels_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(f'<Relationship Id="{i}" Type="{rel}{t}" Target="{g}"/>' for i, t, g in doc_rels)
                + "</Relationships>")
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/'
          'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
          'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" '
          'ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="'
          'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/'
          'settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
          + ('<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.'
             'wordprocessingml.footer+xml"/>' if P["numbers"] else "")
          + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-'
          'properties+xml"/></Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.'
                 'openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.'
                 'openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                 '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/'
                 'core-properties" Target="docProps/core.xml"/></Relationships>')
    core = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.'
            'openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
            '<dc:creator>Игорь Яковлев</dc:creator><dc:title>ВКР</dc:title></cp:coreProperties>')
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("docProps/core.xml", core)
        z.writestr("word/document.xml", document)
        z.writestr("word/styles.xml", styles())
        z.writestr("word/settings.xml", settings)
        z.writestr("word/_rels/document.xml.rels", rels_xml)
        if P["numbers"]:
            z.writestr("word/footer1.xml", footer)
        for _, target, path in images:
            z.write(path, "word/" + target)
    print("written", OUT, os.path.getsize(OUT), "bytes,", len(images), "images")


if __name__ == "__main__":
    main()
