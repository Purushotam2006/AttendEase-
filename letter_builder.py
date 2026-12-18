"""Builds the NSS permission letter (.docx) from the reference template ``Letter.docx``.

Everything in the template stays byte-for-byte the same (letterhead, fonts, signature table,
department headings, page layout) EXCEPT:
  * the Subject line text,
  * the body paragraphs between "Respected Sir/Madam," and "Yours Obediently,",
  * the blank space under each department heading on pages 2 and 3, which is filled
    with the roll numbers of the students of that department.

The template is edited at XML level (not rebuilt), so the formatting is preserved exactly.
"""
import io
import re
import copy
import zipfile
from xml.sax.saxutils import escape

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XMLNS = "http://www.w3.org/XML/1998/namespace"


def q(tag):
    return f"{{{W}}}{tag}"


# Heading text in the letter (after "Dept. of") -> department value used in the student Excel sheets.
HEADING_TO_CODE = {
    "CSE": "CSE",
    "CST": "CST",
    "CAI": "CAI",
    "AI": "CAI",
    "ECE": "ECE",
    "AI&ML": "CAM",
    "CS": "CSC",
    "DS": "CSD",
    "EEE": "EEE",
    "CIVIL": "CIVIL",
    "AI&DS": "CAD",
}

# Column start positions of the three headings, measured from the left margin (twips),
# and the table geometry used for the roll-number blocks under the headings.
COL_WIDTHS = [3300, 3500, 2900]
BLOCK_MIN_HEIGHT = 5600  # twips (~3.9 in) - keeps two blocks per page like the template


def _text(el):
    return "".join(t.text or "" for t in el.iter(q("t")))


def _load(template_path):
    with zipfile.ZipFile(template_path) as z:
        entries = [(i, z.read(i.filename)) for i in z.infolist()]
    xml = next(data for info, data in entries if info.filename == "word/document.xml")
    return entries, etree.fromstring(xml)


def _find_body_paragraphs(body):
    """Return (greeting_index, closing_index, [body paragraph elements])."""
    children = list(body)
    greeting = closing = None
    for i, ch in enumerate(children):
        if ch.tag != q("p"):
            continue
        t = _text(ch).strip()
        if greeting is None and t.startswith("Respected"):
            greeting = i
        elif greeting is not None and t.startswith("Yours Obediently"):
            closing = i
            break
    if greeting is None or closing is None:
        raise ValueError("Template does not contain the expected greeting/closing lines.")
    paras = [c for c in children[greeting + 1:closing] if c.tag == q("p") and _text(c).strip()]
    return greeting, closing, paras


def read_template_defaults(template_path):
    """Return (subject, body_text) currently in the template, to prefill the form."""
    _, root = _load(template_path)
    body = root.find(q("body"))
    subject = ""
    for p in body.findall(q("p")):
        t = _text(p).strip()
        if t.startswith("Subject:"):
            subject = t[len("Subject:"):].strip()
            break
    _, _, paras = _find_body_paragraphs(body)
    return subject, "\n\n".join(_text(p).strip() for p in paras)


def _set_subject(body, subject):
    for p in body.findall(q("p")):
        if not _text(p).strip().startswith("Subject:"):
            continue
        runs = p.findall(q("r"))
        label_idx = next((i for i, r in enumerate(runs) if _text(r).strip() == "Subject:"), 0)
        tail = runs[label_idx + 1:]
        # tail = [" " spacer run, subject-text run, ...]; keep spacer, replace subject text.
        text_runs = [r for r in tail if _text(r).strip()]
        if text_runs:
            target = text_runs[0]
            for extra in text_runs[1:]:
                p.remove(extra)
        else:
            target = etree.SubElement(p, q("r"))
        for t in target.findall(q("t")):
            target.remove(t)
        t = etree.SubElement(target, q("t"))
        t.text = subject
        t.set(f"{{{XMLNS}}}space", "preserve")
        return
    raise ValueError("Template has no Subject line.")


def _set_body(body, body_text):
    greeting, closing, paras = _find_body_paragraphs(body)
    lines = [ln.strip() for ln in re.split(r"\r?\n", body_text or "") if ln.strip()]
    if not lines:
        lines = [""]
    proto = copy.deepcopy(paras[1] if len(paras) > 1 else paras[0])
    # keep the template's first-line indent exactly (Letter.docx indents the first paragraph with spaces)
    lead = re.match(r"\s*", _text(paras[0])).group(0)
    anchor = paras[0]
    new_elements = []
    for idx, line in enumerate(lines):
        p = copy.deepcopy(proto)
        for child in list(p):
            if child.tag != q("pPr"):
                p.remove(child)
        r = etree.SubElement(p, q("r"))
        t = etree.SubElement(r, q("t"))
        t.text = (lead + line) if idx == 0 else line
        t.set(f"{{{XMLNS}}}space", "preserve")
        new_elements.append(p)
    pos = list(body).index(anchor)
    for old in paras:
        body.remove(old)
    for k, el in enumerate(new_elements):
        body.insert(pos + k, el)


def _dept_rows(body):
    """Paragraphs on pages 2/3 that hold the department headings (page-1 signature rows are skipped)."""
    dept_paras = [p for p in body.findall(q("p")) if re.match(r"^\s*Dept\.?\s*of\b", _text(p))]
    first_cse = next((i for i, p in enumerate(dept_paras) if re.search(r"\bCSE\b", _text(p))), None)
    second_cse = next((i for i, p in enumerate(dept_paras)
                       if i > (first_cse or 0) and re.search(r"\bCSE\b", _text(p))), None)
    return dept_paras[second_cse:] if second_cse is not None else []


def _heading_labels(p):
    parts = [x.strip() for x in re.split(r"(?=Dept\.?\s*of)", _text(p)) if x.strip()]
    codes = []
    for part in parts:
        m = re.match(r"Dept\.?\s*of\s*(.+)$", part, re.I)
        short = re.sub(r"\s+", "", m.group(1)).upper() if m else ""
        codes.append(HEADING_TO_CODE.get(short))
    return codes


def _is_empty_table(el):
    """A leftover roll-number table from an earlier letter (no text in it)."""
    return el.tag == q("tbl") and not _text(el).strip()


def _is_blank_paragraph(el):
    if el.tag != q("p"):
        return False
    if _text(el).strip():
        return False
    return not (el.findall(f".//{q('drawing')}") or el.findall(f".//{q('pict')}") or el.findall(f".//{q('sectPr')}"))


def _roll_cell(rolls, width):
    paras = []
    per_line = 1 if len(rolls) <= 22 else 2
    lines = [", ".join(rolls[i:i + per_line]) for i in range(0, len(rolls), per_line)] or [""]
    for line in lines:
        paras.append(
            '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            '<w:r><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>'
            f'<w:t xml:space="preserve">{escape(line)}</w:t></w:r></w:p>'
        )
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{"".join(paras)}</w:tc>'


def _roll_table(columns):
    total = sum(COL_WIDTHS)
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in COL_WIDTHS)
    cells = "".join(_roll_cell(columns[i] if i < len(columns) else [], COL_WIDTHS[i]) for i in range(len(COL_WIDTHS)))
    xml = (
        f'<w:tbl xmlns:w="{W}"><w:tblPr><w:tblW w:w="{total}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>'
        f'<w:tblGrid>{grid}</w:tblGrid><w:tr><w:trPr><w:trHeight w:val="{BLOCK_MIN_HEIGHT}" w:hRule="atLeast"/></w:trPr>{cells}</w:tr></w:tbl>'
    )
    return etree.fromstring(xml)


def _page_break_before(p):
    ppr = p.find(q("pPr"))
    if ppr is None:
        ppr = etree.Element(q("pPr"))
        p.insert(0, ppr)
    if ppr.find(q("pageBreakBefore")) is None:
        ppr.insert(0, etree.Element(q("pageBreakBefore")))


def _fill_departments(body, rolls_by_code):
    rows = _dept_rows(body)
    placed = 0
    for n, row in enumerate(rows):
        codes = _heading_labels(row)
        columns = []
        for code in codes:
            lst = sorted(rolls_by_code.get(code, [])) if code else []
            placed += len(lst)
            columns.append(lst)
        # Remove the blank spacer paragraphs below this heading (never the document's final paragraph).
        sib = row.getnext()
        while sib is not None and (_is_blank_paragraph(sib) or _is_empty_table(sib)):
            nxt = sib.getnext()
            if nxt is None or nxt.tag == q("sectPr"):
                break
            body.remove(sib)
            sib = nxt
        row.addnext(_roll_table(columns))
    # Keep the template's 3-page structure stable: page 2 starts at the first row, page 3 at the third.
    if rows:
        _page_break_before(rows[0])
    if len(rows) >= 3:
        _page_break_before(rows[2])
    return placed


def _table_xml(rows_xml):
    total = sum(COL_WIDTHS)
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in COL_WIDTHS)
    return etree.fromstring(
        f'<w:tbl xmlns:w="{W}"><w:tblPr><w:tblW w:w="{total}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>'
        f'<w:tblGrid>{grid}</w:tblGrid>{rows_xml}</w:tbl>')


def _heading_cell(text, width):
    inner = (f'<w:p><w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>') if text else '<w:p/>'
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{inner}</w:tc>'


def _heading_row(names):
    cells = "".join(_heading_cell(f"Dept. of {names[i]}" if i < len(names) else "", COL_WIDTHS[i]) for i in range(len(COL_WIDTHS)))
    return f"<w:tr>{cells}</w:tr>"


def _roll_row(columns):
    cells = "".join(_roll_cell(columns[i] if i < len(columns) else [], COL_WIDTHS[i]) for i in range(len(COL_WIDTHS)))
    return f'<w:tr><w:trPr><w:trHeight w:val="{BLOCK_MIN_HEIGHT}" w:hRule="atLeast"/></w:trPr>{cells}</w:tr>'


def _blank_paragraph():
    return etree.fromstring(f'<w:p xmlns:w="{W}"/>')


def _page_start_paragraph():
    # invisible paragraph that starts a new page (a table cannot carry pageBreakBefore itself)
    return etree.fromstring(
        f'<w:p xmlns:w="{W}"><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>')


def _add_extra_departments(body, extra, rolls_by_code):
    """Departments added in the app (not in the template): a heading after the last HOD-signature row on
    page 1, and heading + roll numbers after the last department block of the roll-number pages."""
    if not extra:
        return 0
    dept_paras = [p for p in body.findall(q("p")) if re.match(r"^\s*Dept\.?\s*of\b", _text(p))]
    first_cse = next((i for i, p in enumerate(dept_paras) if re.search(r"\bCSE\b", _text(p))), None)
    second_cse = next((i for i, p in enumerate(dept_paras) if i > (first_cse or 0) and re.search(r"\bCSE\b", _text(p))), None)
    chunks = [extra[i:i + 3] for i in range(0, len(extra), 3)]
    # 1) page 1: after the last department row of the signature list
    page1 = dept_paras[:second_cse] if second_cse is not None else dept_paras
    if page1:
        anchor = page1[-1]
        for chunk in chunks:
            for el in (_blank_paragraph(), _blank_paragraph(), _table_xml(_heading_row([d["name"] for d in chunk]))):
                anchor.addnext(el)
                anchor = el
        # the template's blank spacer paragraphs after the signature list would spill onto an empty page now
        # that page 1 is fuller: drop them (the next heading starts its own page anyway)
        nxt = anchor.getnext()
        while nxt is not None and _is_blank_paragraph(nxt) and nxt.find(f".//{q('pageBreakBefore')}") is None:
            following = nxt.getnext()
            body.remove(nxt)
            nxt = following
    # 2) roll-number pages: after the last block (its roll table follows the last heading row)
    rows = dept_paras[second_cse:] if second_cse is not None else []
    placed = 0
    if rows:
        anchor = rows[-1].getnext() if (rows[-1].getnext() is not None and rows[-1].getnext().tag == q("tbl")) else rows[-1]
        for i, chunk in enumerate(chunks):
            columns = []
            for d in chunk:
                lst = sorted(rolls_by_code.get(d["code"], []))
                placed += len(lst)
                columns.append(lst)
            elements = ([_page_start_paragraph()] if i % 2 == 0 else [])
            elements.append(_table_xml(_heading_row([d["name"] for d in chunk]) + _roll_row(columns)))
            for el in elements:
                anchor.addnext(el)
                anchor = el
    return placed


STANDARD_NAMES = ["CSE", "CST", "CAI", "CS", "ECE", "DS", "AI&ML", "EEE", "CIVIL", "AI&DS"]


def _rebuild_departments(body, depts, rolls_by_code):
    """Used when some of the standard departments are NOT selected for the letter: the department sections
    (HOD-signature list on page 1 and the roll-number pages) are rebuilt for exactly the selected departments."""
    dept_paras = [p for p in body.findall(q("p")) if re.match(r"^\s*Dept\.?\s*of\b", _text(p))]
    if not dept_paras:
        return 0
    anchor = dept_paras[0].getprevious()
    el = dept_paras[0]
    while el is not None and el.tag != q("sectPr"):          # drop the old department sections
        nxt = el.getnext()
        body.remove(el)
        el = nxt
    sect = body.find(q("sectPr"))
    chunks = [depts[i:i + 3] for i in range(0, len(depts), 3)]
    new = []
    for chunk in chunks:                                      # page 1: heading rows with signature space between
        new += [_blank_paragraph(), _blank_paragraph(), _table_xml(_heading_row([d["name"] for d in chunk]))]
    placed = 0
    for i, chunk in enumerate(chunks):                        # roll-number pages: 2 blocks per page
        columns = []
        for d in chunk:
            lst = sorted(rolls_by_code.get(d["code"], []))
            placed += len(lst)
            columns.append(lst)
        if i % 2 == 0:
            new.append(_page_start_paragraph())
        new.append(_table_xml(_heading_row([d["name"] for d in chunk]) + _roll_row(columns)))
    new.append(_blank_paragraph())                            # a document must end with a paragraph
    for e in new:
        if sect is not None:
            sect.addprevious(e)
        else:
            body.append(e)
    return placed


def build_letter(template_path, subject, body_text, rolls_by_code, extra_departments=None, departments=None):
    """Return the finished letter as .docx bytes. ``rolls_by_code`` maps Excel dept code -> list of roll numbers."""
    entries, root = _load(template_path)
    body = root.find(q("body"))
    _set_subject(body, subject.strip())
    _set_body(body, body_text)
    if departments is None:
        placed = _fill_departments(body, rolls_by_code)
        placed += _add_extra_departments(body, extra_departments or [], rolls_by_code)
    else:
        std_selected = {d["name"] for d in departments if d.get("builtin")}
        if std_selected == set(STANDARD_NAMES):
            # every standard department selected: the template sections stay exactly as they are,
            # added departments go at the end of the HOD list and of the roll-number pages
            placed = _fill_departments(body, rolls_by_code)
            placed += _add_extra_departments(body, [d for d in departments if not d.get("builtin")], rolls_by_code)
        else:
            placed = _rebuild_departments(body, departments, rolls_by_code)
    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in entries:
            if info.filename == "word/document.xml":
                data = new_xml
            z.writestr(info.filename, data)
    return out.getvalue(), placed
