"""Final 22: Word -> PDF for the Letter. Uses LibreOffice when the server has it (best fidelity); otherwise a built-in
renderer (reportlab) that reproduces the letter's text and tables."""
import io
import os
import shutil
import subprocess
import tempfile


def docx_to_pdf(data):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            with tempfile.TemporaryDirectory() as tmp:
                src = os.path.join(tmp, "letter.docx")
                with open(src, "wb") as fh: fh.write(data)
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, src],
                               check=True, timeout=90, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                               env={**os.environ, "HOME": tmp})
                out = os.path.join(tmp, "letter.pdf")
                if os.path.exists(out):
                    with open(out, "rb") as fh: return io.BytesIO(fh.read())
        except Exception:
            pass                                                  # fall back to the built-in renderer
    return _builtin(data)


def _esc(s):
    return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _builtin(data):
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph as DocPara
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table as RLTable, TableStyle
    doc = Document(io.BytesIO(data)); ss = getSampleStyleSheet()
    base = ParagraphStyle("b", parent=ss["Normal"], fontName="Times-Roman", fontSize=11, leading=14)
    cell = ParagraphStyle("c", parent=base, fontSize=9.5, leading=11.5)
    story = []

    def para(p, style=base):
        runs = []
        for r in p.runs:
            t = _esc(r.text).replace("\n", "<br/>")
            if not t: continue
            if r.bold: t = f"<b>{t}</b>"
            if r.italic: t = f"<i>{t}</i>"
            if r.underline: t = f"<u>{t}</u>"
            runs.append(t)
        text = "".join(runs) or _esc(p.text)
        al = {1: 1, 2: 2, 3: 4}.get(int(p.alignment) if p.alignment is not None else 0, 0)
        return Paragraph(text or "&nbsp;", ParagraphStyle("p", parent=style, alignment=al))

    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            p = DocPara(el, doc)
            if 'w:br w:type="page"' in el.xml or 'w:lastRenderedPageBreak' in el.xml and False: story.append(PageBreak())
            story.append(para(p))
        elif tag == "tbl":
            t = Table(el, doc); data_rows = []
            for r in t.rows:
                seen, line = set(), []
                for tc in r._tr.tc_lst:
                    if id(tc) in seen: continue
                    seen.add(id(tc))
                    from docx.table import _Cell
                    c = _Cell(tc, t)
                    line.append([para(p, cell) for p in c.paragraphs] or "")
                data_rows.append(line)
            if data_rows:
                width = max(len(r) for r in data_rows)
                data_rows = [r + [""] * (width - len(r)) for r in data_rows]
                rt = RLTable(data_rows, colWidths=[(A4[0] - 3.6 * cm) / width] * width, repeatRows=0)
                rt.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.black), ("VALIGN", (0, 0), (-1, -1), "TOP")]))
                story += [rt, Spacer(1, 6)]
    bio = io.BytesIO()
    SimpleDocTemplate(bio, pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm).build(story or [Paragraph("Empty letter", base)])
    bio.seek(0)
    return bio
