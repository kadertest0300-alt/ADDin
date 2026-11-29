#!/usr/bin/env python3
"""Erzeugt aus einer alten DocKit eine leere Basisvorlage nach den Formalia.

Übernimmt Deckblatt (mit Logo), Seitenränder und Eigenständigkeitserklärung aus
der alten Arbeit, löscht alle alten Inhalte und legt an:
  Deckblatt, Inhaltsverzeichnis, Bearbeitungsanteile, Abkürzungs-, Abbildungs-
  und Tabellenverzeichnis, Textteil (Startmarke für das Add-in),
  Literaturverzeichnis, Anhang, Hilfsmittelverzeichnis, Eigenständigkeitserklärung.

Formatvorlagen (Standardwerte):
  Times New Roman 12 pt, Zeilenabstand 1,5, Blocksatz; Überschrift 1: 16 pt,
  Überschrift 2: 14 pt; Fußnoten 10 pt einzeilig; Ränder o 3,0 / u 2,0 / l 3,5 / r 2,5 cm.

Aufruf:
    python3 make_template.py alte_arbeit.docx deckblatt.json -o RH_Vorlage.docx
"""
from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "Times New Roman"
TEXT_START_MARK = "[TEXTTEIL – hier Kapitel mit dem Add-in einfügen]"
BIB_MARK = "[LITERATURVERZEICHNIS – hier mit dem Add-in einfügen]"


# ---------------------------------------------------------------- Helfer
def set_font(style_or_run_font, size=None, bold=None, italic=None):
    f = style_or_run_font
    f.name = FONT
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    f.color.rgb = RGBColor(0, 0, 0)


def force_rfonts(style):
    """Theme-Schriften entfernen, damit überall Times New Roman gilt."""
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in list(rfonts.attrib):
        if "Theme" in attr:
            del rfonts.attrib[attr]
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), FONT)


def get_or_add_style(doc, name, kind=WD_STYLE_TYPE.PARAGRAPH, base="Normal"):
    try:
        return doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(name, kind)
        if base:
            st.base_style = doc.styles[base]
        st.quick_style = True
        return st


def para_fmt(style, *, align=None, spacing=None, before=None, after=None, keep_next=None, first=None, left=None, outline=None):
    pf = style.paragraph_format
    if align is not None:
        pf.alignment = align
    if spacing == 1.5:
        pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    elif spacing == 1.0:
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if before is not None:
        pf.space_before = Pt(before)
    if after is not None:
        pf.space_after = Pt(after)
    if keep_next is not None:
        pf.keep_with_next = keep_next
    if first is not None:
        pf.first_line_indent = Cm(first)
    if left is not None:
        pf.left_indent = Cm(left)
    if outline is not None:
        ppr = style.element.get_or_add_pPr()
        for old in ppr.findall(qn("w:outlineLvl")):
            ppr.remove(old)
        ol = OxmlElement("w:outlineLvl")
        ol.set(qn("w:val"), str(outline))
        ppr.append(ol)


def drop_numbering(style):
    ppr = style.element.get_or_add_pPr()
    for n in ppr.findall(qn("w:numPr")):
        ppr.remove(n)


def add_field(paragraph, instr: str, placeholder: str = ""):
    """Fügt ein komplexes Word-Feld ein (TOC, PAGE, ...)."""
    def fld(t):
        r = OxmlElement("w:r")
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), t)
        if t == "begin":
            fc.set(qn("w:dirty"), "true")
        r.append(fc)
        return r

    p = paragraph._p
    p.append(fld("begin"))
    r = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r.append(it)
    p.append(r)
    p.append(fld("separate"))
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = placeholder
    r.append(t)
    p.append(r)
    p.append(fld("end"))


def set_text_keep_format(paragraph, text: str):
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r.text = ""


def page_break_before(paragraph):
    paragraph.paragraph_format.page_break_before = True


def table_borders_booktabs(table):
    """Linie oben, unter dem Kopf und unten – wie im Wissenschaftssatz üblich."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, val in (("top", "single"), ("left", "nil"), ("bottom", "single"), ("right", "nil"), ("insideH", "nil"), ("insideV", "nil")):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), val)
        if val != "nil":
            e.set(qn("w:sz"), "8")
            e.set(qn("w:color"), "000000")
        borders.append(e)
    tblPr.append(borders)
    # Linie unter der Kopfzeile
    for cell in table.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        b = OxmlElement("w:tcBorders")
        e = OxmlElement("w:bottom")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
        tcPr.append(b)


def fill_table(doc, rows, header=True, widths=None):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = val
            for p in cell.paragraphs:
                p.style = doc.styles["Tabelleninhalt"]
                if header and i == 0:
                    for r in p.runs:
                        r.bold = True
            if widths:
                cell.width = Cm(widths[j])
    table_borders_booktabs(t)
    return t


def footer_page_number(section, fmt: str, start: int | None):
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    if start is not None:
        pg.set(qn("w:start"), str(start))
    sectPr.append(pg)
    section.footer.is_linked_to_previous = False
    fp = section.footer.paragraphs[0] if section.footer.paragraphs else section.footer.add_paragraph()
    for r in list(fp.runs):
        r._r.getparent().remove(r._r)
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_field(fp, "PAGE", "1")
    for r in fp.runs:
        set_font(r.font, 12)


# ---------------------------------------------------------------- Aufbau
def configure_styles(doc):
    # Dokumentstandard
    normal = doc.styles["Normal"]
    set_font(normal.font, 12)
    force_rfonts(normal)
    para_fmt(normal, align=WD_ALIGN_PARAGRAPH.JUSTIFY, spacing=1.5, before=0, after=6)

    for name, size, before, after in (("Heading 1", 16, 18, 12), ("Heading 2", 14, 12, 6), ("Heading 3", 12, 12, 6)):
        st = doc.styles[name]
        set_font(st.font, size, bold=True, italic=False)
        force_rfonts(st)
        drop_numbering(st)
        para_fmt(st, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.5, before=before, after=after, keep_next=True, first=0, left=0)

    # Verzeichnistitel: sieht aus wie Ü1, erscheint aber nicht im Inhaltsverzeichnis
    vt = get_or_add_style(doc, "Verzeichnistitel")
    set_font(vt.font, 16, bold=True)
    force_rfonts(vt)
    para_fmt(vt, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.5, before=0, after=12, keep_next=True)

    fn = get_or_add_style(doc, "footnote text")
    set_font(fn.font, 10)
    force_rfonts(fn)
    para_fmt(fn, align=WD_ALIGN_PARAGRAPH.JUSTIFY, spacing=1.0, before=0, after=0, first=0)

    cap = get_or_add_style(doc, "Caption")
    set_font(cap.font, 11, bold=True, italic=False)
    force_rfonts(cap)
    para_fmt(cap, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.0, before=12, after=6, keep_next=True)

    q = get_or_add_style(doc, "Quellenangabe")
    set_font(q.font, 10, italic=False)
    force_rfonts(q)
    para_fmt(q, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.0, before=4, after=12)

    tc = get_or_add_style(doc, "Tabelleninhalt")
    set_font(tc.font, 10)
    force_rfonts(tc)
    para_fmt(tc, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.0, before=2, after=2, first=0)

    lit = get_or_add_style(doc, "Literatur")
    set_font(lit.font, 12)
    force_rfonts(lit)
    para_fmt(lit, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.5, before=0, after=6, left=1.0, first=-1.0)

    for name in ("toc 1", "toc 2", "toc 3", "table of figures"):
        st = get_or_add_style(doc, name)
        set_font(st.font, 12)
        force_rfonts(st)
        para_fmt(st, spacing=1.5, after=3)
    for name in ("Normal (Web)", "List Paragraph", "Body Text", "First Paragraph", "Formatvorlage1"):
        try:
            force_rfonts(doc.styles[name])
            doc.styles[name].font.name = FONT
        except KeyError:
            pass


def strip_after(doc, keep_count: int):
    """Entfernt alles im Body nach dem keep_count-ten Absatz (sectPr bleibt)."""
    body = doc.element.body
    paras_seen = 0
    remove = []
    for child in list(body):
        if child.tag == qn("w:sectPr"):
            continue
        if paras_seen >= keep_count:
            remove.append(child)
        if child.tag == qn("w:p"):
            paras_seen += 1
    for c in remove:
        body.remove(c)


def build(src: Path, cfg: dict, out: Path):
    doc = docx.Document(str(src))
    old = doc.paragraphs

    # Eigenständigkeitserklärung aus der Vorlage retten (Zeilen zusammenfügen)
    decl_lines, grab = [], False
    for p in old:
        t = p.text.strip()
        if t == "Eigenständigkeitserklärung":
            grab = True
            continue
        if grab:
            if not t:
                if decl_lines:
                    break
                continue
            decl_lines.append(t)
    decl = ""
    for ln in decl_lines:
        if decl.endswith("-") and ln[:1].islower():
            decl = decl[:-1] + ln
        else:
            decl = (decl + " " + ln).strip()

    # Deckblatt = alles vor der Überschrift "Inhaltsverzeichnis"
    cover_end = next(i for i, p in enumerate(old) if p.text.strip() == "Inhaltsverzeichnis")
    cover = old[:cover_end]
    by_text = {p.text.strip(): p for p in cover if p.text.strip()}

    def replace(startswith, text):
        for t, p in by_text.items():
            if t.startswith(startswith):
                set_text_keep_format(p, text)
                return p
        return None

    # Titel zuerst bestimmen (längster Deckblatt-Absatz), dann ersetzen
    title_p = max(cover, key=lambda p: len(p.text.strip()))
    if cfg.get("art_alt"):
        replace(cfg["art_alt"], cfg["art"])  # Zeile mit der Art der Arbeit auf dem alten Deckblatt
    if title_p is not None:
        set_text_keep_format(title_p, cfg["titel"])
    replace("1. Prüfer", f"Prüfer:\t{cfg['pruefer']}")
    replace("Sommersemester", cfg["semester"])
    # Verfasser in die Leerzeilen nach dem Prüfer schreiben
    pr_idx = next(i for i, p in enumerate(cover) if p.text.startswith("Prüfer"))
    slots = [p for p in cover[pr_idx + 1:] if not p.text.strip()]
    lines = [f"Vorgelegt von:\t{cfg['autoren'][0]}"] + [f"\t{a}" for a in cfg["autoren"][1:]] + [f"Abgabe:\t{cfg['abgabe']}"]
    pr_ppr = cover[pr_idx]._p.pPr
    pr_rpr = cover[pr_idx].runs[0]._r.rPr if cover[pr_idx].runs else None
    for p, text in zip(slots, lines):
        # gleiche Einrückung/Tabstopps wie die Prüfer-Zeile
        if pr_ppr is not None:
            if p._p.pPr is not None:
                p._p.remove(p._p.pPr)
            p._p.insert(0, copy.deepcopy(pr_ppr))
        r = p.add_run(text)
        if pr_rpr is not None:
            r._r.insert(0, copy.deepcopy(pr_rpr))

    strip_after(doc, cover_end)
    configure_styles(doc)

    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Cm(3.0), Cm(2.0)
    sec.left_margin, sec.right_margin = Cm(3.5), Cm(2.5)
    sec.different_first_page_header_footer = True
    footer_page_number(sec, "upperRoman", 1)

    # ---------------- Verzeichnisse (römisch nummeriert)
    p = doc.add_paragraph("Inhaltsverzeichnis", style="Verzeichnistitel")
    page_break_before(p)
    p = doc.add_paragraph()
    add_field(p, 'TOC \\o "1-3" \\h \\z \\u', "Verweise → Inhaltsverzeichnis → Aktualisieren")

    p = doc.add_paragraph("Übersicht der Bearbeitungsanteile", style="Heading 1")
    page_break_before(p)
    if cfg.get("anteile_text"):
        doc.add_paragraph(cfg["anteile_text"])
    fill_table(doc, [["Verfasser", "Kapitel"]] + [[a.split(" (")[0], "[Kapitel eintragen]"] for a in cfg["autoren"]], widths=[6, 9])

    p = doc.add_paragraph("Abkürzungsverzeichnis", style="Heading 1")
    page_break_before(p)
    fill_table(doc, [["Abkürzung", "Bedeutung"]] + [list(x) for x in cfg.get("abkuerzungen", [["…", "…"]])], widths=[4, 11])

    p = doc.add_paragraph("Abbildungsverzeichnis", style="Heading 1")
    page_break_before(p)
    p = doc.add_paragraph()
    add_field(p, 'TOC \\h \\z \\c "Abbildung"', "Wird nach dem Einfügen der Abbildungen aktualisiert.")

    p = doc.add_paragraph("Tabellenverzeichnis", style="Heading 1")
    page_break_before(p)
    p = doc.add_paragraph()
    add_field(p, 'TOC \\h \\z \\c "Tabelle"', "Wird nach dem Einfügen der Tabellen aktualisiert.")

    # ---------------- Textteil (neuer Abschnitt, arabisch ab 1)
    new = doc.add_section(WD_SECTION.NEW_PAGE)
    new.different_first_page_header_footer = False
    footer_page_number(new, "decimal", 1)
    doc.add_paragraph(TEXT_START_MARK)

    p = doc.add_paragraph("Literaturverzeichnis", style="Heading 1")
    page_break_before(p)
    doc.add_paragraph(BIB_MARK)

    p = doc.add_paragraph("Anhang", style="Heading 1")
    page_break_before(p)
    for a in cfg.get("anhang", []):
        doc.add_paragraph(a, style="Heading 2")
        doc.add_paragraph("[Inhalt einfügen]")

    p = doc.add_paragraph("Hilfsmittelverzeichnis", style="Heading 1")
    page_break_before(p)
    doc.add_paragraph("Die folgenden Hilfsmittel wurden bei der Erstellung der Arbeit verwendet:")
    fill_table(doc, [["Hilfsmittel", "Zweck", "Betroffene Teile"]] + [[h, "[Zweck eintragen]", "[Kapitel eintragen]"] for h in cfg.get("hilfsmittel", [])], widths=[5, 6, 4])

    p = doc.add_paragraph("Eigenständigkeitserklärung", style="Heading 1")
    page_break_before(p)
    doc.add_paragraph(decl)
    for a in cfg["autoren"]:
        name = a.split(" (")[0]
        doc.add_paragraph("")
        doc.add_paragraph("______________________________\t______________________________").paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        q = doc.add_paragraph(f"Ort, Datum\t\t\t\tUnterschrift {name}")
        q.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Dokumenteigenschaften
    cp = doc.core_properties
    cp.title = cfg["titel"]
    cp.subject = cfg["art"]
    cp.author = ", ".join(a.split(" (")[0] for a in cfg["autoren"])
    cp.comments = ""
    doc.save(str(out))


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("quelle", type=Path, help="alte DocKit (.docx)")
    ap.add_argument("config", type=Path, help="Deckblatt-Daten (JSON)")
    ap.add_argument("-o", "--out", type=Path, required=True)
    a = ap.parse_args(argv)
    cfg = json.loads(a.config.read_text(encoding="utf-8"))
    build(a.quelle, cfg, a.out)
    print(f"Vorlage geschrieben: {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
