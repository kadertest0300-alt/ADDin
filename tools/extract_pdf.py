#!/usr/bin/env python3
"""Quell-PDF -> Import-JSON für das DocKit.

Liest ein im LaTeX-Satz (Times) erzeugtes PDF und zerlegt es in
Kapitel, Absätze, Fußnoten, Tabellen, Abbildungen und Literaturverzeichnis.
Das Ergebnis lädt man im Add-in über "Import-Datei öffnen".

Aufruf:
    python3 extract_pdf.py paper.pdf -o paper_import.json

Benötigt: pdfplumber (bringt pypdfium2 für die Abbildungen mit).
Die JSON-Datei enthält eure Inhalte: nicht ins öffentliche Repo legen.
"""
from __future__ import annotations

import argparse
import base64
import io
import json
import re
import statistics
import sys
from pathlib import Path

import pdfplumber

H1_SIZE = 16.7
H2_SIZE = 13.7
BODY_SIZE = 12.0
TABLE_SIZE = 11.0
NOTE_SIZE = 10.0
SUP_MAX = 9.0  # Zeichen kleiner als das sind hochgestellte Fußnotenzeichen

FN = "⟦fn:{}⟧"  # ⟦fn:12⟧ als Platzhalter im Text
NOTE_STARTS = ("Quelle:", "Hinweis:", "Beschreibung:", "Anmerkung:")
SKIP_SECTIONS = {"eigenständigkeitserklärung"}  # plus alles, was auf "erklärung" endet


def near(a: float, b: float, tol: float = 0.4) -> bool:
    return abs(a - b) <= tol


def is_bold(ch: dict) -> bool:
    return "Bold" in ch["fontname"]


def is_italic(ch: dict) -> bool:
    return "Italic" in ch["fontname"] or "Oblique" in ch["fontname"]


def line_text(chars: list[dict], base_size: float) -> str:
    """Rekonstruiert eine Zeile mit Leerzeichen und Fußnoten-Platzhaltern."""
    out: list[str] = []
    sup: list[str] = []
    prev = None

    def flush_sup():
        if sup:
            num = "".join(sup).strip()
            if num.isdigit():
                # Leerzeichen vor dem Fußnotenzeichen entfernen (Generator-Platzhalter)
                while out and out[-1] == " ":
                    out.pop()
                out.append(FN.format(num))
            else:
                out.append(num)
            sup.clear()

    for ch in chars:
        small = ch["size"] < SUP_MAX and base_size > SUP_MAX
        if prev is not None:
            gap = ch["x0"] - prev["x1"]
            # Buchstabenabstand <= 0,3 pt, Wortabstand im Blocksatz >= ~2,2 pt
            if gap > 0.09 * min(ch["size"], prev["size"]) and not (small and sup):
                flush_sup() if not small else None
                if not small:
                    out.append(" ")
        if small:
            if ch["text"].isdigit():
                sup.append(ch["text"])
            else:
                flush_sup()
                out.append(ch["text"])
        else:
            flush_sup()
            out.append(ch["text"])
        prev = ch
    flush_sup()
    return re.sub(r" {2,}", " ", "".join(out)).strip()


def join_lines(lines: list[str]) -> str:
    """Fügt Zeilen zusammen und löst Silbentrennung am Zeilenende auf."""
    text = ""
    for ln in lines:
        ln = ln.strip()
        if not ln:
            continue
        if not text:
            text = ln
        elif text.endswith("-") and not text.endswith(" -"):
            # "Prozes-" + "se" -> "Prozesse"; "Online-" + "Shop" bleibt "Online-Shop"
            if ln[:1].islower() and not re.search(r"\b(und|oder|bzw\.)$", ln):
                text = text[:-1] + ln
            else:
                text = text + ln
        else:
            text = text + " " + ln
    return text


def dominant(chars: list[dict]) -> tuple[float, bool, bool]:
    big = [c for c in chars if c["size"] >= SUP_MAX and c["text"].strip()] or chars
    size = statistics.mode(round(c["size"], 1) for c in big)
    bold = sum(is_bold(c) for c in big) > len(big) / 2
    ital = sum(is_italic(c) for c in big) > len(big) / 2
    return size, bold, ital


def render_image(page, bbox, resolution=170) -> str:
    x0, top, x1, bottom = bbox
    x0, top = max(x0, 0), max(top, 0)
    x1, bottom = min(x1, page.width), min(bottom, page.height)
    im = page.crop((x0, top, x1, bottom)).to_image(resolution=resolution)
    buf = io.BytesIO()
    im.original.convert("RGB").save(buf, format="PNG", optimize=True)
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


class Extractor:
    def __init__(self, pdf_path: Path):
        self.pdf_path = pdf_path
        self.sections: list[dict] = []
        self.footnotes: dict[str, str] = {}
        self.meta: dict = {}
        self.cur: dict | None = None
        # Absatzpuffer
        self.par_lines: list[str] = []
        self.last_body_bottom: float | None = None
        self.last_body_x1: float = 0
        # Tabellenzustand
        self.table: dict | None = None
        self.table_state: str | None = None  # thead | tbody | repeat
        self.table_lines: list[dict] = []
        self.pending_caption: dict | None = None
        # Notizen (Quelle/Hinweis) hinter Tabellen und Abbildungen
        self.note_lines: list[str] = []
        self.last_float: dict | None = None
        self.fn_current: str | None = None

    # ---------- Ausgabe-Helfer ----------
    def new_section(self, level: int, heading: str):
        self.flush_paragraph()
        self.flush_note()
        m = re.match(r"^(\d+(?:\.\d+)*)\s+(.*)$", heading)
        number, title = (m.group(1), m.group(2)) if m else ("", heading)
        sec = {
            "id": f"s{len(self.sections) + 1}",
            "level": level,
            "number": number,
            "title": title.strip(),
            "kind": "body",
            "blocks": [],
        }
        low = title.strip().lower()
        if low.startswith("literaturverzeichnis"):
            sec["kind"] = "bibliography"
        elif low.startswith("anh"):
            sec["kind"] = "appendix"
        elif low in SKIP_SECTIONS or low.endswith("erklärung"):
            sec["kind"] = "skip"
        elif level > 1 and self.cur is not None and self.cur["kind"] == "appendix":
            sec["kind"] = "appendix"  # Unterabschnitte des Anhangs
        self.sections.append(sec)
        self.cur = sec

    def add_block(self, block: dict):
        if self.cur is None:
            return
        self.cur["blocks"].append(block)

    def flush_paragraph(self):
        if self.par_lines:
            text = join_lines(self.par_lines)
            if self.cur and self.cur["kind"] == "bibliography":
                self.add_block({"type": "bib", "text": text})
            else:
                self.add_block({"type": "p", "text": text})
        self.par_lines = []
        self.last_body_bottom = None

    def flush_note(self):
        if self.note_lines:
            text = join_lines(self.note_lines)
            target = self.last_float
            if target is not None:
                target.setdefault("notes", []).append(text)
            else:
                self.add_block({"type": "note", "text": text})
        self.note_lines = []

    def close_table(self):
        if self.table is None:
            return
        head = getattr(self, "_head_lines", [])
        allw = [w for l in head + self.table_lines for w in l["words"]]
        cols = self.column_bounds(allw) if allw else [(0, 1)]
        if head:
            per_col = [[] for _ in cols]
            for l in head:
                for i, c in enumerate(self.cells_for(l["words"], cols)):
                    if c:
                        per_col[i].append(c)
            self.table["header"] = [join_lines(p) for p in per_col]
        self.table["rows"] = self.build_rows(self.table_lines, cols)
        self.table.pop("_cols", None)
        self._head_lines = []
        self.table_lines = []
        self.table_state = None
        self.last_float = self.table
        self.table = None

    # ---------- Tabellen ----------
    @staticmethod
    def column_bounds(words: list[dict]) -> list[tuple[float, float]]:
        spans = sorted((w["x0"], w["x1"]) for w in words)
        merged: list[list[float]] = []
        for a, b in spans:
            if merged and a <= merged[-1][1] + 4.5:
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        return [(a, b) for a, b in merged]

    @staticmethod
    def cells_for(words: list[dict], cols) -> list[str]:
        cells = [[] for _ in cols]
        for w in sorted(words, key=lambda w: w["x0"]):
            mid = (w["x0"] + w["x1"]) / 2
            idx = min(range(len(cols)), key=lambda i: 0 if cols[i][0] - 2 <= mid <= cols[i][1] + 2 else min(abs(mid - cols[i][0]), abs(mid - cols[i][1])))
            cells[idx].append(w["text"])
        return [" ".join(c) for c in cells]

    def build_rows(self, lines: list[dict], cols) -> list[list[str]]:
        rows: list[list[list[str]]] = []
        n = len(cols)
        for ln in lines:
            cells = self.cells_for(ln["words"], cols)
            filled = sum(1 for c in cells if c)
            first = cells[0]
            # Neue Zeile: (fast) alle Zellen gefüllt, erste Zelle beginnt groß
            # und mindestens eine weitere Zelle beginnt ebenfalls groß/mit Ziffer.
            # Fortsetzungszeilen beginnen in den Nachbarzellen meist klein.
            enough = filled == n or (n >= 4 and filled >= n - 1)
            head_ok = first[:1].isupper() or first[:1].isdigit()
            others_ok = any(c[:1].isupper() or c[:1].isdigit() for c in cells[1:] if c)
            starts_new = (not rows) or (enough and head_ok and others_ok)
            if starts_new:
                rows.append([[c] if c else [] for c in cells])
            else:
                for i, c in enumerate(cells):
                    if c:
                        rows[-1][i].append(c)
        return [[join_lines(parts) for parts in row] for row in rows]

    # ---------- Seiten ----------
    def run(self) -> dict:
        with pdfplumber.open(str(self.pdf_path)) as pdf:
            self.read_title(pdf.pages[0])
            started = False
            for pno, page in enumerate(pdf.pages, start=1):
                started = self.read_page(page, pno, started)
        self.flush_paragraph()
        self.flush_note()
        self.close_table()
        return {
            "format": "dockit-import/1",
            "source": self.pdf_path.name,
            "meta": self.meta,
            "sections": [s for s in self.sections if s["kind"] != "skip"],
            "footnotes": self.footnotes,
        }

    def read_title(self, page):
        lines = page.extract_text_lines(x_tolerance=1, return_chars=True)
        title_lines = [ln for ln in lines if dominant(ln["chars"])[0] > 15]
        self.meta["title"] = join_lines([line_text(ln["chars"], 20) for ln in title_lines])

    def read_page(self, page, pno: int, started: bool) -> bool:
        lines = page.extract_text_lines(x_tolerance=1, return_chars=True)
        rules = sorted(
            (l for l in page.lines if abs(l["top"] - l["bottom"]) < 1.5),
            key=lambda l: l["top"],
        )
        full_rules = [r["top"] for r in rules if r["x1"] - r["x0"] > 300]
        short_rules = [r["top"] for r in rules if 100 < r["x1"] - r["x0"] <= 300]
        fn_sep = short_rules[-1] if short_rules else None
        words = page.extract_words(x_tolerance=1, keep_blank_chars=False, extra_attrs=["size"])

        items: list[tuple[float, str, object]] = []
        for ln in lines:
            items.append((ln["top"], "line", ln))
        for r in full_rules:
            items.append((r, "rule", r))
        for img in page.images:
            items.append((img["top"], "image", img))
        items.sort(key=lambda t: (t[0], 0 if t[1] == "rule" else 1))

        footnote_lines = []
        for top, kind, obj in items:
            if fn_sep is not None and top > fn_sep and kind == "line":
                footnote_lines.append(obj)
                continue
            if kind == "line":
                ln = obj
                size, bold, ital = dominant(ln["chars"])
                text = line_text(ln["chars"], size)
                # Seitenzahl unten mittig
                if re.fullmatch(r"\d{1,3}", text) and ln["top"] > page.height - 70:
                    continue
                if not started:
                    if bold and near(size, H1_SIZE) and re.match(r"^1\s", text):
                        started = True
                    else:
                        continue
                self.handle_line(ln, text, size, bold, ital, page, words)
            elif kind == "rule" and started:
                self.handle_rule()
            elif kind == "image" and started:
                self.flush_paragraph()
                self.flush_note()
                img = obj
                fig = {
                    "type": "figure",
                    "caption": (self.pending_caption or {}).get("text", ""),
                    "image": render_image(page, (img["x0"], img["top"], img["x1"], img["bottom"])),
                    "width_pt": round(img["x1"] - img["x0"], 1),
                    "height_pt": round(img["bottom"] - img["top"], 1),
                }
                self.pending_caption = None
                self.add_block(fig)
                self.last_float = fig
        if started:
            self.read_footnotes(footnote_lines)
        # Tabelle über Seitengrenze: Kopf auf Folgeseite wird wiederholt
        if self.table is not None and self.table_state == "tbody":
            self.table_state = "await_repeat"
        return started

    def handle_rule(self):
        if self.table is None:
            if self.table_state is None:
                self.flush_paragraph()
                self.flush_note()
                cap = self.pending_caption or {}
                self.pending_caption = None
                self.table = {"type": "table", "caption": cap.get("text", ""), "header": [], "rows": [], "_cols": None}
                self.add_block(self.table)
                self.table_state = "thead"
                self.table_lines = []
                self._head_lines = []
            return
        if self.table_state == "thead":
            self.table_state = "tbody"
        elif self.table_state == "tbody":
            self.close_table()
        elif self.table_state == "await_repeat":
            self.table_state = "repeat"
        elif self.table_state == "repeat":
            self.table_state = "tbody"

    def handle_line(self, ln, text, size, bold, ital, page, words):
        # Tabelleninhalt
        if self.table is not None and self.table_state in ("thead", "tbody", "repeat"):
            lw = [w for w in words if w["top"] >= ln["top"] - 2 and w["bottom"] <= ln["bottom"] + 2 and w["size"] > SUP_MAX]
            if self.table_state == "thead":
                self._head_lines.append({"words": lw})
            elif self.table_state == "tbody":
                self.table_lines.append({"words": lw})
            # "repeat": wiederholter Tabellenkopf auf Folgeseite -> verwerfen
            return
        if self.table is not None and self.table_state == "await_repeat":
            # Text ohne Linie nach Seitenwechsel: Tabelle war doch zu Ende
            self.close_table()

        # Überschriften
        if bold and near(size, H1_SIZE):
            self.close_table()
            self.new_section(1, text)
            return
        if bold and near(size, H2_SIZE):
            self.close_table()
            self.new_section(2, text)
            return
        # Beschriftungen
        if bold and re.match(r"^(Tabelle|Abbildung)\s+\d+", text):
            self.flush_paragraph()
            self.flush_note()
            self.last_float = None
            self.pending_caption = {"text": text}
            return
        # Quelle/Hinweis/Beschreibung (kursiv, 10 pt)
        if ital and near(size, NOTE_SIZE, 0.6):
            self.flush_paragraph()
            if text.startswith(NOTE_STARTS):
                self.flush_note()
            self.note_lines.append(text)
            return
        # Fließtext
        if near(size, BODY_SIZE, 0.6) or (self.cur and self.cur["kind"] != "body"):
            self.flush_note()
            self.last_float = None
            gap = None if self.last_body_bottom is None else ln["top"] - self.last_body_bottom
            new_par = False
            if self.par_lines:
                prev = self.par_lines[-1]
                if gap is not None and gap > 14:  # Leerraum zwischen Absätzen
                    new_par = True
                elif self.last_body_x1 < 470 and prev.rstrip().endswith((".", ":", "!", "?")) and not (self.cur and self.cur["kind"] == "bibliography"):
                    new_par = True
                if self.cur and self.cur["kind"] == "bibliography" and ln["x0"] < 75:
                    new_par = True
            if new_par:
                self.flush_paragraph()
            self.par_lines.append(text)
            self.last_body_bottom = ln["bottom"]
            self.last_body_x1 = ln["x1"]

    def read_footnotes(self, lines):
        for ln in lines:
            chars = ln["chars"]
            if not chars or re.fullmatch(r"\d{1,3}", ln["text"].strip()):
                continue  # Seitenzahl
            # führende hochgestellte Ziffern = neue Fußnote
            i = 0
            num = ""
            while i < len(chars) and chars[i]["size"] < SUP_MAX and chars[i]["text"].isdigit():
                num += chars[i]["text"]
                i += 1
            rest = line_text(chars[i:], NOTE_SIZE) if i < len(chars) else ""
            rest = rest.replace("⟦fn:", "").replace("⟧", "")
            if num:
                self.fn_current = num
                self.footnotes[num] = rest
            elif self.fn_current:
                self.footnotes[self.fn_current] = join_lines([self.footnotes[self.fn_current], rest])


def finalize(data: dict) -> dict:
    # Tabellen: Spalten aus Kopf + Körper bestimmen, Kopfzeile bauen
    return data


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=None)
    args = ap.parse_args(argv)
    ex = Extractor(args.pdf)
    data = ex.run()
    out = args.out or args.pdf.with_name(args.pdf.stem + "_import.json")
    out.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    n_par = sum(1 for s in data["sections"] for b in s["blocks"] if b["type"] == "p")
    n_tab = sum(1 for s in data["sections"] for b in s["blocks"] if b["type"] == "table")
    n_fig = sum(1 for s in data["sections"] for b in s["blocks"] if b["type"] == "figure")
    print(f"{out}: {len(data['sections'])} Abschnitte, {n_par} Absätze, {n_tab} Tabellen, {n_fig} Abbildungen, {len(data['footnotes'])} Fußnoten")
    return 0


if __name__ == "__main__":
    sys.exit(main())
