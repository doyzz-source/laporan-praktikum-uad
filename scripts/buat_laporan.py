#!/usr/bin/env python3
"""Pembuat Laporan Praktikum UAD (.docx) dari spesifikasi JSON.

Pemakaian:
    python3 buat_laporan.py spesifikasi.json keluaran.docx

Format mengikuti Template_Laporan_Praktikum_UAD.docx:
  margin 3-3-3-3 cm, Calibri 11, kode Courier New 10 bernomor baris dan berbingkai,
  gambar bernomor di bawah gambar, tabel bernomor di atas tabel,
  nomor mengikuti bab (I Pre Test = 1.x, II Hasil Praktikum = 2.x, III Post Test = 3.x).
"""
import json
import os
import re
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_LOGO = os.path.join(HERE, "..", "assets", "logo.jpg")
ROMAWI = ["I", "II", "III", "IV", "V"]
LABEL = {"gambar": "Gambar", "tabel": "Tabel", "kode": "Kode Program"}
WARNINGS = []


# ---------------------------------------------------------------- util dasar
def warn(msg):
    WARNINGS.append(msg)


def title_case(s):
    """Capital Each Word (aturan template untuk nama gambar, tabel, kode)."""
    out = []
    for w in s.split(" "):
        out.append(w[0].upper() + w[1:] if w and w[0].islower() else w)
    return " ".join(out)


def set_run_font(run, name="Calibri", size=11, bold=None, italic=None):
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), name)
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic


TOKEN = re.compile(r"(\*\*.+?\*\*|\*.+?\*|`.+?`)")


def add_inline(par, text, size=11, bold=False, italic=False):
    """Teks dengan **tebal**, *miring* (istilah asing), dan `kode`."""
    for part in TOKEN.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = par.add_run(part[2:-2])
            set_run_font(r, size=size, bold=True, italic=italic)
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            r = par.add_run(part[1:-1])
            set_run_font(r, name="Courier New", size=min(size, 10), bold=bold)
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = par.add_run(part[1:-1])
            set_run_font(r, size=size, bold=bold, italic=True)
        else:
            r = par.add_run(part)
            set_run_font(r, size=size, bold=bold, italic=italic)


def fmt(par, align=None, line=None, before=0, after=0, left=None, first=None, keep_next=False):
    pf = par.paragraph_format
    if align is not None:
        par.alignment = align
    pf.line_spacing = line if line is not None else 1.0
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if left is not None:
        pf.left_indent = Cm(left)
    if first is not None:
        pf.first_line_indent = Cm(first)
    pf.keep_with_next = keep_next


def set_cell_border(cell):
    tcPr = cell._element.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tcPr.append(borders)


def shade(cell, fill="D9D9D9"):
    tcPr = cell._element.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_width(cell, cm):
    cell.width = Cm(cm)


def add_field(par, instr, size=11):
    run = par.add_run()
    set_run_font(run, size=size)
    for kind, text in (("begin", None), (None, instr), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._element.append(el)


# ------------------------------------------------------ penomoran dan rujukan
def walk(blocks):
    for b in blocks:
        if isinstance(b, dict):
            yield b
            if b.get("type") == "soal":
                yield from walk([j for j in b.get("jawaban", []) if isinstance(j, dict)])
                yield from walk(b.get("blok", []))


def assign_numbers(sections):
    """Beri nomor bab.urut dan kumpulkan peta (jenis, id) -> 'Gambar 2.1'."""
    refs = {}
    for si, sec in enumerate(sections, 1):
        count = {"gambar": 0, "tabel": 0, "kode": 0}
        for b in walk(sec["blocks"]):
            t = b.get("type")
            if t in count:
                count[t] += 1
                b["_nomor"] = f"{si}.{count[t]}"
                if b.get("id"):
                    refs[(t, b["id"])] = f"{LABEL[t]} {b['_nomor']}"
    return refs


REF = re.compile(r"\{(gambar|tabel|kode):([\w\-]+)\}")


# ----------------------------------------------------------------- pembangun
class Builder:
    def __init__(self, spec):
        self.spec = spec
        self.spasi = float(spec.get("spasi_isi", 1.5))
        self.text_w = spec.get("lebar_halaman_cm", 21.0) - 6.0
        self.doc = Document()
        self.base_dir = spec.get("_base_dir", ".")
        self.refs, self.used = {}, set()
        self.huruf = 0

    # --- gaya dasar & halaman
    def setup(self):
        st = self.doc.styles["Normal"]
        st.font.name = "Calibri"
        st.font.size = Pt(11)
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), "Calibri")
        for sec in self.doc.sections:
            self.page(sec)

    def page(self, sec):
        sec.page_width = Cm(self.spec.get("lebar_halaman_cm", 21.0))
        sec.page_height = Cm(self.spec.get("tinggi_halaman_cm", 29.7))
        sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Cm(3)
        sec.header_distance = sec.footer_distance = Cm(1.25)

    def path(self, p):
        return p if os.path.isabs(p) else os.path.join(self.base_dir, p)

    # --- sampul
    def cover(self):
        s, d = self.spec, self.doc

        def line(text, size=12, bold=False, before=0, after=0):
            p = d.add_paragraph()
            fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 1.0, before, after)
            r = p.add_run(text)
            set_run_font(r, size=size, bold=bold)
            return p

        line("LAPORAN PRAKTIKUM", 14, True, before=60)
        line(s["mata_praktikum"], 14, True)
        line("Materi", 14, True)
        line(s["judul_pertemuan"], 14, True)
        line(s["hari_tanggal_sesi"], 14, True)
        p = d.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 1.0, before=70, after=70)
        p.add_run().add_picture(self.path(s.get("logo", DEFAULT_LOGO)), width=Cm(5), height=Cm(5))
        line("Disusun Oleh:", 12, True)
        line(s["nama"])
        line(str(s["nim"]))
        line(s.get("prodi", "PROGRAM STUDI S1 INFORMATIKA"), 12, True, before=60)
        line(s.get("fakultas", "FAKULTAS TEKNOLOGI INDUSTRI"), 12, True)
        line(s.get("universitas", "UNIVERSITAS AHMAD DAHLAN"), 12, True)
        line(str(s["tahun"]), 12, True, before=12)

    def content_section(self):
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        self.page(sec)
        pg = OxmlElement("w:pgNumType")
        pg.set(qn("w:start"), "1")
        sec._sectPr.append(pg)
        sec.footer.is_linked_to_previous = False
        p = sec.footer.paragraphs[0]
        fmt(p, WD_ALIGN_PARAGRAPH.CENTER)
        add_field(p, "PAGE")

    # --- blok isi
    def text(self, t):
        def sub(m):
            key = (m.group(1), m.group(2))
            if key in self.refs:
                self.used.add(key)
                return self.refs[key]
            warn(f"Rujukan tidak dikenal: {m.group(0)}")
            return m.group(0)

        return REF.sub(sub, t)

    def paragraf(self, t, indent=True):
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.JUSTIFY, self.spasi, after=6, first=1.0 if indent else None)
        add_inline(p, self.text(t))

    def judul_bab(self, no, judul, miring=False):
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.LEFT, 1.0, before=12, after=8, left=1.0, first=-1.0, keep_next=True)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.0))
        add_inline(p, f"{ROMAWI[no - 1]}.\t", bold=True)
        add_inline(p, judul, bold=True, italic=miring)

    def subjudul(self, huruf, t):
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.LEFT, 1.0, before=6, after=4, left=0.75, first=-0.75, keep_next=True)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(0.75))
        add_inline(p, f"{huruf}.\t", bold=True)
        add_inline(p, self.text(t), bold=True)

    def daftar(self, items):
        for it in items:
            p = self.doc.add_paragraph()
            fmt(p, WD_ALIGN_PARAGRAPH.JUSTIFY, self.spasi, after=2, left=1.5, first=-0.5)
            p.paragraph_format.tab_stops.add_tab_stop(Cm(1.5))
            add_inline(p, "\u2022\t")
            add_inline(p, self.text(it))

    def caption(self, kind, nomor, judul, keep_next=False):
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 1.0, before=4, after=10, keep_next=keep_next)
        add_inline(p, f"{LABEL[kind]} {nomor} {title_case(self.text(judul))}")

    def gambar(self, b):
        path = self.path(b["path"])
        if not os.path.exists(path):
            warn(f"Gambar tidak ditemukan: {b['path']}")
            return
        with Image.open(path) as im:
            w, h = im.size
        lebar = min(float(b.get("lebar_cm", 12)), self.text_w)
        tinggi = lebar * h / w
        maks = float(b.get("tinggi_maks_cm", 14))
        if tinggi > maks:
            lebar = lebar * maks / tinggi
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.CENTER, 1.0, before=6, keep_next=True)
        p.add_run().add_picture(path, width=Cm(lebar))
        self.caption("gambar", b["_nomor"], b["caption"])

    def tabel(self, b):
        self.caption("tabel", b["_nomor"], b["caption"], keep_next=True)
        head, rows = b["header"], b["rows"]
        t = self.doc.add_table(rows=1, cols=len(head))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        rasio = b.get("lebar") or [1] * len(head)
        lebar = [self.text_w * r / sum(rasio) for r in rasio]

        def isi(cell, teks, i, bold=False, center=False):
            set_cell_width(cell, lebar[i])
            set_cell_border(cell)
            p = cell.paragraphs[0]
            fmt(p, WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT, 1.0, 2, 2)
            add_inline(p, self.text(str(teks)), size=10, bold=bold)

        for i, h in enumerate(head):
            c = t.rows[0].cells[i]
            isi(c, h, i, True, True)
            shade(c)
        trPr = t.rows[0]._tr.get_or_add_trPr()
        for tag in ("w:cantSplit", "w:tblHeader"):
            trPr.append(OxmlElement(tag))
        for row in rows:
            r = t.add_row()
            r._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            for i, v in enumerate(row):
                isi(r.cells[i], v, i)
        for i, w in enumerate(lebar):
            t.columns[i].width = Cm(w)
        sp = self.doc.add_paragraph()
        fmt(sp, None, 1.0, after=6)

    def kode(self, b):
        t = self.doc.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        c = t.rows[0].cells[0]
        t.columns[0].width = Cm(self.text_w)
        set_cell_width(c, self.text_w)
        set_cell_border(c)
        lines = b["code"].replace("\t", "    ").rstrip("\n").split("\n")
        lebar_no = 0.2 + 0.22 * len(str(len(lines)))
        for n, ln in enumerate(lines, 1):
            p = c.paragraphs[0] if n == 1 else c.add_paragraph()
            fmt(p, WD_ALIGN_PARAGRAPH.LEFT, 1.0, left=lebar_no + 0.25, first=-(lebar_no + 0.25))
            ts = p.paragraph_format.tab_stops
            ts.add_tab_stop(Cm(lebar_no), WD_TAB_ALIGNMENT.RIGHT)
            ts.add_tab_stop(Cm(lebar_no + 0.25))
            r = p.add_run(f"\t{n}\t{ln}")
            set_run_font(r, "Courier New", 10)
        self.caption("kode", b["_nomor"], b["caption"])

    def blok(self, b):
        if isinstance(b, str):
            return self.paragraf(b)
        t = b.get("type", "p")
        if t == "p":
            self.paragraf(b["text"])
        elif t == "h":
            self.huruf += 1
            self.subjudul(chr(64 + self.huruf), b["text"])
        elif t == "daftar":
            self.daftar(b["items"])
        elif t == "gambar":
            self.gambar(b)
        elif t == "tabel":
            self.tabel(b)
        elif t == "kode":
            self.kode(b)
        elif t == "soal":
            self.soal(b)
        else:
            warn(f"Jenis blok tidak dikenal: {t}")

    def soal(self, b):
        p = self.doc.add_paragraph()
        fmt(p, WD_ALIGN_PARAGRAPH.LEFT, self.spasi, before=4, after=2, left=1.5, first=-0.75, keep_next=True)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.5))
        add_inline(p, f"{b['huruf']}.\t")
        add_inline(p, self.text(b["pertanyaan"]))
        n = 0
        for j in b.get("jawaban", []):
            if isinstance(j, dict):
                self.blok(j)
                continue
            n += 1
            q = self.doc.add_paragraph()
            fmt(q, WD_ALIGN_PARAGRAPH.JUSTIFY, self.spasi, after=4, left=2.25, first=-0.75)
            q.paragraph_format.tab_stops.add_tab_stop(Cm(2.25))
            add_inline(q, f"{n}.\t")
            add_inline(q, self.text(j))
        for x in b.get("blok", []):
            self.blok(x)

    def build(self):
        s = self.spec
        self.setup()
        self.cover()
        self.content_section()

        def soal_blocks(items):
            out = []
            for i, it in enumerate(items):
                it = dict(it)
                it["type"], it["huruf"] = "soal", chr(65 + i)
                out.append(it)
            return out

        pre, hasil, post = s.get("pre_test", {}), s.get("hasil", {}), s.get("post_test", {})
        pre_blocks = ([pre["pengantar"]] if pre.get("pengantar") else []) + soal_blocks(pre.get("soal", [])) + pre.get("blok", [])
        hasil_blocks = list(hasil.get("isi", []))
        if hasil.get("ulasan"):
            hasil_blocks.append({"type": "h_ulasan"})
        post_blocks = ([post["pengantar"]] if post.get("pengantar") else []) + soal_blocks(post.get("soal", [])) + post.get("blok", [])
        sections = [
            {"judul": "Pre Test", "miring": True, "blocks": pre_blocks},
            {"judul": "Hasil Praktikum", "miring": False, "blocks": hasil_blocks},
            {"judul": "Post Test", "miring": True, "blocks": post_blocks},
        ]
        self.refs = assign_numbers(sections)

        for i, sec in enumerate(sections, 1):
            self.huruf = 0
            self.judul_bab(i, sec["judul"], sec["miring"])
            for b in sec["blocks"]:
                if isinstance(b, dict) and b.get("type") == "h_ulasan":
                    p = self.doc.add_paragraph()
                    fmt(p, WD_ALIGN_PARAGRAPH.LEFT, 1.0, before=8, after=4, keep_next=True)
                    add_inline(p, "Ulasan Praktikum", bold=True)
                    ul = hasil["ulasan"]
                    for u in [ul] if isinstance(ul, str) else ul:
                        self.paragraf(u)
                else:
                    self.blok(b)

        for (t, i), label in self.refs.items():
            if (t, i) not in self.used:
                warn(f"{label} (id '{i}') belum dirujuk di teks. Aturan template: setiap gambar, tabel, dan kode harus dijelaskan atau dirujuk. Pakai {{{t}:{i}}}.")

        cp = self.doc.core_properties
        cp.author = s["nama"]
        cp.title = f"Laporan Praktikum {s['mata_praktikum']} - {s['judul_pertemuan']}"
        return self.doc


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    spec_path, out = sys.argv[1], sys.argv[2]
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    spec["_base_dir"] = os.path.dirname(os.path.abspath(spec_path))
    for k in ("mata_praktikum", "judul_pertemuan", "hari_tanggal_sesi", "nama", "nim", "tahun"):
        if not spec.get(k):
            sys.exit(f"Isian wajib belum ada: {k}")
    Builder(spec).build().save(out)
    print(f"OK: {out}")
    for w in WARNINGS:
        print("PERINGATAN:", w)


if __name__ == "__main__":
    main()
