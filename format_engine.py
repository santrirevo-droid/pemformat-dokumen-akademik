# -*- coding: utf-8 -*-
"""
format_engine.py
=================
Inti logika untuk mengubah dokumen Word "polos" (tanpa format khusus)
menjadi dokumen dengan format akademik yang rapi (mis. format skripsi/tesis):
- ukuran kertas & margin
- font & spasi paragraf isi (rata kiri-kanan, indentasi baris pertama)
- deteksi & gaya judul (BAB, A./B., 1./2., a./b.)
- penomoran halaman (opsional: romawi utk bagian awal, angka mulai BAB I)
- opsional: sisipkan bidang Daftar Isi otomatis

File ini SENGAJA dipisah dari antarmuka (GUI) supaya bisa diuji langsung
lewat baris perintah / skrip Python biasa.
"""
from __future__ import annotations

import copy
import datetime
import os
import re

from lxml import etree
from dataclasses import dataclass, field, asdict
from typing import Callable, Optional

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph


# =====================================================================
# 1. PENGATURAN (bisa diubah lewat GUI)
# =====================================================================

@dataclass
class PengaturanFormat:
    # --- Ukuran halaman & margin (cm) ---
    # B5 sesuai Pedoman Penulisan PTIQ Jakarta: 18,2 x 25,7 cm (BUKAN B5 ISO 17,6x25)
    lebar_kertas_cm: float = 18.2
    tinggi_kertas_cm: float = 25.7
    margin_atas_cm: float = 2.5
    margin_bawah_cm: float = 2.5
    margin_kiri_cm: float = 2.5
    margin_kanan_cm: float = 2.5

    # --- Font & paragraf isi ---
    font_latin: str = "Times New Roman"
    ukuran_font_latin_pt: float = 12
    font_arab: str = "Traditional Arabic"
    ukuran_font_arab_pt: float = 16          # sesuai Pedoman (bukan 14)
    spasi_baris: float = 1.0                 # 1.0 / 1.15 / 1.5 / 2.0
    indentasi_baris_pertama_cm: float = 1.0
    rata_kiri_kanan: bool = True              # justify
    spasi_setelah_paragraf_pt: float = 0

    # --- Deteksi & gaya judul ---
    deteksi_bab: bool = True
    deteksi_huruf_besar: bool = True          # A.  B.  C.
    deteksi_angka: bool = False               # 1.  2.  3.   (rawan salah -> default mati)
    deteksi_huruf_kecil: bool = False         # a.  b.  c.   (rawan salah -> default mati)
    halaman_baru_tiap_bab: bool = True
    huruf_besar_judul_bab: bool = True        # BAB & judul bab -> HURUF BESAR semua
    # Jarak dari batas atas kertas ke judul BAB. Pedoman: margin atas KHUSUS
    # halaman bab/pengantar/daftar isi/daftar tabel/daftar pustaka = 10 cm
    # (bukan 2,5 cm seperti halaman biasa). Karena python-docx tak bisa
    # mengubah margin HANYA utk satu halaman tanpa section terpisah,
    # nilai ini disimulasikan sbg spasi TAMBAHAN di atas margin normal
    # (mis. margin_atas_cm=2,5 + jarak_atas_judul_bab_cm=7,5 = total 10cm).
    jarak_atas_judul_bab_cm: float = 7.5
    ukuran_font_bab_pt: float = 12            # pedoman tak sebutkan ukuran khusus -> ikut body (12)
    ukuran_font_subbab_a_pt: float = 12
    ukuran_font_subbab_angka_pt: float = 12
    ukuran_font_subbab_huruf_kecil_pt: float = 12
    # Jarak sebelum judul anak-bab (level A./B./C.) dari BAB/anak-bab sebelumnya:
    # Pedoman B.3.c = "tiga spasi". Dikonversi ke pt (~13,8pt/spasi @ 12pt TNR).
    spasi_sebelum_subbab_a_pt: float = 41.0       # ~3 spasi
    # Jarak transisi lain (body<->subbab level 1./a., dst): Pedoman A.6.a = "1,5 spasi"
    spasi_transisi_judul_pt: float = 21.0         # ~1,5 spasi

    # --- Penomoran halaman ---
    nomor_halaman_aktif: bool = True
    posisi_nomor_halaman: str = "bawah-tengah"    # dipakai utk bagian AWAL (romawi)
    romawi_untuk_bagian_awal: bool = False
    # Mode resmi sesuai Pedoman utk bagian ISI (angka Arab): halaman ganjil
    # di kanan-atas, genap di kiri-atas, KECUALI halaman pertama tiap BAB
    # di tengah-bawah. Bila False, bagian isi memakai posisi_nomor_halaman
    # yang sama & konsisten di semua halaman (lebih sederhana tapi tidak
    # 100% sesuai pedoman resmi).
    nomor_halaman_ganjil_genap: bool = True
    # Nomor catatan kaki mulai ulang dari 1 di setiap BAB (perlu section
    # terpisah per BAB - lihat nomor_halaman_ganjil_genap).
    catatan_kaki_mulai_ulang_tiap_bab: bool = True

    # --- Catatan kaki ---
    format_catatan_kaki_aktif: bool = True
    ukuran_font_catatan_kaki_pt: float = 10
    ukuran_font_catatan_kaki_arab_pt: float = 14

    # --- Lain-lain ---
    sisipkan_daftar_isi: bool = False


@dataclass
class KandidatJudul:
    """Satu paragraf yang terdeteksi (atau berpotensi) sebagai judul/heading."""
    index_paragraf: int
    cuplikan: str
    level: Optional[str]        # 'bab' | 'judul_bab' | 'a' | 'num' | 'low' | None (=bukan judul)
    level_asli: Optional[str] = None   # simpan dugaan awal mesin, utk ditampilkan di GUI


@dataclass
class LaporanProses:
    total_paragraf: int = 0
    paragraf_isi_diformat: int = 0
    judul_bab: int = 0
    judul_subbab_a: int = 0
    judul_subbab_angka: int = 0
    judul_subbab_huruf_kecil: int = 0
    pesan: list = field(default_factory=list)

    def tambah_pesan(self, teks: str):
        self.pesan.append(teks)


LEVEL_LABEL = {
    "bab": "Judul BAB",
    "judul_bab": "Judul Bab (baris ke-2)",
    "a": "Sub-judul A./B./C.",
    "num": "Sub-judul 1./2./3.",
    "low": "Sub-judul a./b./c.",
    None: "Bukan judul",
}


# =====================================================================
# 2. POLA TEKS UNTUK DETEKSI JUDUL
# =====================================================================

_RE_BAB = re.compile(r"^\s*BAB\s+([IVXLCDM]+)\b\s*[.:]?\s*(.*)$", re.IGNORECASE)
_RE_HURUF_BESAR = re.compile(r"^\s*([A-Z])\.\s+(\S.*)$")
_RE_ANGKA = re.compile(r"^\s*(\d{1,2})\.\s+(\S.*)$")
_RE_HURUF_KECIL = re.compile(r"^\s*([a-z])\.\s+(\S.*)$")

# Baris yang sebenarnya adalah entri "Daftar Isi" (mis. "A.\tLatar Belakang\t\t1")
# dikenali dari adanya tab/titik-titik/spasi ganda diikuti angka di ujung baris.
_RE_EKOR_NOMOR_HALAMAN = re.compile(r"(\t|\.{2,}|\s{2,})\s*\d{1,4}\s*$")

_MAKS_KATA_JUDUL = 18  # baris lebih panjang dari ini dianggap paragraf isi, bukan judul


def _bersihkan_spasi(teks: str) -> str:
    """Gabungkan tab & spasi berlebih jadi satu spasi, untuk teks judul."""
    return re.sub(r"[ \t]+", " ", teks).strip()


def _kemungkinan_entri_daftar_isi(teks: str) -> bool:
    return bool(_RE_EKOR_NOMOR_HALAMAN.search(teks))


def _tebak_level(teks: str) -> Optional[str]:
    """Menebak level judul HANYA berdasar pola teks (belum mempertimbangkan
    apakah fitur terkait diaktifkan atau tidak - itu difilter di scan_dokumen)."""
    t = teks.strip()
    if not t:
        return None
    if _kemungkinan_entri_daftar_isi(t):
        return None  # ini baris daftar isi, bukan judul asli

    jumlah_kata = len(t.split())

    if _RE_BAB.match(t):
        # "BAB I" saja selalu OK; "BAB I <judul>" hanya dianggap judul bila
        # judulnya pendek (bukan kalimat/paragraf biasa yang kebetulan
        # diawali kata "Bab").
        return "bab" if jumlah_kata <= _MAKS_KATA_JUDUL else None

    if jumlah_kata > _MAKS_KATA_JUDUL:
        return None

    if _RE_HURUF_BESAR.match(t):
        return "a"
    if _RE_ANGKA.match(t):
        return "num"
    if _RE_HURUF_KECIL.match(t):
        return "low"
    return None


# =====================================================================
# 2b. MEMBANGUN ULANG DOKUMEN KE STRUKTUR BARU YANG BERSIH
# =====================================================================
#
# Alih-alih memformat file sumber di tempat, seluruh isi (paragraf, tabel,
# gambar) disalin dulu ke dokumen baru yang bersih, baru diformat di sana.
# Ini terbukti jauh lebih andal saat file dibuka kembali oleh Word/LibreOffice
# dibanding mengubah file sumber secara langsung, terutama utk dokumen besar
# yang sudah melalui banyak proses edit/simpan sebelumnya.

RELTYPE_PERLU_RID_SAMA = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate",
}
RELTYPE_RID_BEBAS = {
    # footnote/endnote TIDAK direferensikan lewat rId di body (referensinya
    # lewat w:id internal <w:footnoteReference w:id="N">, terpisah dari
    # sistem rId) - jadi rId boleh beda dari sumber, aman dipakaikan rId
    # baru bila rId sumber kebetulan sudah dipakai bagian lain di tujuan.
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes",
}
RELTYPE_BOLEH_DISALIN = RELTYPE_PERLU_RID_SAMA | RELTYPE_RID_BEBAS


def _salin_relasi(src_doc: DocumentObject, dst_doc: DocumentObject) -> tuple[int, int]:
    """Menyalin relationship KONTEN (gambar, hyperlink eksternal, objek OLE,
    footnotes/endnotes) dari dokumen sumber ke dokumen tujuan. Utk gambar/
    hyperlink/oleObject, rId HARUS sama persis dgn sumber (karena body XML
    merujuknya langsung via r:id="rIdX"). Utk footnotes/endnotes, rId boleh
    beda (dipakaikan rId baru bila terjadi tabrakan) karena referensinya
    lewat w:id internal, bukan rId. SENGAJA tidak menyalin relationship
    struktural lain (styles, settings, theme, fontTable, numbering) karena
    dokumen tujuan sudah memiliki bagian-bagian itu sendiri - menyalinnya
    lagi hanya akan membuat bagian ganda/berbenturan yang bisa membuat
    Word atau LibreOffice gagal membuka dokumennya."""
    ok, gagal = 0, 0
    for rId, rel in list(src_doc.part.rels.items()):
        if rel.reltype not in RELTYPE_BOLEH_DISALIN:
            continue
        rid_tujuan = rId
        if rId in dst_doc.part.rels:
            if rel.reltype in RELTYPE_RID_BEBAS:
                rid_tujuan = dst_doc.part.rels._next_rId
            else:
                continue
        try:
            if rel.is_external:
                dst_doc.part.rels.add_relationship(rel.reltype, rel.target_ref, rid_tujuan, is_external=True)
            else:
                src_part = rel.target_part
                bagian_baru = Part(src_part.partname, src_part.content_type,
                                    src_part.blob, dst_doc.part.package)
                dst_doc.part.rels.add_relationship(rel.reltype, bagian_baru, rid_tujuan)
            ok += 1
        except Exception:
            gagal += 1
    return ok, gagal


def _bangun_ulang_dokumen(path_masuk: str) -> DocumentObject:
    """Membuka dokumen sumber, lalu menyalin seluruh isi body (paragraf,
    tabel, gambar) ke dalam dokumen baru yang bersih. Pengaturan halaman
    awal ikut disalin dari section terakhir dokumen sumber (nanti akan
    ditimpa ulang sesuai `PengaturanFormat` oleh proses_dokumen)."""
    src = Document(path_masuk)
    dst = Document()

    for p in list(dst.paragraphs):
        p._p.getparent().remove(p._p)

    _salin_relasi(src, dst)

    src_body = src.element.body
    dst_body = dst.element.body
    dst_sectPr = dst_body.find(qn("w:sectPr"))
    src_sectPr = src_body.find(qn("w:sectPr"))

    for anak in list(src_body):
        if anak.tag == qn("w:sectPr"):
            continue
        salinan = copy.deepcopy(anak)
        if dst_sectPr is not None:
            dst_sectPr.addprevious(salinan)
        else:
            dst_body.append(salinan)

    if src_sectPr is not None and dst_sectPr is not None:
        pgSz = src_sectPr.find(qn("w:pgSz"))
        pgMar = src_sectPr.find(qn("w:pgMar"))
        if pgSz is not None:
            lama = dst_sectPr.find(qn("w:pgSz"))
            if lama is not None:
                dst_sectPr.remove(lama)
            dst_sectPr.insert(0, copy.deepcopy(pgSz))
        if pgMar is not None:
            lama = dst_sectPr.find(qn("w:pgMar"))
            if lama is not None:
                dst_sectPr.remove(lama)
            _sisip_elemen_sectpr(dst_sectPr, copy.deepcopy(pgMar), "pgMar")

    # Perbaikan kecil: <w:zoom> bawaan python-docx tidak menyertakan
    # w:percent (technically melanggar skema, meski umumnya diabaikan).
    settings_el = dst.settings.element
    zoom = settings_el.find(qn("w:zoom"))
    if zoom is not None and zoom.get(qn("w:percent")) is None:
        zoom.set(qn("w:percent"), "100")

    return dst


# =====================================================================
# 3. PEMINDAIAN (SCAN) DOKUMEN -> daftar kandidat judul
# =====================================================================

def scan_dokumen(doc: DocumentObject, pengaturan: PengaturanFormat) -> list[KandidatJudul]:
    """Menyusuri seluruh paragraf dan menandai kandidat judul.
    Tidak mengubah dokumen sama sekali - aman dipanggil berkali-kali."""
    hasil: list[KandidatJudul] = []
    # True selagi mengumpulkan baris judul tepat sesudah "BAB X" (termasuk
    # judul yang dibungkus manual jadi >1 baris, mis. judul panjang).
    mode_judul_bab = False

    for i, p in enumerate(doc.paragraphs):
        teks = p.text
        t = teks.strip()

        if mode_judul_bab:
            if not t:
                mode_judul_bab = False  # baris kosong -> blok judul bab selesai
                continue
            level_lain = _tebak_level(t)
            if (level_lain is None and len(t.split()) <= _MAKS_KATA_JUDUL
                    and not _kemungkinan_entri_daftar_isi(t)):
                hasil.append(KandidatJudul(i, t[:90], "judul_bab", "judul_bab"))
                continue  # masih dalam blok judul (mis. judul 2 baris), lanjut baris berikut
            mode_judul_bab = False
            # baris ini bukan bagian judul bab -> jatuh ke pemrosesan biasa di bawah

        level = _tebak_level(t)
        if level is None:
            continue

        if level == "bab" and not pengaturan.deteksi_bab:
            continue
        if level == "a" and not pengaturan.deteksi_huruf_besar:
            continue
        if level == "num" and not pengaturan.deteksi_angka:
            continue
        if level == "low" and not pengaturan.deteksi_huruf_kecil:
            continue

        hasil.append(KandidatJudul(i, t[:90], level, level))
        if level == "bab":
            mode_judul_bab = True

    return hasil


# =====================================================================
# 4. UTILITAS OXML TINGKAT RENDAH
# =====================================================================

def _pt_ke_setengahpt(pt: float) -> int:
    return int(round(pt * 2))


def _set_font_run(run, latin_name: str, latin_pt: float, cs_name: str, cs_pt: float):
    """Menerapkan font Latin + font Arab/complex-script pada satu run.
    Word otomatis memilih font mana yang dipakai berdasarkan jenis huruf
    (huruf Arab akan otomatis pakai font & ukuran 'cs' walau berada
    dalam run/​paragraf yang sama dengan teks Latin)."""
    run.font.name = latin_name
    run.font.size = Pt(latin_pt)

    rPr = run._element.get_or_add_rPr()
    rFonts, _ = _cari_atau_buat_anak_rpr(rPr, "rFonts")
    # PENTING: buang referensi tema (asciiTheme/hAnsiTheme/dst). Bila atribut
    # eksplisit (w:ascii) DAN atribut tema (w:asciiTheme) sama-sama ada,
    # sebagian aplikasi (termasuk LibreOffice) tetap memakai font tema,
    # sehingga font yang baru kita atur seolah tidak berpengaruh.
    for tema_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if rFonts.get(qn(f"w:{tema_attr}")) is not None:
            del rFonts.attrib[qn(f"w:{tema_attr}")]
    rFonts.set(qn("w:ascii"), latin_name)
    rFonts.set(qn("w:hAnsi"), latin_name)
    rFonts.set(qn("w:eastAsia"), latin_name)
    rFonts.set(qn("w:cs"), cs_name)

    szCs, _ = _cari_atau_buat_anak_rpr(rPr, "szCs")
    szCs.set(qn("w:val"), str(_pt_ke_setengahpt(cs_pt)))


# Urutan anak yang sah di dalam <w:rPr> (baik pada run maupun paragraph-mark)
# menurut skema OOXML (CT_RPrBase). Dipakai supaya elemen baru selalu
# disisipkan di posisi yang benar, bukan sekadar ditempel di akhir -
# elemen yang salah urutan bisa membuat Word/LibreOffice gagal membuka
# atau menyimpan dokumen.
_URUTAN_ANAK_RPR = [
    "ins", "del", "moveFrom", "moveTo",
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]


def _cari_atau_buat_anak_rpr(rPr, tag_lokal: str):
    """Mencari anak <w:{tag_lokal}> di dalam rPr; bila belum ada, buat
    elemen baru dan sisipkan pada posisi yang benar menurut urutan skema
    OOXML (bukan sekadar append di akhir, karena itu bisa merusak urutan
    jika rPr sudah memiliki elemen lain seperti <w:lang>)."""
    tag_qn = qn(f"w:{tag_lokal}")
    existing = rPr.find(tag_qn)
    if existing is not None:
        return existing, False
    elemen_baru = OxmlElement(f"w:{tag_lokal}")
    idx_target = _URUTAN_ANAK_RPR.index(tag_lokal)
    for anak in list(rPr):
        lokal = anak.tag.split("}")[-1]
        if lokal in _URUTAN_ANAK_RPR and _URUTAN_ANAK_RPR.index(lokal) > idx_target:
            anak.addprevious(elemen_baru)
            return elemen_baru, True
    rPr.append(elemen_baru)
    return elemen_baru, True


def _hapus_semua_run(paragraph: Paragraph):
    for r in list(paragraph.runs):
        r._element.getparent().remove(r._element)
    # hapus juga hyperlink / elemen lain yang membawa teks (jarang di baris judul)
    for tag in ("w:hyperlink",):
        for el in paragraph._p.findall(qn(tag)):
            paragraph._p.remove(el)


_URUTAN_ANAK_PPR = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
    "rPr", "sectPr", "pPrChange",
]


def _cari_atau_buat_rpr_pada_ppr(pPr):
    """Sama seperti _cari_atau_buat_anak_rpr, tapi khusus utk <w:rPr> milik
    <w:pPr> (paragraph-mark), yang harus disisipkan SEBELUM <w:sectPr>/
    <w:pPrChange> bila keduanya kebetulan sudah ada."""
    existing = pPr.find(qn("w:rPr"))
    if existing is not None:
        return existing
    elemen_baru = OxmlElement("w:rPr")
    idx_target = _URUTAN_ANAK_PPR.index("rPr")
    for anak in list(pPr):
        lokal = anak.tag.split("}")[-1]
        if lokal in _URUTAN_ANAK_PPR and _URUTAN_ANAK_PPR.index(lokal) > idx_target:
            anak.addprevious(elemen_baru)
            return elemen_baru
    pPr.append(elemen_baru)
    return elemen_baru


def _set_font_tanda_paragraf(paragraph: Paragraph, latin_name: str, latin_pt: float,
                              cs_name: str, cs_pt: float):
    """Mengatur font pada 'paragraph mark' (rPr di dalam pPr) - tidak
    memengaruhi teks yang sudah ada, tapi memastikan huruf baru yang
    diketik di akhir paragraf ini nanti (di Word) memakai font yang sama."""
    pPr = paragraph._p.get_or_add_pPr()
    rPr = _cari_atau_buat_rpr_pada_ppr(pPr)
    rFonts, _ = _cari_atau_buat_anak_rpr(rPr, "rFonts")
    for tema_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if rFonts.get(qn(f"w:{tema_attr}")) is not None:
            del rFonts.attrib[qn(f"w:{tema_attr}")]
    rFonts.set(qn("w:ascii"), latin_name)
    rFonts.set(qn("w:hAnsi"), latin_name)
    rFonts.set(qn("w:eastAsia"), latin_name)
    rFonts.set(qn("w:cs"), cs_name)
    sz, _ = _cari_atau_buat_anak_rpr(rPr, "sz")
    sz.set(qn("w:val"), str(_pt_ke_setengahpt(latin_pt)))
    szCs, _ = _cari_atau_buat_anak_rpr(rPr, "szCs")
    szCs.set(qn("w:val"), str(_pt_ke_setengahpt(cs_pt)))


def _ganti_teks_paragraf(paragraph: Paragraph, teks_baru: str):
    """Mengosongkan seluruh run pada satu paragraf lalu mengisi ulang
    dengan SATU run baru berisi teks_baru. Dipakai khusus untuk paragraf
    judul (aman, karena judul biasanya cuma satu potongan teks pendek)."""
    _hapus_semua_run(paragraph)
    paragraph.add_run(teks_baru)


# =====================================================================
# 5. PENERAPAN FORMAT KE PARAGRAF
# =====================================================================

def _terapkan_format_isi(paragraph: Paragraph, pengaturan: PengaturanFormat):
    """Format untuk paragraf ISI (bukan judul): rata kiri-kanan, indentasi
    baris pertama, font & spasi. Teks paragraf TIDAK diubah sama sekali."""
    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if pengaturan.rata_kiri_kanan else WD_ALIGN_PARAGRAPH.LEFT
    pf.first_line_indent = Cm(pengaturan.indentasi_baris_pertama_cm)
    pf.line_spacing = pengaturan.spasi_baris
    pf.space_after = Pt(pengaturan.spasi_setelah_paragraf_pt)
    pf.space_before = Pt(0)
    pf.left_indent = None
    pf.page_break_before = False

    _set_font_tanda_paragraf(paragraph, pengaturan.font_latin, pengaturan.ukuran_font_latin_pt,
                              pengaturan.font_arab, pengaturan.ukuran_font_arab_pt)
    if not paragraph.runs:
        return
    for run in paragraph.runs:
        _set_font_run(
            run,
            pengaturan.font_latin, pengaturan.ukuran_font_latin_pt,
            pengaturan.font_arab, pengaturan.ukuran_font_arab_pt,
        )


def _terapkan_format_judul(paragraph: Paragraph, level: str, pengaturan: PengaturanFormat,
                            style_map: dict):
    """Format untuk paragraf JUDUL sesuai level ('bab'/'judul_bab'/'a'/'num'/'low')."""
    teks = _bersihkan_spasi(paragraph.text)
    if level in ("bab", "judul_bab") and pengaturan.huruf_besar_judul_bab:
        teks = teks.upper()
    _ganti_teks_paragraf(paragraph, teks)

    style_key = {"bab": "Heading 1", "judul_bab": "Heading 1",
                 "a": "Heading 2", "num": "Heading 3", "low": "Heading 4"}[level]
    paragraph.style = style_map[style_key]

    pf = paragraph.paragraph_format
    pf.left_indent = None
    if level == "bab":
        pf.page_break_before = bool(pengaturan.halaman_baru_tiap_bab)
        pf.space_before = Pt(Cm(pengaturan.jarak_atas_judul_bab_cm).pt)
        pf.space_after = Pt(0)  # BAB menempel dgn judul bab di bawahnya (tanpa spasi)
    elif level == "judul_bab":
        pf.page_break_before = False
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)  # judul bab menempel dgn konten berikutnya
    elif level == "a":
        pf.page_break_before = False
        # Pedoman B.3.c: judul anak-bab (level A./B./C.) berjarak "tiga spasi"
        # dari garis terakhir judul bab ATAU anak-bab sebelumnya - tapi
        # menempel (tanpa spasi) dgn paragraf pertama SESUDAHnya.
        pf.space_before = Pt(pengaturan.spasi_sebelum_subbab_a_pt)
        pf.space_after = Pt(0)
    else:
        pf.page_break_before = False
        pf.space_before = Pt(pengaturan.spasi_transisi_judul_pt)
        pf.space_after = Pt(0)  # sub-judul menempel dgn paragraf pertama sesudahnya

    ukuran_pt = {
        "bab": pengaturan.ukuran_font_bab_pt,
        "judul_bab": pengaturan.ukuran_font_bab_pt,
        "a": pengaturan.ukuran_font_subbab_a_pt,
        "num": pengaturan.ukuran_font_subbab_angka_pt,
        "low": pengaturan.ukuran_font_subbab_huruf_kecil_pt,
    }[level]

    for run in paragraph.runs:
        _set_font_run(run, pengaturan.font_latin, ukuran_pt,
                      pengaturan.font_arab, ukuran_pt + 2)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
        if level == "low":
            run.font.italic = True
    _set_font_tanda_paragraf(paragraph, pengaturan.font_latin, ukuran_pt,
                              pengaturan.font_arab, ukuran_pt + 2)


# =====================================================================
# 6. GAYA (STYLE) HEADING 1-4 & NORMAL
# =====================================================================

def _siapkan_gaya_dasar(doc: DocumentObject, pengaturan: PengaturanFormat) -> dict:
    """Menyiapkan style Normal & Heading 1-4 supaya Word mengenalinya
    sebagai judul asli (perlu utk Daftar Isi otomatis / navigasi Word)."""
    styles = doc.styles

    normal = styles["Normal"]
    normal.font.name = pengaturan.font_latin
    normal.font.size = Pt(pengaturan.ukuran_font_latin_pt)
    rpr = normal.element.get_or_add_rPr()
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rpr.insert(0, rFonts)
    for tema_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        if rFonts.get(qn(f"w:{tema_attr}")) is not None:
            del rFonts.attrib[qn(f"w:{tema_attr}")]
    rFonts.set(qn("w:ascii"), pengaturan.font_latin)
    rFonts.set(qn("w:hAnsi"), pengaturan.font_latin)
    rFonts.set(qn("w:cs"), pengaturan.font_arab)

    style_map = {"Heading 1": None, "Heading 2": None, "Heading 3": None, "Heading 4": None}
    sp_bab = Cm(pengaturan.jarak_atas_judul_bab_cm).pt
    sp_a = pengaturan.spasi_sebelum_subbab_a_pt
    sp_transisi = pengaturan.spasi_transisi_judul_pt
    konfigurasi = {
        "Heading 1": dict(align=WD_ALIGN_PARAGRAPH.CENTER, ukuran=pengaturan.ukuran_font_bab_pt,
                          before=sp_bab, after=0, outline=0),
        "Heading 2": dict(align=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran=pengaturan.ukuran_font_subbab_a_pt,
                          before=sp_a, after=0, outline=1),
        "Heading 3": dict(align=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran=pengaturan.ukuran_font_subbab_angka_pt,
                          before=sp_transisi, after=0, outline=2),
        "Heading 4": dict(align=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran=pengaturan.ukuran_font_subbab_huruf_kecil_pt,
                          before=sp_transisi, after=0, outline=3),
    }
    for nama, cfg in konfigurasi.items():
        st = styles[nama]
        st.font.name = pengaturan.font_latin
        st.font.size = Pt(cfg["ukuran"])
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.alignment = cfg["align"]
        st.paragraph_format.space_before = Pt(cfg["before"])
        st.paragraph_format.space_after = Pt(cfg["after"])
        st.paragraph_format.line_spacing = 1.0
        st.paragraph_format.left_indent = None
        st.paragraph_format.first_line_indent = None
        rpr = st.element.get_or_add_rPr()
        rFonts = rpr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rpr.insert(0, rFonts)
        for tema_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            if rFonts.get(qn(f"w:{tema_attr}")) is not None:
                del rFonts.attrib[qn(f"w:{tema_attr}")]
        rFonts.set(qn("w:ascii"), pengaturan.font_latin)
        rFonts.set(qn("w:hAnsi"), pengaturan.font_latin)
        rFonts.set(qn("w:cs"), pengaturan.font_arab)
        style_map[nama] = st

    return style_map


# =====================================================================
# 7. PENGATURAN HALAMAN (ukuran, margin) & PENOMORAN
# =====================================================================

_URUTAN_ANAK_SECTPR = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols",
    "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi",
    "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]


def _sisip_elemen_sectpr(sectPr, elemen_baru, tag_lokal: str):
    """Menyisipkan elemen anak baru ke <w:sectPr> pada posisi yang benar
    menurut urutan skema OOXML (supaya tidak dianggap rusak oleh Word)."""
    idx_target = _URUTAN_ANAK_SECTPR.index(tag_lokal)
    for anak in list(sectPr):
        lokal = anak.tag.split("}")[-1]
        if lokal in _URUTAN_ANAK_SECTPR and _URUTAN_ANAK_SECTPR.index(lokal) > idx_target:
            anak.addprevious(elemen_baru)
            return
    sectPr.append(elemen_baru)


def _set_pgnumtype(sectPr, fmt: Optional[str] = None, start: Optional[int] = None):
    tag = qn("w:pgNumType")
    lama = sectPr.find(tag)
    if lama is not None:
        sectPr.remove(lama)
    el = OxmlElement("w:pgNumType")
    if fmt:
        el.set(qn("w:fmt"), fmt)
    if start is not None:
        el.set(qn("w:start"), str(start))
    _sisip_elemen_sectpr(sectPr, el, "pgNumType")


def _atur_ukuran_margin_section(section, pengaturan: PengaturanFormat):
    section.page_width = Cm(pengaturan.lebar_kertas_cm)
    section.page_height = Cm(pengaturan.tinggi_kertas_cm)
    section.top_margin = Cm(pengaturan.margin_atas_cm)
    section.bottom_margin = Cm(pengaturan.margin_bawah_cm)
    section.left_margin = Cm(pengaturan.margin_kiri_cm)
    section.right_margin = Cm(pengaturan.margin_kanan_cm)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)


def _tambah_bidang_nomor_halaman(paragraph: Paragraph, posisi: str):
    if posisi == "atas-kanan":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif posisi == "atas-kiri":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif posisi in ("atas-tengah", "bawah-tengah"):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def buat(tag_field, teks_instr=None, teks_cache=None):
        run = paragraph.add_run()
        el = OxmlElement("w:fldChar" if tag_field != "instrText" else "w:instrText")
        if tag_field == "begin":
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), "begin")
            run._r.append(el)
        elif tag_field == "instrText":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = teks_instr
            run._r.append(el)
        elif tag_field == "separate":
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), "separate")
            run._r.append(el)
        elif tag_field == "text":
            el = OxmlElement("w:t")
            el.text = teks_cache
            run._r.append(el)
        elif tag_field == "end":
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), "end")
            run._r.append(el)
        return run

    buat("begin")
    buat("instrText", teks_instr=" PAGE   \\* MERGEFORMAT ")
    buat("separate")
    buat("text", teks_cache="1")
    buat("end")


def _pecah_section_sebelum(doc: DocumentObject, paragraf_pemecah: Paragraph):
    """Menyisipkan section break TEPAT SEBELUM `paragraf_pemecah`
    (dipakai supaya bagian awal & isi punya format penomoran berbeda).
    Mengembalikan sectPr milik section yang BARU dibuat (section awal/depan)."""
    body = doc.element.body
    sectPr_akhir = body.find(qn("w:sectPr"))  # sectPr paling akhir = section TERAKHIR (isi)

    p_baru = OxmlElement("w:p")
    paragraf_pemecah._p.addprevious(p_baru)
    p_pemisah = Paragraph(p_baru, doc)

    sectPr_depan = copy.deepcopy(sectPr_akhir)
    # putuskan tautan header/footer dari section sebelumnya spy tdk mewarisi punya section lain
    for tag in ("w:headerReference", "w:footerReference"):
        for el in sectPr_depan.findall(qn(tag)):
            sectPr_depan.remove(el)
    for tag in ("w:headerReference", "w:footerReference"):
        for el in sectPr_akhir.findall(qn(tag)):
            sectPr_akhir.remove(el)

    pPr = p_pemisah._p.get_or_add_pPr()
    pPr.append(sectPr_depan)
    return sectPr_depan, sectPr_akhir


def _atur_penomoran_dua_bagian(doc: DocumentObject, daftar_paragraf_bab: list,
                                pengaturan: PengaturanFormat,
                                akhir_cover_paragraf: Optional[Paragraph] = None):
    """Bagian sebelum BAB pertama -> angka romawi kecil (i, ii, iii, ...).
    Mulai dari BAB pertama -> angka 1, 2, 3, ... (mulai ulang dari 1).

    Bila `akhir_cover_paragraf` diisi (paragraf pertama SESUDAH halaman
    sampul, mis. paragraf 'ABSTRAK'), sampul dipisah jadi section
    TERSENDIRI tanpa nomor halaman sama sekali, dan bagian depan sesudahnya
    (Abstrak dst) mulai penomoran romawinya dari "iii" (bukan "i") - sesuai
    pola pada dokumen acuan (halaman i & ii dianggap ada tapi tak dicetak
    nomornya, lazim utk halaman judul).

    Bila pengaturan.nomor_halaman_ganjil_genap aktif dan ada >=1 judul BAB
    terdeteksi, SETIAP bab dijadikan section tersendiri supaya bisa
    menerapkan aturan resmi Pedoman Penulisan A.8.a: halaman ganjil di
    kanan-atas, genap di kiri-atas, KECUALI halaman pertama tiap bab di
    tengah-bawah - sekaligus mengaktifkan restart nomor catatan kaki per
    bab (Pedoman D.4). Bila nonaktif, seluruh bagian isi memakai satu
    posisi nomor halaman yang konsisten (posisi_nomor_halaman)."""
    ada_cover_terpisah = False
    if akhir_cover_paragraf is not None:
        try:
            _ = akhir_cover_paragraf.text  # pastikan elemen masih valid/terpasang
            sectPr_cover, _sisa_setelah_cover = _pecah_section_sebelum(doc, akhir_cover_paragraf)
            _set_pgnumtype(sectPr_cover, fmt="lowerRoman")  # tak pernah tampil (tanpa footer)
            ada_cover_terpisah = True
        except Exception:
            ada_cover_terpisah = False

    paragraf_bab_pertama = daftar_paragraf_bab[0]
    sectPr_depan, sisa = _pecah_section_sebelum(doc, paragraf_bab_pertama)
    _set_pgnumtype(sectPr_depan, fmt="lowerRoman", start=3 if ada_cover_terpisah else 1)

    pakai_ganjil_genap = pengaturan.nomor_halaman_ganjil_genap

    # Susun sectPr per-BAB dgn URUTAN YANG BENAR: _pecah_section_sebelum(doc, p)
    # selalu memecah section YANG SEDANG "aktif di akhir" (variabel `sisa`)
    # jadi [bagian sebelum p] + [sisa baru = mulai dari p]. Jadi memanggilnya
    # utk BAB ke-2 akan menghasilkan section BAB PERTAMA yg sudah lengkap
    # (bukan section BAB ke-2!) - makanya hasil "bagian sebelum p" itulah
    # yg didorong ke daftar, BUKAN `sisa`-nya.
    sectPr_tiap_bab = []
    if pakai_ganjil_genap and len(daftar_paragraf_bab) > 1:
        for p_bab in daftar_paragraf_bab[1:]:
            sectPr_bab_selesai, sisa = _pecah_section_sebelum(doc, p_bab)
            sectPr_tiap_bab.append(sectPr_bab_selesai)
    sectPr_tiap_bab.append(sisa)  # BAB terakhir = sisa yg tersisa di akhir body

    if pakai_ganjil_genap:
        for i, sectPr in enumerate(sectPr_tiap_bab):
            _set_pgnumtype(sectPr, fmt="decimal", start=1 if i == 0 else None)
            _atur_footnote_restart_per_bab(sectPr, pengaturan.catatan_kaki_mulai_ulang_tiap_bab)
            if sectPr.find(qn("w:titlePg")) is None:
                _sisip_elemen_sectpr(sectPr, OxmlElement("w:titlePg"), "titlePg")
    else:
        # tanpa mode ganjil/genap: tetap 1 section utk seluruh isi (spt semula)
        _set_pgnumtype(sisa, fmt="decimal", start=1)

    for sect in doc.sections:
        _atur_ukuran_margin_section(sect, pengaturan)

    if ada_cover_terpisah:
        cover_sect = doc.sections[0]
        cover_sect.footer.is_linked_to_previous = False
        for p in cover_sect.footer.paragraphs:
            p.text = ""  # sengaja dikosongkan - sampul TIDAK bernomor halaman
        idx_depan = 1
    else:
        idx_depan = 0

    depan = doc.sections[idx_depan]
    depan.footer.is_linked_to_previous = False
    for p in depan.footer.paragraphs:
        p.text = ""
    fp_depan = depan.footer.paragraphs[0] if depan.footer.paragraphs else depan.footer.add_paragraph()
    _tambah_bidang_nomor_halaman(fp_depan, pengaturan.posisi_nomor_halaman)

    seksi_isi = doc.sections[idx_depan + 1:]
    if pakai_ganjil_genap:
        doc.settings.odd_and_even_pages_header_footer = True
        for sect in seksi_isi:
            sect.different_first_page_header_footer = True
            # footer HANYA tampil di halaman pertama tiap bab (tengah-bawah)
            sect.first_page_footer.is_linked_to_previous = False
            for p in sect.first_page_footer.paragraphs:
                p.text = ""
            fp = (sect.first_page_footer.paragraphs[0] if sect.first_page_footer.paragraphs
                  else sect.first_page_footer.add_paragraph())
            _tambah_bidang_nomor_halaman(fp, "bawah-tengah")
            sect.footer.is_linked_to_previous = False
            for p in sect.footer.paragraphs:
                p.text = ""
            # header genap -> kiri-atas
            sect.even_page_header.is_linked_to_previous = False
            for p in sect.even_page_header.paragraphs:
                p.text = ""
            hp_genap = (sect.even_page_header.paragraphs[0] if sect.even_page_header.paragraphs
                        else sect.even_page_header.add_paragraph())
            _tambah_bidang_nomor_halaman(hp_genap, "atas-kiri")
            # header ganjil (default) -> kanan-atas
            sect.header.is_linked_to_previous = False
            for p in sect.header.paragraphs:
                p.text = ""
            hp_ganjil = sect.header.paragraphs[0] if sect.header.paragraphs else sect.header.add_paragraph()
            _tambah_bidang_nomor_halaman(hp_ganjil, "atas-kanan")
    else:
        for sect in seksi_isi:
            sect.footer.is_linked_to_previous = False
            for p in sect.footer.paragraphs:
                p.text = ""
            fp_isi = sect.footer.paragraphs[0] if sect.footer.paragraphs else sect.footer.add_paragraph()
            _tambah_bidang_nomor_halaman(fp_isi, pengaturan.posisi_nomor_halaman)


def _atur_penomoran_satu_bagian(doc: DocumentObject, pengaturan: PengaturanFormat):
    section = doc.sections[0]
    section.footer.is_linked_to_previous = False
    for p in section.footer.paragraphs:
        p.text = ""
    fp = section.footer.paragraphs[0] if section.footer.paragraphs else section.footer.add_paragraph()
    _tambah_bidang_nomor_halaman(fp, pengaturan.posisi_nomor_halaman)


# =====================================================================
# 8. DAFTAR ISI OTOMATIS (opsional)
# =====================================================================

def _sisipkan_daftar_isi(doc: DocumentObject):
    """Mencari paragraf berbunyi 'DAFTAR ISI' dan menyisipkan field TOC
    Word tepat sesudahnya. Field ini baru terisi setelah dibuka di Word
    lalu di-update (klik kanan atas area TOC -> Update Field, atau
    tekan Ctrl+A lalu F9)."""
    target = None
    for p in doc.paragraphs:
        if p.text.strip().upper() == "DAFTAR ISI":
            target = p
            break
    if target is None:
        return False

    p_baru_el = OxmlElement("w:p")
    target._p.addnext(p_baru_el)
    p_toc = Paragraph(p_baru_el, doc)

    run1 = p_toc.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run1._r.append(fld_begin)

    run2 = p_toc.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    run2._r.append(instr)

    run3 = p_toc.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run3._r.append(fld_sep)

    run4 = p_toc.add_run("Klik kanan di sini lalu pilih \u201cUpdate Field\u201d setelah membuka file ini di Word.")

    run5 = p_toc.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run5._r.append(fld_end)
    return True


def _kumpulkan_paragraf_tabel(doc: DocumentObject):
    """Mengumpulkan semua paragraf di dalam sel tabel (termasuk tabel
    bersarang), karena doc.paragraphs TIDAK menjangkau isi tabel."""
    hasil = []

    def telusuri_tabel(tabel):
        for baris in tabel.rows:
            for sel in baris.cells:
                hasil.extend(sel.paragraphs)
                for sub_tabel in sel.tables:
                    telusuri_tabel(sub_tabel)

    for t in doc.tables:
        telusuri_tabel(t)
    return hasil


def _terapkan_format_sel_tabel(paragraph: Paragraph, pengaturan: PengaturanFormat):
    """Format ringan utk paragraf di dalam sel tabel: font & ukuran
    konsisten, TANPA indentasi baris-pertama (supaya isi tabel tidak
    tampak aneh menjorok)."""
    pf = paragraph.paragraph_format
    pf.first_line_indent = None
    pf.line_spacing = 1.0
    _set_font_tanda_paragraf(paragraph, pengaturan.font_latin, pengaturan.ukuran_font_latin_pt,
                              pengaturan.font_arab, pengaturan.ukuran_font_arab_pt)
    for run in paragraph.runs:
        _set_font_run(run, pengaturan.font_latin, pengaturan.ukuran_font_latin_pt,
                      pengaturan.font_arab, pengaturan.ukuran_font_arab_pt)


# =====================================================================
# 8b. CATATAN KAKI (footnotes.xml)
# =====================================================================
# python-docx tidak punya API tingkat-tinggi utk footnotes, jadi bagian
# ini diakses & ditulis ulang langsung lewat relationship + XML mentah.
# PENTING: memakai docx.oxml.parse_xml (BUKAN lxml.etree biasa) supaya
# elemen yang dihasilkan dikenali sebagai kelas CT_P dst milik python-docx
# (kalau pakai lxml polos, Paragraph(...).text akan diam-diam bernilai
# None alih-alih teks sesungguhnya).

_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _bagian_footnotes(doc: DocumentObject):
    """Mengembalikan (Part, elemen_akar) utk word/footnotes.xml, atau
    (None, None) bila dokumen tidak memilikinya."""
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes"):
            bagian = rel.target_part
            akar = parse_xml(bagian.blob)
            return bagian, akar
    return None, None


def format_catatan_kaki(doc: DocumentObject, pengaturan: PengaturanFormat) -> int:
    """Memformat seluruh isi catatan kaki (footnotes.xml) sesuai Pedoman
    Penulisan D.3: font ukuran 10 (Latin) / 14 (Arab), rata kiri-kanan,
    baris pertama menjorok spt paragraf biasa. Baris separator/
    continuationSeparator bawaan Word TIDAK disentuh. Mengembalikan
    jumlah paragraf catatan kaki yang diformat."""
    bagian, akar = _bagian_footnotes(doc)
    if bagian is None:
        return 0

    jumlah = 0
    for footnote in akar.findall(qn("w:footnote")):
        jenis = footnote.get(qn("w:type"))
        if jenis in ("separator", "continuationSeparator"):
            continue
        for p_el in footnote.findall(qn("w:p")):
            paragraph = Paragraph(p_el, doc)
            pf = paragraph.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.first_line_indent = Cm(pengaturan.indentasi_baris_pertama_cm)
            pf.line_spacing = 1.0
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            _set_font_tanda_paragraf(
                paragraph, pengaturan.font_latin, pengaturan.ukuran_font_catatan_kaki_pt,
                pengaturan.font_arab, pengaturan.ukuran_font_catatan_kaki_arab_pt,
            )
            for run in paragraph.runs:
                _set_font_run(
                    run, pengaturan.font_latin, pengaturan.ukuran_font_catatan_kaki_pt,
                    pengaturan.font_arab, pengaturan.ukuran_font_catatan_kaki_arab_pt,
                )
            jumlah += 1

    if jumlah:
        bagian._blob = etree.tostring(akar, xml_declaration=True, encoding="UTF-8", standalone=True)
    return jumlah


def _atur_footnote_restart_per_bab(sectPr, aktif: bool = True):
    """Mengatur <w:footnotePr><w:numRestart val='eachSect'/></w:footnotePr>
    pada satu sectPr, supaya penomoran catatan kaki mulai ulang dari 1
    setiap section baru (Pedoman D.4: "nomor catatan kaki dimulai dari
    angka 1 pada setiap bab"). Perlu section terpisah per BAB agar benar2
    per-bab, bukan sekadar per-section-lain."""
    lama = sectPr.find(qn("w:footnotePr"))
    if lama is not None:
        sectPr.remove(lama)
    if not aktif:
        return
    footnotePr = OxmlElement("w:footnotePr")
    numRestart = OxmlElement("w:numRestart")
    numRestart.set(qn("w:val"), "eachSect")
    footnotePr.append(numRestart)
    _sisip_elemen_sectpr(sectPr, footnotePr, "footnotePr")


# =====================================================================
# 9. FUNGSI UTAMA
# =====================================================================

@dataclass
class DataAdministratif:
    """Data isian untuk menghasilkan halaman administratif tesis/skripsi
    (Sampul/Cover, Pernyataan Keaslian, Tanda Persetujuan, Tanda Pengesahan)."""
    jenis_karya: str = "TESIS"                 # atau "SKRIPSI"
    judul: str = ""
    nama: str = ""
    nim: str = ""
    program_studi: str = ""
    konsentrasi: str = ""
    strata: str = "Strata Dua"
    gelar: str = "Magister Agama (M.Ag.)"
    nama_program_lengkap: str = ""             # utk baris "Diajukan kepada Program Studi..."
    kota: str = "Jakarta"
    tanggal: str = ""                          # kosongkan utk titik-titik "..............."
    pembimbing_1: str = ""
    pembimbing_2: str = ""
    ketua_sidang: str = ""
    penguji_1: str = ""
    penguji_2: str = ""
    sekretaris: str = ""
    # --- khusus halaman sampul/cover ---
    nama_kampus_lengkap: str = "PASCASARJANA UNIVERSITAS PTIQ JAKARTA"
    tahun_masehi: str = ""                     # kosongkan utk otomatis (tahun berjalan)
    tahun_hijriah: str = ""                    # kosongkan utk tidak menampilkan "H."
    sisipkan_logo: bool = False
    path_logo: str = ""                        # kosongkan utk pakai logo bawaan (assets/logo_ptiq.png)


# =====================================================================
# 10. HALAMAN ADMINISTRATIF (Pernyataan Keaslian / Tanda Persetujuan /
#     Tanda Pengesahan) — dibangun ulang dari nol sesuai templat presisi,
#     BUKAN sekadar deteksi+format teks bebas (layout halaman ini terlalu
#     baku/khas utk didekati dgn heuristik paragraf biasa).
# =====================================================================

# Logo bawaan (PTIQ) disertakan sbg contoh di folder assets/ persis
# sebelah format_engine.py - dicari relatif thd lokasi modul ini, BUKAN thd
# direktori kerja saat ini, supaya tetap ketemu walau aplikasi dijalankan
# dari folder lain.
PATH_LOGO_BAWAAN = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "logo_ptiq.png")
LEBAR_LOGO_CM_DEFAULT = 5.72  # sesuai ukuran pada dokumen acuan pengguna

JUDUL_HALAMAN_ADMINISTRATIF = [
    "ABSTRAK", "ABSTRACT", "PERNYATAAN KEASLIAN TESIS", "PERNYATAAN KEASLIAN SKRIPSI",
    "TANDA PERSETUJUAN TESIS", "TANDA PERSETUJUAN SKRIPSI",
    "TANDA PENGESAHAN TESIS", "TANDA PENGESAHAN SKRIPSI",
    "PEDOMAN TRANSLITERASI ARAB-LATIN", "KATA PENGANTAR", "DAFTAR ISI",
    "DAFTAR TABEL", "DAFTAR GAMBAR", "DAFTAR LAMPIRAN", "DAFTAR PUSTAKA",
]

# Pedoman Penulisan (Bab III.A.4.b): margin ATAS 10cm HANYA utk halaman bab,
# kata pengantar, daftar isi, daftar tabel, dan daftar pustaka - bukan utk
# SEMUA judul bagian awal (mis. Abstrak/Pernyataan/dll tetap margin biasa).
JUDUL_DAPAT_MARGIN_10CM = [
    "KATA PENGANTAR", "DAFTAR ISI", "DAFTAR TABEL", "DAFTAR PUSTAKA",
]


def terapkan_halaman_baru_judul_baku(doc: DocumentObject, pengaturan: PengaturanFormat) -> int:
    """Menandai paragraf yang PERSIS berjudul salah satu bagian awal baku
    (ABSTRAK, KATA PENGANTAR, DAFTAR ISI, dst - lihat JUDUL_HALAMAN_ADMINISTRATIF)
    supaya mulai halaman baru + tengah + tebal, walau judul itu tidak
    cocok pola BAB/A./1./a. yang dideteksi scan_dokumen(). Teks paragraf
    TIDAK diubah. Aman dipanggil kapan pun (mis. sebelum ATAU sesudah
    menyisipkan templat Pernyataan/Persetujuan/Pengesahan).

    Sesuai Pedoman Penulisan: KATA PENGANTAR/DAFTAR ISI/DAFTAR TABEL/
    DAFTAR PUSTAKA didorong ke margin-10cm (spt halaman bab); judul
    bagian awal lainnya (Abstrak, Pernyataan Keaslian, dst) memakai
    margin standar (space_after kecil saja, tidak didorong jauh)."""
    jumlah = 0
    for p in doc.paragraphs:
        t = p.text.strip().upper()
        if t in JUDUL_HALAMAN_ADMINISTRATIF:
            for run in p.runs:
                run.font.bold = True
            pf = p.paragraph_format
            pf.page_break_before = True
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = None
            if t in JUDUL_DAPAT_MARGIN_10CM:
                pf.space_before = Pt(Cm(pengaturan.jarak_atas_judul_bab_cm).pt)
            else:
                pf.space_before = Pt(0)
            pf.space_after = Pt(pengaturan.spasi_transisi_judul_pt)
            jumlah += 1
    return jumlah


def _paragraf_kosong_setelah(p: Paragraph) -> Paragraph:
    """Menyisipkan satu paragraf kosong baru TEPAT SESUDAH `p`, mengembalikan
    paragraf baru tsb supaya bisa dipakai sbg acuan sisip berikutnya."""
    p_baru_el = OxmlElement("w:p")
    p._p.addnext(p_baru_el)
    return Paragraph(p_baru_el, p._parent)


def _cari_rentang_bagian(doc: DocumentObject, judul_target: str) -> Optional[tuple]:
    """Mencari indeks paragraf [awal, akhir) utk satu bagian front-matter
    yang judulnya PERSIS `judul_target` (tanpa memandang huruf besar/kecil).
    `akhir` adalah indeks pertama SESUDAH bagian ini (batas: judul
    front-matter lain, judul BAB, atau akhir dokumen)."""
    paras = doc.paragraphs
    idx_judul = None
    for i, p in enumerate(paras):
        if p.text.strip().upper() == judul_target.upper():
            idx_judul = i
            break
    if idx_judul is None:
        return None
    akhir = len(paras)
    for j in range(idx_judul + 1, len(paras)):
        t = paras[j].text.strip().upper()
        if t in JUDUL_HALAMAN_ADMINISTRATIF and t != judul_target.upper():
            akhir = j
            break
        if _RE_BAB.match(paras[j].text.strip()):
            akhir = j
            break
    return (idx_judul, akhir)


def _hapus_paragraf_indeks(doc: DocumentObject, awal: int, akhir: int) -> Paragraph:
    """Menghapus paragraf doc.paragraphs[awal:akhir]. Mengembalikan paragraf
    tepat SEBELUM rentang yg dihapus (acuan utk menyisip konten baru
    menggantikannya) - membuat paragraf kosong baru bila awal==0."""
    paras = doc.paragraphs
    if awal == 0:
        acuan_el = OxmlElement("w:p")
        paras[0]._p.addprevious(acuan_el)
        acuan = Paragraph(acuan_el, doc)
    else:
        acuan = paras[awal - 1]
    for p in paras[awal:akhir]:
        p._p.getparent().remove(p._p)
    return acuan


def _atur_paragraf_dasar(paragraph: Paragraph, pengaturan: PengaturanFormat,
                          jc=None, spasi_sebelum_pt=0, spasi_sesudah_pt=0):
    pf = paragraph.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(spasi_sebelum_pt)
    pf.space_after = Pt(spasi_sesudah_pt)
    pf.first_line_indent = None
    pf.left_indent = None
    if jc is not None:
        pf.alignment = jc


def _tambah_teks(paragraph: Paragraph, teks: str, pengaturan: PengaturanFormat,
                  tebal=False, ukuran_pt=None):
    run = paragraph.add_run(teks)
    _set_font_run(run, pengaturan.font_latin, ukuran_pt or pengaturan.ukuran_font_latin_pt,
                  pengaturan.font_arab, (ukuran_pt or pengaturan.ukuran_font_latin_pt) + 2)
    run.font.bold = tebal
    return run


def _cari_atau_buat_anak_ppr(pPr, tag_lokal: str):
    """Sama seperti _cari_atau_buat_anak_rpr, tapi generik utk anak <w:pPr>
    APAPUN (mis. w:tabs, w:ind, w:numPr) - selalu disisipkan pada posisi
    yang benar menurut _URUTAN_ANAK_PPR, bukan sekadar ditempel di akhir."""
    tag_qn = qn(f"w:{tag_lokal}")
    existing = pPr.find(tag_qn)
    if existing is not None:
        return existing
    elemen_baru = OxmlElement(f"w:{tag_lokal}")
    idx_target = _URUTAN_ANAK_PPR.index(tag_lokal)
    for anak in list(pPr):
        lokal = anak.tag.split("}")[-1]
        if lokal in _URUTAN_ANAK_PPR and _URUTAN_ANAK_PPR.index(lokal) > idx_target:
            anak.addprevious(elemen_baru)
            return elemen_baru
    pPr.append(elemen_baru)
    return elemen_baru


def _tambah_tab_stop(paragraph: Paragraph, posisi_cm: float, jenis: str = "left"):
    pPr = paragraph._p.get_or_add_pPr()
    tabs = _cari_atau_buat_anak_ppr(pPr, "tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), jenis)
    tab.set(qn("w:pos"), str(Cm(posisi_cm).twips))
    tabs.append(tab)


def _judul_halaman_administratif(doc: DocumentObject, teks: str, pengaturan: PengaturanFormat,
                                  style_map: dict, jarak_atas_cm: float = 0.0) -> Paragraph:
    """Membuat judul halaman administratif (mis. 'PERNYATAAN KEASLIAN TESIS'):
    halaman baru, tengah, tebal. Sesuai Pedoman Penulisan, halaman ini TIDAK
    termasuk yang mendapat margin-atas 10cm (hanya bab/pengantar/daftar isi/
    daftar tabel/daftar pustaka yang dapat itu) - jadi default TIDAK didorong
    turun, memakai margin standar seperti naskah biasa."""
    p = doc.add_paragraph()
    p.style = style_map["Heading 1"]
    pf = p.paragraph_format
    pf.page_break_before = True
    pf.space_before = Pt(Cm(jarak_atas_cm).pt) if jarak_atas_cm else Pt(0)
    pf.space_after = Pt(pengaturan.spasi_transisi_judul_pt)
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _tambah_teks(p, teks, pengaturan, tebal=True, ukuran_pt=pengaturan.ukuran_font_latin_pt)
    return p


def _baris_label_nilai(doc: DocumentObject, label: str, nilai: str, pengaturan: PengaturanFormat,
                        posisi_tab_cm: float = 4.5) -> Paragraph:
    p = doc.add_paragraph()
    _atur_paragraf_dasar(p, pengaturan)
    _tambah_tab_stop(p, posisi_tab_cm)
    _tambah_teks(p, label, pengaturan)
    p.add_run("\t")
    _tambah_teks(p, f": {nilai}", pengaturan)
    return p


def _paragraf_tengah(doc: DocumentObject, teks: str, pengaturan: PengaturanFormat,
                      tebal=False) -> Paragraph:
    p = doc.add_paragraph()
    _atur_paragraf_dasar(p, pengaturan, jc=WD_ALIGN_PARAGRAPH.CENTER)
    _tambah_teks(p, teks, pengaturan, tebal=tebal)
    return p


def _paragraf_rata_kiri(doc: DocumentObject, teks: str, pengaturan: PengaturanFormat) -> Paragraph:
    p = doc.add_paragraph()
    _atur_paragraf_dasar(p, pengaturan)
    _tambah_teks(p, teks, pengaturan)
    return p


def _paragraf_kosong(doc: DocumentObject) -> Paragraph:
    p = doc.add_paragraph()
    _atur_paragraf_dasar(p, PengaturanFormat())
    return p


def _blok_tanda_tangan_tunggal(doc: DocumentObject, baris_baris: list, pengaturan: PengaturanFormat,
                                indent_kiri_cm: float = 7.5):
    """Blok tanda tangan di sisi kanan (mis. 'Jakarta, ...' / 'Yang Membuat
    Pernyataan,'), dibuat dgn indentasi-kiri besar + rata tengah (bukan rata
    kanan murni) - meniru teknik pada dokumen acuan."""
    for baris in baris_baris:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_after = Pt(0)
        pf.left_indent = Cm(indent_kiri_cm)
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _tambah_teks(p, baris, pengaturan)


def _daftar_bernomor(doc: DocumentObject, butir_butir: list, pengaturan: PengaturanFormat):
    """Daftar bernomor sederhana (1. 2. 3. ...) memakai indentasi gantung,
    TANPA bergantung ke definisi numbering.xml (supaya tak perlu menyalin
    definisi list dari dokumen lain - lebih portabel)."""
    for i, teks in enumerate(butir_butir, start=1):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.line_spacing = 1.0
        pf.space_after = Pt(6)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.left_indent = Cm(0.7)
        pf.first_line_indent = Cm(-0.7)
        _tambah_teks(p, f"{i}.\t", pengaturan)
        _tambah_teks(p, teks, pengaturan)


def _tabel_penguji(doc: DocumentObject, baris_baris: list, pengaturan: PengaturanFormat):
    """Tabel daftar penguji 4 kolom (No / Nama Penguji / Jabatan dalam Tim /
    Tanda Tangan), meniru struktur & lebar kolom dokumen acuan."""
    tabel = doc.add_table(rows=1, cols=4)
    tabel.style = "Table Grid"
    tabel.alignment = WD_TABLE_ALIGNMENT.CENTER
    lebar_kolom_cm = [1.0, 5.6, 4.5, 3.3]
    for sel, lebar in zip(tabel.rows[0].cells, lebar_kolom_cm):
        sel.width = Cm(lebar)
    header = ["No", "Nama Penguji", "Jabatan dalam Tim", "Tanda Tangan"]
    for sel, teks in zip(tabel.rows[0].cells, header):
        sel.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _tambah_teks(sel.paragraphs[0], teks, pengaturan, tebal=False)
    for no, nama, jabatan in baris_baris:
        row = tabel.add_row()
        for sel, lebar in zip(row.cells, lebar_kolom_cm):
            sel.width = Cm(lebar)
        row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _tambah_teks(row.cells[0].paragraphs[0], str(no), pengaturan)
        _tambah_teks(row.cells[1].paragraphs[0], nama or "", pengaturan)
        row.cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        _tambah_teks(row.cells[2].paragraphs[0], jabatan, pengaturan)
    return tabel


def _elemen_terakhir_body(doc: DocumentObject):
    """Elemen anak body PALING AKHIR sebelum sectPr saat ini (dipakai sbg
    penanda 'batas lama' SEBELUM menambah paragraf/tabel baru lewat
    doc.add_paragraph()/add_table(), supaya nanti bisa dibedakan mana
    yang lama vs yang baru ditambahkan)."""
    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    anak = list(body)
    if sectPr is not None:
        idx = anak.index(sectPr)
        return anak[idx - 1] if idx > 0 else None
    return anak[-1] if anak else None


def _pindahkan_elemen_ke_posisi(doc: DocumentObject, acuan: Paragraph, penanda_lama=None):
    """python-docx selalu MENAMBAHKAN paragraf/tabel baru di AKHIR body
    (doc.add_paragraph/add_table). Fungsi ini memindahkan HANYA elemen yang
    baru saja ditambahkan - yaitu semua elemen SESUDAH `penanda_lama`
    (batas akhir body SEBELUM konten baru mulai ditambahkan; ambil dari
    `_elemen_terakhir_body()` yang dipanggil SEBELUM menambah konten baru)
    sampai akhir body - ke posisi tepat SESUDAH `acuan`. Konten lain yang
    kebetulan berada di antara `acuan` dan akhir dokumen (mis. BAB-BAB
    sesudahnya) TIDAK ikut disentuh."""
    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    semua_anak = list(body)
    if penanda_lama is not None:
        idx_mulai = semua_anak.index(penanda_lama) + 1
    else:
        idx_mulai = 0
    idx_akhir = semua_anak.index(sectPr) if sectPr is not None else len(semua_anak)
    elemen_baru = semua_anak[idx_mulai:idx_akhir]

    penanda = acuan._p
    for el in elemen_baru:
        penanda.addnext(el)
        penanda = el


def sisipkan_pernyataan_keaslian(doc: DocumentObject, data: DataAdministratif,
                                  pengaturan: PengaturanFormat, style_map: dict) -> bool:
    judul_cari = f"PERNYATAAN KEASLIAN {data.jenis_karya}"
    rentang = _cari_rentang_bagian(doc, judul_cari)
    acuan = _hapus_paragraf_indeks(doc, *rentang) if rentang else doc.paragraphs[-1]
    penanda_lama = _elemen_terakhir_body(doc)

    _judul_halaman_administratif(doc, judul_cari, pengaturan, style_map)
    _paragraf_kosong(doc)
    _paragraf_rata_kiri(doc, "Yang bertanda tangan dibawah ini:", pengaturan)
    _paragraf_kosong(doc)
    _baris_label_nilai(doc, "Nama", data.nama, pengaturan)
    _baris_label_nilai(doc, "Nomor Induk Mahasiswa", data.nim, pengaturan)
    _baris_label_nilai(doc, "Program Studi", data.program_studi, pengaturan)
    _baris_label_nilai(doc, "Konsentrasi", data.konsentrasi, pengaturan)
    _baris_label_nilai(doc, "Judul", data.judul, pengaturan)
    _paragraf_kosong(doc)
    _paragraf_rata_kiri(doc, "Menyatakan bahwa:", pengaturan)
    _daftar_bernomor(doc, [
        f"{data.jenis_karya.capitalize()} ini adalah murni hasil karya sendiri. "
        "Apabila saya mengutip dari karya orang lain, maka saya akan mencantumkan "
        "sumbernya sesuai dengan ketentuan yang berlaku.",
        f"Apabila di kemudian hari terbukti atau dapat dibuktikan {data.jenis_karya.lower()} "
        "ini hasil jiplakan (plagiat), maka saya bersedia menerima sanksi atas perbuatan "
        "tersebut sesuai dengan sanksi yang berlaku dilingkungan Universitas PTIQ dan "
        "peraturan perundang-undangan yang berlaku.",
    ], pengaturan)
    _paragraf_kosong(doc)
    _paragraf_kosong(doc)
    tanggal = data.tanggal or "…………………………"
    _blok_tanda_tangan_tunggal(doc, [f"{data.kota}, {tanggal}", "Yang Membuat Pernyataan,",
                                      "", "", "", f"{data.nama}"], pengaturan)

    _pindahkan_elemen_ke_posisi(doc, acuan, penanda_lama)
    return True


def sisipkan_cover(doc: DocumentObject, data: DataAdministratif) -> Optional[Paragraph]:
    """Membangun ulang halaman SAMPUL/COVER meniru persis contoh acuan
    pengguna: rata tengah, font Cambria 12pt (BUKAN font body dokumen -
    ini sesuai apa yg tercatat di contoh acuan), tanpa tebal kecuali nama
    mahasiswa, tanpa nomor halaman. Menggantikan seluruh isi dari AWAL
    dokumen sampai paragraf pertama yg cocok judul bagian awal baku (mis.
    'ABSTRAK') - itulah batas akhir sampul. Bila penanda itu tak
    ditemukan sama sekali, sampul disisipkan di paling depan TANPA
    menghapus apa pun (supaya tidak berisiko menghapus seluruh dokumen).

    Mengembalikan paragraf PERTAMA SESUDAH sampul (mis. paragraf 'ABSTRAK')
    - dipakai pemanggil utk memisahkan sampul jadi section tersendiri TANPA
    nomor halaman (lihat `terapkan_format`/`_atur_penomoran_dua_bagian`).
    None bila tak ada paragraf sesudahnya (jarang, dokumen cuma berisi
    sampul saja)."""
    batas_akhir = None
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip().upper() in JUDUL_HALAMAN_ADMINISTRATIF:
            batas_akhir = i
            break

    if batas_akhir is not None and batas_akhir > 0:
        acuan = _hapus_paragraf_indeks(doc, 0, batas_akhir)
    elif doc.paragraphs:
        acuan_el = OxmlElement("w:p")
        doc.paragraphs[0]._p.addprevious(acuan_el)
        acuan = Paragraph(acuan_el, doc)
    else:
        acuan = doc.add_paragraph()
    penanda_lama = _elemen_terakhir_body(doc)

    font_sampul = "Cambria"
    ukuran_sampul = 12.0

    def _p_sampul(teks: str = "", tebal: bool = False) -> Paragraph:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.line_spacing = 1.0
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.first_line_indent = None
        if teks:
            run = p.add_run(teks)
            _set_font_run(run, font_sampul, ukuran_sampul, font_sampul, ukuran_sampul)
            run.font.bold = tebal
        return p

    _p_sampul(data.judul.upper())
    _p_sampul()
    _p_sampul(data.jenis_karya)
    _p_sampul(f"Diajukan kepada {data.nama_program_lengkap or data.program_studi}")
    _p_sampul(f"sebagai salah satu persyaratan menyelesaikan studi {data.strata}")
    _p_sampul(f"untuk memperoleh gelar {data.gelar}")

    path_logo_dipakai = (data.path_logo or "").strip() or PATH_LOGO_BAWAAN
    logo_terpasang = False
    if data.sisipkan_logo and os.path.isfile(path_logo_dipakai):
        # Struktur presisi sesuai dokumen acuan pengguna (dgn logo): 2 baris
        # kosong, lalu gambar rata-tengah lebar ~5,72cm (tinggi menyesuaikan
        # proporsi asli gambar), lalu 1 baris kosong, baru "Oleh:".
        _p_sampul()
        _p_sampul()
        p_gambar = doc.add_paragraph()
        p_gambar.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_gambar.paragraph_format.space_before = Pt(0)
        p_gambar.paragraph_format.space_after = Pt(0)
        try:
            p_gambar.add_run().add_picture(path_logo_dipakai, width=Cm(LEBAR_LOGO_CM_DEFAULT))
            logo_terpasang = True
        except Exception:
            logo_terpasang = False
        _p_sampul()
    if not logo_terpasang:
        for _ in range(10):  # ruang kosong (spt tempat logo pada contoh acuan tanpa logo)
            _p_sampul()

    _p_sampul("Oleh:")
    _p_sampul(data.nama.upper())
    _p_sampul(f"NIM: {data.nim}")
    for _ in range(3):
        _p_sampul()
    _p_sampul((data.nama_program_lengkap or data.program_studi).upper())
    _p_sampul(f"KONSENTRASI {data.konsentrasi.upper()}")
    _p_sampul(data.nama_kampus_lengkap.upper())
    tahun_m = data.tahun_masehi.strip() or str(datetime.date.today().year)
    tahun_h = data.tahun_hijriah.strip()
    p_terakhir = _p_sampul(f"{tahun_m} M/{tahun_h} H." if tahun_h else tahun_m)

    _pindahkan_elemen_ke_posisi(doc, acuan, penanda_lama)
    if not acuan.text.strip():
        # acuan adalah paragraf kosong yang sengaja dibuat sbg penanda sisip
        # (bukan konten asli) - buang supaya tidak ada baris kosong nyasar
        # di posisi paling awal dokumen.
        acuan._p.getparent().remove(acuan._p)

    p_setelah_el = p_terakhir._p.getnext()
    if p_setelah_el is not None and p_setelah_el.tag == qn("w:p"):
        return Paragraph(p_setelah_el, doc)
    return None


def sisipkan_tanda_persetujuan(doc: DocumentObject, data: DataAdministratif,
                                pengaturan: PengaturanFormat, style_map: dict) -> bool:
    judul_cari = f"TANDA PERSETUJUAN {data.jenis_karya}"
    rentang = _cari_rentang_bagian(doc, judul_cari)
    acuan = _hapus_paragraf_indeks(doc, *rentang) if rentang else doc.paragraphs[-1]
    penanda_lama = _elemen_terakhir_body(doc)

    _judul_halaman_administratif(doc, judul_cari, pengaturan, style_map)
    _paragraf_kosong(doc)
    _paragraf_tengah(doc, data.judul.upper(), pengaturan)
    _paragraf_kosong(doc)
    _paragraf_tengah(doc, data.jenis_karya, pengaturan)
    _paragraf_tengah(
        doc, f"Diajukan kepada {data.nama_program_lengkap or data.program_studi}", pengaturan)
    _paragraf_tengah(doc, f"sebagai salah satu persyaratan menyelesaikan studi {data.strata}", pengaturan)
    _paragraf_tengah(doc, f"untuk memperoleh gelar {data.gelar}", pengaturan)
    _paragraf_kosong(doc)
    _paragraf_tengah(doc, "Disusun Oleh:", pengaturan)
    _paragraf_tengah(doc, data.nama, pengaturan)
    _paragraf_tengah(doc, f"NIM: {data.nim}", pengaturan)
    _paragraf_kosong(doc)
    _paragraf_tengah(doc, "Telah selesai dibimbing oleh kami, dan menyetujui untuk selanjutnya "
                          "dapat diujikan.", pengaturan)
    _paragraf_kosong(doc)
    tanggal = data.tanggal or "…………………………"
    _paragraf_tengah(doc, f"{data.kota}, {tanggal}", pengaturan)
    _paragraf_tengah(doc, "Menyetujui:", pengaturan)
    _paragraf_kosong(doc)

    p_label = doc.add_paragraph()
    _atur_paragraf_dasar(p_label, pengaturan)
    _tambah_tab_stop(p_label, 0.75)
    _tambah_tab_stop(p_label, 8.5)
    p_label.add_run("\t")
    _tambah_teks(p_label, "Pembimbing I,", pengaturan)
    p_label.add_run("\t")
    _tambah_teks(p_label, "Pembimbing II,", pengaturan)
    for _ in range(4):
        _paragraf_kosong(doc)
    p_nama = doc.add_paragraph()
    _atur_paragraf_dasar(p_nama, pengaturan)
    _tambah_tab_stop(p_nama, 0.75)
    _tambah_tab_stop(p_nama, 8.5)
    p_nama.add_run("\t")
    _tambah_teks(p_nama, data.pembimbing_1 or "……………………………", pengaturan)
    p_nama.add_run("\t")
    _tambah_teks(p_nama, data.pembimbing_2 or "……………………………", pengaturan)

    _pindahkan_elemen_ke_posisi(doc, acuan, penanda_lama)
    return True


def sisipkan_tanda_pengesahan(doc: DocumentObject, data: DataAdministratif,
                               pengaturan: PengaturanFormat, style_map: dict) -> bool:
    judul_cari = f"TANDA PENGESAHAN {data.jenis_karya}"
    rentang = _cari_rentang_bagian(doc, judul_cari)
    acuan = _hapus_paragraf_indeks(doc, *rentang) if rentang else doc.paragraphs[-1]
    penanda_lama = _elemen_terakhir_body(doc)

    _judul_halaman_administratif(doc, judul_cari, pengaturan, style_map)
    _paragraf_kosong(doc)
    _paragraf_tengah(doc, data.judul.upper(), pengaturan)
    _paragraf_kosong(doc)
    _paragraf_rata_kiri(doc, "Disusun Oleh:", pengaturan)
    _baris_label_nilai(doc, "Nama", data.nama, pengaturan)
    _baris_label_nilai(doc, "Nomor Induk Mahasiswa", data.nim, pengaturan)
    _baris_label_nilai(doc, "Program Studi", data.program_studi, pengaturan)
    _baris_label_nilai(doc, "Konsentrasi", data.konsentrasi, pengaturan)
    _paragraf_kosong(doc)
    tanggal = data.tanggal or "…………………………"
    _paragraf_tengah(doc, f"Telah diajukan pada sidang munaqasah pada tanggal {tanggal}", pengaturan)
    _paragraf_kosong(doc)

    _tabel_penguji(doc, [
        (1, data.ketua_sidang, "Ketua"),
        (2, data.penguji_1, "Penguji I"),
        (3, data.penguji_2, "Penguji II"),
        (4, data.pembimbing_1, "Pembimbing I"),
        (5, data.pembimbing_2, "Pembimbing II"),
        (6, data.sekretaris, "Panitia/Sekretaris"),
    ], pengaturan)

    _paragraf_kosong(doc)
    _paragraf_tengah(doc, f"{data.kota}, {tanggal}", pengaturan)

    _pindahkan_elemen_ke_posisi(doc, acuan, penanda_lama)
    return True


def proses_dokumen(
    path_masuk: str,
    path_keluar: str,
    pengaturan: PengaturanFormat,
    daftar_judul: list[KandidatJudul],
    progres: Optional[Callable[[str], None]] = None,
) -> LaporanProses:
    """Fungsi ringkas utk baris-perintah/pengujian: muat dari `path_masuk`,
    terapkan format, simpan ke `path_keluar`. Untuk GUI, lebih baik pakai
    `muat_dokumen()` + `terapkan_format()` terpisah (lihat di bawah) supaya
    hasil pemindaian & penerapan memakai objek dokumen yang PERSIS sama."""
    def log(msg):
        if progres:
            progres(msg)

    log("Membuka dokumen…")
    doc = muat_dokumen(path_masuk)
    laporan = terapkan_format(doc, pengaturan, daftar_judul, progres)
    log("Menyimpan dokumen hasil…")
    doc.save(path_keluar)
    log("Selesai.")
    return laporan


def muat_dokumen(path_masuk: str) -> DocumentObject:
    """Memuat dokumen sumber & langsung membangunnya ulang ke struktur
    baru yang bersih (lihat `_bangun_ulang_dokumen`). Gunakan objek yang
    dikembalikan fungsi ini baik untuk `scan_dokumen()` maupun
    `terapkan_format()` supaya indeks paragrafnya taat asas."""
    return _bangun_ulang_dokumen(path_masuk)


def terapkan_format(
    doc: DocumentObject,
    pengaturan: PengaturanFormat,
    daftar_judul: list[KandidatJudul],
    progres: Optional[Callable[[str], None]] = None,
    data_admin: Optional["DataAdministratif"] = None,
    halaman_admin_aktif: Optional[dict] = None,
) -> LaporanProses:
    """Menerapkan seluruh pemformatan ke `doc` (hasil `muat_dokumen()`)
    berdasarkan `pengaturan` & hasil pemindaian `daftar_judul`. TIDAK
    menyimpan file - panggil `doc.save(path)` sendiri sesudahnya.

    `data_admin` + `halaman_admin_aktif` (dict dgn kunci 'pernyataan',
    'persetujuan', 'pengesahan' -> bool) bersifat opsional: bila diisi,
    halaman administratif terkait akan dibangun ulang dari templat presisi
    (menggantikan bagian lama berjudul sama bila ditemukan)."""

    def log(msg):
        if progres:
            progres(msg)

    laporan = LaporanProses()
    laporan.total_paragraf = len(doc.paragraphs)

    log("Menyiapkan gaya paragraf & judul…")
    style_map = _siapkan_gaya_dasar(doc, pengaturan)

    peta_judul = {kj.index_paragraf: kj.level for kj in daftar_judul if kj.level}

    log(f"Memformat {laporan.total_paragraf} paragraf…")
    daftar_paragraf_bab: list[Paragraph] = []
    for i, p in enumerate(doc.paragraphs):
        level = peta_judul.get(i)
        if level:
            _terapkan_format_judul(p, level, pengaturan, style_map)
            if level == "bab":
                laporan.judul_bab += 1
                daftar_paragraf_bab.append(p)
            elif level == "a":
                laporan.judul_subbab_a += 1
            elif level == "num":
                laporan.judul_subbab_angka += 1
            elif level == "low":
                laporan.judul_subbab_huruf_kecil += 1
        else:
            _terapkan_format_isi(p, pengaturan)
            laporan.paragraf_isi_diformat += 1

    log("Mengatur ukuran halaman & margin…")
    for sect in doc.sections:
        _atur_ukuran_margin_section(sect, pengaturan)

    akhir_cover_paragraf = None
    if data_admin is not None and halaman_admin_aktif:
        style_map_admin = style_map
        if halaman_admin_aktif.get("cover"):
            log("Menyisipkan halaman Sampul (Cover)…")
            akhir_cover_paragraf = sisipkan_cover(doc, data_admin)
        if halaman_admin_aktif.get("pernyataan"):
            log("Menyisipkan halaman Pernyataan Keaslian…")
            sisipkan_pernyataan_keaslian(doc, data_admin, pengaturan, style_map_admin)
        if halaman_admin_aktif.get("persetujuan"):
            log("Menyisipkan halaman Tanda Persetujuan…")
            sisipkan_tanda_persetujuan(doc, data_admin, pengaturan, style_map_admin)
        if halaman_admin_aktif.get("pengesahan"):
            log("Menyisipkan halaman Tanda Pengesahan…")
            sisipkan_tanda_pengesahan(doc, data_admin, pengaturan, style_map_admin)
        for sect in doc.sections:
            _atur_ukuran_margin_section(sect, pengaturan)

    log("Merapikan judul bagian awal baku (Abstrak, Kata Pengantar, dst)…")
    n_judul_baku = terapkan_halaman_baru_judul_baku(doc, pengaturan)
    if n_judul_baku:
        laporan.tambah_pesan(f"{n_judul_baku} judul bagian awal baku dirapikan (mis. Abstrak, "
                              "Kata Pengantar, Daftar Isi) - mulai halaman baru & tengah-tebal.")

    paragraf_tabel = _kumpulkan_paragraf_tabel(doc)
    if paragraf_tabel:
        log(f"Memformat {len(paragraf_tabel)} paragraf di dalam tabel…")
        for p in paragraf_tabel:
            _terapkan_format_sel_tabel(p, pengaturan)

    if pengaturan.format_catatan_kaki_aktif:
        log("Merapikan catatan kaki (footnote)…")
        n_footnote = format_catatan_kaki(doc, pengaturan)
        if n_footnote:
            laporan.tambah_pesan(
                f"{n_footnote} paragraf catatan kaki dirapikan (font "
                f"{pengaturan.ukuran_font_catatan_kaki_pt}pt, rata kiri-kanan)."
            )

    if pengaturan.nomor_halaman_aktif:
        log("Menambahkan nomor halaman…")
        if pengaturan.romawi_untuk_bagian_awal and daftar_paragraf_bab:
            _atur_penomoran_dua_bagian(doc, daftar_paragraf_bab, pengaturan,
                                        akhir_cover_paragraf=akhir_cover_paragraf)
            pesan_ganjil_genap = (
                " Bagian isi memakai aturan resmi Pedoman: ganjil di kanan-atas, "
                "genap di kiri-atas, kecuali halaman pertama tiap BAB di tengah-bawah "
                "(catatan kaki ikut mulai ulang tiap BAB)."
                if pengaturan.nomor_halaman_ganjil_genap else ""
            )
            laporan.tambah_pesan(
                "Nomor halaman: angka Romawi sebelum BAB pertama, "
                "lalu angka 1, 2, 3… mulai dari BAB pertama." + pesan_ganjil_genap
            )
        else:
            _atur_penomoran_satu_bagian(doc, pengaturan)
            if pengaturan.romawi_untuk_bagian_awal and not daftar_paragraf_bab:
                laporan.tambah_pesan(
                    "Catatan: opsi angka Romawi diaktifkan tapi tidak ada "
                    "judul BAB yang terdeteksi, jadi dipakai satu jenis "
                    "penomoran (angka) untuk seluruh dokumen."
                )

    if pengaturan.sisipkan_daftar_isi:
        log("Menyisipkan bidang Daftar Isi otomatis…")
        ok = _sisipkan_daftar_isi(doc)
        if ok:
            laporan.tambah_pesan(
                "Daftar Isi otomatis disisipkan setelah paragraf berjudul "
                "'DAFTAR ISI'. Buka file di Word, klik kanan di area itu, "
                "lalu pilih 'Update Field' agar terisi."
            )
        else:
            laporan.tambah_pesan(
                "Tidak menemukan paragraf berjudul persis 'DAFTAR ISI', "
                "jadi Daftar Isi otomatis tidak disisipkan."
            )

    return laporan
