import os, re, sys
sys.path.insert(0, os.path.dirname(__file__))
import chemdraw as cd
from chemdraw import scheme, cycle
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

OUT = r"d:\ANGEL"
cd.set_dir(os.path.join(OUT, "_build_sintesis", "gambar"))
DOCX = os.path.join(OUT, "Jawaban_UAS_Sintesis_Organik.docx")

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for s in ("left_margin", "right_margin"):
    setattr(sec, s, Cm(2.2))
sec.top_margin = sec.bottom_margin = Cm(2)

st = doc.styles["Normal"]
st.font.name = "Times New Roman"
st.font.size = Pt(11.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.line_spacing = 1.15
for hn, sz in (("Heading 1", 16), ("Heading 2", 13.5), ("Heading 3", 12)):
    h = doc.styles[hn]
    h.font.name = "Times New Roman"
    h.font.size = Pt(sz)
    h.font.bold = True
    h.font.color.rgb = RGBColor(0, 0, 0)
    h.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    h.element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    h.element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")

TOKEN = re.compile(r"(\*\*.+?\*\*|\*.+?\*|_\{.+?\}|\^\{.+?\})")
SUBSUP = re.compile(r"(_\{.+?\}|\^\{.+?\})")


def _add_sub_runs(p, text, bold=False, italic=False):
    for part in SUBSUP.split(text):
        if not part:
            continue
        if part.startswith("_{"):
            r = p.add_run(part[2:-1]); r.font.subscript = True
        elif part.startswith("^{"):
            r = p.add_run(part[2:-1]); r.font.superscript = True
        else:
            r = p.add_run(part)
        if bold:
            r.bold = True
        if italic:
            r.italic = True


def runs(p, text):
    for part in TOKEN.split(text):
        if not part:
            continue
        if part.startswith("**"):
            _add_sub_runs(p, part[2:-2], bold=True)
        elif part.startswith("_{"):
            r = p.add_run(part[2:-1]); r.font.subscript = True
        elif part.startswith("^{"):
            r = p.add_run(part[2:-1]); r.font.superscript = True
        elif part.startswith("*"):
            _add_sub_runs(p, part[1:-1], italic=True)
        else:
            p.add_run(part)


def P(text, align=None, keep_next=False):
    p = doc.add_paragraph()
    runs(p, text)
    p.paragraph_format.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.JUSTIFY
    if keep_next:
        p.paragraph_format.keep_with_next = True
    return p


def BL(items, style="List Bullet"):
    for t in items:
        p = doc.add_paragraph(style=style)
        runs(p, t)


def NL(items):
    for idx, t in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.45)
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(f"{idx}. ")
        r.bold = True
        runs(p, t)


def H1(t):
    h = doc.add_heading(t, 1)
    h.paragraph_format.keep_with_next = True


def H2(t):
    h = doc.add_heading(t, 2)
    h.paragraph_format.keep_with_next = True


def H3(t):
    h = doc.add_heading(t, 3)
    h.paragraph_format.keep_with_next = True


def IMG(path, caption=None, maxcm=16.4):
    from PIL import Image
    w = Image.open(path).width
    wcm = min(maxcm, w / 105.0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(path, width=Cm(wcm))
    if caption:
        c = doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = c.add_run(caption); r.italic = True; r.font.size = Pt(10)


def TABLE(header, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]; c.text = ""
        r = c.paragraphs[0].add_run(h); r.bold = True
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            runs(cells[i].paragraphs[0], v)
    if widths:
        for row in t.rows:
            for i, wd in enumerate(widths):
                row.cells[i].width = Cm(wd)
    doc.add_paragraph()


def SOAL(t):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    r = p.add_run("Soal: "); r.bold = True
    r2 = p.add_run(t); r2.italic = True


def TIP(t):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    runs(p, "**Kunci hafalan:** " + t)


# =====================================================================
# SAMPUL
# =====================================================================
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("PEMBAHASAN SOAL SINTESIS ORGANIK"); r.bold = True; r.font.size = Pt(18)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Retrosintesis, Diskoneksi, Sinton, Reagen, dan Rute Sintesis\nBahan Belajar UAS"); r.font.size = Pt(13)
P("Dokumen ini membahas semua soal pada berkas yang diunggah (12 halaman). Setiap soal sintesis dijawab dengan pola yang sama: "
  "(1) nama senyawa target, (2) analisis retrosintesis lengkap dengan diskoneksi dan sinton, (3) reagen ekuivalen sintetiknya, "
  "(4) rute sintesis maju beserta reagen dan kondisi, dan (5) alasan mengapa jalur itu dipilih. Soal-soal non-sintesis "
  "(prediksi produk, SN1/SN2/E1/E2, resonansi/isomer, bahan awal) dibahas di bagian akhir.")

# =====================================================================
H1("Bagian 0. Konsep Dasar yang Wajib Dipahami Dulu")
P("Sebelum masuk ke soal, pahami dulu istilah-istilah ini. Kalau bagian ini sudah paham, semua soal akan terasa seperti pola yang berulang.")
TABLE(["Istilah", "Arti sederhana"], [
    ["**Molekul target (TM)**", "Senyawa yang ingin kita buat (yang digambar di soal)."],
    ["**Retrosintesis**", "Berpikir mundur: dari TM, kita \"potong\" molekul menjadi potongan yang lebih sederhana sampai ketemu bahan awal yang mudah dibeli. Ditandai panah ganda berongga (⇒), dibaca \"dibuat dari\"."],
    ["**Diskoneksi**", "Pemotongan imajiner sebuah ikatan di TM (misalnya C–N, C–O, C–C). Pada gambar struktur, ikatan yang dipotong ditandai dengan **garis bergelombang merah** memotong ikatan tersebut. Diskoneksi yang baik adalah kebalikan dari reaksi yang benar-benar ada."],
    ["**FGI** (*Functional Group Interconversion*)", "Mengubah satu gugus fungsi menjadi gugus lain tanpa memotong ikatan C–C. Contoh: NH_{2} ⇒ NO_{2} (karena NH_{2} dibuat dengan mereduksi NO_{2})."],
    ["**Sinton**", "Potongan ideal hasil diskoneksi, biasanya bermuatan: satu potongan bermuatan negatif (nukleofil, donor elektron) dan satu bermuatan positif (elektrofil, akseptor elektron). Sinton TIDAK bisa dibeli, hanya konsep."],
    ["**Ekuivalen sintetik (reagen)**", "Senyawa nyata yang berperilaku seperti sinton. Contoh: sinton CH_{3}^{−} → reagennya CH_{3}MgBr atau (CH_{3})_{2}CuLi; sinton CH_{3}CH_{2}^{+} → reagennya CH_{3}CH_{2}Br."],
    ["**Sintesis (maju)**", "Urutan reaksi nyata dari bahan awal menuju TM, lengkap dengan reagen dan kondisi (ditandai panah tunggal →)."],
], [4.2, 12.2])
P("**Cara kerja tiap soal (resep umum):**")
NL(["Kenali gugus fungsi pada TM (amina, eter, ester, alkohol, alkuna, dll).",
    "Cari ikatan yang \"mudah dibentuk\": biasanya ikatan antara heteroatom (N, O, S, X) dan karbon (diskoneksi C–X) atau ikatan C–C di dekat gugus fungsi (diskoneksi C–C).",
    "Potong ikatan tersebut, tentukan sinton: heteroatom hampir selalu menjadi bagian negatif (nukleofil), karbon menjadi bagian positif (elektrofil).",
    "Ganti sinton dengan reagen nyata.",
    "Tulis sintesis majunya dan cek: apakah reaksinya benar-benar bisa terjadi? Apakah ada reaksi samping?"])
TABLE(["Sinton", "Reagen ekuivalen yang umum"], [
    ["R^{−} (karbanion alkil/aril)", "RMgBr (Grignard), RLi, R_{2}CuLi (untuk adisi 1,4)"],
    ["R^{+} (karbokation alkil)", "R–Br, R–I, R–OTs (alkil halida primer untuk SN2)"],
    ["RC≡C^{−}", "RC≡CH + NaNH_{2} (asetilida)"],
    ["RCO^{+} (kation asil)", "RCOCl, (RCO)_{2}O, RCOOR' (ester)"],
    ["RO^{−}, RS^{−}, R_{2}N^{−}", "ROH/RSH + basa; amina R_{2}NH"],
    ["^{−}CH_{2}COOH", "Dietil malonat + NaOEt (sintesis ester malonat)"],
    ["^{−}COOH", "CO_{2} (dengan Grignard) atau CN^{−} lalu hidrolisis"],
    ["Ar^{+} (kation aril)", "Hanya bisa jika cincin teraktivasi gugus penarik elektron (NO_{2}) pada posisi orto/para: Ar–Cl + Nu (SNAr)"],
    ["Ar^{−} (aril nukleofil)", "Cincin aromatik kaya elektron pada reaksi Friedel–Crafts / SEAr"],
], [5.5, 10.9])

# =====================================================================
H1("Bagian A. Soal Topik Diskoneksi (Halaman 1)")
# ---------------- 1a
H2("A1(a). Diskoneksi C–X: N-isopropilanilina")
SOAL("Jelaskan cara mensintesis senyawa berikut, berikan analisis diskoneksi, alasan memilih diskoneksi, dan reagennya.")
P("**Nama senyawa target:** N-isopropilanilina (N-(propan-2-il)anilina), C_{6}H_{5}–NH–CH(CH_{3})_{2}.")
P("**Analisis retrosintesis.** Gugus fungsinya amina sekunder. Ada dua ikatan C–N yang bisa dipotong: N–aril dan N–isopropil. Kita pilih memotong N–isopropil.")
IMG(scheme([("m", "CC(C)Nc1ccccc1", "TM: N-isopropilanilina", ("C[CH:1](C)[NH:2]c1ccccc1", [(1, 2, "")])),
            ("r", "diskoneksi C–N", "(sisi alkil)"),
            ("m", "[NH-]c1ccccc1", "sinton nukleofil: PhNH⁻"), ("+",),
            ("m", "C[CH+]C", "sinton elektrofil: (CH₃)₂CH⁺")], "a1a_retro"),
    "Gambar A1a-1. Diskoneksi C–N dan sinton.")
P("Sinton PhNH^{−} ekuivalen dengan **anilina** (PhNH_{2}). Sinton (CH_{3})_{2}CH^{+} secara teori ekuivalen dengan 2-bromopropana, tetapi alkilasi langsung amina dengan alkil halida menghasilkan campuran (amina bisa teralkilasi berkali-kali) dan alkil halida sekunder mudah mengalami eliminasi. "
  "Karena itu dipakai ekuivalen yang lebih baik: **aseton** (C=O sebagai elektrofil) melalui imina, yang kemudian direduksi (FGI: amina ⇒ imina).")
IMG(scheme([("m", "CC(C)Nc1ccccc1", "TM"), ("r", "FGI", "(reduksi)"),
            ("m", "CC(C)=Nc1ccccc1", "imina (basa Schiff)", ("C[C:1](C)=[N:2]c1ccccc1", [(1, 2, "")])), ("r", "C=N", ""),
            ("m", "Nc1ccccc1", "anilina"), ("+",), ("m", "CC(C)=O", "aseton")], "a1a_retro2"),
    "Gambar A1a-2. Retrosintesis lewat imina (aminasi reduktif).")
P("**Sintesis (aminasi reduktif):**", keep_next=True)
IMG(scheme([("m", "Nc1ccccc1", "anilina"), ("+",), ("m", "CC(C)=O", "aseton"),
            ("f", "AcOH kat., pH 5–6", "(−H₂O)"), ("m", "CC(C)=Nc1ccccc1", "imina"),
            ("f", "NaBH₃CN, MeOH", "atau H₂, Pd/C"), ("m", "CC(C)Nc1ccccc1", "N-isopropilanilina")], "a1a_fwd"),
    "Gambar A1a-3. Sintesis N-isopropilanilina.")
P("**Mengapa begitu?** Diskoneksi N–aril tidak dipilih karena kation aril (Ph^{+}) tidak punya ekuivalen yang praktis: klorobenzena biasa tidak bereaksi SN2 maupun SNAr dengan amina. Sebaliknya, diskoneksi N–alkil memakai reaksi yang mudah. "
  "Aminasi reduktif dipilih karena hanya menambahkan satu gugus alkil (tidak terjadi polialkilasi), dan NaBH_{3}CN cukup lemah sehingga hanya mereduksi ion iminium, bukan aseton.")
TIP("amina sekunder/tersier ⇒ potong C–N ⇒ amina + aldehida/keton ⇒ aminasi reduktif.")

# ---------------- 1b
H2("A1(b). Diskoneksi C–X: N-isopropil-2,4-dinitroanilina")
P("**Nama senyawa target:** N-isopropil-2,4-dinitroanilina (2,4-dinitro-N-(propan-2-il)anilina).")
P("**Analisis retrosintesis.** Berbeda dengan soal (a), di sini justru ikatan **N–aril** yang dipotong, karena cincin membawa dua gugus NO_{2} pada posisi orto dan para terhadap N.")
IMG(scheme([("m", "CC(C)Nc1ccc(cc1[N+](=O)[O-])[N+](=O)[O-]", "TM", ("CC(C)[NH:1][c:2]1ccc(cc1[N+](=O)[O-])[N+](=O)[O-]", [(1, 2, "")])),
            ("r", "diskoneksi C–N", "(sisi aril)"),
            ("m", "[C+]1=C([N+](=O)[O-])C=C([N+](=O)[O-])C=C1", "sinton: kation 2,4-dinitrofenil"), ("+",),
            ("m", "CC(C)[NH-]", "sinton: iPrNH⁻")], "a1b_retro"),
    "Gambar A1b-1. Diskoneksi Ar–N.")
IMG(scheme([("t", "ekuivalen sintetik:"),
            ("m", "Clc1ccc(cc1[N+](=O)[O-])[N+](=O)[O-]", "1-kloro-2,4-dinitrobenzena", ("Clc1[c:1]([N+:2](=O)[O-])c[c:3]([N+:4](=O)[O-])cc1", [(1, 2, ""), (3, 4, "")])), ("+",),
            ("m", "CC(C)N", "isopropilamina"),
            ("r", "C–N", "(nitrasi)"), ("m", "Clc1ccccc1", "klorobenzena")], "a1b_retro2"),
    "Gambar A1b-2. Reagen ekuivalen dan bahan awal.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "Clc1ccccc1", "klorobenzena"), ("f", "HNO₃ pekat / H₂SO₄ pekat", "panas (dinitrasi)"),
            ("m", "Clc1ccc(cc1[N+](=O)[O-])[N+](=O)[O-]", "1-kloro-2,4-dinitrobenzena"),
            ("f", "(CH₃)₂CHNH₂ (2 ekuiv.)", "EtOH, refluks (SNAr)"),
            ("m", "CC(C)Nc1ccc(cc1[N+](=O)[O-])[N+](=O)[O-]", "TM")], "a1b_fwd"),
    "Gambar A1b-3. Sintesis lewat substitusi nukleofilik aromatik (SNAr).")
P("**Mengapa begitu?** Gugus NO_{2} adalah penarik elektron kuat. Pada posisi orto dan para terhadap Cl, NO_{2} menstabilkan muatan negatif zat antara (kompleks Meisenheimer) lewat resonansi, sehingga amina dapat menyerang karbon yang mengikat Cl, lalu Cl^{−} lepas (mekanisme adisi–eliminasi). "
  "Cl pada klorobenzena mengarahkan nitrasi ke orto dan para, jadi dinitrasi menghasilkan pola 2,4 yang tepat. "
  "Jalur sebaliknya (membuat N-isopropilanilina lalu dinitrasi) buruk karena gugus amina mudah teroksidasi oleh HNO_{3} dan dalam asam kuat terprotonasi menjadi –NH_{2}R^{+} yang mengarahkan ke meta. Kelebihan amina (2 ekuiv.) dipakai untuk menetralkan HCl yang terbentuk.")
TIP("Ar–N/Ar–O boleh dipotong HANYA bila ada NO_{2} (atau gugus penarik kuat) di orto/para ⇒ SNAr.")

# ---------------- 1c
H2("A1(c). Diskoneksi C–X: isopropil prenil sulfida")
P("**Nama senyawa target:** 1-(isopropiltio)-3-metilbut-2-ena, yaitu isopropil 3-metilbut-2-enil sulfida, (CH_{3})_{2}C=CH–CH_{2}–S–CH(CH_{3})_{2}.")
P("**Analisis retrosintesis.** Gugus fungsinya sulfida (tioeter, C–S–C). Dari dua ikatan C–S, kita potong ikatan **S–CH_{2} alilik**.")
IMG(scheme([("m", "CC(C)=CCSC(C)C", "TM", ("CC(C)=C[CH2:1][S:2]C(C)C", [(1, 2, "")])), ("r", "diskoneksi C–S", "(sisi alilik)"),
            ("m", "CC(C)[S-]", "sinton: iPrS⁻"), ("+",), ("m", "CC(C)=C[CH2+]", "sinton: kation prenil (alilik)")], "a1c_retro"),
    "Gambar A1c-1. Diskoneksi C–S.")
IMG(scheme([("t", "ekuivalen:"), ("m", "CC(C)S", "propana-2-tiol"), ("+",), ("m", "CC(C)=CCBr", "prenil bromida\n(1-bromo-3-metilbut-2-ena)"),
            ("r", "FGI / adisi HBr", "(adisi 1,4)"), ("m", "C=CC(C)=C", "isoprena")], "a1c_retro2"),
    "Gambar A1c-2. Reagen ekuivalen.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "C=CC(C)=C", "isoprena"), ("f", "HBr (1 ekuiv.)", "adisi 1,4"), ("m", "CC(C)=CCBr", "prenil bromida"),
            ("f", "(CH₃)₂CHS⁻ Na⁺", "(dari iPrSH + NaOH/NaOEt), EtOH, SN2"), ("m", "CC(C)=CCSC(C)C", "TM")], "a1c_fwd"),
    "Gambar A1c-3. Sintesis sulfida.")
P("**Mengapa begitu?** Ion tiolat (RS^{−}) adalah nukleofil yang sangat kuat tetapi basa lemah, sehingga ideal untuk SN2. Halida alilik primer (prenil bromida) sangat reaktif pada SN2 karena keadaan transisinya distabilkan oleh ikatan rangkap di sebelahnya, dan karbonnya primer (tidak terhalang). "
  "Jika memotong sisi lain (S–isopropil), kita perlu SN2 pada karbon sekunder (2-bromopropana) yang lebih lambat dan bersaing dengan eliminasi. Prenil bromida mudah dibuat dari adisi HBr ke isoprena (adisi 1,4 melalui kation alilik).")
TIP("eter/sulfida ⇒ potong pada sisi yang menghasilkan halida PRIMER/alilik/benzilik; heteroatom menjadi nukleofil.")

# ---------------- 2a
H2("A2(a). Diskoneksi C–C: (E)-hept-5-en-1-unilbenzena")
P("**Nama senyawa target:** (E)-1-fenilhept-5-en-1-una (hept-5-en-1-unilbenzena), Ph–C≡C–CH_{2}–CH_{2}–CH=CH–CH_{3}.")
P("**Analisis retrosintesis.** Alkuna adalah \"pegangan\" yang bagus karena H ujung alkuna bersifat asam (pK_{a} ≈ 25) sehingga dapat dijadikan nukleofil (ion asetilida). Kita potong ikatan antara C alkuna dan CH_{2} di sebelahnya.")
IMG(scheme([("m", "C/C=C/CCC#Cc1ccccc1", "TM", ("C/C=C/C[CH2:1][C:2]#Cc1ccccc1", [(1, 2, "")])), ("r", "diskoneksi C–C", "(C≡C–CH₂)"),
            ("m", "[C-]#Cc1ccccc1", "sinton: anion fenilasetilida"), ("+",), ("m", "C/C=C/C[CH2+]", "sinton: kation pent-3-enil")], "a2a_retro"),
    "Gambar A2a-1. Diskoneksi C–C pada alkuna.")
IMG(scheme([("t", "ekuivalen:"), ("m", "C#Cc1ccccc1", "fenilasetilena"), ("+",), ("m", "C/C=C/CCBr", "(E)-5-bromopent-2-ena"),
            ("r", "FGI", ""), ("m", "C/C=C/CCO", "(E)-pent-3-en-1-ol")], "a2a_retro2"),
    "Gambar A2a-2. Reagen ekuivalen.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "C/C=C/CCO", "(E)-pent-3-en-1-ol"), ("f", "PBr₃", "eter, 0 °C"), ("m", "C/C=C/CCBr", "bromida primer"),
            ("f", "PhC≡C⁻ Na⁺", "NH₃(l) atau THF, SN2"), ("m", "C/C=C/CCC#Cc1ccccc1", "TM")], "a2a_fwd"),
    "Gambar A2a-3. Sintesis.")
IMG(scheme([("m", "C#Cc1ccccc1", "fenilasetilena"), ("f", "NaNH₂", "NH₃ cair, −33 °C"), ("m", "[C-]#Cc1ccccc1.[Na+]", "natrium fenilasetilida")], "a2a_fwd0"),
    "Gambar A2a-4. Pembuatan nukleofil asetilida.")
P("**Mengapa begitu?** Ion asetilida bereaksi baik dengan alkil halida **primer** lewat SN2. Diskoneksi Ph–C≡C tidak dipilih karena halida aril tidak bereaksi SN2 (kecuali memakai kopling Sonogashira berkatalis Pd, yang biasanya belum dibahas di bab diskoneksi dasar). "
  "Ikatan rangkap E sudah ada di bahan awal sehingga geometrinya tetap terjaga (SN2 terjadi jauh dari C=C). Bromida primer juga dipilih karena alkil halida sekunder/tersier akan mengalami eliminasi E2 dengan asetilida yang bersifat basa kuat.")

# ---------------- 2b
H2("A2(b). Diskoneksi C–C: 2,5,8-trimetilnonan-5-ol")
P("**Nama senyawa target:** 2,5,8-trimetilnonan-5-ol, alkohol tersier simetris: (CH_{3})_{2}CHCH_{2}CH_{2}–C(OH)(CH_{3})–CH_{2}CH_{2}CH(CH_{3})_{2}.")
P("**Analisis retrosintesis.** Alkohol tersier ⇒ dibuat dari reaksi Grignard dengan keton atau ester. Karena molekulnya **simetris** (dua gugus isopentil identik pada C–OH), kita potong DUA ikatan C–C yang sama sekaligus.")
IMG(scheme([("m", "CC(C)CCC(C)(O)CCC(C)C", "TM", ("CC(C)C[CH2:1][C:2](C)(O)CCC(C)C", [(1, 2, "")])), ("r", "C–C", "(1 kali)"),
            ("m", "CC(=O)CCC(C)C", "6-metilheptan-2-on", ("C[C:1](=O)[CH2:2]CC(C)C", [(1, 2, "")])), ("+",), ("m", "CC(C)C[CH2-]", "sinton: isopentil⁻"),
            ("r", "C–C", "(2 kali)"), ("m", "C[C+]=O", "sinton: asetil⁺"), ("+",), ("t", "2 × isopentil⁻")], "a2b_retro"),
    "Gambar A2b-1. Diskoneksi ganda karena simetri.")
IMG(scheme([("t", "ekuivalen:"), ("m", "CCOC(C)=O", "etil asetat"), ("+",), ("t", "2 (CH₃)₂CHCH₂CH₂MgBr", "isopentilmagnesium bromida"),
            ("r", "", ""), ("m", "CC(C)CCBr", "1-bromo-3-metilbutana"), ("r", "FGI", ""), ("m", "CC(C)CCO", "isoamil alkohol")], "a2b_retro2"),
    "Gambar A2b-2. Reagen ekuivalen.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "CC(C)CCO", "3-metilbutan-1-ol"), ("f", "PBr₃", ""), ("m", "CC(C)CCBr", "isopentil bromida"),
            ("f", "Mg", "eter kering"), ("t", "(CH₃)₂CHCH₂CH₂MgBr"),
            ("f", "1) CH₃COOEt (0,5 ekuiv.), eter\n2) NH₄Cl(aq) / H₃O⁺ encer", ""), ("m", "CC(C)CCC(C)(O)CCC(C)C", "TM")], "a2b_fwd"),
    "Gambar A2b-3. Sintesis dengan 2 ekuiv. Grignard + ester.")
P("**Mengapa begitu?** Ester bereaksi dengan Grignard dua kali: adisi pertama menghasilkan keton (gugus –OEt lepas), keton ini lebih reaktif daripada ester sehingga langsung diserang Grignard kedua, menghasilkan alkohol tersier dengan dua gugus R yang sama. "
  "Memanfaatkan simetri membuat sintesis paling pendek (dua ikatan C–C terbentuk dalam satu tahap). Alternatif yang juga benar: CH_{3}MgBr + di-isopentil keton, tetapi keton tersebut harus dibuat terlebih dahulu. Pekerjaan (*work-up*) dengan NH_{4}Cl/asam encer dingin agar alkohol tersier tidak terdehidrasi menjadi alkena.")
TIP("alkohol tersier dengan 2 gugus sama ⇒ ester + 2 RMgBr.")

# ---------------- 3
H2("A3. Diskoneksi 1,1-diX: 4-etil-2,2,5,5-tetrametil-1,3-dioksana")
P("**Nama senyawa target:** 4-etil-2,2,5,5-tetrametil-1,3-dioksana (asetal siklik / asetonida).")
P("**Konsep 1,1-diX.** Jika satu atom karbon mengikat DUA heteroatom (di sini C2 mengikat dua O), karbon itu berasal dari **gugus karbonil** (aldehida/keton). Asetal = karbonil + 2 gugus OH. Jadi diskoneksinya: putus kedua ikatan C–O sekaligus.")
IMG(scheme([("m", "CCC1OC(C)(C)OCC1(C)C", "TM (asetal siklik)", ("CCC1[O:1][C:2](C)(C)[O:3]CC1(C)C", [(1, 2, ""), (2, 3, "")])), ("r", "1,1-diX", "(2 × C–O)"),
            ("m", "CC(C)=O", "aseton (ekuiv. sinton (CH₃)₂C²⁺)"), ("+",), ("m", "CCC(O)C(C)(C)CO", "2,2-dimetilpentana-1,3-diol")], "a3_retro1"),
    "Gambar A3-1. Diskoneksi 1,1-diX pada karbon asetal.")
P("Diol yang diperoleh memiliki hubungan **1,3-dioksigenasi** (O pada C1 dan C3). Pola 1,3-diO adalah \"sidik jari\" reaksi aldol. Satu OH (CH_{2}OH primer) berasal dari reduksi CHO (FGI).")
IMG(scheme([("m", "CCC(O)C(C)(C)CO", "diol"), ("r", "FGI", "(reduksi)"), ("m", "CCC(O)C(C)(C)C=O", "3-hidroksi-2,2-dimetilpentanal", ("CC[CH:1](O)[C:2](C)(C)C=O", [(1, 2, "")])),
            ("r", "C–C", "(aldol, 1,3-diO)"), ("m", "C[C-](C)C=O", "sinton: enolat isobutiraldehida"), ("+",), ("m", "CC[CH+]O", "sinton: ⁺CH(OH)Et")], "a3_retro2"),
    "Gambar A3-2. Diskoneksi aldol.")
IMG(scheme([("t", "ekuivalen:"), ("m", "CC(C)C=O", "2-metilpropanal (isobutiraldehida)"), ("+",), ("m", "CCC=O", "propanal"), ("+",), ("m", "CC(C)=O", "aseton")], "a3_sm"),
    "Gambar A3-3. Bahan awal.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "CC(C)C=O", "isobutiraldehida"), ("f", "1) LDA, THF, −78 °C\n2) CH₃CH₂CHO\n3) H₃O⁺", ""),
            ("m", "CCC(O)C(C)(C)C=O", "aldol"), ("f", "NaBH₄", "MeOH"), ("m", "CCC(O)C(C)(C)CO", "diol"),
            ("f", "aseton (atau 2,2-dimetoksipropana)", "p-TsOH kat., Dean–Stark (−H₂O)"), ("m", "CCC1OC(C)(C)OCC1(C)C", "TM")], "a3_fwd"),
    "Gambar A3-4. Sintesis asetal.")
P("**Mengapa begitu?** (1) Karbon yang mengikat dua O selalu berasal dari C=O: asetalisasi adalah reaksi kesetimbangan berkatalis asam, sehingga air dibuang (Dean–Stark) agar kesetimbangan bergeser ke produk. Diol-1,3 dengan aseton membentuk cincin 6 anggota yang stabil. "
  "(2) Enolat isobutiraldehida dibuat lebih dahulu secara kuantitatif dengan LDA (basa kuat, besar, suhu rendah), baru propanal ditambahkan. Ini mencegah propanal beraldol dengan dirinya sendiri (aldol silang terkontrol). "
  "Karena karbon α isobutiraldehida menjadi kuarterner, produk aldol tidak bisa terdehidrasi menjadi enal, jadi berhenti di β-hidroksi aldehida. (3) NaBH_{4} mereduksi CHO menjadi CH_{2}OH tanpa mengganggu OH yang sudah ada.")
TIP("C dengan 2 O (asetal/ketal) ⇒ C=O + diol. 1,3-diO ⇒ aldol.")

# ---------------- 4
H2("A4. Prioritas Diskoneksi: (2-metoksi-5-metilfenil)(4-nitrofenil)metanon")
P("**Nama senyawa target:** (2-metoksi-5-metilfenil)(4-nitrofenil)metanon, suatu diaril keton. Diaril keton dibuat dengan **asilasi Friedel–Crafts**: Ar–H + Ar'COCl / AlCl_{3}. Ada dua ikatan C(O)–Ar yang bisa dipotong (ditandai **a** dan **b**).")
IMG(scheme([("m", "COc1ccc(C)cc1C(=O)c1ccc(cc1)[N+](=O)[O-]", "TM: dua pilihan diskoneksi (a vs b)", ("COc1ccc(C)c[c:1]1[C:2](=O)[c:3]2ccc(cc2)[N+](=O)[O-]", [(1, 2, "a"), (2, 3, "b")]))], "a4_ab"),
    "Gambar A4-0. Dua kemungkinan diskoneksi awal (a dan b).")
H3("Jalur A (potongan a): potong ikatan C=O dengan cincin metoksi-metil (cincin kaya elektron)")
IMG(scheme([("m", "COc1ccc(C)cc1C(=O)c1ccc(cc1)[N+](=O)[O-]", "TM", ("COc1ccc(C)c[c:1]1[C:2](=O)c2ccc(cc2)[N+](=O)[O-]", [(1, 2, "a")])), ("r", "C–C", "(jalur A)"),
            ("m", "O=[C+]c1ccc(cc1)[N+](=O)[O-]", "sinton: kation 4-nitrobenzoil"), ("+",), ("m", "COc1ccc(C)c[c-]1", "sinton: aril⁻ dari 4-metilanisol")], "a4_A"),
    "Gambar A4-1. Jalur A.")
IMG(scheme([("t", "ekuivalen:"), ("m", "O=C(Cl)c1ccc(cc1)[N+](=O)[O-]", "4-nitrobenzoil klorida"), ("+",), ("m", "COc1ccc(C)cc1", "4-metilanisol"), ("+",), ("t", "AlCl₃")], "a4_Aeq"),
    "Gambar A4-2. Reagen jalur A.")
H3("Jalur B (potongan b): potong ikatan C=O dengan cincin nitrofenil")
IMG(scheme([("m", "COc1ccc(C)cc1C(=O)c1ccc(cc1)[N+](=O)[O-]", "TM", ("COc1ccc(C)cc1[C:2](=O)[c:3]2ccc(cc2)[N+](=O)[O-]", [(2, 3, "b")])), ("r", "C–C", "(jalur B)"),
            ("m", "COc1ccc(C)cc1[C+]=O", "sinton: kation aroil"), ("+",), ("m", "[c-]1ccc(cc1)[N+](=O)[O-]", "sinton: 4-nitrofenil⁻"),
            ("t", "≡"), ("m", "COc1ccc(C)cc1C(=O)Cl", ""), ("+",), ("m", "O=[N+]([O-])c1ccccc1", "nitrobenzena")], "a4_B"),
    "Gambar A4-3. Jalur B (tidak dapat dilakukan).")
P("**Jalur mana yang lebih baik? Jalur A.** Alasannya:")
BL(["**Jalur B gagal:** nitrobenzena sangat terdeaktivasi (NO_{2} penarik elektron kuat) sehingga tidak bereaksi Friedel–Crafts. Selain itu, seandainya bereaksi pun, NO_{2} adalah pengarah **meta**, bukan para seperti pada TM.",
    "**Jalur A berhasil:** 4-metilanisol kaya elektron. –OCH_{3} adalah pengarah orto/para yang kuat; posisi para sudah ditempati CH_{3}, sehingga asilasi masuk **orto terhadap OCH_{3}**, tepat sesuai TM. CH_{3} juga sedikit mengaktifkan dan tidak bertentangan.",
    "Aturan umum: pada Friedel–Crafts, cincin yang kaya elektron harus menjadi nukleofil, dan gugus penarik elektron (NO_{2}) diletakkan pada komponen asil klorida."])
P("**Sintesis (jalur A):**")
IMG(scheme([("m", "Cc1ccc(cc1)[N+](=O)[O-]", "4-nitrotoluena"), ("f", "KMnO₄, panas", "lalu H₃O⁺"), ("m", "OC(=O)c1ccc(cc1)[N+](=O)[O-]", "asam 4-nitrobenzoat"),
            ("f", "SOCl₂", "refluks"), ("m", "O=C(Cl)c1ccc(cc1)[N+](=O)[O-]", "4-nitrobenzoil klorida")], "a4_fwd1"))
IMG(scheme([("m", "Oc1ccc(C)cc1", "p-kresol"), ("f", "CH₃I, K₂CO₃", "aseton (Williamson)"), ("m", "COc1ccc(C)cc1", "4-metilanisol"),
            ("f", "4-nitrobenzoil klorida", "AlCl₃, CH₂Cl₂, 0 °C"), ("m", "COc1ccc(C)cc1C(=O)c1ccc(cc1)[N+](=O)[O-]", "TM")], "a4_fwd2"),
    "Gambar A4-4. Sintesis jalur A.")

# =====================================================================
H1("Bagian B. Soal Grignard, Friedel–Crafts, Kemoselektivitas, Organologam (Halaman 2 sampai 4)")
H2("B1. Bromosikloheksana + Mg + asetaldehida (Reagen Grignard)")
P("**Produk utama akhir:** 1-sikloheksiletan-1-ol (alkohol sekunder), C_{6}H_{11}–CH(OH)–CH_{3}.")
IMG(scheme([("m", "BrC1CCCCC1", "bromosikloheksana"), ("f", "Mg", "dietil eter, refluks"), ("m", "Br[Mg]C1CCCCC1", "sikloheksilmagnesium bromida"),
            ("f", "CH₃CHO", "eter, refluks"), ("m", "CC(O[Mg]Br)C1CCCCC1", "garam alkoksida"),
            ("f", "HCl 0,1 M", "sampai pH ≈ 4"), ("m", "CC(O)C1CCCCC1", "1-sikloheksiletan-1-ol")], "b1"),
    "Gambar B1. Tahap-tahap reaksi Grignard.")
P("**Tahap reaksi dan penjelasannya:**")
NL(["**Pembentukan reagen Grignard:** Mg menyisip ke ikatan C–Br (melalui transfer elektron di permukaan logam). Polaritas karbon berbalik: C yang tadinya δ+ (terikat Br) menjadi δ− (terikat Mg), sehingga bersifat nukleofil/karbanion. Eter wajib kering karena air akan langsung memprotonasi Grignard menjadi sikloheksana. Eter juga menstabilkan Mg dengan koordinasi pasangan elektron O.",
    "**Adisi nukleofilik ke karbonil:** karbon sikloheksil (nukleofil) menyerang karbon C=O asetaldehida yang δ+. Ikatan π C=O putus, terbentuk alkoksida magnesium (R–O^{−} ^{+}MgBr).",
    "**Protonasi (work-up asam encer):** HCl 0,1 M memberi H^{+} ke alkoksida menghasilkan alkohol, dan melarutkan garam Mg(OH)Br menjadi MgBrCl yang larut air. pH hanya sekitar 4 (asam lemah) supaya alkohol sekunder tidak terdehidrasi (E1) menjadi alkena."])
P("**Hubungan dengan retrosintesis:**")
IMG(scheme([("m", "CC(O)C1CCCCC1", "1-sikloheksiletanol", ("C[CH:1](O)[CH:2]1CCCCC1", [(1, 2, "")])), ("r", "C–C", "(Grignard)"),
            ("m", "[C-]1CCCCC1", "sinton C₆H₁₁⁻ (= C₆H₁₁MgBr)"), ("+",), ("m", "C[CH+]O", "sinton CH₃CH⁺OH (= CH₃CHO)")], "b1_retro"),
    "Gambar B1-2. Diskoneksi C–C untuk alkohol sekunder.")

H2("B2. Fenil trisikloheksil metana dari trisikloheksil metanol (Friedel–Crafts)")
P("**Target:** (trisikloheksilmetil)benzena, Ph–C(C_{6}H_{11})_{3}. **Bahan:** trisikloheksilmetanol + benzena, katalis asam (H_{2}SO_{4} pekat, atau BF_{3}, atau AlCl_{3} setelah diubah menjadi klorida dengan HCl).")
IMG(scheme([("m", "c1ccc(cc1)C(C1CCCCC1)(C1CCCCC1)C1CCCCC1", "TM", ("[c:1]1([C:2](C2CCCCC2)(C2CCCCC2)C2CCCCC2)ccccc1", [(1, 2, "")])), ("r", "C–C", "(Friedel–Crafts)"),
            ("m", "[c-]1ccccc1", "sinton Ph⁻ = benzena"), ("+",), ("m", "[C+](C1CCCCC1)(C1CCCCC1)C1CCCCC1", "sinton: kation trisikloheksilmetil")], "b2_retro"),
    "Gambar B2-1. Retrosintesis.")
IMG(scheme([("m", "OC(C1CCCCC1)(C1CCCCC1)C1CCCCC1", "trisikloheksilmetanol"), ("f", "H₂SO₄ pekat", "(protonasi OH, −H₂O)"),
            ("m", "[C+](C1CCCCC1)(C1CCCCC1)C1CCCCC1", "karbokation tersier"), ("f", "benzena", "serangan elektrofilik"),
            ("m", "[CH+]1C=CC=CC1C(C2CCCCC2)(C2CCCCC2)C2CCCCC2", "ion arenium (kompleks σ)"), ("f", "−H⁺", "(aromatisasi kembali)"),
            ("m", "c1ccc(cc1)C(C1CCCCC1)(C1CCCCC1)C1CCCCC1", "fenil trisikloheksil metana")], "b2_fwd"),
    "Gambar B2-2. Mekanisme alkilasi Friedel–Crafts.")
NL(["**Protonasi gugus OH:** OH adalah gugus pergi yang buruk; setelah diprotonasi menjadi –OH_{2}^{+}, ia lepas sebagai H_{2}O (gugus pergi baik).",
    "**Pembentukan karbokation tersier:** kation (C_{6}H_{11})_{3}C^{+} stabil (tersier, distabilkan hiperkonjugasi tiga cincin), sehingga tidak mengalami penataan ulang.",
    "**Serangan elektrofilik ke benzena (tahap lambat):** elektron π benzena menyerang karbokation, membentuk ion arenium (kompleks σ) yang distabilkan resonansi.",
    "**Deprotonasi:** basa (HSO_{4}^{−}) mengambil H dari karbon sp^{3} cincin sehingga aromatisitas kembali. Benzena dipakai berlebih (sebagai pelarut) untuk menekan polialkilasi; lagi pula gugus yang sangat besar ini menghalangi alkilasi kedua."])

H2("B3(a). Parasetamol (Bab Kemoselektivitas)")
P("**Nama:** parasetamol = N-(4-hidroksifenil)asetamida (asetaminofen).")
IMG(scheme([("m", "CC(=O)Nc1ccc(O)cc1", "parasetamol", ("C[C:1](=O)[NH:2]c1ccc(O)cc1", [(1, 2, "")])), ("r", "C–N amida", ""),
            ("m", "C[C+]=O", "sinton: asetil⁺"), ("+",), ("m", "[NH-]c1ccc(O)cc1", "sinton: ArNH⁻"),
            ("t", "≡"), ("m", "CC(=O)OC(C)=O", "anhidrida asetat"), ("+",), ("m", "Nc1ccc(O)cc1", "4-aminofenol")], "b3a_r1"),
    "Gambar B3a-1. Diskoneksi amida.")
IMG(scheme([("m", "Nc1ccc(O)cc1", "4-aminofenol"), ("r", "FGI", "(NH₂ dari NO₂)"), ("m", "O=[N+]([O-])c1ccc(O)cc1", "4-nitrofenol", ("O=[N+:1]([O-])[c:2]1ccc(O)cc1", [(1, 2, "")])),
            ("r", "C–N", "(nitrasi)"), ("m", "[N+](=O)=O", "sinton: NO₂⁺ (HNO₃)"), ("+",), ("m", "Oc1ccccc1", "fenol (bahan awal)")], "b3a_r2"),
    "Gambar B3a-2. Retrosintesis lanjutan sampai fenol.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "Oc1ccccc1", "fenol"), ("f", "HNO₃ encer", "20 °C"), ("m", "O=[N+]([O-])c1ccc(O)cc1", "4-nitrofenol\n(dipisah dari isomer orto)"),
            ("f", "H₂, Pd/C", "atau Fe/HCl, Sn/HCl"), ("m", "Nc1ccc(O)cc1", "4-aminofenol"),
            ("f", "(CH₃CO)₂O (1 ekuiv.)", "air, hangat"), ("m", "CC(=O)Nc1ccc(O)cc1", "parasetamol")], "b3a_fwd"),
    "Gambar B3a-3. Sintesis parasetamol.")
P("**Mengapa begitu (kemoselektivitas)?** 4-aminofenol memiliki dua nukleofil: –NH_{2} dan –OH. Nitrogen kurang elektronegatif daripada oksigen sehingga pasangan elektron bebasnya lebih mudah diberikan; akibatnya –NH_{2} jauh lebih nukleofilik. "
  "Dengan 1 ekuivalen anhidrida asetat tanpa basa kuat, hanya N yang terasetilasi (terbentuk amida), sedangkan OH fenol tetap bebas. Inilah yang disebut **kemoselektif**: reagen memilih satu gugus fungsi di antara beberapa gugus yang mirip. "
  "Fenol sangat teraktivasi sehingga cukup dinitrasi dengan HNO_{3} encer (bukan campuran pekat) agar tidak terjadi polinitrasi/oksidasi. Isomer orto dipisahkan dengan distilasi uap (o-nitrofenol lebih volatil karena ikatan hidrogen intramolekul). Bahan awal fenol dapat diperoleh secara industri dari benzena (proses kumena).")

H2("B3(b). α-Alanin (Bab Diskoneksi Dua Gugus C–X)")
P("**Nama:** alanin = asam 2-aminopropanoat, CH_{3}–CH(NH_{2})–COOH. Karbon α mengikat dua \"gugus\": NH_{2} dan COOH. Ada dua cara memotong.")
H3("Cara 1: Sintesis Strecker (diskoneksi 1,1: C–COOH dan C–N pada karbon yang sama)")
IMG(scheme([("m", "CC(N)C(=O)O", "alanin"), ("r", "FGI", "(COOH dari CN)"), ("m", "CC(N)C#N", "2-aminopropanitril", ("C[CH:1](N)[C:2]#N", [(1, 2, "")])),
            ("r", "C–C", ""), ("m", "CC=[NH2+]", "sinton/ekuiv.: ion iminium", ("C[CH:1]=[NH2+:2]", [(1, 2, "")])), ("+",), ("m", "[C-]#N", "sinton ⁻COOH = CN⁻"),
            ("r", "C=N", ""), ("m", "CC=O", "asetaldehida"), ("+",), ("t", "NH₃")], "b3b_r1"),
    "Gambar B3b-1. Retrosintesis Strecker.")
IMG(scheme([("m", "CC=O", "asetaldehida"), ("f", "NH₄Cl, NaCN", "H₂O"), ("m", "CC(N)C#N", "α-aminonitril"),
            ("f", "H₃O⁺ (HCl pekat)", "panas (hidrolisis)"), ("m", "CC(N)C(=O)O", "(±)-alanin")], "b3b_f1"),
    "Gambar B3b-2. Sintesis Strecker.")
P("Penjelasan: NH_{3} bereaksi dengan asetaldehida membentuk imina/ion iminium, kemudian CN^{−} (sinton ^{−}COOH) menyerang karbon iminium. Gugus nitril lalu dihidrolisis asam menjadi COOH. Satu karbon (CN) ditambahkan dan NH_{2} dipasang pada karbon yang sama dalam satu tahap.")
H3("Cara 2: diskoneksi C–N (α-halo asam + amonia)")
IMG(scheme([("m", "CC(N)C(=O)O", "alanin", ("C[CH:1]([NH2:2])C(=O)O", [(1, 2, "")])), ("r", "C–N", ""), ("m", "C[CH+]C(=O)O", "sinton kation"), ("+",), ("m", "[NH2-]", "sinton NH₂⁻ = NH₃"),
            ("t", "≡"), ("m", "CC(Br)C(=O)O", "asam 2-bromopropanoat"), ("r", "FGI", "(HVZ)"), ("m", "CCC(=O)O", "asam propanoat")], "b3b_r2"),
    "Gambar B3b-3. Retrosintesis lewat α-bromo asam.")
IMG(scheme([("m", "CCC(=O)O", "asam propanoat"), ("f", "Br₂, PBr₃ kat.", "lalu H₂O (Hell–Volhard–Zelinsky)"), ("m", "CC(Br)C(=O)O", "asam 2-bromopropanoat"),
            ("f", "NH₃ berlebih", "(SN2)"), ("m", "CC(N)C(=O)O", "(±)-alanin")], "b3b_f2"),
    "Gambar B3b-4. Sintesis lewat reaksi HVZ.")
P("**Mengapa begitu?** Reaksi HVZ secara selektif memasukkan Br di karbon α karena berlangsung melalui enol dari asil bromida. Karbon α bersebelahan dengan C=O sehingga SN2 oleh NH_{3} cepat. NH_{3} dipakai sangat berlebih agar amina primer yang terbentuk tidak teralkilasi lagi. "
  "Kedua cara menghasilkan campuran rasemat (±), karena serangan terjadi dari dua sisi bidang yang sama peluangnya.")

H2("B3(c). Salbutamol dari asam salisilat")
P("**Nama:** salbutamol (albuterol) = 4-[2-(tert-butilamino)-1-hidroksietil]-2-(hidroksimetil)fenol.")
P("**Analisis retrosintesis.** (1) Gugus –CH_{2}OH berasal dari reduksi ester –COOCH_{3} (FGI), dan –CH(OH)– berasal dari reduksi keton (FGI); keduanya dapat direduksi bersamaan dengan LiAlH_{4}. (2) Amina diproteksi dengan benzil agar tidak bereaksi ganda. (3) Potong C–N: amina + α-kloroketon. (4) Potong C–C antara cincin dan C=O: asilasi Friedel–Crafts pada metil salisilat.")
IMG(scheme([("m", "CC(C)(C)NCC(O)c1ccc(O)c(CO)c1", "salbutamol"), ("r", "FGI", "(reduksi + deproteksi)"),
            ("m", "COC(=O)c1cc(ccc1O)C(=O)CN(Cc1ccccc1)C(C)(C)C", "aminoketon terproteksi")], "b3c_r1"))
IMG(scheme([("m", "COC(=O)c1cc(ccc1O)C(=O)CN(Cc1ccccc1)C(C)(C)C", "aminoketon terproteksi", ("COC(=O)c1cc(ccc1O)C(=O)[CH2:1][N:2](Cc1ccccc1)C(C)(C)C", [(1, 2, "")])), ("r", "C–N", ""),
            ("m", "COC(=O)c1cc(ccc1O)C(=O)[CH2+]", "sinton elektrofil"), ("+",), ("m", "[N-](Cc1ccccc1)C(C)(C)C", "sinton amida⁻")], "b3c_r2"))
IMG(scheme([("t", "≡"), ("m", "COC(=O)c1cc(ccc1O)C(=O)CCl", "metil 5-(kloroasetil)salisilat"), ("+",), ("m", "CC(C)(C)NCc1ccccc1", "N-benzil-tert-butilamina")], "b3c_r3"))
IMG(scheme([("m", "COC(=O)c1cc(ccc1O)C(=O)CCl", "metil 5-(kloroasetil)salisilat", ("COC(=O)c1c[c:1](ccc1O)[C:2](=O)CCl", [(1, 2, "")])), ("r", "C–C", "(Friedel–Crafts)"), ("m", "COC(=O)c1c[c-]ccc1O", "sinton aril⁻"), ("+",), ("m", "ClC[C+]=O", "sinton kloroasetil⁺"),
            ("r", "FGI", "(ester)"), ("m", "OC(=O)c1ccccc1O", "asam salisilat")], "b3c_r4"),
    "Gambar B3c-1. Retrosintesis salbutamol sampai asam salisilat.")
P("**Sintesis:**", keep_next=True)
IMG(scheme([("m", "OC(=O)c1ccccc1O", "asam salisilat"), ("f", "CH₃OH, H₂SO₄ kat.", "refluks (Fischer)"), ("m", "COC(=O)c1ccccc1O", "metil salisilat"),
            ("f", "ClCH₂COCl, AlCl₃", "(asilasi Friedel–Crafts)"), ("m", "COC(=O)c1cc(ccc1O)C(=O)CCl", "metil 5-(kloroasetil)-2-hidroksibenzoat")], "b3c_f1"))
IMG(scheme([("f", "PhCH₂NH-tBu", "Et₃N, MeCN (SN2)"), ("m", "COC(=O)c1cc(ccc1O)C(=O)CN(Cc1ccccc1)C(C)(C)C", "aminoketon"),
            ("f", "1) LiAlH₄, THF\n2) H₂O", ""), ("m", "OCc1cc(ccc1O)C(O)CN(Cc1ccccc1)C(C)(C)C", "N-benzilsalbutamol"),
            ("f", "H₂, Pd/C", "EtOH (debenzilasi)"), ("m", "CC(C)(C)NCC(O)c1ccc(O)c(CO)c1", "(±)-salbutamol")], "b3c_f2"),
    "Gambar B3c-2. Rute sintesis salbutamol.")
P("**Mengapa begitu?** (1) Esterifikasi dulu agar COOH tidak bereaksi dengan AlCl_{3}/amina, dan ester nantinya mudah direduksi LiAlH_{4} menjadi CH_{2}OH. "
  "(2) Regioselektivitas asilasi: –OH adalah pengarah orto/para yang kuat, –COOCH_{3} pengarah meta. Posisi para terhadap OH sekaligus meta terhadap ester, jadi kedua gugus \"sepakat\" mengarahkan asil ke posisi C5. "
  "(3) Amina sekunder yang terproteksi benzil dipakai agar hanya terjadi satu kali alkilasi dan aminoketon tidak bereaksi dengan dirinya sendiri. "
  "(4) LiAlH_{4} mereduksi keton menjadi alkohol sekunder dan ester menjadi alkohol primer dalam satu tahap. (5) Hidrogenolisis H_{2}/Pd-C memutus ikatan N–benzil (benzil adalah gugus pelindung yang mudah dilepas).")

H2("B4. Siklus Hidrogenasi Wilkinson: 1-oktena → oktana")
P("**Katalis:** RhCl(PPh_{3})_{3} (Rh(I), d^{8}, 16 elektron; *catatan: pada lembar soal tertulis \"rutenium\", namun rumus RhCl(Ph_{3}P)_{3} adalah kompleks rodium yang dikenal sebagai katalis Wilkinson*). **Reaksi total:** CH_{2}=CH–C_{6}H_{13} + H_{2} → CH_{3}–CH_{2}–C_{6}H_{13} (oktana). Untuk TON = 1, satu molekul katalis mengubah satu molekul 1-oktena dalam satu putaran siklus.")
IMG(cycle("Tahap 1 (aktivasi):\nRhCl(PPh₃)₃ (16 e)\n−PPh₃ → RhCl(PPh₃)₂",
          ["RhCl(PPh₃)₂ (+ pelarut S)\nRh(I), 14 e (spesies aktif)",
           "RhH₂Cl(PPh₃)₂\nRh(III), 16 e",
           "RhH₂Cl(PPh₃)₂(η²-1-oktena)\nRh(III), 18 e",
           "RhH(n-oktil)Cl(PPh₃)₂\nRh(III), 16 e"],
          ["2) adisi oksidatif\n(+ H₂)", "3) koordinasi alkena\n(+ 1-oktena)", "4) insersi\nmigratori", "5) eliminasi reduktif\n(→ n-oktana lepas)"],
          "b4_cycle"), "Gambar B4. Siklus katalitik Wilkinson (satu putaran, TON = 1).")
NL(["**Disosiasi ligan:** satu PPh_{3} lepas (dibantu pelarut benzena, S) menghasilkan RhCl(PPh_{3})_{2} 14 elektron yang tidak jenuh koordinasi sehingga punya tempat kosong.",
    "**Adisi oksidatif H_{2}:** ikatan H–H putus dan kedua H terikat ke Rh sebagai hidrida (cis). Bilangan oksidasi Rh naik dari +1 menjadi +3, jumlah elektron 14 → 16.",
    "**Koordinasi (asosiasi) alkena:** 1-oktena berikatan π (η^{2}) ke Rh melalui ikatan rangkapnya, menjadi kompleks 18 elektron.",
    "**Insersi migratori (insersi 1,2):** satu hidrida berpindah ke karbon alkena; terbentuk ikatan Rh–alkil (n-oktil) dan C–H baru. Elektron 18 → 16. H masuk ke C2 sehingga Rh terikat di C1 (ujung yang tidak terhalang).",
    "**Eliminasi reduktif:** hidrida kedua dan gugus alkil bergabung membentuk ikatan C–H; oktana lepas. Rh kembali ke +1 (14 e) dan siap mengulang siklus."])

H2("B5. Prinsip umum mekanisme katalis organologam (satu siklus)")
P("Secara umum (misalnya kopling Suzuki/Heck berkatalis Pd(0), atau hidrogenasi berkatalis Rh), siklus katalitik terdiri atas tahapan berikut:")
IMG(cycle("Siklus umum\nkatalis logam transisi\n(contoh: kopling Pd)",
          ["LₙM(0)\nspesies aktif (14–16 e)", "R–M(II)Lₙ–X\nsetelah adisi oksidatif",
           "R–M(II)Lₙ–R'\nsetelah transmetalasi / insersi", "R–R' (produk)\n+ LₙM(0)"],
          ["adisi oksidatif\n(+ R–X)", "transmetalasi\n(+ R'–M')\natau insersi migratori", "eliminasi\nreduktif", "regenerasi\nkatalis"],
          "b5_cycle"), "Gambar B5. Siklus umum katalis organologam.")
TABLE(["Tahap", "Jenis reaksi", "Perubahan pada logam"], [
    ["0", "Disosiasi/asosiasi ligan (aktivasi prakatalis)", "Membuka tempat koordinasi kosong; bilangan oksidasi tetap"],
    ["1", "**Adisi oksidatif** (R–X atau H_{2} masuk)", "Bilangan oksidasi +2, jumlah elektron +2, koordinasi +2"],
    ["2", "**Transmetalasi** (Suzuki, Stille, Negishi) atau **koordinasi + insersi migratori** (Heck, hidrogenasi)", "Gugus organik kedua masuk ke logam; bilangan oksidasi tetap"],
    ["3", "**β-Eliminasi hidrida** (khusus Heck, untuk melepas alkena)", "Membentuk M–H dan alkena"],
    ["4", "**Eliminasi reduktif**", "Ikatan C–C/C–H terbentuk, produk lepas; bilangan oksidasi −2, katalis kembali ke bentuk aktif"],
], [1.3, 7.6, 7.5])

# =====================================================================
H1("Bagian C. Benzokain dan Cateben (Halaman 5 dan 6)")
H2("C1. Benzokain (etil 4-aminobenzoat)")
P("**(a) Sinton hasil retrosintesis sampai bahan awal paling ekonomis (toluena):**", keep_next=True)
IMG(scheme([("m", "CCOC(=O)c1ccc(N)cc1", "benzokain"), ("r", "FGI", "(NH₂ dari NO₂)"), ("m", "CCOC(=O)c1ccc(cc1)[N+](=O)[O-]", "etil 4-nitrobenzoat", ("CC[O:1][C:2](=O)c1ccc(cc1)[N+](=O)[O-]", [(1, 2, "")])),
            ("r", "C–O ester", ""), ("m", "O=[C+]c1ccc(cc1)[N+](=O)[O-]", "sinton: asil⁺"), ("+",), ("m", "CC[O-]", "sinton: EtO⁻ (= etanol)")], "c1_r1"))
IMG(scheme([("t", "≡"), ("m", "OC(=O)c1ccc(cc1)[N+](=O)[O-]", "asam 4-nitrobenzoat"), ("r", "FGI", "(COOH dari CH₃)"), ("m", "Cc1ccc(cc1)[N+](=O)[O-]", "4-nitrotoluena", ("Cc1cc[c:1](cc1)[N+:2](=O)[O-]", [(1, 2, "")])),
            ("r", "C–N", "(nitrasi)"), ("m", "Cc1cc[c-]cc1", "sinton: aril⁻ = toluena"), ("+",), ("m", "[N+](=O)=O", "sinton: NO₂⁺")], "c1_r2"),
    "Gambar C1-1. Retrosintesis benzokain sampai toluena.")
P("**(b) Rute sintesis:**", keep_next=True)
IMG(scheme([("m", "Cc1ccccc1", "toluena"), ("f", "HNO₃ / H₂SO₄", "(pisahkan isomer para)"), ("m", "Cc1ccc(cc1)[N+](=O)[O-]", "4-nitrotoluena"),
            ("f", "KMnO₄, NaOH, panas", "lalu H₃O⁺"), ("m", "OC(=O)c1ccc(cc1)[N+](=O)[O-]", "asam 4-nitrobenzoat")], "c1_f1"))
IMG(scheme([("f", "EtOH, H₂SO₄ kat.", "refluks (esterifikasi Fischer)"), ("m", "CCOC(=O)c1ccc(cc1)[N+](=O)[O-]", "etil 4-nitrobenzoat"),
            ("f", "H₂, Pd/C (EtOH)", "atau Sn/HCl lalu NaOH"), ("m", "CCOC(=O)c1ccc(N)cc1", "benzokain")], "c1_f2"),
    "Gambar C1-2. Sintesis benzokain dari toluena.")
P("**Mengapa urutannya begitu?** (1) Nitrasi dilakukan pada **toluena**, karena CH_{3} pengarah orto/para; jika yang dinitrasi asam benzoat, COOH mengarahkan ke **meta** sehingga posisinya salah. "
  "(2) Oksidasi CH_{3} menjadi COOH dilakukan saat N masih berupa NO_{2}, karena NH_{2} akan ikut teroksidasi oleh KMnO_{4}. "
  "(3) Reduksi NO_{2} menjadi NH_{2} diletakkan di akhir. H_{2}/Pd-C mereduksi NO_{2} tanpa mengganggu ester. "
  "(Alternatif yang juga diterima: reduksi dulu menjadi asam 4-aminobenzoat (PABA), lalu esterifikasi Fischer dengan EtOH/H_{2}SO_{4} berlebih.) Toluena adalah bahan paling ekonomis karena murah dan tersedia dalam jumlah besar dari minyak bumi.")

H2("C2. Cateben dari benzokain")
P("**Target:** etil 4-(pentadesilamino)benzoat, R = n-C_{15}H_{31} pada N. Diperlukan **mono-N-alkilasi** amina aromatik tanpa merusak ester.")
IMG(scheme([("m", "CCCCCCCCCCCCCCCNc1ccc(cc1)C(=O)OCC", "cateben", ("CCCCCCCCCCCCCC[CH2:1][NH:2]c1ccc(cc1)C(=O)OCC", [(1, 2, "")])), ("r", "C–N", "(FGI imina)"),
            ("m", "CCOC(=O)c1ccc(N)cc1", "benzokain"), ("+",), ("m", "CCCCCCCCCCCCCCC=O", "pentadekanal")], "c2_r"),
    "Gambar C2-1. Retrosintesis cateben.")
P("**Rute utama: aminasi reduktif.**", keep_next=True)
IMG(scheme([("m", "CCOC(=O)c1ccc(N)cc1", "benzokain"), ("+",), ("m", "CCCCCCCCCCCCCCC=O", "pentadekanal, C₁₄H₂₉CHO"),
            ("f", "AcOH kat.", "(−H₂O)"), ("m", "CCCCCCCCCCCCCC/C=N/c1ccc(cc1)C(=O)OCC", "imina"),
            ("f", "NaBH₃CN atau NaBH(OAc)₃", "MeOH / DCE"), ("m", "CCCCCCCCCCCCCCCNc1ccc(cc1)C(=O)OCC", "cateben")], "c2_f"),
    "Gambar C2-2. Sintesis cateben.")
P("**Mengapa begitu?** Alkilasi langsung dengan 1-bromopentadekana (K_{2}CO_{3}, DMF, panas) sebenarnya juga bisa, tetapi berisiko terjadi dialkilasi (amina sekunder produk masih nukleofilik). Aminasi reduktif hanya memasang satu gugus. "
  "NaBH_{3}CN/NaBH(OAc)_{3} adalah reduktor lemah yang mereduksi ion iminium tetapi **tidak** mereduksi ester, jadi gugus –COOEt tetap utuh. "
  "Pentadekanal (15 C) menyumbang CH_{2} pada N sehingga total gugus N-alkil = C_{15}H_{31}. Alternatif lain: asilasi dengan pentadekanoil klorida (piridin) lalu reduksi amida secara selektif dengan BH_{3}·THF; jangan memakai LiAlH_{4} karena ester ikut tereduksi.")

# =====================================================================
H1("Bagian D. Retrosintesis dengan Dua Bahan Awal Berbeda (Halaman 7)")
H2("D(a). 3,3-Dimetilsikloheksan-1-ol")
H3("Jalur 1: dari 3-metilsikloheks-2-en-1-on (adisi konjugat kuprat)")
IMG(scheme([("m", "OC1CCCC(C)(C)C1", "TM"), ("r", "FGI", "(alkohol dari keton)"), ("m", "O=C1CCCC(C)(C)C1", "3,3-dimetilsikloheksanon", ("O=C1CCC[C:1]([CH3:2])(C)C1", [(1, 2, "")])),
            ("r", "C–C", "(adisi 1,4)"), ("m", "O=C1CCC[C+](C)C1", "sinton: β-kation"), ("+",), ("m", "[CH3-]", "sinton CH₃⁻")], "da_r1"))
IMG(scheme([("t", "≡"), ("m", "CC1=CC(=O)CCC1", "3-metilsikloheks-2-en-1-on"), ("+",), ("t", "(CH₃)₂CuLi")], "da_r1b"),
    "Gambar Da-1. Retrosintesis jalur 1.")
IMG(scheme([("m", "CC1=CC(=O)CCC1", "3-metilsikloheksenon"), ("f", "1) (CH₃)₂CuLi, eter, −78 °C\n2) NH₄Cl / H₃O⁺", ""), ("m", "O=C1CCCC(C)(C)C1", "3,3-dimetilsikloheksanon"),
            ("f", "NaBH₄", "MeOH"), ("m", "OC1CCCC(C)(C)C1", "TM")], "da_f1"),
    "Gambar Da-2. Sintesis jalur 1.")
P("Alasan: kuprat (Gilman) adalah nukleofil lunak yang menyerang karbon β enon (adisi 1,4), bukan karbon karbonil, sehingga terbentuk karbon kuarterner gem-dimetil. Grignard (CH_{3}MgBr) justru cenderung adisi 1,2 ke C=O. NaBH_{4} lalu mereduksi keton menjadi alkohol.")
H3("Jalur 2: dari dimedon (5,5-dimetilsikloheksana-1,3-dion)")
IMG(scheme([("m", "OC1CCCC(C)(C)C1", "TM"), ("r", "FGI", ""), ("m", "O=C1CCCC(C)(C)C1", "keton"), ("r", "FGI", "(hidrogenasi C=C)"),
            ("m", "O=C1C=CCC(C)(C)C1", "5,5-dimetilsikloheks-2-enon"), ("r", "FGI", "(transposisi)"), ("m", "CCOC1=CC(=O)CC(C)(C)C1", "3-etoksi-5,5-dimetil-\nsikloheks-2-enon"),
            ("r", "FGI", "(enol eter)"), ("m", "CC1(C)CC(=O)CC(=O)C1", "dimedon")], "da_r2"),
    "Gambar Da-3. Retrosintesis jalur 2.")
IMG(scheme([("m", "CC1(C)CC(=O)CC(=O)C1", "dimedon"), ("f", "EtOH, p-TsOH", "(−H₂O)"), ("m", "CCOC1=CC(=O)CC(C)(C)C1", "enol eter"),
            ("f", "1) LiAlH₄\n2) H₃O⁺", "(Stork–Danheiser)"), ("m", "O=C1C=CCC(C)(C)C1", "enon"),
            ("f", "H₂, Pd/C", ""), ("m", "O=C1CCCC(C)(C)C1", "keton"), ("f", "NaBH₄", ""), ("m", "OC1CCCC(C)(C)C1", "TM")], "da_f2"),
    "Gambar Da-4. Sintesis jalur 2.")
P("Alasan: dimedon murah (dibuat dari mesitil oksida + dietil malonat) dan sudah memiliki gugus gem-dimetil di posisi yang benar. Salah satu C=O diubah menjadi enol eter, LiAlH_{4} mereduksi C=O yang tersisa, lalu asam menghidrolisis enol eter sehingga terbentuk enon \"tertukar\" (satu oksigen hilang). H_{2}/Pd-C menjenuhkan C=C, dan NaBH_{4} mereduksi keton.")

H2("D(b). N,N-Dimetilbenzamida")
H3("Jalur 1: dari asam benzoat (diskoneksi C–N amida)")
IMG(scheme([("m", "CN(C)C(=O)c1ccccc1", "TM", ("C[N:1](C)[C:2](=O)c1ccccc1", [(1, 2, "")])), ("r", "C–N", ""), ("m", "O=[C+]c1ccccc1", "sinton benzoil⁺"), ("+",), ("m", "C[N-]C", "sinton Me₂N⁻"),
            ("t", "≡"), ("m", "O=C(Cl)c1ccccc1", "benzoil klorida"), ("+",), ("m", "CNC", "dimetilamina")], "db_r1"))
IMG(scheme([("m", "OC(=O)c1ccccc1", "asam benzoat"), ("f", "SOCl₂", "refluks"), ("m", "O=C(Cl)c1ccccc1", "benzoil klorida"),
            ("f", "HN(CH₃)₂ (2 ekuiv.)", "atau + Et₃N, CH₂Cl₂"), ("m", "CN(C)C(=O)c1ccccc1", "TM")], "db_f1"),
    "Gambar Db-1. Jalur 1.")
P("Alasan: asam karboksilat langsung + amina hanya membentuk garam; karena itu COOH diaktifkan menjadi asil klorida (Cl gugus pergi yang baik). Amina berlebih/Et_{3}N menetralkan HCl yang terbentuk.")
H3("Jalur 2: dari bromobenzena (diskoneksi C–C aril–karbonil)")
IMG(scheme([("m", "CN(C)C(=O)c1ccccc1", "TM", ("CN(C)[C:1](=O)[c:2]1ccccc1", [(1, 2, "")])), ("r", "C–C", ""), ("m", "[c-]1ccccc1", "sinton Ph⁻"), ("+",), ("m", "CN(C)[C+]=O", "sinton Me₂NC⁺=O"),
            ("t", "≡"), ("t", "PhMgBr"), ("+",), ("m", "CN(C)C(=O)Cl", "N,N-dimetilkarbamoil klorida")], "db_r2"))
IMG(scheme([("m", "Brc1ccccc1", "bromobenzena"), ("f", "Mg", "eter kering"), ("m", "Br[Mg]c1ccccc1", "fenilmagnesium bromida"),
            ("f", "1) ClCON(CH₃)₂, eter, 0 °C\n2) H₃O⁺", ""), ("m", "CN(C)C(=O)c1ccccc1", "TM")], "db_f2"),
    "Gambar Db-2. Jalur 2.")
P("Alasan: Grignard menyerang karbonil karbamoil klorida dan Cl lepas. Produk amida kurang elektrofilik (pasangan elektron N beresonansi dengan C=O), sehingga tidak bereaksi lagi dengan Grignard kedua (berbeda dengan ester).")

H2("D(c). Asam 3,4-dimetilpentanoat")
H3("Jalur 1: sintesis ester malonat (bahan awal dietil malonat)")
IMG(scheme([("m", "CC(C)C(C)CC(=O)O", "TM", ("CC(C)[CH:1](C)[CH2:2]C(=O)O", [(1, 2, "")])), ("r", "C–C", "(Cα–Cβ)"), ("m", "[CH2-]C(=O)O", "sinton ⁻CH₂COOH"), ("+",), ("m", "CC(C)[CH+]C", "sinton kation 3-metilbut-2-il"),
            ("t", "≡"), ("m", "CCOC(=O)CC(=O)OCC", "dietil malonat"), ("+",), ("m", "CC(Br)C(C)C", "2-bromo-3-metilbutana")], "dc_r1"))
IMG(scheme([("m", "CCOC(=O)CC(=O)OCC", "dietil malonat"), ("f", "1) NaOEt, EtOH\n2) 2-bromo-3-metilbutana", ""), ("m", "CCOC(=O)C(C(C)C(C)C)C(=O)OCC", "malonat teralkilasi"),
            ("f", "1) NaOH, H₂O, panas\n2) H₃O⁺, panas (−CO₂)", ""), ("m", "CC(C)C(C)CC(=O)O", "TM")], "dc_f1"),
    "Gambar Dc-1. Jalur 1.")
P("Alasan: H di antara dua C=O malonat sangat asam (pK_{a} ≈ 13), sehingga mudah dijadikan enolat dengan NaOEt lalu dialkilasi SN2. Setelah hidrolisis ester, terbentuk asam β-dikarboksilat (asam malonat tersubstitusi) yang melepas CO_{2} saat dipanaskan. Jadi dietil malonat adalah ekuivalen sinton ^{−}CH_{2}COOH. (Catatan: halida sekunder bereaksi lebih lambat, sehingga reaksi dipanaskan cukup lama.)")
H3("Jalur 2: adisi konjugat pada ester α,β-tak jenuh (bahan awal isobutiraldehida)")
IMG(scheme([("m", "CC(C)C(C)CC(=O)O", "TM"), ("r", "FGI", "(asam dari ester)"), ("m", "CCOC(=O)CC(C)C(C)C", "etil ester", ("CCOC(=O)C[CH:1]([CH3:2])C(C)C", [(1, 2, "")])),
            ("r", "C–C", "(adisi 1,4)"), ("m", "CCOC(=O)/C=C/C(C)C", "etil (E)-4-metilpent-2-enoat", ("CCOC(=O)/[CH:1]=[CH:2]/C(C)C", [(1, 2, "")])), ("+",), ("m", "[CH3-]", "CH₃⁻ = Me₂CuLi"),
            ("r", "C=C", "(Wittig/HWE)"), ("m", "CC(C)C=O", "isobutiraldehida")], "dc_r2"))
IMG(scheme([("m", "CC(C)C=O", "isobutiraldehida"), ("f", "(EtO)₂P(O)CH₂COOEt, NaH", "THF (Horner–Wadsworth–Emmons)"), ("m", "CCOC(=O)/C=C/C(C)C", "ester enoat"),
            ("f", "1) (CH₃)₂CuLi, eter\n2) NH₄Cl", ""), ("m", "CCOC(=O)CC(C)C(C)C", "etil 3,4-dimetilpentanoat"),
            ("f", "1) NaOH, H₂O\n2) H₃O⁺", ""), ("m", "CC(C)C(C)CC(=O)O", "TM")], "dc_f2"),
    "Gambar Dc-2. Jalur 2.")
P("Alasan: reaksi HWE membentuk C=C terkonjugasi dengan ester; kuprat menambahkan CH_{3} ke karbon β (adisi Michael/1,4) sehingga cabang metil terpasang di C3. Hidrolisis ester menghasilkan asam karboksilat. (Alternatif lain: 1-bromo-2,3-dimetilbutana + Mg, lalu CO_{2}, lalu H_{3}O^{+}.)")

# =====================================================================
H1("Bagian E. Soal Prediksi Produk dan Konsep (Halaman 8 sampai 12)")
H2("E1. Give the major product(s) (Halaman 8)")
IMG(scheme([("m", "CCC(=O)C1(C)CCCCC1", "1-(1-metilsikloheksil)propan-1-on"), ("f", "Br₂, H₃O⁺", "(α-halogenasi asam)"), ("m", "CC(Br)C(=O)C1(C)CCCCC1", "2-bromo-1-(1-metilsikloheksil)propan-1-on")], "e1_1"),
    "E1-1. α-Brominasi berkatalis asam.")
P("Dalam asam, keton membentuk enol lalu enol menyerang Br_{2}; hanya terjadi **monobrominasi** (Br penarik elektron memperlambat enolisasi berikutnya). Karbon cincin yang terikat C=O bersifat kuarterner (tidak punya H α), sehingga Br masuk ke CH_{2} etil. Produk rasemat (pusat kiral baru dari enol planar).")
IMG(scheme([("m", "CC(=O)C1=CCCCC1", "1-asetilsikloheksena"), ("f", "1) Et₂CuLi\n2) H₂O", ""), ("m", "CCC1CCCCC1C(C)=O", "1-(2-etilsikloheksil)etan-1-on")], "e1_2"),
    "E1-2. Adisi konjugat (1,4) kuprat.")
P("Kuprat adalah nukleofil lunak sehingga menyerang karbon β (C=C cincin), membentuk enolat yang diprotonasi air. Produk campuran cis/trans, trans dominan (lebih stabil).")
IMG(scheme([("m", "CC=C([O-])C", "enolat butanon"), ("+",), ("m", "C=CC(=O)C(C)C", "4-metilpent-1-en-3-on"), ("f", "adisi Michael", "lalu H⁺"), ("m", "CC(=O)C(C)CCC(=O)C(C)C", "3,7-dimetiloktana-2,6-dion")], "e1_3"),
    "E1-3. Adisi Michael.")
P("Karbon nukleofil enolat menyerang karbon β (CH_{2} ujung) vinil keton, membentuk 1,5-diketon. Jika dipanaskan dalam basa, 1,5-diketon ini bisa lanjut aldol intramolekul (anulasi Robinson), tetapi produk utama yang diminta adalah produk Michael.")
IMG(scheme([("m", "C=CC(C)=O", "metil vinil keton"), ("+",), ("m", "CC(C)(C)C=O", "2,2-dimetilpropanal"), ("f", "NaOH", "(aldol, −H₂O)"), ("m", "C=CC(=O)/C=C/C(C)(C)C", "(E)-6,6-dimetilhepta-1,4-dien-3-on")], "e1_4"),
    "E1-4. Kondensasi aldol silang.")
P("Pivaldehida tidak punya H α sehingga hanya bisa menjadi elektrofil. Enolat terbentuk dari CH_{3} metil vinil keton, menyerang CHO, menghasilkan β-hidroksi keton (jika suhu dingin) yang sangat mudah terdehidrasi menjadi enon terkonjugasi **(E)-6,6-dimetilhepta-1,4-dien-3-on** (isomer E lebih stabil).")

H2("E2. Nucleophilic Substitution & Elimination (Halaman 9)")
TABLE(["Soal", "Substrat dan reagen", "Mekanisme", "Produk utama dan alasan"], [
    ["a", "1-iodopropana + EtO^{−}/EtOH", "**SN2**", "1-etoksipropana (etil propil eter). Substrat primer tidak terhalang + nukleofil kuat, I gugus pergi sangat baik."],
    ["b", "(S)-2-kloropentana + NaOH", "**E2** (utama), SN2 (minor)", "(E)-pent-2-ena (Zaitsev, alkena lebih tersubstitusi, trans lebih stabil). Substrat sekunder + basa kuat lebih condong ke E2. Produk minor SN2: (R)-pentan-2-ol (inversi)."],
    ["c", "1-bromopropana + t-BuOK", "**E2**", "Propena. t-BuO^{−} basa kuat yang besar (meruah), sulit menyerang karbon (SN2 terhalang), jadi mengambil H β."],
    ["d", "1-bromobutana + NaOH", "**SN2**", "Butan-1-ol. Primer + nukleofil kuat yang tidak meruah."],
], [1.2, 4.3, 3.0, 7.9])
IMG(scheme([("m", "CCCI", ""), ("f", "EtO⁻/EtOH", "SN2"), ("m", "CCCOCC", "a"), ("t", "   "),
            ("m", "CCC[C@H](C)Cl", "(S)-2-kloropentana"), ("f", "NaOH", "E2"), ("m", "CC/C=C/C", "b (utama)"), ("+",), ("m", "CCC[C@@H](C)O", "b (minor, SN2)")], "e2_1"))
IMG(scheme([("m", "CCCBr", ""), ("f", "t-BuOK", "E2"), ("m", "C=CC", "c: propena"), ("t", "   "),
            ("m", "CCCCBr", ""), ("f", "NaOH", "SN2"), ("m", "CCCCO", "d: butan-1-ol")], "e2_2"), "Gambar E2. Produk SN/E.")

H2("E3. Give the major product(s) (Halaman 10)")
IMG(scheme([("m", "CC[C@@H](C)Br", "(R)-2-bromobutana"), ("f", "NaN₃", "SN2 (inversi)"), ("m", "CC[C@H](C)N=[N+]=[N-]", "(S)-2-azidobutana")], "e3_1"))
P("Azida (N_{3}^{−}) nukleofil kuat dan basa lemah, substrat sekunder ⇒ SN2 dengan **inversi Walden** (konfigurasi R menjadi S).")
IMG(scheme([("m", "CC(C)CC(N)=O", "3-metilbutanamida"), ("f", "Br₂, NaOH, H₂O", "(penataan ulang Hofmann)"), ("m", "CC(C)CN", "2-metilpropan-1-amina"), ("+",), ("t", "CO₂")], "e3_2"))
P("Penataan ulang Hofmann: amida → N-bromoamida → gugus alkil bermigrasi ke N membentuk isosianat → dihidrolisis menjadi amina dengan **satu karbon lebih sedikit** (C=O hilang sebagai CO_{2}).")
IMG(scheme([("m", "CCCCN", "butan-1-amina"), ("f", "1) MeI berlebih\n2) Ag₂O, H₂O\n3) NaOH, panas", "(eliminasi Hofmann)"), ("m", "C=CCC", "but-1-ena"), ("+",), ("m", "CN(C)C", "trimetilamina")], "e3_3"))
P("Metilasi lengkap membentuk garam amonium kuarterner (gugus pergi baik), Ag_{2}O mengganti I^{−} dengan OH^{−}, lalu pemanasan memicu E2 yang menghasilkan alkena **paling sedikit tersubstitusi** (aturan Hofmann) karena gugus pergi –N(CH_{3})_{3}^{+} besar.")
IMG(scheme([("m", "CC(=O)C1CCCCC1", "sikloheksil metil keton"), ("f", "CH₃NH₂, HCl kat.", "(−H₂O)"), ("m", "CC(=NC)C1CCCCC1", "N-metil imina")], "e3_4"))
P("Amina primer + keton dalam suasana sedikit asam (pH ≈ 4–5) membentuk **imina** melalui karbinolamina yang kemudian kehilangan air.")

H2("E4. Resonance, constitutional isomers, or conformers? (Halaman 11)")
TABLE(["Pasangan", "Jawaban", "Alasan"], [
    ["1. Dua anion enolat dari 3-oksobutanal", "**Struktur resonansi**", "Posisi atom sama persis, yang berpindah hanya elektron π dan muatan negatif."],
    ["2. Dua gambar 3,4-dimetilheksana", "**Konformer**", "Rumus dan urutan ikatan sama; hanya berbeda rotasi pada ikatan tunggal C3–C4."],
    ["3. Pent-2-en-2-ol dan pent-3-en-2-ol", "**Isomer konstitusi**", "Letak C=C dan atom H berbeda (urutan ikatan berbeda), bukan hanya elektron."],
    ["4. Siklopentanon dan siklopent-1-en-1-ol", "**Isomer konstitusi** (tautomer keto–enol)", "Atom H berpindah dari C ke O. Karena atom berpindah, ini bukan resonansi."],
], [5.4, 3.8, 7.2])

H2("E5. Give the starting material(s) (Halaman 12)")
IMG(scheme([("m", "COC(=O)CCCCC(=O)OC", "dimetil heksanadioat (adipat)"), ("f", "1) NaOMe, MeOH\n2) H⁺, H₂O", "(kondensasi Dieckmann)"), ("m", "COC(=O)C1CCCC1=O", "metil 2-oksosiklopentanakarboksilat")], "e5_1"))
IMG(scheme([("t", "2 ×"), ("m", "CCOC(C)=O", "etil asetat"), ("f", "1) NaOEt, EtOH\n2) H⁺, H₂O", "(kondensasi Claisen)"), ("m", "CCOC(=O)CC(C)=O", "etil asetoasetat")], "e5_2"))
IMG(scheme([("m", "COC(=O)CC(C)=O", "metil asetoasetat"), ("f", "1) NaOMe, MeOH\n2) EtBr", "(alkilasi enolat)"), ("m", "CCC(C(C)=O)C(=O)OC", "metil 2-etil-3-oksobutanoat")], "e5_3"))
IMG(scheme([("m", "CCCC(=O)CC(=O)O", "asam 3-oksoheksanoat"), ("t", "atau"), ("m", "CC(=O)C(CC)C(=O)O", "asam 2-asetilbutanoat"), ("f", "panas (Δ)", "(−CO₂)"), ("m", "CCCC(C)=O", "pentan-2-on")], "e5_4"),
    "Gambar E5. Bahan awal reaksi Claisen/Dieckmann/alkilasi/dekarboksilasi.")
P("Alasan: (1) Dieckmann = Claisen intramolekul; diester 1,6 (adipat) membentuk cincin 5 anggota. (2) Dua molekul ester bergabung menjadi β-ketoester. (3) Enolat metil asetoasetat (H di antara dua C=O) dialkilasi SN2 oleh EtBr. "
  "(4) Dekarboksilasi termal hanya terjadi pada **asam β-keto** (melalui keadaan transisi siklik 6 anggota), sehingga bahan awalnya harus asam β-keto yang jika kehilangan CO_{2} menghasilkan pentan-2-on (5 karbon: asam 3-oksoheksanoat atau asam 2-asetilbutanoat).")

H1("Ringkasan Strategi Cepat untuk UAS")
TABLE(["Jika TM berisi...", "Diskoneksi", "Reagen/reaksi"], [
    ["Amina R–NH–R'", "C–N (sisi alkil)", "Amina + aldehida/keton, NaBH_{3}CN (aminasi reduktif)"],
    ["Ar–NHR dengan NO_{2} di o/p", "C–N (sisi aril)", "Ar–Cl + amina (SNAr)"],
    ["Eter/sulfida R–O–R', R–S–R'", "C–O/C–S ke arah halida primer", "RO^{−}/RS^{−} + R'Br (Williamson, SN2)"],
    ["Alkuna R–C≡C–CH_{2}R'", "C≡C–C", "RC≡CH + NaNH_{2}, lalu R'CH_{2}Br"],
    ["Alkohol (sekunder/tersier)", "C–C di sebelah C–OH", "RMgBr + aldehida/keton/ester"],
    ["Asetal/ketal (C dengan 2 O)", "1,1-diX", "C=O + diol, H^{+}, −H_{2}O"],
    ["1,3-diO (β-hidroksi karbonil)", "C–C aldol", "Enolat + aldehida"],
    ["Aril keton", "Ar–C(O)", "Friedel–Crafts: cincin KAYA elektron + RCOCl/AlCl_{3}"],
    ["Ar–NH_{2}", "FGI", "Ar–NO_{2}, reduksi H_{2}/Pd atau Sn/HCl"],
    ["Ar–COOH", "FGI", "Ar–CH_{3}, oksidasi KMnO_{4}"],
    ["Ester / amida", "C–O / C–N", "RCOOH + ROH (H^{+}); RCOCl + amina"],
    ["Asam R–CH_{2}COOH", "Cα–Cβ", "Sintesis malonat: dietil malonat + RBr"],
    ["Gugus di karbon β keton/ester", "C–C (1,4)", "Enon + R_{2}CuLi"],
], [5.2, 3.6, 7.6])

doc.save(DOCX)
print("saved", DOCX)

