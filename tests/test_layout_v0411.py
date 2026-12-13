r"""Unit test perbaikan v0.4.11 — stdlib murni, tanpa engine.

Laporan hasil IEEE 2-kolom (Jurnal_IEEE__IEEEtran_.docx tetap 1 kolom
penuh di MS Word):
1. URUTAN SKEMA CT_SectPr: <w:type>+<w:cols> dulu ditenggelamkan di
   belakang formProt/textDirection/docGrid — LibreOffice toleran, MS Word
   mengabaikan sectPr ber-urutan salah (type default nextPage -> abstrak
   loncat ke halaman 2, kolom tetap 1). Kini disisipkan sesuai urutan
   skema dan SEMUA sectPr bagian badan — termasuk sisa sectPr
   per-figure/table yang menempel di paragraf BERKONTEN (pola hapus
   v0.4.10 hanya menyapu paragraf sect-break hampa) — dipaksa continuous
   + w:num="2".
2. Style Abstract (ind kiri+kanan 1701 dxa ~ 3 cm) direset saat 2 kolom:
   di kolom ~8 cm abstrak menjadi celah ~2 cm.
3. Marker t2ddoccols dipancarkan di \begin{document} jatuh DI LUAR
   <office:text> (antara office:automatic-styles dan office:body) — dulu
   dihapus fix_odt begitu saja sehingga dokumen 2 kolom tanpa \maketitle
   tidak terdeteksi; kini dipindah ke awal <office:text>.
4. gridCol tabel persamaan 3 kolom (1088|6894|1088 ~ 16 cm, halaman
   penuh) diskalakan ke lebar satu kolom saat 2 kolom.
5. fldChar end penutup field BIBLIOGRAPHY dicari BERSEIMBANG — dulu SEMUA
   run fldChar end di dokumen dihapus sehingga field lain bisa yatim.
"""
import re
import zipfile

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v046 import ODT_NS, STYLE_NS, _odt, _read_odt

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

# sectPr penutup <w:body> gaya ekspor LibreOffice — lengkap dengan
# footnotePr/pgNumType/formProt/textDirection/docGrid (tempat type+cols
# lama ditenggelamkan di posisi melawan skema).
LO_SECTPR_TAIL = (
    '<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr>'
    '<w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
    'w:header="720" w:footer="720" w:gutter="0"/>'
    '<w:pgNumType w:start="1"/>'
    '<w:formProt w:val="false"/>'
    '<w:textDirection w:val="lrTb"/>'
    '<w:docGrid w:linePitch="360"/>'
    '</w:sectPr>')

DOC_2COL_HEAD = (
    f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
    '<w:p><w:r><w:t>Judul Jurnal</w:t></w:r></w:p>'
    '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
    '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi abstrak.</w:t></w:r></w:p>'
)
DOC_TAIL = (
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="1080" w:right="900" w:bottom="1440" w:left="900"/>'
    '<w:cols w:space="720"/></w:sectPr></w:body></w:document>'
)

ABS_STYLES = (
    '<?xml version="1.0"?><w:styles '
    f'xmlns:w="{W_NS}">'
    '<w:style w:type="paragraph" w:styleId="Abstract">'
    '<w:name w:val="Abstract"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:ind w:start="1701" w:end="1701"/>'
    '<w:spacing w:after="200"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Other">'
    '<w:name w:val="Other"/>'
    '<w:pPr><w:ind w:start="567"/></w:pPr></w:style>'
    '</w:styles>'
)

EQ_2COL = (
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>'
    '<w:jc w:val="start"/><w:tblLayout w:type="fixed"/></w:tblPr>'
    '<w:tblGrid><w:gridCol w:w="4534"/><w:gridCol w:w="4536"/></w:tblGrid>'
    '<w:tr>'
    '<w:tc><w:p><w:pPr><w:pStyle w:val="Equp"/></w:pPr>'
    f'<w:r><m:oMath xmlns:m="{M_NS}"><m:r><m:t>a+b=c</m:t></m:r>'
    '</m:oMath></w:r></w:p></w:tc>'
    '<w:tc><w:p><w:pPr><w:pStyle w:val="Equnump"/></w:pPr>'
    '<w:r><w:t>(3.1)</w:t></w:r></w:p></w:tc>'
    '</w:tr></w:tbl>'
)


def _docx(tmp_path, doc_xml, styles_xml=None):
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', doc_xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml',
                   styles_xml or '<?xml version="1.0"?><w:styles/>')
    return str(src)


# ---------- 1. urutan skema CT_SectPr + sisa sectPr per-figure ----------

def test_sectpr_urutan_skema_dan_sisa_sectpr_figure(tmp_path):
    r"""sectPr gaya LibreOffice (footnotePr..pgNumType..formProt..
    textDirection..docGrid) + sectPr per-figure yang menempel di paragraf
    berkonten: type wajib sebelum pgSz, cols wajib sesudah pgNumType dan
    sebelum formProt; sisa sectPr figure ikut continuous + 2 kolom."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:r><w:t>Judul Jurnal IEEE</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Nama Penulis</w:t></w:r></w:p>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi abstrak.</w:t></w:r></w:p>'
        # sectPr per-figure menempel di paragraf caption berkonten —
        # pola hapus paragraf sect-break hampa v0.4.10 tidak menyapunya
        '<w:p><w:pPr><w:jc w:val="center"/><w:sectPr>'
        '<w:type w:val="nextPage"/><w:cols w:space="720"/></w:sectPr></w:pPr>'
        '<w:r><w:t>Gambar 1. Arsitektur</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>II. Metode</w:t></w:r></w:p>'
        + LO_SECTPR_TAIL + '</w:body></w:document>'
    )
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')

    sects = re.findall(r'<w:sectPr>(?:(?!</w:sectPr>).)*</w:sectPr>',
                       out, re.S)
    assert len(sects) == 3          # head_sect + sisa figure + penutup body
    head_s, fig_s, body_s = sects
    # head_sect: area judul/penulis tetap 1 kolom
    assert '<w:cols w:space="720"/>' in head_s
    assert '<w:cols w:num="2"' not in head_s
    # sisa sectPr figure: continuous + 2 kolom, urutan type < cols
    assert '<w:type w:val="continuous"/>' in fig_s
    assert '<w:cols w:num="2" w:space="240"/>' in fig_s
    assert fig_s.index('<w:type') < fig_s.index('<w:cols')
    # penutup body: urutan skema CT_SectPr penuh
    assert body_s.index('<w:type w:val="continuous"/>') < body_s.index('<w:pgSz')
    assert (body_s.index('<w:pgNumType') <
            body_s.index('<w:cols w:num="2" w:space="240"/>') <
            body_s.index('<w:formProt'))
    assert 'w:val="nextPage"' not in out
    assert 't2dcols_' not in out    # bookmark marker dibersihkan


# ---------- 2. indent style Abstract saat 2 kolom ----------

def test_indent_abstract_direset_saat_2kolom(tmp_path):
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, DOC_2COL_HEAD + DOC_TAIL, ABS_STYLES), dst)
    st = zipfile.ZipFile(dst).read('word/styles.xml').decode('utf-8')
    abs_blk = re.search(r'<w:style[^>]*w:styleId="Abstract".*?</w:style>',
                        st, re.S).group(0)
    assert 'w:start="1701"' not in abs_blk
    assert 'w:end="1701"' not in abs_blk
    assert '<w:spacing w:after="200"/>' in abs_blk   # props lain utuh
    other_blk = re.search(r'<w:style[^>]*w:styleId="Other".*?</w:style>',
                          st, re.S).group(0)
    assert 'w:start="567"' in other_blk              # style lain tak tersentuh


def test_indent_abstract_utuh_tanpa_2kolom(tmp_path):
    plain = DOC_2COL_HEAD.replace(
        '<w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>', ''
    ).replace('<w:bookmarkEnd w:id="1"/>', '')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, plain + DOC_TAIL, ABS_STYLES), dst)
    st = zipfile.ZipFile(dst).read('word/styles.xml').decode('utf-8')
    abs_blk = re.search(r'<w:style[^>]*w:styleId="Abstract".*?</w:style>',
                        st, re.S).group(0)
    assert 'w:start="1701"' in abs_blk               # dokumen 1 kolom: utuh


# ---------- 3. t2ddoccols di luar <office:text> ----------

def test_doccols_di_luar_office_text_dipindah(tmp_path):
    r"""Marker t2ddoccols dipancarkan di \begin{document} — tex4ht menutup
    elemen sebelum <office:text> dibuka sehingga komentar jatuh ANTARA
    office:automatic-styles dan office:body. fix_odt memindahkannya ke
    awal teks; bookmark t2ddoccols tetap lahir di paragraf pertama."""
    content = (
        f'<office:document-content xmlns:office="{ODT_NS["office"]}" '
        f'xmlns:text="{ODT_NS["text"]}" xmlns:style="{STYLE_NS}">'
        '<office:automatic-styles/>'
        '<!--t2ddoccols:2,w=252.0pt,sep=12.0pt-->'
        '<office:body><office:text>'
        '<text:p>Isi jurnal tanpa \\maketitle.</text:p>'
        '</office:text></office:body></office:document-content>'
    )
    dst = str(tmp_path / 'out.odt')
    pkg.fix_odt.run(_odt(tmp_path, content), dst)
    out = _read_odt(dst)
    assert 't2ddoccols:2' not in out                 # komentar marker habis
    assert 'text:name="t2ddoccols_2_240"' in out     # bookmark ditanam


# ---------- 4. grid tabel persamaan ke lebar satu kolom ----------

def test_grid_persamaan_diskalakan_ke_lebar_kolom(tmp_path):
    r"""Kolom 2 kolom = (12240-900-900-240)/2 = 5100 dxa; grid persamaan
    1088|6894|1088 (total 9070) wajib digulirkan proporsional ke 5100."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract.</w:t></w:r></w:p>'
        + EQ_2COL + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    gm = re.search(r'<w:tblGrid>\s*(.*?)\s*</w:tblGrid>', doc, re.S)
    ws = [int(x) for x in re.findall(r'<w:gridCol\b[^>]*\bw:w="(\d+)"',
                                     gm.group(1))]
    assert len(ws) == 3
    assert sum(ws) == 5100                            # tepat lebar kolom
    assert abs(ws[1] - 6894 * 5100 / 9070) <= 2       # proporsional
    assert '(3.1)' in doc and 'a+b=c' in doc          # isi selamat
    assert '<w:tcW w:w="3800" w:type="pct"/>' in doc  # sel persen utuh


# ---------- 5. fldChar end BIBLIOGRAPHY dicari berseimbang ----------

def test_field_bibliography_end_berseimbang(tmp_path):
    r"""Field lain (PAGE) di dalam hasil BIBLIOGRAPHY tidak boleh ikut
    dijadikan yatim: hanya run end penutup field LUAR yang dibuang."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract.</w:t></w:r></w:p>'
        '<w:p>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>[1] Ref satu, 2025.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>7</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:t>[2] Ref dua, 2026.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p>' + DOC_TAIL
    )
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'BIBLIOGRAPHY' not in out                  # wrapper luar lepas
    assert out.count('w:fldCharType="begin"') == 1    # field PAGE utuh
    assert out.count('w:fldCharType="end"') == 1
    assert ' PAGE ' in out
    assert '[1] Ref satu, 2025.' in out               # isi pustaka selamat
    assert '[2] Ref dua, 2026.' in out
