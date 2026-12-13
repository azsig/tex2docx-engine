r"""Unit test perbaikan v0.4.7 — stdlib murni, tanpa engine.

Empat laporan lanjutan dari Naskah_LaTeX.docx v0.4.6 + permintaan font
murni dari LaTeX:
1. drawing_above lama memakai prev_nonempty: MELOMPATI paragraf gambar
   murni (teksnya kosong) dan bisa mendarat di logo halaman judul
   (byline teks bukan tembok) — halaman judul terpotong setelah SKRIPSI;
2. fo:font-size junk ooffice.4ht (17.3pt) diaktifkan v0.4.6 -> bab
   17.5pt; solusi umum: probe NFSS \f@size/\f@series/\f@shape dari
   \@makechapterhead & \@startsection (t2dcfg) + fallback fix_odt;
3+4. persamaan 2 kolom 50/50 dan persamaan dalam \item bukan tabel ->
     semua dinormalisasi jadi tabel 3 kolom di polish;
5. 900+ <text:span> TFM (bold/italic/ukuran LaTeX) diabaikan LibreOffice
   karena style-nya tak pernah didefinisikan ooffice.4ht.
"""
import re
import zipfile
from xml.etree import ElementTree as ET

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v046 import (EMU_CM, FO_NS, ODT_NS, STYLE_NS, _docx_drawing,
                              _odt, _read_odt)

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


# ---------- 1. drawing_above versi baru ----------

def _fake_segs(raws, texts):
    segs = []
    for raw in raws:
        segs.append(['text', ''])
        segs.append(['para', raw])
    idxs = [i for i, (k, _) in enumerate(segs) if k == 'para']
    return segs, idxs, {i: texts[i // 2] for i in idxs}


def test_drawing_above_gambar_murni_langsung_di_atas_caption():
    r"""Kasus inti Gambar 4.4: paragraf gambar tak ber-TEKS — prev_nonempty
    lama melompatinya sehingga break tak pernah naik ke gambar."""
    segs, idxs, texts = _fake_segs(
        ['<w:p><w:drawing><wp:x/></w:p>',
         '<w:p><w:t>Gambar 4.4 Kurva</w:t></w:p>'],
        ['', 'gambar44kurva'])
    assert pkg.graft._drawing_above(1, segs, idxs, texts) == 0


def test_drawing_above_byline_jadi_tembok_cover():
    r"""Halaman judul: break PERNYATAAN tak boleh naik ke logo cover —
    paragraf teks byline di antara menghentikan pencarian."""
    segs, idxs, texts = _fake_segs(
        ['<w:p><w:drawing><wp:x/></w:p>',      # logo cover
         '<w:p><w:t>diajukan oleh YASIR ABDULAZIZ</w:t></w:p>',
         '<w:p/>', '<w:p/>', '<w:p/>',
         '<w:p><w:t>PERNYATAAN BEBAS PLAGIASI</w:t></w:p>'],
        ['', 'diajukanolehyasirabdulaziz', '', '', '', 'pernyataanbebasplagiasi'])
    assert pkg.graft._drawing_above(5, segs, idxs, texts) is None


def test_drawing_above_paragraf_kosong_dilompati_dan_teks_panjang_menolak():
    segs, idxs, texts = _fake_segs(
        ['<w:p><w:drawing><wp:x/></w:p>', '<w:p/>', '<w:p/>',
         '<w:p><w:t>Gambar 5.1</w:t></w:p>'],
        ['', '', '', 'gambar51'])
    assert pkg.graft._drawing_above(3, segs, idxs, texts) == 0
    # gambar bawa teks panjang -> bukan paragraf gambar murni, tolak
    segs2, idxs2, texts2 = _fake_segs(
        ['<w:p><w:drawing><wp:x/></w:p>', '<w:p><w:t>teks</w:t></w:p>'],
        ['x' * 50, 'tekssetelah'])
    assert pkg.graft._drawing_above(1, segs2, idxs2, texts2) is None


# ---------- 2. fallback font heading + span TFM ----------

def test_tfm_span_styles_dibuatkan(tmp_path):
    r"""900+ span TFM ooffice.4ht (bold/italic/ukuran LaTeX) diabaikan
    LibreOffice karena style-nya tak terdefinisi — dibuatkan otomatis."""
    content = (f'<office:document-content xmlns:office="{ODT_NS["office"]}" '
               f'xmlns:text="{ODT_NS["text"]}" xmlns:style="{STYLE_NS}">'
               '<office:body><office:text>'
               '<text:p><text:span text:style-name="ptmb8t-x-x-144">'
               'JUDUL SKRIPSI</text:span></text:p>'
               '<text:p><text:span text:style-name="ptmbi8t-x-x-144">'
               'DYNAMIC CHANNEL ATTENTION</text:span></text:p>'
               '<text:p><text:span text:style-name="ptmr8t-x-x-80">'
               'catatan kecil</text:span></text:p>'
               '<text:p><text:span text:style-name="BukanTFM">x</text:span>'
               '</text:p>'
               '</office:text></office:body></office:document-content>')
    dst = str(tmp_path / 'out.odt')
    pkg.fix_odt.run(_odt(tmp_path, content), dst)
    root = ET.fromstring(_read_odt(dst))
    made = {st.get(f'{{{STYLE_NS}}}name'): st
            for st in root.iter(f'{{{STYLE_NS}}}style')}
    b = made.get('ptmb8t-x-x-144')
    assert b is not None
    tp = b.find(f'{{{STYLE_NS}}}text-properties')
    assert tp.get(f'{{{FO_NS}}}font-weight') == 'bold'
    assert tp.get(f'{{{FO_NS}}}font-size') == '14.4pt'
    bi = made['ptmbi8t-x-x-144'].find(f'{{{STYLE_NS}}}text-properties')
    assert bi.get(f'{{{FO_NS}}}font-weight') == 'bold'
    assert bi.get(f'{{{FO_NS}}}font-style') == 'italic'
    sm = made['ptmr8t-x-x-80'].find(f'{{{STYLE_NS}}}text-properties')
    assert sm.get(f'{{{FO_NS}}}font-size') == '8pt'
    assert 'BukanTFM' not in made           # nama non-TFM dibiarkan


def test_tfm_ec_dan_cm_size():
    for nm, sz in (('ecrm1200', '12pt'), ('ecti1000', '10pt'),
                   ('cmbx12', '12pt'), ('lmr12', '12pt')):
        m = pkg.fix_odt.RE_TFM_SPAN.match(nm)
        assert m, nm
        fam, variant, d1, d2 = m.groups()
        assert (d2 or d1) is not None
        val = int(d2) / 10 if d2 else (
            int(d1) / 100 if int(d1) >= 100 else float(d1))
        assert f'{val:g}pt' == sz, nm


# ---------- 3+4. normalisasi persamaan 3 kolom di polish ----------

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
    '</w:tr></w:tbl>')


def test_persamaan_2kolom_jadi_3kolom(tmp_path):
    xml = (f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
           f'xmlns:wp="x" xmlns:m="{M_NS}"><w:body>'
           f'<w:p><w:r><w:t>tanda satu-satunya paragraf biasa.</w:t></w:r></w:p>'
           + EQ_2COL + '</w:body></w:document>')
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src), dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:gridCol w:w="1088"/><w:gridCol w:w="6894"/>' in doc
    assert '<w:jc w:val="end"/>' in doc          # sel nomor rata kanan
    assert '(3.1)' in doc and 'a+b=c' in doc     # isi selamat
    assert doc.count('<w:tbl>') == 1


def test_persamaan_ratakan_list_dirangkum_tabel(tmp_path):
    xml = (f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
           f'xmlns:m="{M_NS}"><w:body>'
           # hasil ratakan fix_odt yang diekspor LibreOffice
           '<w:p><w:pPr><w:spacing w:before="100"/></w:pPr>'
           f'<m:oMath xmlns:m="{M_NS}"><m:r><m:t>x=y</m:t></m:r></m:oMath>'
           '<w:r><w:tab/></w:r><w:r><w:t>(3.45)</w:t></w:r></w:p>'
           # matematika INLINE ber-teks sesudahnya: TIDAK boleh dirangkum
           '<w:p><w:r><m:oMath xmlns:m="' + M_NS + '"><m:r><m:t>k</m:t></m:r>'
           '</m:oMath></w:r><w:r><w:t> adalah konstanta dan sebagainya.</w:t>'
           '</w:r></w:p>'
           '</w:body></w:document>')
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src), dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:gridCol w:w="6894"/>' in doc      # persamaan display dirangkum
    assert '(3.45)' in doc
    # paragraf inline tetap paragraf — ekornya bukan tab+nomor persamaan
    assert doc.count('<w:tbl>') == 1
    assert 'adalah konstanta' in doc


# ---------- typography: OMML bukan prosa ----------

def test_paragraf_omml_tak_ditata(tmp_path):
    long_math = 'satu dua tiga empat lima enam tujuh delapan sembilan sepuluh'
    para = (f'<w:p><w:r><m:oMath xmlns:m="{M_NS}"><m:r>'
            f'<m:t>{long_math}</m:t></m:r></m:oMath></w:r></w:p>')
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml',
                   f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
                   f'xmlns:m="{M_NS}"><w:body>'
                   '<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>'
                   + para + '</w:body></w:document>')
    dst = str(tmp_path / 'out.docx')
    pkg.typography.run(str(src), dst, str(tmp_path), 'x')
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)',
                       zipfile.ZipFile(dst).read('word/document.xml')
                       .decode('utf-8'), re.S)
    eqp = next(p for p in paras if 'oMath' in p)
    assert 'w:line="360"' not in eqp and 'w:firstLine' not in eqp


# ---------- polish: drawing besar tetap clamp 14.3cm (regresi) ----------

def test_drawing_besar_non_logo_tetap_clamp(tmp_path):
    cx, cy = int(30 * EMU_CM), int(22.5 * EMU_CM)
    src = _docx_drawing(tmp_path, 'alat_annotated.jpg', cx, cy)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(src, dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert f'cx="{int(14.3 * EMU_CM)}"' in doc


def test_drawing_095_textwidth_tak_terpotong(tmp_path):
    cx, cy = int(13.6 * EMU_CM), int(8 * EMU_CM)      # 0.95\textwidth
    src = _docx_drawing(tmp_path, 'g.png', cx, cy)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(src, dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert f'cx="{cx}"' in doc


# ---------- v0.4.8: tab + nomor dalam SATU w:r ----------

def test_persamaan_list_tab_dan_nomor_satu_run(tmp_path):
    xml = (f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
           f'xmlns:m="{M_NS}"><w:body>'
           '<w:p><w:pPr><w:spacing w:before="100"/></w:pPr>'
           f'<m:oMath xmlns:m="{M_NS}"><m:r><m:t>x=y</m:t></m:r></m:oMath>'
           '<w:r><w:rPr></w:rPr><w:tab/><w:t>(3.45)</w:t></w:r></w:p>'
           '</w:body></w:document>')
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src), dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:gridCol w:w="6894"/>' in doc
    assert '(3.45)' in doc and '<w:tab/>' not in doc
    assert doc.count('<w:tbl>') == 1


# ---------- v0.4.8: marker t2dimg ber-spasi + kutip tunggal ----------

def test_t2dimg_komentar_berspasi_dan_kutip_tunggal():
    cm = ('<!--   t2dimg:hasw=1,w=156.49014pt,hash=0,h=0.0pt,scale=1   -->'
          "<draw:frame svg:width='414pt' svg:height='430pt'>")
    out, n = pkg.fix_odt._apply_latex_image_sizes(cm)
    assert n == 1
    assert 'svg:width="156.49pt"' in out
    assert f'svg:height="{156.49014 * 430 / 414:.2f}pt"' in out


# ---------- v0.4.8: t2dcfg tanpa nama makro bertanda minus ----------

def test_t2dcfg_nama_makro_huruf_saja_dan_fallback_chapter():
    from pathlib import Path
    cfg = (Path(pkg.__file__).parent / 't2dcfg.cfg').read_text('utf-8')
    code = '\n'.join(l for l in cfg.splitlines() if not l.lstrip().startswith('%'))
    assert '\\td-' not in code
    assert '\\def\\tdb{b}' in code and '\\ifx#3\\tdb ' in code
    i = code.index('\\def\\tdfsize{}%')
    tail = code[i:]
    assert tail.index('\\ifx\\tdfsize\\empty\n') < tail.index('Heading-1')
    assert tail.count('tdprobechap') >= 2


# ---------- v0.4.9: elsarticle, IEEEtran 2-kolom, EC-TFM hyphen, article body ----------

def test_tfm_ec_bertanda_minus_dibuatkan(tmp_path):
    r"""elsarticle memakai font EC ber-tanda minus: ecrm-1728, ecbx-1200,
    ecti-1000 — harus terdeteksi dan dibuatkan style text-properties."""
    content = (f'<office:document-content xmlns:office="{ODT_NS["office"]}" '
               f'xmlns:text="{ODT_NS["text"]}" xmlns:style="{STYLE_NS}">'
               '<office:body><office:text>'
               '<text:p><text:span text:style-name="ecrm-1728">Title</text:span></text:p>'
               '<text:p><text:span text:style-name="ecbx-1200">Bold</text:span></text:p>'
               '<text:p><text:span text:style-name="ecti-1000">Italic</text:span></text:p>'
               '</office:text></office:body></office:document-content>')
    dst = str(tmp_path / 'out.odt')
    pkg.fix_odt.run(_odt(tmp_path, content), dst)
    root = ET.fromstring(_read_odt(dst))
    made = {st.get(f'{{{STYLE_NS}}}name'): st.find(f'{{{STYLE_NS}}}text-properties')
            for st in root.iter(f'{{{STYLE_NS}}}style')}
    assert made['ecrm-1728'].get(f'{{{FO_NS}}}font-size') == '17.28pt'
    assert made['ecbx-1200'].get(f'{{{FO_NS}}}font-weight') == 'bold'
    assert made['ecbx-1200'].get(f'{{{FO_NS}}}font-size') == '12pt'
    assert made['ecti-1000'].get(f'{{{FO_NS}}}font-style') == 'italic'
    assert made['ecti-1000'].get(f'{{{FO_NS}}}font-size') == '10pt'


def test_t2dcfg_elsarticle_dan_twocolumn():
    from pathlib import Path
    cfg = (Path(pkg.__file__).parent / 't2dcfg.cfg').read_text('utf-8')
    assert '\\ifx\\elsauthors\\undefined\\else' in cfg
    assert '\\def\\endfrontmatter{\\let\\hrule\\relax\\pprintMaketitle}' in cfg
    assert '\\newif\\iftdtwocol' in cfg
    assert '\\if@twocolumn' in cfg
    assert '\\tdmark{cols:2,w=\\the\\tdcolw,sep=\\the\\tdcolsep}' in cfg
    assert '\\tdmark{doccols:2,w=\\the\\tdcolw,sep=\\the\\tdcolsep}' in cfg


def test_persamaan_3kolom_pakai_persentase_pct(tmp_path):
    xml = (f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
           f'xmlns:wp="x" xmlns:m="{M_NS}"><w:body>'
           + EQ_2COL + '</w:body></w:document>')
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src), dst)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:tcW w:w="600" w:type="pct"/>' in doc
    assert '<w:tcW w:w="3800" w:type="pct"/>' in doc
    assert 'w:type="dxa"/>' not in re.sub(r'<w:tblCellMar>.*?</w:tblCellMar>', '', doc)


def test_twocolumn_fix_odt_bookmark_dan_polish_sectpr(tmp_path):
    r"""Marker <!--t2dcols:2,...--> di ODT diteruskan jadi bookmark oleh
    fix_odt, lalu polish menyisipkan section break 1-kolom sebelum Abstract
    dan memasang <w:cols w:num="2" w:space="240"/> di <w:sectPr> utama."""
    content = (f'<office:document-content xmlns:office="{ODT_NS["office"]}" '
               f'xmlns:text="{ODT_NS["text"]}" xmlns:style="{STYLE_NS}">'
               '<office:body><office:text>'
               '<!--t2ddoccols:2,w=252.0pt,sep=12.0pt-->'
               '<text:p>Judul Jurnal IEEE</text:p>'
               '<text:p>Author Name</text:p>'
               '<!--t2dcols:2,w=252.0pt,sep=12.0pt-->'
               '<text:p>Abstract—Isi abstrak jurnal.</text:p>'
               '</office:text></office:body></office:document-content>')
    dst_odt = str(tmp_path / 'out.odt')
    pkg.fix_odt.run(_odt(tmp_path, content), dst_odt)
    odt_xml = _read_odt(dst_odt)
    assert 'text:name="t2dcols_2_240"' in odt_xml
    assert 'text:name="t2ddoccols_2_240"' in odt_xml

    # Simulasi hasil ekspor LibreOffice ODT -> DOCX dengan bookmark tersebut
    docx_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="0" w:name="t2ddoccols_2_240"/>'
        '<w:bookmarkEnd w:id="0"/><w:r><w:t>Judul Jurnal IEEE</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Author Name</w:t></w:r></w:p>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi abstrak.</w:t></w:r></w:p>'
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1080" w:right="900" w:bottom="1440" w:left="900"/>'
        '<w:cols w:space="720"/></w:sectPr>'
        '</w:body></w:document>'
    )
    src_docx = tmp_path / 'in.docx'
    with zipfile.ZipFile(src_docx, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', docx_xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst_docx = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src_docx), dst_docx)
    out = zipfile.ZipFile(dst_docx).read('word/document.xml').decode('utf-8')
    assert 't2dcols_2_240' not in out
    assert 't2ddoccols_2_240' not in out
    body_s = out[out.rindex('<w:sectPr>'):]
    assert '<w:type w:val="continuous"/>' in body_s
    assert '<w:cols w:num="2" w:space="240"/>' in body_s
    # urutan skema CT_SectPr: type sebelum pgSz, cols sesudah pgMar
    assert body_s.index('<w:type') < body_s.index('<w:pgSz')
    assert body_s.index('<w:pgMar') < body_s.index('<w:cols w:num="2"')
    # section break 1-kolom MENEMPEL di pPr paragraf Author (v0.5.0: bukan
    # paragraf kosong terpisah) — tetap sebelum Abstract
    assert (out.index('<w:p><w:pPr><w:sectPr>') < out.index('Author Name')
            < out.index('Abstract'))


def test_twocolumn_hapus_sectpr_figure_dan_field_bibliography(tmp_path):
    r"""Section break bawaan LibreOffice dari <text:section> figure/table
    (<w:p><w:pPr><w:sectPr><w:footnotePr>...) serta field wrapper BIBLIOGRAPHY
    wajib dibersihkan agar seluruh isi jurnal + References mengalir 2 kolom."""
    docx_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="0" w:name="t2ddoccols_2_240"/>'
        '<w:bookmarkEnd w:id="0"/><w:r><w:t>Judul Jurnal IEEE</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Author Name</w:t></w:r></w:p>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi abstrak.</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Fig. 1. Architecture</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr>'
        '<w:type w:val="nextPage"/><w:cols w:space="720"/></w:sectPr></w:pPr></w:p>'
        '<w:p><w:r><w:t>II. Methodology</w:t></w:r></w:p>'
        '<w:p>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>[1] Author, Paper Title, 2025.</w:t></w:r>'
        '</w:p>'
        '<w:p><w:r><w:t>[2] Second Reference, 2026.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1080" w:right="900" w:bottom="1440" w:left="900"/>'
        '<w:cols w:space="720"/></w:sectPr>'
        '</w:body></w:document>'
    )
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', docx_xml)
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships/>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(str(src), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    # Hanya tinggal 2 <w:sectPr>: 1 untuk header 1-kolom setelah Author, 1 di akhir <w:body>
    assert out.count('<w:sectPr>') == 2
    assert 'w:val="nextPage"' not in out
    assert 'BIBLIOGRAPHY' not in out
    assert '[1] Author, Paper Title, 2025.' in out
    assert '[2] Second Reference, 2026.' in out


def test_typography_jurnal_tanpa_bab_i_menata_isi(tmp_path):
    r"""Jurnal class article/elsarticle/IEEEtran tanpa 'BAB I' (mulai dari
    Heading2 \section): paragraf badan harus ditata sebagai isi BAB (indent +
    1.5 spasi + justify), bukan front matter surat."""
    xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:r><w:t>Paper Title</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Abstract</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>This is a long abstract paragraph exceeding sixty '
        'characters so that it is formatted as prose instead of letter.</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
        '<w:r><w:t>1. Introduction</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>This is a long introduction paragraph exceeding sixty '
        'characters that must receive body indentation and justify.</w:t></w:r></w:p>'
        '</w:body></w:document>'
    )
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
    dst = str(tmp_path / 'out.docx')
    pkg.typography.run(str(src), dst, str(tmp_path), 'main')
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', doc, re.S)
    abs_p = next(p for p in paras if 'long abstract paragraph' in p)
    intro_p = next(p for p in paras if 'long introduction paragraph' in p)
    assert 'w:firstLine="720"' in abs_p and 'w:line="360"' in abs_p
    assert 'w:firstLine="720"' in intro_p and '<w:jc w:val="both"/>' in intro_p


def test_graft_twocolumn_tidak_tanam_pagebreak_dan_tidak_salah_center(tmp_path, monkeypatch):
    r"""Pada DOCX 2 kolom (<w:cols w:num="2"), graft tidak boleh menanam
    <w:pageBreakBefore/> di area 2 kolom dan tidak boleh mem-center baris
    kolom kiri yang y-nya sejajar dengan kolom kanan."""
    docx_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:r><w:t>IEEE Journal Paper Title</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:sectPr><w:cols w:space="720"/></w:sectPr></w:pPr></w:p>'
        '<w:p><w:r><w:t>Optical shadow asymmetry illuminances left column text</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Second page paragraph inside two column body</w:t></w:r></w:p>'
        '<w:sectPr><w:type w:val="continuous"/><w:cols w:num="2" w:space="240"/></w:sectPr>'
        '</w:body></w:document>'
    )
    src = tmp_path / 'in.docx'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', docx_xml)
    dst = str(tmp_path / 'out.docx')

    class _Res:
        def __init__(self, stdout):
            self.stdout = stdout
            self.returncode = 0

    def fake_run(cmd, **kw):
        if '-layout' in cmd:
            return _Res(
                'IEEE Journal Paper Title\n'
                'Optical shadow asymmetry illuminances left column text\n'
                '\f'
                'Second page paragraph inside two column body\n'
            )
        if '-bbox' in cmd:
            return _Res(
                '<doc>'
                '<page width="612" height="792">'
                '<word xMin="180" yMin="50" xMax="432" yMax="64">IEEE Journal Paper Title</word>'
                '<word xMin="50" yMin="120" xMax="280" yMax="132">Optical shadow asymmetry illuminances left column text</word>'
                '<word xMin="330" yMin="120" xMax="560" yMax="132">Right column text aligned</word>'
                '</page>'
                '<page width="612" height="792">'
                '<word xMin="50" yMin="80" xMax="280" yMax="92">Second page paragraph inside two column body</word>'
                '</page>'
                '</doc>'
            )
        raise FileNotFoundError('pdftohtml not needed')

    monkeypatch.setattr(pkg.graft.subprocess, 'run', fake_run)
    pkg.graft.run(str(tmp_path / 'dummy.pdf'), str(src), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:pageBreakBefore/>' not in out
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', out, re.S)
    left_p = next(p for p in paras if 'Optical shadow asymmetry' in p)
    assert 'w:val="center"' not in left_p
