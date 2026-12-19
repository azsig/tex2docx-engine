r"""Unit test perbaikan v0.5.0 — stdlib murni, tanpa engine.

Batch 1 jurnal 2 kolom + TeX Layout Probe — semuanya generik (tanpa nama
kelas), prinsip pembagian peran modul: cfg EKSTRAK, pipeline MEMANFAATKAN,
polish MENGONSUMSI:
1. Nilai marker t2dvs negatif DISENAMKAN ('neg8.0pt') — tex4ht memutilasi
   '-' di dalam komentar (-8.00996pt terekspor 88.00996pt = gap POSITIF
   raksasa di atas Abstract); fix_odt mem-parse neg8.0pt + bentuk lama -8pt.
2. Guard dua-emisi \vspace: hook \a:vspace (\tdvsl) + \vskip kernel \@vspace
   memancarkan marker 2x untuk satu \vspace (fix_odt menjumlahkan glue
   beruntun -> gap 2x) — flag \iftdinvspace menyatukan emisi, glue asli
   tetap diterapkan.
3. Probe layout TeX (<main>.t2dprobe): pgSz/pgMar polish dari register
   LaTeX asli — kiri = 1in + oddsidemargin, atas badan = 1in + topmargin +
   headheight + headsep, kanan/bawah = sisa kertas setelah textwidth/
   textheight — eksak, bukan warisan default ODT/LibreOffice.
4. sectPr 1-kolom penutup section judul MENEMPEL di pPr paragraf penulis
   (OOXML: sectPr paragraf mengakhiri section) — bukan paragraf kosong.
5. Paragraf yatim \thanks (hanya footnoteReference) digabung ke baris
   penulis, anchor disembunyikan <w:vanish/> (urutan CT_RPr sesudah rStyle).
6. fldChar berpasangan (<w:fldChar ...></w:fldChar>) diterima regex
   BIBLIOGRAPHY — LibreOffice menulis keduanya.
7. Struktur t2dcfg: emisi neg, guard, patch abstract generik per-perintah
   (setelah blok elsarticle), probe, small-caps dari shape NFSS.
"""
import re
import zipfile
from pathlib import Path

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v0411 import DOC_2COL_HEAD, DOC_TAIL, EQ_2COL, W_NS, _docx
from test_layout_v046 import ODT_NS, STYLE_NS, _odt, _read_odt

# Register TeX contoh IEEEtran 10pt (letter): lm = 72.27+17.73 = 90pt,
# atas badan = 72.27+22.5+12+15 = 121.77pt, kanan = 612-90-468 = 54pt,
# bawah = 792-121.77-650 = 20.23pt -> dxa: 1800/2435/1080/405.
PROBE = {
    'paperwidth': '612pt', 'paperheight': '792pt',
    'textwidth': '468pt', 'textheight': '650pt',
    'oddsidemargin': '17.73pt', 'topmargin': '22.5pt',
    'headheight': '12pt', 'headsep': '15pt', 'columnsep': '12pt',
    'parindent': '10pt', 'baselineskip': '12pt',
}


# ---------- 1. nilai vs negatif ----------

def test_re_vs_neg_dan_lama():
    f = pkg.fix_odt.RE_VS.search
    v = pkg.fix_odt._vs_value
    assert v(f('t2dvs:neg8.00996pt')) == -8.00996   # bentuk baru (disenamkan)
    assert v(f('t2dvs:-8.00996pt')) == -8.00996     # bentuk lama (ODT lama)
    assert v(f('t2dvs:14.2pt')) == 14.2             # positif tanpa prefix


def test_vs_neg_tak_jadi_gap_positif(tmp_path):
    r"""Nilai negatif yang benar -> bersih < 1pt -> dibuang (bukan diterapkan
    sebagai margin positif); positif tetap diterapkan."""
    def run_marker(marker):
        content = (
            f'<office:document-content xmlns:office="{ODT_NS["office"]}" '
            f'xmlns:text="{ODT_NS["text"]}" xmlns:style="{STYLE_NS}">'
            '<office:body><office:text>'
            '<text:p>Sebelum.</text:p>'
            f'{marker}'
            '<text:p>Sesudah vs.</text:p>'
            '</office:text></office:body></office:document-content>')
        dst = str(tmp_path / 'out.odt')
        pkg.fix_odt.run(_odt(tmp_path, content), dst)
        return _read_odt(dst)

    assert 'fo:margin-top="14.2pt"' in run_marker('<!--t2dvs:14.2pt-->')
    for mk in ('<!--t2dvs:neg8.00996pt-->', '<!--t2dvs:-8.00996pt-->'):
        assert 'fo:margin-top' not in run_marker(mk), mk


# ---------- 2+7. struktur t2dcfg (emisi neg, guard, patch, probe, smallcaps) ----------

def test_t2dcfg_neg_guard_patch_probe_smallcaps():
    cfg = (Path(pkg.__file__).parent / 't2dcfg.cfg').read_text('utf-8')
    # 1a: minus disenamkan — negasi DI LUAR \edef (v0.5.0: assignment tak
    # dieksekusi di dalam \edef, marker negatif korup)
    assert '\\ifdim\\tddimen<\\z@' in cfg and 'neg\\the\\tddimen' in cfg
    assert '\\def\\tdemitvs' in cfg
    assert cfg.count('\\tdemitvs') >= 3   # def + \tdvsl + \tdvskipemit
    i = cfg.index('\\def\\tdemitvs')
    emit = cfg[i:cfg.index('\\def\\tdvsl')]
    assert emit.index('\\tddimen=-\\tddimen') < emit.index('\\edef')
    assert '\\def\\tdvstxt' not in cfg    # emisi lama (korup) tak tersisa
    # 1b: guard dua-emisi \vspace/\vskip, glue asli tetap diterapkan
    assert '\\newif\\iftdinvspace' in cfg
    assert '\\ifvmode\\tdinvspacetrue' in cfg
    i = cfg.index('\\def\\tdvskipemit')
    block = cfg[i:cfg.index('\\def\\tdvskipdispatch')]
    assert '\\iftdinvspace' in block and '\\tdinvspacefalse' in block
    assert '\\tdorigvskip\\the\\tdskip' in block
    # 1c: patch generik per-perintah, SETELAH blok elsarticle (menangkap
    # endabstract hasil override-nya); TANPA \begingroup sendiri (grup env
    # bawaan LaTeX) dan TANPA wrapper penutup; idiom \expandafter yang benar:
    # satu di depan, kedua di dalam name-scan \csname (v0.5.0 menimpa
    # primitif \csname -> "Use of \csname doesn't match its definition")
    assert '\\def\\tdtwocolenv#1{' in cfg
    assert ('\\expandafter\\let\\csname tdorig#1\\expandafter\\endcsname'
            '\\csname #1\\endcsname') in cfg
    assert '\\@twocolumntrue\\csname tdorig#1\\endcsname' in cfg
    envblk = cfg[cfg.index('\\def\\tdtwocolenv'):
                 cfg.index('\\tdtwocolenv{abstract}')]
    assert '\\begingroup' not in envblk and '\\endgroup' not in envblk
    for env in ('abstract', 'keywords', 'keyword', 'IEEEkeywords'):
        assert f'\\tdtwocolenv{{{env}}}%' in cfg
        assert f'\\tdtwocolenv{{{env}}}{{end' not in cfg
    assert cfg.index('\\tdtwocolenv{abstract}') > \
        cfg.index('\\ifx\\elsauthors\\undefined')
    # probe layout: file <jobname>.t2dprobe + register kunci
    assert '\\immediate\\openout\\tdprobeout\\jobname.t2dprobe' in cfg
    assert '\\immediate\\closeout\\tdprobeout' in cfg
    for k in ('paperwidth', 'paperheight', 'textwidth', 'textheight',
              'columnsep', 'columnwidth', 'parindent', 'baselineskip',
              'parskip', 'fontsize', 'oddsidemargin', 'topmargin',
              'headheight', 'headsep', 'footskip'):
        assert f'{k}=' in cfg, k
    # margin & kolom dari hasil PROLEH PREAMBLE — nilai begin-document sudah
    # dipalsukan \onecolumn bawaan IEEEtran.4ht (oddsidemargin=0,
    # columnwidth=\textwidth — v0.5.0: margin DOCX miring)
    assert '\\tdoddmarg=\\oddsidemargin' in cfg
    assert cfg.index('\\tdoddmarg=\\oddsidemargin') < \
        cfg.index('\\immediate\\openout\\tdprobeout')
    assert 'oddsidemargin=\\the\\tdoddmarg' in cfg
    assert 'oddsidemargin=\\the\\oddsidemargin' not in cfg
    assert 'columnsep=\\iftdtwocol \\the\\tdcolsep\\else \\the\\columnsep\\fi' in cfg
    assert 'columnwidth=\\iftdtwocol \\the\\tdcolw\\else \\the\\columnwidth\\fi' in cfg
    # twocolumn dibaca dari \iftdtwocol (diproleh di preamble, bukan
    # \if@twocolumn yang sudah dipalsukan .4ht saat begin-document)
    assert '\\iftdtwocol twocolumn=1\\else twocolumn=0\\fi' in cfg
    # small caps dari shape NFSS (Heading IEEEtran memakai \scshape) —
    # spasi pemisah DI DALAM definisi, \tdfv tepat sebelum /> (tokenizer
    # menelan spasi setelah control word — v0.5.0: styles.xml korup)
    assert '\\def\\tdsc{sc}' in cfg
    assert '\\def\\tdfv{ fo:font-variant="small-caps"}' in cfg
    assert '\\tdfv/>' in cfg
    assert 'properties \\tdfv' not in cfg


# ---------- 3. probe layout TeX ----------

def test_probe_parser_pipeline(tmp_path):
    p = tmp_path / 'main.t2dprobe'
    p.write_text('paperwidth=612pt\n\npaperheight=792pt\n'
                 'baris-tak-valid\n=\n', encoding='utf-8')
    assert pkg.pipeline._load_layout_probe(str(tmp_path), 'main') == {
        'paperwidth': '612pt', 'paperheight': '792pt'}
    assert pkg.pipeline._load_layout_probe(str(tmp_path), 'tidakada') is None


def test_probe_pgmar_pg_eksak(tmp_path):
    r"""pgSz/pgMar dari register LaTeX: kiri=(72.27+17.73)pt=90pt -> 1800 dxa,
    kanan=612-90-468=54pt -> 1080, atas=(72.27+22.5+12+15)pt -> 2435,
    bawah=792-121.77-650=20.23pt -> 405 — head_sect & body satu geometri."""
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, DOC_2COL_HEAD + DOC_TAIL), dst,
                   probe=dict(PROBE))
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert '<w:pgSz w:w="12240" w:h="15840"/>' in out
    assert 'w:left="1800"' in out and 'w:right="1080"' in out
    assert 'w:top="2435"' in out and 'w:bottom="405"' in out
    # warisan ODT tak tersisa di sectPr yang ditulis ulang
    assert out.count('w:left="900"') == 0
    body_s = out[out.rindex('<w:sectPr>'):]
    assert '<w:type w:val="continuous"/>' in body_s
    assert '<w:cols w:num="2" w:space="240"/>' in body_s
    assert body_s.index('<w:type') < body_s.index('<w:pgSz')


def test_probe_colw_grid_persamaan(tmp_path):
    r"""Kolom = (12240-1800-1080-240)/2 = 4560 dxa — grid tabel persamaan
    mengikuti geometri probe, bukan tebakan ODT."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}" '
        f'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        f'<w:body>{DOC_2COL_HEAD[DOC_2COL_HEAD.index("<w:body>") + 7:]}'
        + EQ_2COL + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst, probe=dict(PROBE))
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    gm = re.search(r'<w:tblGrid>\s*(.*?)\s*</w:tblGrid>', doc, re.S)
    ws = [int(x) for x in re.findall(r'<w:gridCol\b[^>]*\bw:w="(\d+)"',
                                     gm.group(1))]
    assert sum(ws) == 4560


def test_probe_margin_negatif_simetris(tmp_path):
    r"""Kasus IEEEtran nyata (hasil container): oddsidemargin -23.13pt di
    paperwidth 614.295pt + textwidth 516pt -> kiri = kanan = 49.14pt = 983
    dxa. v0.5.0 menerima oddsidemargin=0 hasil \onecolumn .4ht -> kiri 1445 /
    kanan 520 (miring)."""
    probe = dict(PROBE, paperwidth='614.295pt', textwidth='516pt',
                 oddsidemargin='-23.13pt', textheight='650pt')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, DOC_2COL_HEAD + DOC_TAIL), dst,
                   probe=probe)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'w:left="983"' in out and 'w:right="983"' in out
    assert out.count('w:left="1445"') == 0


def test_probe_glue_registr_diterima(tmp_path):
    r"""Register TeX bisa berbentuk glue ('650pt plus 2.0pt') — panjang
    natural dipakai, sisanya diabaikan."""
    probe = dict(PROBE, textheight='650pt plus 2.0pt')
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, DOC_2COL_HEAD + DOC_TAIL), dst,
                   probe=probe)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'w:left="1800"' in out       # nilai lain tetap terhitung


def test_probe_kosong_tak_leyak_fallback_ekstraksi(tmp_path):
    r"""Probe tidak lengkap/tak waras -> ekstraksi ODT/LO dipakai apa adanya
    (perilaku v0.4.11) — fallback wajib, dokumen lama tetap jalan."""
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, DOC_2COL_HEAD + DOC_TAIL), dst,
                   probe={'foo': 'bukan-pt', 'paperwidth': '612pt'})
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'w:left="900"' in out          # warisan fixture LO tetap


# ---------- 4+5. head_sect menempel + paragraf thanks yatim ----------

def test_head_sect_di_ppr_penulis_dan_thanks_digabung(tmp_path):
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:r><w:t>Judul Jurnal</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Nama Penulis</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:spacing w:before="720"/></w:pPr>'
        '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
        '<w:footnoteReference w:id="1"/></w:r></w:p>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi.</w:t></w:r></w:p>'
        + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    # paragraf yatim thanks lenyap (spacing before=720 ikut hilang)
    assert '<w:spacing w:before="720"/>' not in out
    assert out.count('<w:footnoteReference') == 1
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', out, re.S)
    author_p = next(p for p in paras if 'Nama Penulis' in p)
    # run thanks pindah ke UJUNG paragraf penulis, anchor vanish sesudah
    # rStyle (urutan CT_RPr), dan sectPr 1-kolom menempel di pPr paragraf itu
    assert '<w:sectPr>' in author_p
    assert '<w:footnoteReference' in author_p
    assert '<w:rPr><w:rStyle w:val="FootnoteReference"/><w:vanish/></w:rPr>' \
        in author_p
    assert author_p.index('Nama Penulis') < author_p.index('<w:footnoteReference')
    assert out.count('<w:sectPr>') == 2
    assert out.index('Nama Penulis') < out.index('Abstract')


def test_head_sect_fallback_paragraf_kosong(tmp_path):
    r"""Bookmark di paragraf PERTAMA (tak ada paragraf sebelumnya) -> fallback
    paragraf kosong pembawa sectPr, persis perilaku lama."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi.</w:t></w:r></w:p>'
        + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert out.index('<w:p><w:pPr><w:sectPr>') < out.index('Abstract')
    assert out.count('<w:sectPr>') == 2


def test_paragraf_biasa_tak_disangka_thanks(tmp_path):
    r"""Paragraf teks biasa sebelum Abstract tidak tersentuh (merge hanya
    untuk paragraf footnoteReference-murni)."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:r><w:t>Nama Penulis</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Afiliasi, email penulis.</w:t></w:r></w:p>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract—Isi.</w:t></w:r></w:p>'
        + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'Afiliasi, email penulis.' in out
    assert '<w:vanish/>' not in out
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', out, re.S)
    aff_p = next(p for p in paras if 'Afiliasi' in p)
    assert '<w:sectPr>' in aff_p          # paragraf terakhir yg memikul break


# ---------- 6. fldChar berpasangan ----------

def test_fldchar_paired_bibliography(tmp_path):
    r"""LibreOffice kadang menulis <w:fldChar w:fldCharType="begin">
    </w:fldChar> (berpasangan, bukan self-closing) — wrapper BIBLIOGRAPHY
    tetap harus lepas dan isi pustaka selamat."""
    doc_xml = (
        f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:bookmarkStart w:id="1" w:name="t2dcols_2_240"/>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t>Abstract.</w:t></w:r></w:p>'
        '<w:p>'
        '<w:r><w:fldChar w:fldCharType="begin"></w:fldChar></w:r>'
        '<w:r><w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"></w:fldChar></w:r>'
        '<w:r><w:t>[1] Ref satu, 2025.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"></w:fldChar></w:r>'
        '</w:p>' + DOC_TAIL)
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, doc_xml), dst)
    out = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    assert 'BIBLIOGRAPHY' not in out
    assert 'fldChar' not in out           # wrapper begin/separate/end lepas
    assert '[1] Ref satu, 2025.' in out   # isi pustaka selamat
