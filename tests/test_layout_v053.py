r"""Unit test v0.5.3 — empat temuan uji container IEEE (semua universal):

1. Abstract kurus ~3cm & melar menyebrang kolom kanan: direct formatting
   paragraf (<w:ind w:start="1701" w:end="1701"/>) MENANG atas style —
   v0.4.11 hanya mereset styles.xml; kini paragraf abstract/keywords di
   document.xml ikut direset.
2. Halaman miring ke kanan (left 1445 vs right 520 dxa): proleh
   \oddsidemargin di jalur make4ht bisa bernilai 0 (latex.4ht meresetnya
   sebelum nilai kelas) — fallback SIMETRIS saat odm~0 & rm < 0.6*lm
   (layout TeX yang benar selalu menaruh textwidth di tengah kertas).
3. Body text melar 12pt padahal kelas 10pt: docDefaults + style Normal
   default LO tak pernah diset dari \normalsize — kini probe fontsize=
   \f@size ditanam ke keduanya (references 8pt tak lagi tampak jomplang).
4. Entri pustaka [1] menjorok ganda (start style 567 + firstLine paragraf
   200 terjumlahkan) — typography mengecualikan paragraf ber-style *bib*
   dari penambahan w:firstLine (hanging indent utuh).
"""
import re
import zipfile

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v0411 import DOC_2COL_HEAD, DOC_TAIL, W_NS, _docx
from test_layout_v047 import W_NS as _W47  # noqa: F401 (konsistensi import)

STYLES = (
    '<?xml version="1.0"?><w:styles '
    f'xmlns:w="{W_NS}">'
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
    '<w:sz w:val="24"/><w:szCs w:val="24"/>'
    '</w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:styleId="Normal">'
    '<w:name w:val="Normal"/>'
    '<w:rPr><w:rFonts w:ascii="Times New Roman"/>'
    '<w:lang w:val="en-US"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Abstract">'
    '<w:name w:val="Abstract"/>'
    '<w:pPr><w:ind w:start="1701" w:end="1701"/></w:pPr>'
    '<w:rPr><w:sz w:val="18"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="Heading1">'
    '<w:name w:val="heading 1"/>'
    '<w:rPr><w:sz w:val="28"/></w:rPr></w:style>'
    '</w:styles>'
)

ABS_PARA = ('<w:p><w:pPr><w:pStyle w:val="Abstract"/>'
            '<w:ind w:start="1701" w:end="1701" w:hanging="0"/></w:pPr>'
            '<w:r><w:t>Abstract—Isi abstrak jurnal dua kolom.</w:t></w:r></w:p>')
KW_PARA = ('<w:p><w:pPr><w:pStyle w:val="IEEEkeywords"/>'
           '<w:ind w:start="1701" w:end="1701"/></w:pPr>'
           '<w:r><w:t>Index Terms—Kata kunci jurnal.</w:t></w:r></w:p>')
BODY_PARA = ('<w:p><w:r><w:t>Paragraf badan biasa tanpa indent direct '
             'apa pun di dalamnya.</w:t></w:r></w:p>')


def _run_polish(tmp_path, body, styles, probe):
    dst = str(tmp_path / 'out.docx')
    pkg.polish.run(_docx(tmp_path, body, styles), dst, probe=probe)
    return (zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8'),
            zipfile.ZipFile(dst).read('word/styles.xml').decode('utf-8'))


# ---------- 1. direct indent paragraf abstract/keywords ----------

def test_direct_indent_paragraf_abstract_direset(tmp_path):
    doc, styles = _run_polish(
        tmp_path, DOC_2COL_HEAD + ABS_PARA + KW_PARA + BODY_PARA + DOC_TAIL,
        STYLES, {'fontsize': '10pt'})
    abs_p = re.search(r'<w:p\b[^>]*>(?:(?!</w:p>).)*jurnal dua kolom(?:(?!</w:p>).)*'
                      '</w:p>', doc, re.S).group(0)
    ind = re.search(r'<w:ind\b[^>]*/>', abs_p)
    assert 'w:start="1701"' not in ind.group(0)
    assert 'w:end="1701"' not in ind.group(0)
    assert 'w:hanging="0"' in ind.group(0)     # properti lain utuh
    kw_p = re.search(r'<w:p\b[^>]*>(?:(?!</w:p>).)*Kata kunci jurnal(?:(?!</w:p>).)*'
                     '</w:p>', doc, re.S).group(0)
    assert 'w:start="1701"' not in kw_p
    # STYLE juga ikut direset (perilaku v0.4.11) — direct paragraf baru (v0.5.3)
    assert '<w:ind/>' in re.search(r'<w:style[^>]*w:styleId="Abstract".*?</w:style>',
                                   styles, re.S).group(0)


# ---------- 2. fallback margin simetris ----------

PROBE_LOP = {'paperwidth': '614.295pt', 'paperheight': '792pt',
             'textwidth': '516pt', 'textheight': '650pt',
             'oddsidemargin': '0pt', 'topmargin': '22.5pt',
             'headheight': '12pt', 'headsep': '15pt', 'columnsep': '12pt'}

PROBE_OK = dict(PROBE_LOP, oddsidemargin='-23.13pt')


def _margins(doc):
    return set(re.findall(r'w:left="(\d+)"', doc)), \
        set(re.findall(r'w:right="(\d+)"', doc))


def test_margin_simetris_fallback_saat_odm_nol(tmp_path):
    doc, _ = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES, PROBE_LOP)
    lefts, rights = _margins(doc)
    # 614.295pt kertas, 516pt teks -> simetris (614.295-516)/2 = 49.1475pt
    # -> 983 dxa; bukan lagi 1445 vs 520 (miring)
    assert lefts == {'983'} and rights == {'983'}


def test_margin_proleh_sah_tak_disentuh(tmp_path):
    doc, _ = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES, PROBE_OK)
    lefts, rights = _margins(doc)
    assert lefts == {'983'} and rights == {'983'}   # IEEEtran odm -23.13pt


def test_margin_asimetris_legitim_tetap(tmp_path):
    r"""Layout asimetris sah (rm > 0.6*lm) — fallback TIDAK menyala."""
    probe = dict(PROBE_LOP, paperwidth='612pt', textwidth='345pt')
    doc, _ = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES, probe)
    lefts, rights = _margins(doc)
    assert lefts == {'1445'} and rights == {'3895'}   # 72.27pt / 194.73pt


# ---------- 3. fontsize probe -> docDefaults + Normal ----------

def test_fontsize_body_dari_probe(tmp_path):
    doc, styles = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES,
        dict(PROBE_OK, fontsize='10pt'))
    dd = re.search(r'<w:rPrDefault>.*?</w:rPrDefault>', styles, re.S).group(0)
    assert '<w:sz w:val="20"/>' in dd and '<w:szCs w:val="20"/>' in dd
    normal = re.search(r'<w:style[^>]*w:styleId="Normal".*?</w:style>',
                       styles, re.S).group(0)
    assert '<w:sz w:val="20"/>' in normal
    assert '<w:lang w:val="en-US"/>' in normal   # props lain utuh
    # Heading ber-sz eksplisit tak tersentuh
    h1 = re.search(r'<w:style[^>]*w:styleId="Heading1".*?</w:style>',
                   styles, re.S).group(0)
    assert '<w:sz w:val="28"/>' in h1


def test_fontsize_12pt_skripsi_nominal(tmp_path):
    doc, styles = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES,
        dict(PROBE_OK, fontsize='12pt'))
    dd = re.search(r'<w:rPrDefault>.*?</w:rPrDefault>', styles, re.S).group(0)
    assert '<w:sz w:val="24"/>' in dd            # 12pt -> 24, tetap


def test_fontsize_absen_fallback(tmp_path):
    doc, styles = _run_polish(
        tmp_path, DOC_2COL_HEAD + BODY_PARA + DOC_TAIL, STYLES, PROBE_OK)
    dd = re.search(r'<w:rPrDefault>.*?</w:rPrDefault>', styles, re.S).group(0)
    assert '<w:sz w:val="24"/>' in dd            # probe absen: LO apa adanya


# ---------- 4. entri pustaka tanpa firstLine ----------

BIB_PARA = ('<w:p><w:pPr><w:pStyle w:val="Pbibitem"/>'
            '<w:ind w:start="567" w:hanging="567"/></w:pPr>'
            '<w:r><w:t>[1] A. Author, "Judul pustaka yang panjang sekali '
            'hingga melewati enam puluh karakter untuk memicu aturan '
            'badan typography," Jurnal, 2026.</w:t></w:r></w:p>')


def test_bibitem_tanpa_firstline_hanging_utuh(tmp_path):
    long_body = ('Ini paragraf badan yang sangat panjang dan melewati enam '
                 'puluhan karakter sehingga aturan badan typography menyala '
                 'untuknya dan diberi indentasi baris pertama dari probe.')
    body = (
        f'<w:document xmlns:w="{W_NS}"><w:body>'
        '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
        '<w:r><w:t>I. Introduction</w:t></w:r></w:p>'
        f'<w:p><w:r><w:t>{long_body}</w:t></w:r></w:p>'
        + BIB_PARA + '</w:body></w:document>')
    dst = str(tmp_path / 'out.docx')
    pkg.typography.run(_docx(tmp_path, body, STYLES), dst, str(tmp_path),
                       'main', probe={'baselineskip': '12pt',
                                      'parindent': '10pt'})
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    bib_p = re.search(r'<w:p\b[^>]*>(?:(?!</w:p>).)*\[1\] A\. Author(?:(?!</w:p>).)*'
                      '</w:p>', doc, re.S).group(0)
    assert 'w:firstLine' not in bib_p            # tidak dijumlahkan lagi
    assert '<w:ind w:start="567" w:hanging="567"/>' in bib_p  # indent utuh
    assert 'w:line="240"' in bib_p               # spasi baris tetap diterapkan
    assert '<w:jc w:val="both"/>' in bib_p       # justify
    # paragraf badan biasa TETAP mendapat firstLine (regresi)
    body_p = re.search(r'<w:p\b[^>]*>(?:(?!</w:p>).)*sangat panjang(?:(?!</w:p>).)*'
                       '</w:p>', doc, re.S).group(0)
    assert 'w:firstLine="200"' in body_p
