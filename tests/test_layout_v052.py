r"""Unit test v0.5.2 — header/footer dari oracle PDF + alignment per-kolom.

graft.py kini:
1. Memanen running header/footer kelas APA PUN dari baris berulang zona
   atas/bawah PDF (dibaca dari EFEK, bukan nama makro) dan menanamnya sebagai
   word/header*.xml + word/footer*.xml — nomor halaman jadi field PAGE,
   titlePg bila halaman 1 beda, evenAndOddHeaders bila ganjil-genap beda,
   jarak w:header/w:footer dari posisi terukur.
2. Chrome-fix: nomor halaman distrip sebelum normalisasi — baris header yang
   nomornya berubah tiap halaman kini TERDETEKSI berulang dan berhenti bocor
   ke anchor/alignment/vgap sebagai konten.
3. Alignment oracle sadar-kolom di dokumen 2 kolom (dulu dimatikan total):
   heading 'I. INTRODUCTION' di tengah kolom kiri dikenali terhadap pusat
   kolomnya sendiri; area judul penuh = rangkaian kontigu baris menyeberang-
   mid (caption figure*/nomor footer tengah tak lagi menelan seluruh halaman).

Semua fixture = keluaran sintetis pdftotext/-layout, pdftotext/-bbox,
pdftohtml/-xml (pdftohtml dibiarkan gagal — jalur weight oracle punya
fallback sendiri).
"""
import re
import zipfile

import tex2docx_engine as pkg  # via tests/conftest.py

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

DOC_BASE = (
    f'<w:document xmlns:w="{W_NS}"><w:body>'
)
DOC_TAIL_1COL = (
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="720" w:right="900" w:bottom="720" w:left="900" '
    'w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>'
)
DOC_TAIL_2COL = (
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
    '<w:pgMar w:top="720" w:right="900" w:bottom="720" w:left="900" '
    'w:header="720" w:footer="720"/>'
    '<w:type w:val="continuous"/><w:cols w:num="2" w:space="240"/>'
    '</w:sectPr></w:body></w:document>'
)


def _w(x0, y0, x1, y1, t):
    return (f'<word xMin="{x0}" yMin="{y0}" xMax="{x1}" yMax="{y1}">'
            f'{t}</word>')


def _docx(tmp_path, body):
    src = tmp_path / 'in.docx'
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           f'{DOC_BASE}{body}')
    if '</w:body>' not in xml:
        xml += '</w:body>'
    if '</w:document>' not in xml:
        xml += '</w:document>'
    with zipfile.ZipFile(src, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', xml)
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0"?><Types xmlns="http://schemas.'
                   'openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '</Types>')
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0"?><Relationships xmlns="http://'
                   'schemas.openxmlformats.org/package/2006/relationships">'
                   '</Relationships>')
        z.writestr('word/settings.xml',
                   '<?xml version="1.0"?><w:settings '
                   f'xmlns:w="{W_NS}"></w:settings>')
        z.writestr('word/styles.xml', '<?xml version="1.0"?><w:styles/>')
    return str(src)


def _fake_run(layout, bbox):
    class R:
        def __init__(self, stdout):
            self.stdout = stdout
            self.returncode = 0

    def fake_run(cmd, **kw):
        if '-layout' in cmd:
            return R(layout)
        if '-bbox' in cmd:
            return R(bbox)
        raise FileNotFoundError('pdftohtml tidak dipakai di fixture ini')

    return fake_run


def _page(w, words):
    return f'<page width="{w}.0" height="792.0">{"".join(words)}</page>'


# ---------- 1. footer nomor tengah (gaya skripsi) + titlePg ----------

def test_footer_nomor_tengah_titlepg(tmp_path, monkeypatch):
    r"""Skripsi: cover tanpa nomor, halaman 2+ nomor TENGAH di bawah —
    footer1.xml (default, jc center + field PAGE), footer2.xml (first,
    kosong), titlePg di sectPr pembuka, w:footer dari posisi terukur."""
    layout = ''
    for p in range(1, 5):
        lines = [f'BARIS {p} A', f'BARIS {p} B', f'BARIS {p} C']
        if p > 1:
            lines.append(str(p))            # footer nomor tengah
        layout += '\n'.join(lines) + '\n\f'
    pages = ''
    for p in range(1, 5):
        ws = [_w(60, 100, 400, 112, f'BARIS{p}A'),
              _w(60, 120, 400, 132, f'BARIS{p}B'),
              _w(60, 140, 400, 152, f'BARIS{p}C')]
        if p > 1:
            ws.append(_w(224, 758, 236, 770, str(p)))   # tengah kolom
        pages += _page(612, ws)
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, f'<doc>{pages}</doc>'))

    body = ('<w:p><w:r><w:t>HALAMAN COVER SKRIPSI</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>BARIS BADAN HALAMAN 1</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    names = z.namelist()
    assert 'word/footer1.xml' in names and 'word/footer2.xml' in names
    assert 'word/header1.xml' not in names
    f1 = z.read('word/footer1.xml').decode('utf-8')
    assert '<w:jc w:val="center"/>' in f1
    assert 'fldSimple w:instr=" PAGE "' in f1
    assert '<w:p/>' in z.read('word/footer2.xml').decode('utf-8')
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:footerReference w:type="default"' in doc
    assert '<w:footerReference w:type="first"' in doc
    assert '<w:titlePg/>' in doc
    assert 'w:footer="440"' in doc                # 792-770 = 22pt -> 440 dxa
    assert '<w:evenAndOddHeaders' not in \
        z.read('word/settings.xml').decode('utf-8')
    ct = z.read('[Content_Types].xml').decode('utf-8')
    assert '/word/footer1.xml' in ct and '/word/footer2.xml' in ct
    rels = z.read('word/_rels/document.xml.rels').decode('utf-8')
    assert 'Target="footer1.xml"' in rels and 'Target="footer2.xml"' in rels
    from xml.etree import ElementTree as ET
    ET.fromstring(z.read('word/footer1.xml'))     # part XML well-formed
    ET.fromstring(z.read('word/footer2.xml'))
    ET.fromstring(z.read('word/document.xml'))


# ---------- 2. header jurnal (teks kiri + nomor kanan) 2-kolom ----------

def test_header_jurnal_dan_alignment_per_kolom(tmp_path, monkeypatch):
    r"""IEEEtran: running header teks kiri + nomor kanan ditanam dengan tab
    kanan + field PAGE; heading 'I. INTRODUCTION' di TENGAH KOLOM KIRI
    mendapat jc center (dulu alignment oracle dimatikan total di 2 kolom),
    paragraf badan kiri/kanan tidak salah center."""
    layout = ''
    for p in range(1, 4):
        layout += ('JOURNAL NAME NOVEMBER ' + str(p) + '\n'
                   'Badan halaman aliran teks\n\f')
    hdr_words = [_w(60, 40, 140, 50, 'JOURNAL'), _w(150, 40, 200, 50, 'NAME'),
                 _w(250, 40, 360, 50, 'NOVEMBER'), _w(540, 40, 552, 50, '1')]
    left_body = [_w(90, 280, 280, 292, 'Leftbodytextfirst'),
                 _w(90, 300, 280, 312, 'paragraphlongenough'),
                 _w(90, 320, 240, 332, 'withmanywordshere')]
    right_body = [_w(330, 280, 560, 292, 'Rightbodytextparagraph'),
                  _w(330, 300, 560, 312, 'alsolongwithplenty'),
                  _w(330, 320, 500, 332, 'ofwordstofillhere')]
    pages = _page(612, [
        _w(200, 100, 412, 112, 'Paper Title For Testing'),
        *hdr_words,
        _w(120, 250, 132, 262, 'I.'), _w(140, 250, 250, 262, 'INTRODUCTION'),
        *left_body, *right_body,
    ])
    for p in (2, 3):
        pages += _page(612, [
            _w(60, 40, 140, 50, 'JOURNAL'), _w(150, 40, 200, 50, 'NAME'),
            _w(250, 40, 360, 50, 'NOVEMBER'), _w(540, 40, 552, 50, str(p)),
            _w(90, 70, 280, 82, f'Fillerleft{p}'),
            _w(330, 70, 560, 82, f'Fillerright{p}'),
        ])
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, f'<doc>{pages}</doc>'))

    body = (
        '<w:p><w:r><w:t>Paper Title For Testing</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="720" w:right="900" w:bottom="720" w:left="900"/>'
        '<w:cols w:space="720"/></w:sectPr></w:pPr></w:p>'
        '<w:p><w:r><w:t>I. Introduction</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Left body text first paragraph long enough with '
        'many words inside it here.</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>Right body text paragraph also long with plenty of '
        'words to fill the column fully here.</w:t></w:r></w:p>'
        + DOC_TAIL_2COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    names = z.namelist()
    assert 'word/header1.xml' in names
    assert 'word/footer1.xml' not in names
    h1 = z.read('word/header1.xml').decode('utf-8')
    assert 'JOURNAL NAME NOVEMBER' in h1          # nomor halaman dipisah
    assert 'fldSimple w:instr=" PAGE "' in h1     # PAGE field ditanam
    assert '<w:tab w:val="right" w:pos="10440"/>' in h1   # 12240-900-900
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:headerReference w:type="default"' in doc
    assert '<w:titlePg/>' not in doc              # hal. 1 juga ber-header
    from xml.etree import ElementTree as ET
    ET.fromstring(z.read('word/header1.xml'))
    ET.fromstring(z.read('word/document.xml'))
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', doc, re.S)
    head_p = next(p for p in paras if 'I. Introduction' in p)
    assert '<w:jc w:val="center"/>' in head_p     # tengah kolom kiri
    left_p = next(p for p in paras if 'Left body text first' in p)
    assert 'w:val="center"' not in left_p         # badan tak salah center
    right_p = next(p for p in paras if 'Right body text paragraph' in p)
    assert 'w:val="center"' not in right_p


# ---------- 3. titlePg: halaman 1 tanpa header, halaman 2+ ber-header ----------

def test_header_dokumen_2_halaman(tmp_path, monkeypatch):
    r"""Paper pendek 2 halaman dengan running header yang SAMA di keduanya:
    kemunculan 2x = 100% halaman — ambang repetisi harus menerima (dulu
    ambang 3 membuat header tak ditanam DAN anchor page-break hilang).
    Nomor halaman tetap jadi field PAGE, tanpa titlePg (hal. 1 sama)."""
    layout = ''
    for p in (1, 2):
        layout += f'JOURNAL NAME {p}\nBadan halaman {p} satu baris teks\n\f'
    pages = ''
    for p in (1, 2):
        pages += _page(612, [
            _w(60, 40, 140, 50, 'JOURNAL'), _w(150, 40, 200, 50, 'NAME'),
            _w(540, 40, 552, 50, str(p)),
            _w(60, 100, 400, 112, f'BADANHALAMAN{p}'),
        ])
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, f'<doc>{pages}</doc>'))

    body = ('<w:p><w:r><w:t>Badan halaman 1 satu baris teks</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    assert 'word/header1.xml' in z.namelist()
    h1 = z.read('word/header1.xml').decode('utf-8')
    assert 'JOURNAL NAME' in h1 and 'fldSimple w:instr=" PAGE "' in h1
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:headerReference w:type="default"' in doc
    assert '<w:titlePg/>' not in doc            # kedua halaman ber-header sama


def test_dokumen_1_halaman_tanpa_header_palsu(tmp_path, monkeypatch):
    r"""Dokumen 1 halaman: kemunculan tunggal tak bisa dibedakan dari konten
    lewat repetisi — sengaja TANPA header (guard false-positive; garis atas
    tak boleh menjadi header yang berulang di seluruh halaman DOCX)."""
    layout = 'Solo Top Line\nIsi satu halaman penuh di sini\n\f'
    pages = _page(612, [
        _w(60, 40, 200, 50, 'Solo Top Line'),
        _w(60, 100, 400, 112, 'Isisatuh alamanpenuh'),
    ])
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, f'<doc>{pages}</doc>'))

    body = ('<w:p><w:r><w:t>Isi satu halaman penuh di sini</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    assert 'word/header1.xml' not in z.namelist()
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:headerReference' not in doc


# ---------- 4. titlePg: halaman 1 tanpa header, halaman 2+ ber-header ----------

def test_titlepg_halaman_pertama_tanpa_header(tmp_path, monkeypatch):
    r"""Halaman 1 (judul) tanpa running header, halaman 2+ ber-header teks
    (tanpa nomor) — first header kosong + titlePg; teks murni tanpa field."""
    layout = ''
    for p in range(1, 5):
        lines = [f'ISI HALAMAN {p}']
        if p > 1:
            lines.insert(0, 'RUNNING HEADER')
        layout += '\n'.join(lines) + '\n\f'
    pages = ''
    for p in range(1, 5):
        ws = [_w(60, 100, 300, 112, f'ISIHALAMAN{p}')]
        if p > 1:
            ws.insert(0, _w(60, 40, 200, 50, 'RUNNING HEADER'))
        pages += _page(612, ws)
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, f'<doc>{pages}</doc>'))

    body = ('<w:p><w:r><w:t>ISI HALAMAN 1</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    h1 = z.read('word/header1.xml').decode('utf-8')
    assert 'RUNNING HEADER' in h1
    assert 'fldSimple' not in h1                  # header tanpa nomor
    assert '<w:p/>' in z.read('word/header2.xml').decode('utf-8')
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:headerReference w:type="default"' in doc
    assert '<w:headerReference w:type="first"' in doc
    assert '<w:titlePg/>' in doc
    # jarak header dari posisi terukur (y=40pt -> 800 dxa)
    assert 'w:header="800"' in doc
