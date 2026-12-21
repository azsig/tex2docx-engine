r"""Unit test v0.6.0 — zona chrome GEOMETRIS dari probe di graft.py.

body-top = 1in + \topmargin + \headheight + \headsep dan body-bottom =
body-top + \textheight (dari .t2dprobe) menjadi batas chrome yang lebih kuat
dari repetisi: baris seluruhnya di luar rentang badan dan teksnya TAK ADA di
badan DOCX = running header/footer, TANPA peduli kemunculan. Dua akibat:
1. Header BEDA-PER-HALAMAN (\leftmark/\rightmark twoside, kemunculan 1x per
   teks) terdeteksi dan diputuskan per paritas -> evenAndOddHeaders.
2. Judul yang ditarik \vspace*{-...} melewati body-top AMAN — teksnya ada di
   badan DOCX sehingga tak pernah dipanen jadi header (dan tetap konten
   bagi alignment/anchor).
Probe absen -> perilaku repetisi lama (fallback wajib, test lama mengunci).
"""
import zipfile

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v052 import DOC_TAIL_1COL, _docx, _fake_run, _page, _w

# body-top = 72.27 + 22.5 + 12 + 15 = 121.77pt; body-bottom = +650 = 771.77pt
PROBE = {'paperwidth': '612pt', 'paperheight': '792pt', 'textheight': '650pt',
         'topmargin': '22.5pt', 'headheight': '12pt', 'headsep': '15pt'}


def _bbox(pages):
    return f'<doc>{pages}</doc>'


def _header_body_pages(p1_hdr, p2_hdr):
    """2 halaman: header di zona geometris (y 40-50), badan di bawah body-top
    (y 140+). p1_hdr/p2_hdr = teks header per halaman (None = tanpa)."""
    layout = ''
    pages = ''
    for p, hdr in ((1, p1_hdr), (2, p2_hdr)):
        lines = []
        ws = []
        if hdr:
            lines.append(hdr)
            for i, wd in enumerate(hdr.split()):     # kata terpisah -> baris
                ws.append(_w(60 + i * 45, 40, 100 + i * 45, 50, wd))  # berspasi
        lines.append(f'Badan halaman {p} satu baris teks')
        ws.append(_w(60, 140, 400, 152, f'BADANHALAMAN{p}'))
        layout += '\n'.join(lines) + '\n\f'
        pages += _page(612, ws)
    return layout, f'<doc>{pages}</doc>'


def test_header_beda_per_halaman_evenodd(tmp_path, monkeypatch):
    r"""\leftmark/\rightmark twoside pada paper 2 halaman: tiap teks muncul
    1x — tidak mungkin lewat repetisi, tapi zona geometris menangkapnya;
    diputuskan per paritas -> evenAndOddHeaders (default=ganjil, even=genap)."""
    layout, bbox = _header_body_pages('LEFT MARK ONE', 'RIGHT MARK TWO')
    monkeypatch.setattr(pkg.graft.subprocess, 'run', _fake_run(layout, bbox))

    body = ('<w:p><w:r><w:t>Badan halaman 1 satu baris teks</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst,
                  probe=dict(PROBE))

    z = zipfile.ZipFile(dst)
    assert 'word/header1.xml' in z.namelist()
    assert 'word/header2.xml' in z.namelist()
    h1 = z.read('word/header1.xml').decode('utf-8')   # default = ganjil
    h2 = z.read('word/header2.xml').decode('utf-8')   # even
    assert 'LEFT MARK ONE' in h1 and 'RIGHT MARK TWO' not in h1
    assert 'RIGHT MARK TWO' in h2 and 'LEFT MARK ONE' not in h2
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:headerReference w:type="default"' in doc
    assert '<w:headerReference w:type="even"' in doc
    assert '<w:titlePg/>' not in doc
    assert '<w:evenAndOddHeaders/>' in \
        z.read('word/settings.xml').decode('utf-8')


def test_judul_ditarik_ke_atas_tak_jadi_header(tmp_path, monkeypatch):
    r"""Judul halaman 1 ditarik \\vspace*{-...} sehingga berada DI ATAS
    body-top: teksnya ada di badan DOCX -> bukan chrome, TIDAK dipanen jadi
    header; header halaman 2 (teks tunggal tanpa repetisi) tetap ditanam
    dengan titlePg + first kosong untuk halaman 1."""
    layout = ''
    pages = ''
    for p, hdr in ((1, None), (2, 'RUNNING HEADER')):
        lines = []
        ws = []
        if p == 1:
            lines.append('Paper Title')           # tertarik ke atas body-top
            ws.append(_w(60, 30, 200, 42, 'PaperTitle'))
        if hdr:
            lines.append(hdr)
            for i, wd in enumerate(hdr.split()):
                ws.append(_w(60 + i * 45, 40, 100 + i * 45, 50, wd))
        lines.append(f'Badan halaman {p} satu baris teks')
        ws.append(_w(60, 140, 400, 152, f'BADANHALAMAN{p}'))
        layout += '\n'.join(lines) + '\n\f'
        pages += _page(612, ws)
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, _bbox(pages)))

    body = ('<w:p><w:r><w:t>Paper Title</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Badan halaman 1 satu baris teks</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst,
                  probe=dict(PROBE))

    z = zipfile.ZipFile(dst)
    h1 = z.read('word/header1.xml').decode('utf-8')
    assert 'RUNNING HEADER' in h1                 # header hal. 2 terpanen
    assert 'Paper Title' not in h1                # judul TIDAK jadi header
    assert '<w:p/>' in z.read('word/header2.xml').decode('utf-8')  # first kosong
    doc = z.read('word/document.xml').decode('utf-8')
    assert '<w:titlePg/>' in doc
    assert '<w:evenAndOddHeaders' not in \
        z.read('word/settings.xml').decode('utf-8')


def test_tanpa_probe_judul_tetap_dilindungi(tmp_path, monkeypatch):
    r"""Probe absen -> zona turunan konten + saringan teks-tak-ada-di-DOCX
    masih bekerja: judul di baris teratas (konten pertama) tidak pernah masuk
    zona, dan header teks-tunggal halaman 2 tetap dipanen lewat repetisi
    chrome + keputusan per-paritas — nol regresi terhadap v0.5.x."""
    layout = ''
    pages = ''
    for p, hdr in ((1, None), (2, 'RUNNING HEADER')):
        lines = []
        ws = []
        if p == 1:
            lines.append('Paper Title')
            ws.append(_w(60, 30, 200, 42, 'PaperTitle'))
        if hdr:
            lines.append(hdr)
            for i, wd in enumerate(hdr.split()):
                ws.append(_w(60 + i * 45, 40, 100 + i * 45, 50, wd))
        lines.append(f'Badan halaman {p} satu baris teks')
        ws.append(_w(60, 140, 400, 152, f'BADANHALAMAN{p}'))
        layout += '\n'.join(lines) + '\n\f'
        pages += _page(612, ws)
    monkeypatch.setattr(pkg.graft.subprocess, 'run',
                        _fake_run(layout, _bbox(pages)))

    body = ('<w:p><w:r><w:t>Paper Title</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Badan halaman 1 satu baris teks</w:t></w:r></w:p>'
            + DOC_TAIL_1COL)
    dst = str(tmp_path / 'out.docx')
    pkg.graft.run(str(tmp_path / 'x.pdf'), _docx(tmp_path, body), dst)

    z = zipfile.ZipFile(dst)
    h1 = z.read('word/header1.xml').decode('utf-8')
    assert 'RUNNING HEADER' in h1
    assert 'Paper Title' not in h1                # judul tak pernah jadi header
    assert '<w:titlePg/>' in z.read('word/document.xml').decode('utf-8')
