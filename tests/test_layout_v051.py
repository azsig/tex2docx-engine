r"""Unit test v0.5.1 — kepadatan dari data: tipografi body dari probe TeX.

typography.py turun pangkat (pembagian peran modul): w:line = baselineskip×20
dan w:firstLine = parindent×20 dari <main>.t2dprobe — kelas + geometry yang
memutuskan, bukan lagi konstanta skripsi. Pemetaan tervalidasi dua fixture:
skripsi 12pt/18pt -> 360/720 (identik nilai lama, output tak berubah) dan
IEEEtran 10pt/12pt -> 240/200 (single spacing + 1em jurnal — sebelumnya
dipaksa 1.5 spasi + 3em sehingga kepadatan 3-4 halaman jadi ~2 halaman PDF).
Konstanta lama (360/720) hanya fallback bila probe absen/tak layak.
"""
import re
import zipfile

import tex2docx_engine as pkg  # via tests/conftest.py

from test_layout_v0411 import W_NS, _docx

DOC_JURNAL = (
    f'<?xml version="1.0"?><w:document xmlns:w="{W_NS}"><w:body>'
    '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
    '<w:r><w:t>I. Introduction</w:t></w:r></w:p>'
    '<w:p>'
    '<w:r><w:t>This is a long body paragraph exceeding sixty characters so '
    'that it receives the body typography treatment.</w:t></w:r></w:p>'
    '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    '</w:pPr><w:r><w:t>List item content that also runs long enough to pass '
    'the sixty character prose threshold safely.</w:t></w:r></w:p>'
    '</w:body></w:document>'
)


def _run_typography(tmp_path, probe):
    src = _docx(tmp_path, DOC_JURNAL)
    dst = str(tmp_path / 'out.docx')
    pkg.typography.run(src, dst, str(tmp_path), 'main', probe=probe)
    doc = zipfile.ZipFile(dst).read('word/document.xml').decode('utf-8')
    paras = re.findall(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', doc, re.S)
    body = next(p for p in paras if 'long body paragraph' in p)
    item = next(p for p in paras if 'List item content' in p)
    return body, item


def test_typography_dari_probe_jurnal_ieee(tmp_path):
    r"""IEEEtran (baselineskip 12pt, parindent 10pt): single spacing + 1em
    indent — bukan lagi 1.5 spasi + 3em skripsi."""
    body, item = _run_typography(
        tmp_path, {'baselineskip': '12pt', 'parindent': '10pt'})
    assert 'w:line="240"' in body
    assert 'w:firstLine="200"' in body
    assert '<w:jc w:val="both"/>' in body
    # list ikut spasi probe, indentasi hanging tetap tanpa firstLine baru
    assert 'w:line="240"' in item
    assert 'w:firstLine' not in item


def test_typography_dari_probe_skripsi_identik_dengan_lama(tmp_path):
    r"""Skripsi (baselineskip 18pt, parindent 36pt) -> 360/720 — persis nilai
    konstanta lama; output dokumen 1 kolom tak berubah (regresi)."""
    body, item = _run_typography(
        tmp_path, {'baselineskip': '18pt', 'parindent': '36pt'})
    assert 'w:line="360"' in body
    assert 'w:firstLine="720"' in body
    assert 'w:line="360"' in item


def test_typography_glue_registr_diterima(tmp_path):
    r"""Register glue ('12pt plus 1pt') — panjang natural dipakai."""
    body, _ = _run_typography(
        tmp_path, {'baselineskip': '12pt plus 1pt', 'parindent': '10pt'})
    assert 'w:line="240"' in body
    assert 'w:firstLine="200"' in body


def test_typography_parindent_nol_tetap_eksak(tmp_path):
    r"""Kelas tanpa indent paragraf (parindent 0pt) — firstLine eksplisit 0,
    spasi tetap dari probe."""
    body, _ = _run_typography(
        tmp_path, {'baselineskip': '12pt', 'parindent': '0pt'})
    assert 'w:line="240"' in body
    assert 'w:firstLine="0"' in body


def test_typography_probe_tak_layak_fallback(tmp_path):
    r"""baselineskip di luar rentang waras -> konstanta lama (360/720) —
    fallback wajib, perilaku v0.5.0 ke bawah tetap."""
    body, item = _run_typography(
        tmp_path, {'baselineskip': '0pt', 'parindent': '10pt'})
    assert 'w:line="360"' in body
    assert 'w:firstLine="720"' in body


def test_typography_tanpa_probe_fallback(tmp_path):
    r"""Probe absen (jalur tanpa cfg / dokumen lama) -> konstanta lama —
    perlihat v0.4.x tak berubah."""
    body, item = _run_typography(tmp_path, None)
    assert 'w:line="360"' in body
    assert 'w:firstLine="720"' in body
    assert 'w:line="360"' in item
