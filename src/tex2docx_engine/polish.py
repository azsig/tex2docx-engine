"""
polish — Bersih-bersih artefak konversi (layer 1 dari 3 post-processing).
PERAN (pembagian modul yang tidak saling menimpa): polish = sanitasi OOXML
murni — ia TIDAK mengukur apa pun; keputusan geometri datang dari probe TeX
(<main>.t2dprobe, dict dari pipeline) atau fallback ekstraksi, dan oracle
PDF (graft) berlaku di atasnya.

1. Artefak hyperlink lintas-file ODT dihapus (w:hyperlink via rels + field HYPERLINK)
2. Font diseragamkan (default: Times New Roman) di document.xml + styles.xml
3. Ukuran gambar di-clamp ke lebar halaman; logo persegi raksasa -> ukuran wajar
4. Tata letak 2 kolom (IEEEtran/twocolumn): sectPr per-figure/table dibuang,
   field BIBLIOGRAPHY dibuka (fldChar end dicari berseimbang, self-closing
   maupun berpasangan), type continuous + cols num=2 dipasang pada SEMUA
   sectPr bagian badan SESUAI URUTAN SKEMA CT_SectPr (Word mengabaikan
   sectPr ber-urutan salah), indent style Abstract dan grid tabel persamaan
   direset ke lebar satu kolom
5. Struktur area judul 2 kolom: sectPr 1-kolom menempel di pPr paragraf
   penulis (bukan paragraf kosong terpisah), paragraf yatim \thanks (hanya
   footnoteReference) digabung ke baris penulis dengan anchor <w:vanish/>
"""
import re
import sys
import zipfile

EMU_CM = 360000
MAX_W_CM, MAX_H_CM, LOGO_CM = 14.3, 18.0, 5.5

PARA_RX = re.compile(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', re.S)
IN_PT = 72.27   # inci TeX (pt asli) — basis konvensi margin LaTeX

# indent kiri+kanan artefak ooffice.4ht di abstract/kata kunci (1701 dxa
# ~ 3cm) — direset baik di style MAUPUN paragraf (direct formatting
# paragraf MENANG atas style, style saja tidak cukup)
ABS_STYLE_RX = re.compile(
    r'w:styleId="[^"]*(?:abstract|keywords?)[^"]*"|'
    r'<w:name w:val="[^"]*(?:abstract|keywords?)[^"]*"', re.I)


def _ind_zero(im):
    """Nolkan indent kiri+kanan <w:ind> (artefak 1701 dxa); properti lain
    (firstLine/hanging) dipertahankan."""
    attrs = re.sub(r'\s+w:(?:start|end|left|right)="[^"]*"', '', im.group(1))
    return f'<w:ind{attrs}/>'


def _rpr_set_sz(blk, half):
    """Set <w:sz>/<w:szCs> pada blok yang memuat satu <w:rPr> — ukuran
    \normalsize kelas (probe). sz ditanam sesudah rFonts (urutan skema
    CT_RPr); sz/szCs lama dibuang dulu; properti lain (lang dsb.) utuh."""
    m = re.search(r'<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr>', blk, re.S)
    if not m:
        return blk
    inner = re.sub(r'<w:sz\b[^>]*/>|<w:szCs\b[^>]*/>', '', m.group(1))
    el = f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>'
    mr = re.search(r'<w:rFonts\b[^>]*/>', inner)
    if mr:
        inner = inner[:mr.end()] + el + inner[mr.end():]
    else:
        inner = el + inner
    return blk[:m.start(1)] + inner + blk[m.end(1):]


def _body_fontsize(styles, fs_pt):
    """docDefaults rPrDefault + style Normal mengikuti \\normalsize kelas —
    LO default 12pt membuat body kelas 10pt (IEEEtran) melar 20% dan
    references 8pt tampak jomplang. Style lain (Heading/Abstract dsb.)
    ber-sz eksplisit tidak tersentuh. Return (styles, half|None)."""
    if not (5 <= fs_pt <= 40):
        return styles, None
    half = int(round(fs_pt * 2))
    mdd = re.search(r'<w:rPrDefault>((?:(?!</w:rPrDefault>).)*)'
                    r'</w:rPrDefault>', styles, re.S)
    if mdd:
        styles = (styles[:mdd.start()] + _rpr_set_sz(mdd.group(0), half)
                  + styles[mdd.end():])
    for sm in re.finditer(r'<w:style\b[^>]*>.*?</w:style>', styles, re.S):
        blk = sm.group(0)
        if re.search(r'w:styleId="Normal"', blk):
            styles = styles.replace(blk, _rpr_set_sz(blk, half), 1)
            break
    return styles, half


def _probe_page_geom(probe, pg_sz, pg_mar):
    """pgSz/pgMar dari register probe LaTeX (<main>.t2dprobe, dipancarkan
    t2dcfg di \\begin{document}) — EKSAK, menggantikan warisan default
    ODT/LibreOffice: kiri = 1in + \\oddsidemargin, atas badan = 1in +
    \\topmargin + \\headheight + \\headsep, kanan = kertas - kiri -
    \\textwidth, bawah = kertas - atas - \\textheight (pt -> dxa = pt×20).
    w:header/w:footer (jarak ke header/footer) dipertahankan dari ekstraksi
    LibreOffice. Return (pg_sz, pg_mar) ekstraksi apa adanya bila probe
    absen/tidak lengkap/tak waras (nilai <= 0) — fallback, dokumen 1 kolom
    pun tak tersentuh bila tak lolos 2 kolom."""
    if not probe:
        return pg_sz, pg_mar

    def pt(key):
        # register bisa berupa GLUE ('0.0pt plus 1.0pt') — ambil panjang
        # naturalnya saja (bagian sebelum plus/minus)
        raw = re.split(r'\s+(?:plus|minus)\b', str(probe.get(key, '')).strip())[0]
        m = re.match(r'(-?[\d.]+)pt$', raw)
        return float(m.group(1)) if m else None

    pw, ph = pt('paperwidth'), pt('paperheight')
    tw, th = pt('textwidth'), pt('textheight')
    odm, tmg = pt('oddsidemargin'), pt('topmargin')
    hh, hs = pt('headheight'), pt('headsep')
    if any(v is None for v in (pw, ph, tw, th, odm, tmg, hh, hs)):
        return pg_sz, pg_mar
    lm = IN_PT + odm
    tp = IN_PT + tmg + hh + hs
    rm = pw - lm - tw
    # Fallback SIMETRIS: latex.4ht mereset \oddsidemargin ke 0 di jalur
    # make4ht (proleh preamble cfg bisa terjadi SEBELUM kelas menetapkan
    # miliknya) — state mustahil sah: kiri 1in penuh + kanan nyaris nol
    # (IEEEtran: 1445 vs 520 dxa, halaman miring ke kanan). Layout TeX yang
    # benar selalu menaruh textwidth di tengah kertas -> lm = rm.
    if abs(odm) < 0.05 and rm < 0.6 * lm:
        lm = rm = (pw - tw) / 2
    bm = ph - tp - th
    if min(lm, rm, tp, bm) <= 0 or tw <= 0 or th <= 0:
        return pg_sz, pg_mar

    def keep(s, k, default):
        m = re.search(k + r'="(\d+)"', s)
        return int(m.group(1)) if m else default

    d = lambda v: int(round(v * 20))
    return (f'<w:pgSz w:w="{d(pw)}" w:h="{d(ph)}"/>',
            f'<w:pgMar w:top="{d(tp)}" w:right="{d(rm)}" w:bottom="{d(bm)}" '
            f'w:left="{d(lm)}" w:header="{keep(pg_mar, "w:header", 720)}" '
            f'w:footer="{keep(pg_mar, "w:footer", 720)}" w:gutter="0"/>')


def _last_para_before(xml_doc, insert_before):
    """Match paragraf TERAKHIR yang menutup sebelum posisi `insert_before`
    (None bila tidak ada)."""
    last = None
    for m in PARA_RX.finditer(xml_doc[:insert_before]):
        last = m
    return last


def _attach_head_sect(xml_doc, insert_before, sect_el):
    """Tanam <w:sectPr> 1-kolom penutup section judul DI DALAM pPr paragraf
    terakhir sebelum area 2 kolom — OOXML: sectPr paragraf MENGAKHIRI
    section, jadi paragraf penulis yang memikulnya (dulu paragraf KOSONG
    terpisah menyisakan baris hampa di bawah penulis dan gampang terhapus
    user). sectPr = anak TERAKHIR pPr sesuai CT_PPr. Fallback paragraf
    kosong bila tak ada paragraf sebelumnya, paragrafnya di dalam tabel,
    atau sudah membawa sectPr. Return (xml_doc, head_end); head_end = posisi
    tepat setelah tanaman — pembatas "sectPr di bawah ini = bagian 2 kolom"
    pada transform continuous."""
    pm = _last_para_before(xml_doc, insert_before)
    fallback = f'<w:p><w:pPr>{sect_el}</w:pPr></w:p>'
    if pm is None:
        xml_doc = xml_doc[:insert_before] + fallback + xml_doc[insert_before:]
        return xml_doc, insert_before + len(fallback)
    head = xml_doc[:insert_before]
    p_xml = pm.group(0)
    inside_tbl = (len(re.findall(r'<w:tbl[ >]', head[:pm.start()]))
                  != len(re.findall(r'</w:tbl>', head[:pm.start()])))
    if inside_tbl or '<w:sectPr' in p_xml:
        xml_doc = head + fallback + xml_doc[insert_before:]
        return xml_doc, insert_before + len(fallback)
    if p_xml.endswith('/>'):            # <w:p/> tanpa isi
        new_p = p_xml[:-2] + f'><w:pPr>{sect_el}</w:pPr></w:p>'
    else:
        m_ppr = re.match(r'<w:p\b[^>]*>\s*(<w:pPr>(?:(?!</w:pPr>).)*</w:pPr>)?',
                         p_xml, re.S)
        if m_ppr.group(1):              # sectPr = anak terakhir pPr
            new_p = (p_xml[:m_ppr.end(1) - len('</w:pPr>')] + sect_el
                     + '</w:pPr>' + p_xml[m_ppr.end(1):])
        else:
            m_open = re.match(r'<w:p\b[^>]*>', p_xml)
            new_p = (m_open.group(0) + f'<w:pPr>{sect_el}</w:pPr>'
                     + p_xml[m_open.end():])
    xml_doc = head[:pm.start()] + new_p + xml_doc[insert_before:]
    return xml_doc, pm.start() + len(new_p)


def _merge_lone_footnote_para(xml_doc, insert_before):
    """Paragraf yatim berisi HANYA <w:footnoteReference> tanpa satu pun teks
    — artefak \\thanks ooffice.4ht/LibreOffice di area judul (angka 1 nyasar
    dalam paragraf sendiri ber-spacing before=720) — digabung ke paragraf
    sebelumnya (baris penulis); anchor disembunyikan <w:vanish/> seperti
    \\thanks IEEEtran (footnote tampil tanpa nomor). Konten footnote di
    footnotes.xml tidak disentuh. Return (xml_doc, insert_before) — paragraf
    yatim dihapus, posisi tergeser; tanpa kandidat yang sah -> apa adanya."""
    head = xml_doc[:insert_before]
    paras = list(PARA_RX.finditer(head))
    if len(paras) < 2:
        return xml_doc, insert_before
    last, prev = paras[-1], paras[-2]
    p_xml, prev_xml = last.group(0), prev.group(0)
    if ('<w:footnoteReference' not in p_xml or re.search(r'<w:t\b', p_xml)
            or prev_xml.endswith('/>') or '<w:sectPr' in prev_xml):
        return xml_doc, insert_before
    runs = re.findall(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?</w:r>', p_xml, re.S)
    if not runs:
        return xml_doc, insert_before

    def _hide(run):
        if '<w:vanish/>' in run:
            return run
        if '<w:rPr>' in run:
            # vanish sesudah rStyle (urutan CT_RPr), sebelum properti lain
            return re.sub(r'(<w:rPr>(?:<w:rStyle\b[^>]*/>)?)',
                          r'\1<w:vanish/>', run, count=1)
        return re.sub(r'(<w:r\b[^>]*>)', r'\1<w:rPr><w:vanish/></w:rPr>',
                      run, count=1)

    new_prev = (prev_xml[:prev_xml.rindex('</w:p>')]
                + ''.join(_hide(r) for r in runs) + '</w:p>')
    return (xml_doc[:prev.start()] + new_prev + xml_doc[last.end():],
            prev.start() + len(new_prev))


def run(SRC, DST, FONT='Times New Roman', probe=None):
    """probe = dict register TeX dari <main>.t2dprobe (pipeline). Ketiadaan
    probe = perilaku lama (geometri dari ekstraksi ODT/LO) — MENGONSUMSI
    data, bukan menebak: pembagian peran modul (cfg ekstrak -> pipeline
    manfaatkan -> polish konsumsi)."""
    zin = zipfile.ZipFile(SRC)
    data = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    doc = data['word/document.xml'].decode('utf-8')
    rels = data['word/_rels/document.xml.rels'].decode('utf-8')
    styles = data['word/styles.xml'].decode('utf-8')
    log = []

    # ---------- 1a. Unwrap w:hyperlink yang menunjuk file .odt ----------
    rid_target = {}
    for tag in re.findall(r'<Relationship\b[^>]*/>', rels):
        mid = re.search(r'\bId="([^"]+)"', tag)
        mtg = re.search(r'\bTarget="([^"]+)"', tag)
        if mid and mtg:
            rid_target[mid.group(1)] = mtg.group(1)
    odt_rids = {rid for rid, t in rid_target.items() if '.odt' in t}

    def _unwrap(m):
        rid = re.search(r'r:id="([^"]+)"', m.group(1))
        if rid and rid.group(1) in odt_rids:
            return m.group(2)
        return m.group(0)

    doc = re.sub(r'<w:hyperlink([^>]*)>(.*?)</w:hyperlink>', _unwrap, doc, flags=re.S)

    # ---------- 1b. Bersihkan field HYPERLINK kompleks ber-target .odt ----------
    def clean_odt_fields(doc):
        out, pos = [], 0
        for m in re.finditer(r'<w:fldChar w:fldCharType="begin"\s*/?>', doc):
            if m.start() < pos:
                continue
            e = re.search(r'<w:fldChar w:fldCharType="end"\s*/?>', doc[m.start():])
            if not e:
                continue
            region = doc[m.start():m.start() + e.end()]
            if '.odt' not in region:
                continue
            out.append(doc[pos:m.start()])
            kept = re.sub(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?(?:<w:fldChar|<w:instrText)(?:(?!</w:r>).)*?</w:r>',
                          '', region, flags=re.S)
            out.append(kept)
            pos = m.start() + e.end()
        out.append(doc[pos:])
        return ''.join(out)

    n_before = doc.count('.odt')
    doc = clean_odt_fields(doc)
    log.append(f'artefak .odt dibersihkan : {n_before} -> {doc.count(".odt")}')

    # ---------- 2. Font seragam ----------
    def unify_font(s):
        for attr in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
            s = re.sub(attr + r'="[^"]*"', attr + '="' + FONT + '"', s)
        for attr in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            s = re.sub(r'\s+' + attr + r'="[^"]*"', '', s)
        return s

    doc = unify_font(doc)
    styles = unify_font(styles)
    log.append(f'font diseragamkan       : {FONT} (document.xml + styles.xml)')

    # Ukuran body dari probe (\normalsize kelas) -> docDefaults + style
    # Normal: LO default 12pt membuat body kelas 10pt (IEEEtran) melar 20%
    # dan references 8pt tampak jomplang berbanding terbalik.
    fs_pt = None
    if probe:
        mfs = re.match(r'(-?[\d.]+)pt$',
                       re.split(r'\s+(?:plus|minus)\b',
                                str(probe.get('fontsize', '')).strip())[0])
        if mfs:
            fs_pt = float(mfs.group(1))
    half_sz = None
    if fs_pt is not None:
        styles, half_sz = _body_fontsize(styles, fs_pt)
        if half_sz:
            log.append(f'fontsize body            : {fs_pt:g}pt (probe) -> '
                       f'docDefaults/Normal w:sz={half_sz}')

    # ---------- 3. Ukuran gambar ----------
    def fix_extents(d):
        m = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"/>', d)
        if not m:
            return d
        cx, cy = int(m.group(1)), int(m.group(2))
        ncx, ncy, ratio = cx, cy, cy / cx
        # Logo: HANYA lewat NAMA gambar (docPr name, mis. 'logoUGM.png').
        # Dulu `or cx > 25cm` ikut menjadikan gambar isi resolusi tinggi
        # "logo": 6 gambar skripsi uji (cx>25cm, rasio 0.5-2.0) menyusut ke
        # 5.5cm padahal LaTeX memesan ~10-13.5cm — sisa halaman menganga.
        # Gambar raksasa non-logo cukup di-clamp ke batas halaman (else).
        # Ukuran persis dari LaTeX sendiri ditanam fix_odt dari marker
        # t2dimg (width/height/scale hasil evaluasi engine) — jalur nama di
        # sini tinggal fallback bila marker tak ada.
        nm = re.search(r'<wp:docPr[^>]*\bname="([^"]*)"', d)
        is_logo = bool(nm and 'logo' in nm.group(1).lower())
        if is_logo and 0.5 < ratio < 2.0 and cx > 2 * LOGO_CM * EMU_CM:
            ncx, ncy = int(LOGO_CM * EMU_CM), int(LOGO_CM * EMU_CM * ratio)
        else:
            if cx > MAX_W_CM * EMU_CM:
                ncx, ncy = int(MAX_W_CM * EMU_CM), int(MAX_W_CM * EMU_CM * ratio)
            if ncy > MAX_H_CM * EMU_CM:
                ncy, ncx = int(MAX_H_CM * EMU_CM), int(MAX_H_CM * EMU_CM / ratio)
        if (ncx, ncy) == (cx, cy):
            return d
        return d.replace(f'cx="{cx}" cy="{cy}"', f'cx="{ncx}" cy="{ncy}"')

    n_img = len(re.findall(r'<w:drawing>', doc))
    doc = re.sub(r'<w:drawing>.*?</w:drawing>', lambda m: fix_extents(m.group(0)), doc, flags=re.S)
    log.append(f'gambar diproses         : {n_img} drawing (clamp {MAX_W_CM}cm, logo {LOGO_CM}cm)')

    # ---------- 4. normalisasi persamaan -> tabel 3 kolom ----------
    # Tabel persamaan ooffice.4ht hanya 2 kolom TANPA lebar grid — LibreOffice
    # membagi 50/50 (4534|4536) dan rumus terdorong ke paruh kiri. Persamaan
    # di dalam \item (list-item ODF melarang table — diratakan fix_odt jadi
    # text:p ber-<m:oMath> + tab + nomor) kini bisa dirangkum kembali jadi
    # tabel tanpa menyentuh penomoran w:numId OOXML. Semua jadi SATU bentuk:
    # [kosong 12% | rumus center 76% | nomor kanan 12%], tanpa border,
    # vAlign center — kolom kiri kosong penyeimbang agar rumus tepat di
    # tengah halaman seperti \begin{equation} LaTeX.
    W_SIDE, W_MID = 1088, 6894
    PCT_SIDE, PCT_MID = 600, 3800

    def _build_3col_eq_table(formula_inner, num_inner):
        return (
            '<w:tbl>'
            '<w:tblPr>'
            '<w:tblW w:w="5000" w:type="pct"/>'
            '<w:jc w:val="center"/>'
            '<w:tblLayout w:type="fixed"/>'
            '<w:tblCellMar>'
            '<w:top w:w="0" w:type="dxa"/><w:start w:w="0" w:type="dxa"/>'
            '<w:bottom w:w="0" w:type="dxa"/><w:end w:w="0" w:type="dxa"/>'
            '</w:tblCellMar>'
            '</w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{W_SIDE}"/>'
            f'<w:gridCol w:w="{W_MID}"/><w:gridCol w:w="{W_SIDE}"/></w:tblGrid>'
            '<w:tr>'
            f'<w:tc><w:tcPr><w:tcW w:w="{PCT_SIDE}" w:type="pct"/>'
            '<w:tcBorders/><w:vAlign w:val="center"/></w:tcPr>'
            '<w:p><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr></w:p></w:tc>'
            f'<w:tc><w:tcPr><w:tcW w:w="{PCT_MID}" w:type="pct"/>'
            '<w:tcBorders/><w:vAlign w:val="center"/></w:tcPr>'
            '<w:p><w:pPr><w:pStyle w:val="Equp"/>'
            '<w:spacing w:before="60" w:after="60"/><w:jc w:val="center"/></w:pPr>'
            f'{formula_inner}</w:p></w:tc>'
            f'<w:tc><w:tcPr><w:tcW w:w="{PCT_SIDE}" w:type="pct"/>'
            '<w:tcBorders/><w:vAlign w:val="center"/></w:tcPr>'
            '<w:p><w:pPr><w:pStyle w:val="Equnump"/>'
            '<w:spacing w:before="60" w:after="60"/><w:jc w:val="end"/></w:pPr>'
            f'{num_inner}</w:p></w:tc>'
            '</w:tr>'
            '</w:tbl>'
        )

    n_eqtbl_up = [0]

    def _upgrade_2col_eq_tbl(m):
        tbl = m.group(0)
        if 'w:val="Equp"' not in tbl and 'w:val="Equnump"' not in tbl:
            return tbl
        tcs = re.findall(r'<w:tc\b[^>]*>.*?</w:tc>', tbl, flags=re.S)
        if len(tcs) != 2:
            return tbl
        p0 = re.search(r'<w:p\b[^>]*>(?:<w:pPr>.*?</w:pPr>)?(.*?)</w:p>',
                       tcs[0], flags=re.S)
        p1 = re.search(r'<w:p\b[^>]*>(?:<w:pPr>.*?</w:pPr>)?(.*?)</w:p>',
                       tcs[1], flags=re.S)
        if not (p0 and p1):
            return tbl
        n_eqtbl_up[0] += 1
        return _build_3col_eq_table(p0.group(1), p1.group(1))

    doc = re.sub(r'<w:tbl\b[^>]*>.*?</w:tbl>', _upgrade_2col_eq_tbl, doc, flags=re.S)

    # ekor paragraf persamaan ratakan list-item: ... <w:tab/> run + nomor run
    # + </w:p> — nomor persamaan (x.y) selalu run terakhir.
    RE_EQNUM_TAIL = re.compile(
        r'(?:<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:tab\s*/>(?:(?!</w:r>).)*?</w:r>\s*)?'
        r'(<w:r\b[^>]*>(?:(?!</w:r>).)*?(?:<w:tab\s*/>)?(?:(?!</w:r>).)*?'
        r'<w:t[^>]*>\((\d+(?:\.\d+)*)\)</w:t>\s*</w:r>)\s*</w:p>$', re.S)

    n_eqwrap = [0]

    def _wrap_flat_eq_para(m):
        p = m.group(0)
        if '<m:oMath' not in p or '<w:tab' not in p:
            return p
        sp = RE_EQNUM_TAIL.search(p)
        if not sp:
            return p
        head = p[:sp.start()]
        head = re.sub(r'^<w:p\b[^>]*>(?:<w:pPr>.*?</w:pPr>)?', '', head,
                      count=1, flags=re.S)
        num_run = re.sub(r'<w:tab\s*/>', '', sp.group(1))
        n_eqwrap[0] += 1
        return _build_3col_eq_table(head, num_run)

    doc = re.sub(r'<w:p\b[^>]*>.*?</w:p>', _wrap_flat_eq_para, doc, flags=re.S)
    if n_eqtbl_up[0] or n_eqwrap[0]:
        log.append(f'persamaan dinormalisasi  : {n_eqtbl_up[0]} tabel 2->3 '
                   f'kolom, {n_eqwrap[0]} paragraf dirangkum tabel')

    # ---------- 5. tata letak 2 kolom (IEEEtran / twocolumn) ----------
    # fix_odt meneruskan marker <!--t2d(doc)?cols:2,w=...,sep=...--> dari
    # t2dcfg sebagai bookmark ODF -> <w:bookmarkStart w:name="t2d(doc)?cols_2_SEP"/>
    # di DOCX. Bagian judul/penulis (\maketitle) tetap 1 kolom di atas halaman 1,
    # diikuti continuous section break lalu badan jurnal 2 kolom.
    def _apply_twocol_layout(xml_doc):
        bm_rx = re.compile(
            r'<w:bookmarkStart\b[^>]*\bw:id="([^"]+)"[^>]*'
            r'\bw:name="t2d(doc)?cols_(\d+)(?:_(\d+))?"[^>]*/>'
            r'|<w:bookmarkStart\b[^>]*\bw:name="t2d(doc)?cols_(\d+)(?:_(\d+))?"[^>]*'
            r'\bw:id="([^"]+)"[^>]*/>')
        cm_rx = re.compile(
            r'<!--\s*t2d(doc)?cols:(\d+),w=[\d.]+pt,sep=([\d.]+)pt\s*-->')
        has_twocol = False
        sep_dxa = 240
        split_pos = None
        bm_ids = set()

        for m in bm_rx.finditer(xml_doc):
            if m.group(1) is not None:
                bid, is_doc, ncols, sep_s = m.group(1), m.group(2), int(m.group(3)), m.group(4)
            else:
                is_doc, ncols, sep_s, bid = m.group(5), int(m.group(6)), m.group(7), m.group(8)
            bm_ids.add(bid)
            if ncols >= 2:
                has_twocol = True
                if sep_s and int(sep_s) > 0:
                    sep_dxa = int(sep_s)
                if not is_doc and split_pos is None:
                    split_pos = m.start()

        for m in cm_rx.finditer(xml_doc):
            is_doc, ncols, sep_pt = m.group(1), int(m.group(2)), float(m.group(3))
            if ncols >= 2:
                has_twocol = True
                if sep_pt > 0:
                    sep_dxa = int(round(sep_pt * 20))
                if not is_doc and split_pos is None:
                    split_pos = m.start()

        if not has_twocol:
            return xml_doc, False, None

        # Ekstrak pgSz/pgMar dari <w:sectPr> utama agar ukuran halaman utuh
        sect_all = list(re.finditer(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', xml_doc, re.S))
        pg_sz = '<w:pgSz w:w="12240" w:h="15840"/>'
        pg_mar = ('<w:pgMar w:top="1080" w:right="900" w:bottom="1440" '
                  'w:left="900" w:header="720" w:footer="720" w:gutter="0"/>')
        for sm in reversed(sect_all):
            msz = re.search(r'<w:pgSz\b[^>]*/>', sm.group(0))
            mmar = re.search(r'<w:pgMar\b[^>]*/>', sm.group(0))
            if msz:
                pg_sz = msz.group(0)
            if mmar:
                pg_mar = mmar.group(0)
            if msz or mmar:
                break

        # Probe TeX (register asli kelas/geometry) MENIMPA warisan ODT/LO —
        # eksak, satu sumber data; fallback tetap ekstraksi bila probe absen
        # atau tak layak. Semua sectPr yang ditulis ulang di bawah (head_sect
        # + body) ikut nilai ini agar judul & badan satu geometri.
        probe_pg_sz = probe_pg_mar = None
        p_sz, p_mar = _probe_page_geom(probe, pg_sz, pg_mar)
        if (p_sz, p_mar) != (pg_sz, pg_mar):
            pg_sz, pg_mar = p_sz, p_mar
            probe_pg_sz, probe_pg_mar = p_sz, p_mar

        # 1. Hapus section break per-figure/table bawaan LibreOffice (<text:section>)
        #    sebelum menghitung posisi insert_before agar tidak memutus area 2 kolom
        #    menjadi 1 kolom.
        xml_doc = re.sub(
            r'<w:p\b[^>]*>\s*<w:pPr>\s*<w:sectPr\b[^>]*>(?:(?!</w:sectPr>).)*?</w:sectPr>\s*</w:pPr>\s*</w:p>',
            '', xml_doc, flags=re.S)

        # 2. Lepas field wrapper BIBLIOGRAPHY agar References tetap mengalir
        #    2 kolom. fldChar end penutup dicari BERSEIMBANG (nested field di
        #    dalam hasil tidak boleh membuat wrapper lain yatim — dulu SEMUA
        #    run fldChar end di seluruh dokumen ikut dihapus).
        if 'BIBLIOGRAPHY' in xml_doc:
            # fldChar ditulis LibreOffice dua bentuk: self-closing (<w:fldChar
            # w:fldCharType="begin"/>) dan berpasangan (<w:fldChar ...>
            # </w:fldChar>) — regex menerima keduanya.
            mb = re.search(
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:fldChar[^>]*begin[^>]*'
                r'(?:/>|>\s*</w:fldChar>)</w:r>\s*'
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:instrText[^>]*>\s*BIBLIOGRAPHY\s*</w:instrText></w:r>\s*'
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:fldChar[^>]*separate[^>]*'
                r'(?:/>|>\s*</w:fldChar>)</w:r>',
                xml_doc, flags=re.S)
            if mb:
                region = xml_doc[mb.end():]
                depth, victim = 1, None
                for rm in re.finditer(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?</w:r>',
                                      region, flags=re.S):
                    kinds = re.findall(r'w:fldCharType="(\w+)"', rm.group(0))
                    for kind in kinds:
                        if kind == 'begin':
                            depth += 1
                        elif kind == 'end':
                            depth -= 1
                    if depth <= 0 and kinds:
                        victim = rm
                        break
                if victim is not None:
                    xml_doc = (xml_doc[:mb.start()] + region[:victim.start()]
                               + region[victim.end():])

        # Hitung ulang split_pos setelah pembersihan sectPr figure/table
        split_pos = None
        for m in bm_rx.finditer(xml_doc):
            is_doc = m.group(2) if m.group(1) is not None else m.group(5)
            ncols = int(m.group(3) if m.group(1) is not None else m.group(6))
            if ncols >= 2 and not is_doc:
                split_pos = m.start()
                break
        if split_pos is None:
            for m in cm_rx.finditer(xml_doc):
                if int(m.group(2)) >= 2 and not m.group(1):
                    split_pos = m.start()
                    break

        # Tentukan indeks awal paragraf pertama bagian 2 kolom
        para_rx = PARA_RX
        insert_before = None
        if split_pos is not None:
            for pm in para_rx.finditer(xml_doc):
                if pm.start() <= split_pos < pm.end():
                    insert_before = pm.start()
                    break
                if pm.start() > split_pos:
                    insert_before = pm.start()
                    break
        if insert_before is None:
            # Fallback: bila hanya doccols (tanpa \maketitle), cari Abstract
            # atau Heading2 pertama setelah >= 1 paragraf judul/penulis.
            paras = list(para_rx.finditer(xml_doc))
            for idx, pm in enumerate(paras):
                if idx == 0:
                    continue
                raw_p = pm.group(0)
                txt_p = re.sub(r'<[^>]+>', '', raw_p).strip()
                if (re.search(r'<w:pStyle w:val="[^"]*[Hh]eading-?2"', raw_p)
                        or re.match(r'^(?:abstract|intisari)\b', txt_p, re.I)):
                    insert_before = pm.start()
                    break

        # Paragraf yatim \thanks (hanya footnoteReference) digabung dulu ke
        # baris penulis — mengubah paragraf terakhir sebelum area 2 kolom.
        if insert_before is not None:
            xml_doc, insert_before = _merge_lone_footnote_para(
                xml_doc, insert_before)

        # Section break 1-kolom MENEMPEL di pPr paragraf terakhir bagian
        # judul/penulis — bukan paragraf kosong terpisah (baris hampa di
        # bawah Author, gampang terhapus user).
        head_end = None
        if insert_before is not None:
            sect_el = (f'<w:sectPr>{pg_sz}{pg_mar}'
                       '<w:cols w:space="720"/></w:sectPr>')
            xml_doc, head_end = _attach_head_sect(xml_doc, insert_before,
                                                  sect_el)

        # Pasang <w:type w:val="continuous"/> + <w:cols w:num="2" .../> pada
        # SEMUA <w:sectPr> bagian 2 kolom — sectPr penutup <w:body> plus sisa
        # sectPr per-figure/table yang menempel di paragraf berkonten (pola
        # langkah 1 hanya menghapus paragraf sect-break HAMPA). Wajib sesuai
        # URUTAN SKEMA CT_SectPr (ECMA-376: footnotePr/endnotePr, type, pgSz,
        # pgMar, pgNumType, cols, formProt, vAlign, textDirection, docGrid):
        # dulu type+cols ditenggelamkan di belakang docGrid — LibreOffice
        # toleran, MS Word mengabaikan sectPr ber-urutan salah sehingga
        # seluruh dokumen kembali 1 kolom dan type default nextPage mempush
        # abstrak loncat ke halaman 2.
        _AFTER_TYPE = ('<w:(?:pgSz|pgMar|paperSrc|pgBorders|lnNumType|'
                       'pgNumType|cols|formProt|vAlign|noEndnote|titlePg|'
                       'textDirection|biDi|rtlGutter|docGrid|'
                       'printerSettings|sectPrChange)\\b')
        _AFTER_COLS = ('<w:(?:formProt|vAlign|noEndnote|titlePg|'
                       'textDirection|biDi|rtlGutter|docGrid|'
                       'printerSettings|sectPrChange)\\b')

        def _sect_ordered_insert(s_xml, el):
            """Sisip elemen sectPr `el` tepat sebelum anak pertama yang
            menurut skema berada SETELAHnya (fallback: ujung sectPr)."""
            m = re.search(_AFTER_TYPE if el.startswith('<w:type')
                          else _AFTER_COLS, s_xml)
            if m:
                return s_xml.replace(m.group(0), el + m.group(0), 1)
            return s_xml.replace('</w:sectPr>', el + '</w:sectPr>', 1)

        # Transform sectPr SEBELUM bookmark marker dibersihkan: head_end
        # dihitung dari offset saat head_sect disisipkan — penghapusan
        # bookmark di antaranya menggeser posisi sectPr body ke kiri sehingga
        # ikut terlewat (regresi v0.4.11: seluruh sectPr tetap 1 kolom).
        sect_matches = list(re.finditer(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', xml_doc, re.S))
        for sm in reversed(sect_matches):   # belakang dulu: offset aman
            if head_end is not None and sm.start() < head_end:
                continue          # head_sect: area judul/penulis tetap 1 kolom
            s_xml = sm.group(0)
            if probe_pg_sz is not None:
                # selaraskan pgSz/pgMar sisa sectPr dengan geometri probe —
                # judul & badan satu sumber data, bukan campuran LO vs LaTeX
                s_xml = re.sub(r'<w:pgSz\b[^>]*/>', probe_pg_sz, s_xml)
                s_xml = re.sub(r'<w:pgMar\b[^>]*/>', probe_pg_mar, s_xml)
            s_xml = re.sub(r'<w:type\b[^>]*/>', '', s_xml)
            s_xml = re.sub(r'<w:cols\b[^>]*(?:/>|>.*?</w:cols>)', '', s_xml, flags=re.S)
            s_xml = _sect_ordered_insert(s_xml, '<w:type w:val="continuous"/>')
            s_xml = _sect_ordered_insert(
                s_xml, f'<w:cols w:num="2" w:space="{sep_dxa}"/>')
            xml_doc = xml_doc[:sm.start()] + s_xml + xml_doc[sm.end():]
        if not sect_matches:
            body_sect = (
                f'<w:sectPr><w:type w:val="continuous"/>{pg_sz}{pg_mar}'
                f'<w:cols w:num="2" w:space="{sep_dxa}"/></w:sectPr>'
            )
            xml_doc = xml_doc.replace('</w:body>', body_sect + '</w:body>', 1)

        # Bersihkan bookmark & komentar marker sementara
        xml_doc = bm_rx.sub('', xml_doc)
        if bm_ids:
            for bid in bm_ids:
                xml_doc = re.sub(
                    rf'<w:bookmarkEnd\b[^>]*\bw:id="{re.escape(bid)}"[^>]*/>',
                    '', xml_doc)
        xml_doc = cm_rx.sub('', xml_doc)

        # Lebar SATU kolom (dxa) utk penskalaan grid tabel persamaan oleh
        # run() — dari geometri halaman sectPr utama yang sudah diekstrak.
        def _attr(tag, names, default):
            for nm in names:
                m = re.search(nm + r'="(\d+)"', tag)
                if m:
                    return int(m.group(1))
            return default

        pg_w = _attr(pg_sz, ('w:w',), 12240)
        mar_l = _attr(pg_mar, ('w:left', 'w:start'), 900)
        mar_r = _attr(pg_mar, ('w:right', 'w:end'), 900)
        col_w = max(1, (pg_w - mar_l - mar_r - sep_dxa) // 2)
        return xml_doc, True, col_w

    doc, applied_2col, col_w_2col = _apply_twocol_layout(doc)
    if applied_2col:
        log.append('tata letak 2 kolom       : continuous section break + <w:cols w:num="2"/>')

        # Style + PARAGRAF abstract/keywords membawa indent kiri+kanan 1701
        # dxa (~3 cm) artefak ooffice.4ht — di kolom ~8 cm abstrak menjadi
        # celah ~2 cm. Direct formatting paragraf MENANG atas style (v0.5.0.1
        # hanya mereset styles.xml — paragraf masih kurus ~3cm dan melar
        # menyeberang kolom kanan), jadi keduanya wajib direset.
        n_absind = [0]

        def _reset_abs_style(sm):
            blk = sm.group(0)
            if not ABS_STYLE_RX.search(blk):
                return blk
            new, k = re.subn(r'<w:ind\b([^>]*)/>', _ind_zero, blk)
            n_absind[0] += k
            return new

        styles = re.sub(r'<w:style\b[^>]*>.*?</w:style>', _reset_abs_style,
                        styles, flags=re.S)

        def _reset_abs_para(pm):
            raw = pm.group(0)
            if not re.search(r'<w:pStyle w:val="[^"]*(?:abstract|keywords?)'
                             r'[^"]*"', raw, re.I):
                return raw
            new, k = re.subn(r'<w:ind\b([^>]*)/>', _ind_zero, raw)
            if k:
                n_absind[0] += k
            return new

        doc = re.sub(PARA_RX, _reset_abs_para, doc)
        if n_absind[0]:
            log.append(f'indent Abstract direset  : {n_absind[0]} w:ind '
                       '(style + direct paragraf; 1701 dxa tak muat di kolom)')

        # gridCol tabel persamaan 3 kolom digulirkan ke lebar SATU kolom:
        # grid bawaan (1088|6894|1088 ≈ 16 cm) dibangun untuk halaman penuh.
        # tcW/tblW persen sudah adaptif, gridCol ikut diselaraskan agar
        # renderer ber-layout fixed tidak meluber dari kolom.
        n_eqgrid = [0]

        def _scale_eq_grid(tm):
            tbl = tm.group(0)
            if 'w:val="Equp"' not in tbl and 'w:val="Equnump"' not in tbl:
                return tbl
            gm = re.search(r'<w:tblGrid>\s*(.*?)\s*</w:tblGrid>', tbl, flags=re.S)
            if not gm:
                return tbl
            ws = [int(w) for w in
                  re.findall(r'<w:gridCol\b[^>]*\bw:w="(\d+)"', gm.group(1))]
            if len(ws) != 3 or sum(ws) <= 0:
                return tbl
            new = [max(1, round(w * col_w_2col / sum(ws))) for w in ws]
            new[-1] = max(1, col_w_2col - new[0] - new[1])  # koreksi pembulatan
            grid = ''.join(f'<w:gridCol w:w="{w}"/>' for w in new)
            n_eqgrid[0] += 1
            return tbl.replace(gm.group(0), f'<w:tblGrid>{grid}</w:tblGrid>', 1)

        doc = re.sub(r'<w:tbl\b[^>]*>.*?</w:tbl>', _scale_eq_grid, doc, flags=re.S)
        if n_eqgrid[0]:
            log.append(f'grid persamaan 2 kolom   : {n_eqgrid[0]} tabel '
                       f'diskalakan ke {col_w_2col} dxa')

    data['word/document.xml'] = doc.encode('utf-8')
    data['word/styles.xml'] = styles.encode('utf-8')
    with zipfile.ZipFile(DST, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in data.items():
            z.writestr(n, b)

    print(f'[polish] {SRC} -> {DST}')
    for line in log:
        print('  -', line)


def main(argv=None):
    a = sys.argv[1:] if argv is None else argv
    if len(a) < 2:
        sys.exit('pemakaian: polish <in.docx> <out.docx> [font]')
    run(a[0], a[1], a[2] if len(a) > 2 else 'Times New Roman')


if __name__ == '__main__':
    main()
