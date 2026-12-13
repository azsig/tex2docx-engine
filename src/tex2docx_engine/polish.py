"""
polish — Bersih-bersih artefak konversi (layer 1 dari 3 post-processing).
1. Artefak hyperlink lintas-file ODT dihapus (w:hyperlink via rels + field HYPERLINK)
2. Font diseragamkan (default: Times New Roman) di document.xml + styles.xml
3. Ukuran gambar di-clamp ke lebar halaman; logo persegi raksasa -> ukuran wajar
4. Tata letak 2 kolom (IEEEtran/twocolumn): sectPr per-figure/table dibuang,
   field BIBLIOGRAPHY dibuka (fldChar end dicari berseimbang), type continuous
   + cols num=2 dipasang pada SEMUA sectPr bagian badan SESUAI URUTAN SKEMA
   CT_SectPr (Word mengabaikan sectPr ber-urutan salah), indent style Abstract
   dan grid tabel persamaan direset ke lebar satu kolom
"""
import re
import sys
import zipfile

EMU_CM = 360000
MAX_W_CM, MAX_H_CM, LOGO_CM = 14.3, 18.0, 5.5


def run(SRC, DST, FONT='Times New Roman'):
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
            mb = re.search(
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:fldChar[^>]*begin[^>]*/></w:r>\s*'
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:instrText[^>]*>\s*BIBLIOGRAPHY\s*</w:instrText></w:r>\s*'
                r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:fldChar[^>]*separate[^>]*/></w:r>',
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
        para_rx = re.compile(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', re.S)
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

        # Sisipkan section break 1-kolom tepat sebelum awal area 2 kolom
        head_end = None
        if insert_before is not None:
            head_sect = (
                f'<w:p><w:pPr><w:sectPr>{pg_sz}{pg_mar}'
                '<w:cols w:space="720"/></w:sectPr></w:pPr></w:p>'
            )
            xml_doc = xml_doc[:insert_before] + head_sect + xml_doc[insert_before:]
            head_end = insert_before + len(head_sect)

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

        # Style Abstract bawaan ooffice.4ht membawa indent kiri+kanan 1701 dxa
        # (±3 cm) — layak di 1 kolom penuh, tetapi di kolom ~8 cm abstrak
        # menjadi celah ~2 cm. Direset agar abstrak mengalir selebar kolom.
        n_absind = [0]

        def _reset_abstract_ind(sm):
            blk = sm.group(0)
            if not re.search(r'w:styleId="[^"]*abstract[^"]*"|'
                             r'<w:name w:val="[^"]*abstract[^"]*"', blk, re.I):
                return blk

            def _zero(im):
                attrs = re.sub(r'\s+w:(?:start|end|left|right)="[^"]*"', '',
                               im.group(1))
                return f'<w:ind{attrs}/>'

            new, k = re.subn(r'<w:ind\b([^>]*)/>', _zero, blk)
            n_absind[0] += k
            return new

        styles = re.sub(r'<w:style\b[^>]*>.*?</w:style>', _reset_abstract_ind,
                        styles, flags=re.S)
        if n_absind[0]:
            log.append(f'indent Abstract direset  : {n_absind[0]} w:ind '
                       '(1701 dxa kiri+kanan tak muat di kolom)')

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
