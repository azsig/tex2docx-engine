"""
fix_odt — dua lapis perbaikan content.xml ODT jalur make4ht (tex2docx-engine):

1. MESIN MARKER NATIVE — komentar marker yang dipancarkan t2dcfg.cfg (tex4ht)
   diterjemahkan jadi automatic style ODT SEBELUM LibreOffice, sehingga
   semantik spasi/perataan dibaca native dari LaTeX, bukan diduga ulang dari
   oracle PDF:
     <!--t2dvs:Npt-->    -> fo:margin-top blok konten berikutnya (glue
                           beruntun dijumlahkan; hasil bersih <1pt dibuang)
     <!--t2dalign:X-->   -> fo:text-align blok di dalam scope, sampai
     <!--t2dalign:end-->    penutup scope (\aftergroup group/env)
     <!--t2dbrk-->       -> fo:break-before="page" blok berikutnya
     <!--t2dimg:...-->   -> svg:width/height <draw:frame> berikutnya ditulis
                            ulang dari ukuran hasil evaluasi LaTeX (width/
                            height/scale graphicx) — mode DVI tanpa .xbb
                            membuat tex4ht menulis ukuran piksel mentah.
   Marker intra-paragraf (mis. \\[X] dan \\\\ di tengah paragraf) dibuang —
   jarak antar-baris dalam satu paragraf tak terrepresentasikan di Word (v1).
   \\\\ polos sendiri sudah menjadi <text:line-break/> via \\Configure{newline}.
   Marker yang jatuh DI LUAR <office:text> (dipancarkan di \\begin{document}
   sebelum tex4ht membuka elemen teks — t2ddoccols 2-kolom tanpa \\maketitle)
   dipindah ke awal <office:text> agar state machine membacanya.

   Judul bab: t2dcfg menanam fo:text-align di style Heading-1..4 (styles.xml).
   Kehadiran atribut itu = sinyal "ditanam engine" (default ooffice.4ht tidak
   memilikinya) -> align disalin ke automatic style tiap text:h terkait
   (anti-drop saat export DOCX oleh LibreOffice).

2. BUNGKUS INLINE YATIM (perilaku lama tetap) — elemen inline langsung di
   bawah <office:text> dibungkus <text:p> agar LibreOffice tak membuangnya.

3. REPAIR SKEMA ODF YANG MEMBUAT KONTEN LENYAP DI LIBREOFFICE:
   - <table:table> di dalam <text:list-item> (render \\begin{equation}
     make4ht) melanggar ODF 1.2 — LibreOffice membuangnya, persamaan
     bernomor di dalam \\item hilang total. Isi sel-selnya dijahit jadi satu
     text:p (frame rumus + tab + nomor).
   - MathML <mrow></mrow><mo>SIMBOL</mo><mrow></mrow> (operator tunggal
     $...$ tanpa operand) dikonversi LibreOffice jadi eqArr 3 placeholder
     kosong bertumpuk, simbolnya hilang. mrow kosong dibuang; <mo> tunggal
     jadi <mi>.
   - ooffice.4ht menaruh fo:font-weight/fo:font-size Heading-1..4 di
     <style:paragraph-properties> (melawan skema ODF; font wajib di
     text-properties) -> LibreOffice mengabaikannya, Heading DOCX lahir
     tanpa bold. Atribut font dipindah ke <style:text-properties>.

Dokumen tanpa marker: satu-satunya perubahan adalah komentar dibuang (sama
dengan parser lama yang juga membuang semua komentar) — ODT lama tetap
kompatibel.
"""
import io
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

TEXT_NS = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0'
OFFICE_NS = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'
STYLE_NS = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0'
# fo: di output make4ht memakai URI XSL-Format klasik (ODF 1.0), bukan
# varian xsl-fo-compatible — harus persis sama agar tak lahir prefiks ns3:.
FO_NS = 'http://www.w3.org/1999/XSL/Format'
TABLE_NS = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0'

BLOCK_TAGS = {
    f'{{{TEXT_NS}}}p', f'{{{TEXT_NS}}}h', f'{{{TEXT_NS}}}list',
    f'{{{TEXT_NS}}}section', f'{{{TEXT_NS}}}table-of-content',
    f'{{{TEXT_NS}}}bibliography',
    f'{{{TABLE_NS}}}table',
}
# Blok konten yang sah menerima fo:margin-top / fo:text-align / fo:break-before.
CONTENT_TAGS = {f'{{{TEXT_NS}}}p', f'{{{TEXT_NS}}}h', f'{{{TEXT_NS}}}list'}
# Wadah float/TOC/pustaka: TIDAK mengonsumsi pending — marker menunggu blok
# konten nyata pertama di dalam / setelahnya.
CONTAINER_TAGS = {f'{{{TEXT_NS}}}section', f'{{{TEXT_NS}}}table-of-content',
                  f'{{{TEXT_NS}}}bibliography'}

RE_VS = re.compile(r't2dvs:(neg|-)?([\d.]+)pt')


def _vs_value(m):
    """Nilai marker t2dvs — bentuk baru 'neg8.0pt' (tanda minus DISENAMKAN
    t2dcfg: tex4ht memutilasi '-' di dalam komentar, -8.00996pt terekspor
    88.00996pt -> gap positif raksasa) dan bentuk lama '-8.0pt' (ODT lama)."""
    return (-1 if m.group(1) else 1) * float(m.group(2))
RE_ALIGN = re.compile(r't2dalign:(center|left|right|end)')
RE_BRK = re.compile(r't2dbrk')
RE_COLS = re.compile(r't2d(doc)?cols:(\d+),w=([\d.]+)pt,sep=([\d.]+)pt')
RE_T2D_ANY = re.compile(r't2d(vs|align|brk|cols|doccols)')
RE_T2D_BYTES = re.compile(rb'<!--\s*t2d[^>]*-->')
# </text:p> LIAR tepat setelah penutup kontainer daftar (paragraf ODF tak
# pernah MEMBAWA index-body/bibliography/list — tutup-p setelahnya pasti
# sampah struktural dari pemulihan error "Missing }" \end{thebibliography}).
RE_STRAY_CLOSE_P = re.compile(
    r'(</text:(?:index-body|bibliography|list)>)\s*</text:p>')
ROOT_CLOSE = '</office:document-content>'

# marker ukuran gambar dari t2dcfg (hook key Gin + pembungkus
# \Ginclude@graphics) — tepat sebelum <draw:frame> yang dirender tex4ht.
RE_T2DIMG = re.compile(
    r'<!--\s*t2dimg:hasw=([01]),w=([\d.]+)pt,hash=([01]),h=([\d.]+)pt,'
    r'scale=([\d.]+)\s*-->\s*(<draw:frame\b[^>]*>)')
RE_EMPTY_MROW = re.compile(r'<mrow\s*/>|<mrow>\s*</mrow>')
RE_LONE_MO = re.compile(
    r'(<math\b[^>]*>)\s*(?:<mrow\s*/>|<mrow>\s*</mrow>)*'
    r'<mo(?:\s[^>]*)?>([^<]+)</mo>'
    r'\s*(?:<mrow\s*/>|<mrow>\s*</mrow>)*\s*(</math>)')
# Atribut font yang menurut skema ODF wajib di text-properties, bukan
# paragraph-properties (pelanggarannya bawaan ooffice.4ht pada Heading-1..4).
FONT_LOCALS = {'font-size', 'font-weight', 'font-style', 'font-family',
               'font-size-asian', 'font-size-complex', 'font-weight-asian',
               'font-weight-complex', 'font-style-asian', 'font-style-complex',
               'font-family-asian', 'font-family-complex'}


def _apply_latex_image_sizes(xml):
    """Tulis ulang svg:width/height <draw:frame> dari ukuran hasil evaluasi
    LaTeX (marker <!--t2dimg:...--> tepat sebelum frame).

    Mode DVI tanpa .xbb membuat \\if:boundingbox false: tex4ht menulis
    ukuran PIKSEL mentah gambar sebagai pt (logo yang diperintahkan 5.5cm
    jadi 414pt = 14.6cm; width=0.7\\linewidth jadi 1600pt = 56cm) — polish
    tidak punya cara membedakan logo dari gambar isi resolusi tinggi, dan
    tebakan apa pun melawan ukuran yang sudah memesan user di LaTeX. Marker
    membawa width/height/scale APA ADANYA hasil evaluasi engine (\\textwidth
    di dalam subfigure/minipage otomatis nilai lokalnya); rasio diambil dari
    frame (rasio piksel asli gambar). Return (xml, jumlah frame diubah)."""
    def repl(m):
        has_w, req_w = m.group(1) == '1', float(m.group(2))
        has_h, req_h = m.group(3) == '1', float(m.group(4))
        scale = float(m.group(5))
        frame = m.group(6)
        mw = re.search(r'svg:width=["\']([\d.]+)pt["\']', frame)
        mh = re.search(r'svg:height=["\']([\d.]+)pt["\']', frame)
        if not (mw and mh):
            return frame
        ow, oh = float(mw.group(1)), float(mh.group(1))
        if ow <= 0 or oh <= 0:
            return frame
        ratio = oh / ow
        if has_w and has_h:
            nw, nh = req_w, req_h
        elif has_w:
            nw, nh = req_w, req_w * ratio
        elif has_h:
            nw, nh = req_h / ratio, req_h
        elif scale != 1.0:
            # 1 px t4ht = 1pt @72dpi; 0.75 = rasio ke 96dpi kali skala user
            nw, nh = ow * 0.75 * scale, oh * 0.75 * scale
        else:
            return frame
        frame = re.sub(r'svg:width=["\'][^"\']*["\']', f'svg:width="{nw:.2f}pt"', frame)
        frame = re.sub(r'svg:height=["\'][^"\']*["\']', f'svg:height="{nh:.2f}pt"', frame)
        return frame
    out = RE_T2DIMG.sub(repl, xml)
    return out, len(RE_T2DIMG.findall(xml))


def _clean_mathml(xml):
    """MathML pola <mrow></mrow><mo>SIMBOL</mo><mrow></mrow> — operator
    tunggal $...$ tanpa operand ($\\times$, $\\odot$, $\\bullet$, $\\dots$) —
    dikonversi LibreOffice Math jadi <m:eqArr> berisi 3 placeholder kosong
    BERTUMPUK dan simbolnya HILANG (8 titik di skripsi uji). mrow kosong
    dibuang; bila isi <math> tinggal satu <mo>, jadi <mi> — dirender sebagai
    simbol tunggal yang benar. Return (xml, n_mrow, n_mo)."""
    n_mrow = len(RE_EMPTY_MROW.findall(xml))
    xml = RE_EMPTY_MROW.sub('', xml)
    xml, n_mo = RE_LONE_MO.subn(r'\1<mi>\2</mi>\3', xml)
    return xml, n_mrow, n_mo


def _flatten_equation_tables(root):
    """<table:table> di dalam <text:list-item> — melawan skema ODF 1.2
    (list-item hanya boleh p/h/list) dan LibreOffice MEMBUANGNYA saat impor:
    persamaan bernomor \\begin{equation} di dalam \\item lenyap total
    (16 persamaan Bab 3-4 skripsi uji). make4ht merender equation sebagai
    tabel [rumus | nomor]; isi sel-selnya dijahit jadi SATU text:p pada
    posisi tabel: frame rumus + <text:tab/> + teks nomor — utuh diekspor
    tanpa memutus penomoran enumerate. Return jumlah tabel diratakan."""
    TABLE = f'{{{TABLE_NS}}}table'
    CELL = f'{{{TABLE_NS}}}table-cell'
    ITEM = f'{{{TEXT_NS}}}list-item'
    parent = {c: p for p in root.iter() for c in p}
    n = 0
    for tbl in list(root.iter(TABLE)):
        holder = parent.get(tbl)
        if holder is None or holder.tag != ITEM:
            continue
        # style-name 'equ-p' = penanda paragraf persamaan hasil ratakan
        # (di OOXML tak ada list-item; polish membungkusnya kembali jadi
        # tabel 3 kolom tanpa menyentuh penomoran enumerate).
        p = ET.Element(TEXT_P, {f'{{{TEXT_NS}}}style-name': 'equ-p'})
        anchor = [None]

        def emit_text(s):
            if not s:
                return
            if anchor[0] is None:
                p.text = (p.text or '') + s
            else:
                anchor[0].tail = (anchor[0].tail or '') + s

        def emit_el(el):
            p.append(el)
            anchor[0] = el

        def drain(el):
            """teks + anak (tail anak disalin lalu dinolkan)"""
            emit_text(el.text)
            for ch in list(el):
                emit_el(ch)
                emit_text(ch.tail)
                ch.tail = None

        for ci, cell in enumerate(tbl.iter(CELL)):
            if ci:
                emit_el(ET.Element(f'{{{TEXT_NS}}}tab'))
            ps = [q for q in cell if q.tag == TEXT_P]
            if ps:
                for q in ps:
                    drain(q)
            else:
                drain(cell)
        idx = list(holder).index(tbl)
        holder.remove(tbl)
        holder.insert(idx, p)
        n += 1
    return n


def _fix_heading_fonts(styles_bytes):
    """ooffice.4ht menaruh fo:font-weight/fo:font-size Heading-1..4 di
    <style:paragraph-properties> — melawan skema ODF (atribut font wajib di
    <style:text-properties>) sehingga LibreOffice mengabaikannya saat
    ekspor DOCX: Heading1..4 lahir dengan <w:rPr> kosong (tak bold).

    Perilaku (fallback bila probe NFSS t2dcfg tak menerbitkan style —
    style hasil probe sudah punya text-properties benar dan tidak disentuh):
    - fo:font-size bawaan ooffice.4ht Heading-1/2 (17.3pt / 14.4pt,
      hardcode melawan ukuran kelas) DIBUANG, bukan dipindah — mengaktifkan
      mereka (v0.4.6) membuat judul bab membengkak jadi 17.5pt. Heading-1
      mewarisi parent 'Heading' (14pt = \\large bab).
    - Semua Heading-1..4 dipastikan bold (Heading-2 ooffice hanya punya
      weight-complex); Heading-2..4 tanpa ukuran diisi 12pt
      (\\normalsize sub-bab/sub-subbab).
    Return (styles_baru_bytes, jumlah atribut) atau (None, 0)."""
    try:
        root = ET.fromstring(styles_bytes)
    except ET.ParseError:
        return None, 0
    touched = 0
    for st in root.iter(f'{{{STYLE_NS}}}style'):
        name = st.get(f'{{{STYLE_NS}}}name')
        if not (name and re.fullmatch(r'Heading-[1-4]', name)):
            continue
        pp = st.find(f'{{{STYLE_NS}}}paragraph-properties')
        if pp is None:
            continue
        grab = {}
        for k in list(pp.attrib):
            local = k.rsplit('}', 1)[-1]
            if local in FONT_LOCALS:
                val = pp.attrib.pop(k)
                if local.startswith('font-size') and \
                        name in ('Heading-1', 'Heading-2'):
                    continue     # junk ukuran hardcode ooffice — jangan aktifkan
                grab[k] = val
        tp = st.find(f'{{{STYLE_NS}}}text-properties')
        if tp is None:
            tp = ET.SubElement(st, f'{{{STYLE_NS}}}text-properties')
        if not any(k.rsplit('}', 1)[-1].startswith('font-weight')
                   for k in tp.attrib):
            grab[f'{{{FO_NS}}}font-weight'] = 'bold'
            grab[f'{{{STYLE_NS}}}font-weight-asian'] = 'bold'
            grab[f'{{{STYLE_NS}}}font-weight-complex'] = 'bold'
        if name in ('Heading-2', 'Heading-3', 'Heading-4') and \
                not any(k.rsplit('}', 1)[-1].startswith('font-size')
                        for k in tp.attrib):
            grab[f'{{{FO_NS}}}font-size'] = '12pt'
            grab[f'{{{STYLE_NS}}}font-size-asian'] = '12pt'
            grab[f'{{{STYLE_NS}}}font-size-complex'] = '12pt'
        if not grab:
            continue
        tp.attrib.update(grab)          # urutan skema: p-pr sebelum t-pr
        touched += len(grab)
    if not touched:
        return None, 0
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(styles_bytes),
                                         events=['start-ns']):
        ET.register_namespace(prefix, uri)
    return ET.tostring(root, encoding='unicode').encode('utf-8'), touched


def _repair_content(data):
    """Perbaikan string PRA-parse untuk luka struktural ujung dokumen tex4ht
    (keduanya terverifikasi di skripsi uji, keduanya di ujung bibliografi):

    1. `</text:p>` liar setelah penutup kontainer daftar — error kronis
       "Missing } inserted" saat \\end{thebibliography} (.bbl ber-\\url)
       menyisakan satu tag tutup paragraf tanpa pembuka, DI LUAR kontainer.
    2. Apa pun SETELAH </office:document-content> — marker <!--t2dbrk--> dari
       \\clearpage yang terpanggil di \\end{document} terpancar SETELAH root
       tertutup (t4ht sudah menutup semuanya saat itu).

    make4ht biasanya menyembuhkan keduanya via reparse HTML-DOM domfilter;
    repair ini menjamin fix_odt tak bergantung pada penyembuh itu (dan tetap
    benar untuk .4oo mentah jalur tanpa-make4ht)."""
    i = data.find(ROOT_CLOSE)
    if i != -1:
        data = data[:i + len(ROOT_CLOSE)]
    return RE_STRAY_CLOSE_P.sub(r'\1', data)


class StyleRegistry:
    """Automatic style t2dP{n} (family=paragraph) dengan dedup + merge:
    blok yang sama dapat props dari beberapa pass (margin + align heading)
    tanpa merantai automatic style atas automatic style."""

    def __init__(self, root):
        self.root = root
        self.by_key = {}   # (parent, props-tuple) -> name
        self.by_name = {}  # name -> paragraph-properties element

    def apply(self, el, props):
        if not props:
            return
        cur = el.get(f'{{{TEXT_NS}}}style-name')
        if cur in self.by_name:  # el sudah pakai t2d style -> gabung atribut
            pp = self.by_name[cur]
            for k, v in props.items():
                pp.set(f'{{{FO_NS}}}{k}', v)
            return
        parent_name = cur or 'Standard'
        key = (parent_name, tuple(sorted(props.items())))
        name = self.by_key.get(key)
        if name is None:
            autostyles = self.root.find(f'{{{OFFICE_NS}}}automatic-styles')
            if autostyles is None:
                body = self.root.find(f'{{{OFFICE_NS}}}body')
                autostyles = ET.Element(f'{{{OFFICE_NS}}}automatic-styles')
                self.root.insert(list(self.root).index(body), autostyles)
            name = f't2dP{len(self.by_name) + 1}'
            st = ET.SubElement(autostyles, f'{{{STYLE_NS}}}style', {
                f'{{{STYLE_NS}}}name': name,
                f'{{{STYLE_NS}}}family': 'paragraph',
                f'{{{STYLE_NS}}}parent-style-name': parent_name,
            })
            pp = ET.SubElement(st, f'{{{STYLE_NS}}}paragraph-properties')
            for k, v in props.items():
                pp.set(f'{{{FO_NS}}}{k}', v)
            self.by_key[key] = name
            self.by_name[name] = pp
        el.set(f'{{{TEXT_NS}}}style-name', name)


def parse_with_comments(xml_text):
    """ElementTree default MENGHAPUS semua komentar — marker butuh mereka."""
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
    return ET.fromstring(xml_text, parser=parser)


TEXT_P = f'{{{TEXT_NS}}}p'


def _unwrap_nested_p(root):
    """Ratakan <text:p> di dalam <text:p> — ODF melarangnya, dan LibreOffice
    MENGHABISI paragraf dalam saat export DOCX (build make4ht tertentu,
    v0.4e: seluruh isi sel tabel jadi nested p — 120 paragraf lenyap, sel
    tampak kosong berisi spasi wrapper 'sty-11L' saja).

    Paragraf dalam diangkat jadi saudara paragraf luar; inline lain di
    sekitarnya (teks/elemen non-p) dijahit jadi paragraf sintetik pembawa
    style paragraf luar — run whitespace murni dibuang (artefak wrapper).
    Return jumlah paragraf luar yang diratakan."""
    n = 0
    parent = {c: p for p in root.iter() for c in p}
    for p in list(root.iter(TEXT_P)):
        if not any(ch.tag == TEXT_P for ch in p):
            continue
        holder = parent.get(p)
        if holder is None:
            continue
        idx = list(holder).index(p)
        style = p.get(f'{{{TEXT_NS}}}style-name')

        def synth_from(buf):
            """Paragraf pembawa style luar dari run inline `buf`
            [(kind, payload)] — None bila run whitespace murni."""
            if not any(k == 'e' for k, _ in buf) and \
                    not any((s or '').strip() for k, s in buf if k == 't'):
                return None
            sp = ET.Element(TEXT_P)
            if style:
                sp.set(f'{{{TEXT_NS}}}style-name', style)
            anchor = None            # elemen terakhir (untuk tail teks)
            for k, s in buf:
                if k == 't':
                    if anchor is None:
                        sp.text = (sp.text or '') + s
                    else:
                        anchor.tail = (anchor.tail or '') + s
                else:
                    sp.append(s)
                    anchor = s
            return sp

        # alirkan konten luar jadi run inline + paragraf dalam
        stream = [('t', p.text)] if p.text else []
        for ch in p:
            stream.append(('e', ch))
            if ch.tail:
                stream.append(('t', ch.tail))
                ch.tail = None
        runs, out = [], []
        for k, payload in stream:
            if k == 'e' and payload.tag == TEXT_P:
                sp = synth_from(runs)
                if sp is not None:
                    out.append(sp)
                runs = []
                out.append(payload)
            else:
                runs.append((k, payload))
        sp = synth_from(runs)
        if sp is not None:
            out.append(sp)
        if not out:                  # tak mungkin (ada inner p), jaga-jaga
            continue
        tail = p.tail
        p.tail = None
        holder.remove(p)
        for off, node in enumerate(out):
            holder.insert(idx + off, node)
            parent[node] = holder   # peta induk ikut berpindah (nesting >2 level)
        if tail:
            out[-1].tail = (out[-1].tail or '') + tail
        n += 1
    return n


def _remove_keep_tail(parent, node):
    """Buang `node` dari `parent` TANPA membuang teks sesudahnya.

    ElementTree menempelkan teks yang mengikuti sebuah anak pada atribut
    `.tail` anak itu — `remove()` polos ikut membuang tail bersama elemen.
    Ini pernah melahap baris sesudah marker intra-paragraf di halaman judul
    (teks polos setelah <!--t2dvs-->: "untuk memperoleh derajat …", nama,
    NIM — hanya teks dalam <text:span> yang selamat) dan sel tabel pada
    build make4ht yang menaruh teks sel setelah komentar debug 'l. N'.
    Tail digulung ke tail kakak sebelumnya (atau text parent bila anak
    pertama); tail node dinolkan agar aman bila node dipindah, bukan dibuang."""
    tail = node.tail
    if tail:
        kids = list(parent)
        i = kids.index(node)
        if i:
            prev = kids[i - 1]
            prev.tail = (prev.tail or '') + tail
        else:
            parent.text = (parent.text or '') + tail
    node.tail = None
    parent.remove(node)


def planted_heading_aligns(styles_xml):
    """Scan styles.xml: Heading-1..4 yang fo:text-align-nya ditanam t2dcfg.
    Return {nama style: nilai align}.

    Agnostik-prefix: make4ht memakai URI fo BERBEDA per bagian (styles.xml =
    xsl-fo-compatible, content.xml = XSL/Format klasik) — cari atribut
    text-align apa pun namanya."""
    out = {}
    if not styles_xml:
        return out
    try:
        root = ET.fromstring(styles_xml)
    except ET.ParseError:
        return out
    for st in root.iter(f'{{{STYLE_NS}}}style'):
        name = st.get(f'{{{STYLE_NS}}}name')
        if not (name and re.fullmatch(r'Heading-[1-4]', name)):
            continue
        for pp in st.findall(f'{{{STYLE_NS}}}paragraph-properties'):
            align = next((v for k, v in pp.attrib.items()
                          if k.rsplit('}', 1)[-1] == 'text-align'), None)
            if align:
                out[name] = align
    return out


RE_TFM_SPAN = re.compile(
    r'^(?:ec-|tc-|ts1-)?'
    r'(ptm|phv|pcr|ppl|pbk|pag|pnc|pzc|cmr|cmbx|cmti|cmsl|cmtt|cmss|'
    r'lmr|lmss|lmtt|ec|ntx|qtm|qhv|qcr)'
    r'([a-z]*?)'
    r'(?:8[tcr]|7t|6t)?'
    r'(?:-?(\d+))?'
    r'(?:-(?:x-x-(\d+))?)?$')


def _inject_missing_tfm_span_styles(root, styles_bytes):
    """ooffice.4ht membungkus tiap perubahan font LaTeX (\\large, \\bfseries,
    \\itshape, \\small, \\ttfamily...) dalam <text:span text:style-name=
    "ptmb8t-x-x-144"> — 900+ di skripsi uji — tapi TAK PERNAH mendefinisikan
    style-nya di automatic-styles; style tak terdefinisi diabaikan
    LibreOffice sehingga seluruh bold/italic/ukuran hasil LaTeX hilang
    (judul cover tak bold-besar, \\small tabel jadi 12pt penuh).

    Nama style = nama font TFM TeX (skema Berry + skala tex4ht):
      ptmb8t-x-x-144 -> 14.4pt bold   ptmbi8t-x-x-144 -> bold+italic
      ptmri8t-x-x-109 -> italic ~11pt  cmbx12 -> 12pt bold
      ecrm1200 -> 12pt                 ecti1000 -> 10pt italic
    Style family=text dibuatkan untuk semua nama yang DIPAKAI tapi belum
    terdefinisi (di content.xml maupun styles.xml). Return jumlah dibuat.
    Tanpa kandidat: TANPA perubahan apa pun (automatic-styles jangan
    lahir kosong — dokumen tanpa marker harus byte-stabil)."""
    defined = {st.get(f'{{{STYLE_NS}}}name')
               for st in root.iter(f'{{{STYLE_NS}}}style')}
    if styles_bytes:
        defined.update(re.findall(r'style:name=["\']([^"\']+)["\']',
                                  styles_bytes.decode('utf-8', 'ignore')))
    used = {sp.get(f'{{{TEXT_NS}}}style-name')
            for sp in root.iter(f'{{{TEXT_NS}}}span')}
    cands = [nm for nm in sorted(used - defined - {None})
             if RE_TFM_SPAN.match(nm)]
    if not cands:
        return 0
    auto = root.find(f'{{{OFFICE_NS}}}automatic-styles')
    if auto is None:
        body = root.find(f'{{{OFFICE_NS}}}body')
        if body is None:
            return 0
        auto = ET.Element(f'{{{OFFICE_NS}}}automatic-styles')
        root.insert(list(root).index(body), auto)
    added = 0
    for nm in cands:
        fam, variant, d1, d2 = RE_TFM_SPAN.match(nm).groups()
        variant = variant or ''
        is_bold = 'b' in variant or fam == 'cmbx'
        is_italic = ('i' in variant or 'sl' in variant or
                     fam in ('cmti', 'cmsl'))
        sz = None
        if d2:
            sz = int(d2) / 10                    # skala tex4ht: 144 -> 14.4
        elif d1:
            val = int(d1)
            if val >= 100:
                sz = val / 100                   # EC: ecrm1200 -> 12
            elif val >= 5:
                sz = float(val)                  # cm/lm: cmbx12 -> 12
        tp = {}
        if is_bold:
            tp[f'{{{FO_NS}}}font-weight'] = 'bold'
            tp[f'{{{STYLE_NS}}}font-weight-asian'] = 'bold'
            tp[f'{{{STYLE_NS}}}font-weight-complex'] = 'bold'
        if is_italic:
            tp[f'{{{FO_NS}}}font-style'] = 'italic'
            tp[f'{{{STYLE_NS}}}font-style-asian'] = 'italic'
            tp[f'{{{STYLE_NS}}}font-style-complex'] = 'italic'
        if sz:
            sz_pt = f'{sz:g}pt'
            tp[f'{{{FO_NS}}}font-size'] = sz_pt
            tp[f'{{{STYLE_NS}}}font-size-asian'] = sz_pt
            tp[f'{{{STYLE_NS}}}font-size-complex'] = sz_pt
        if fam in ('pcr', 'cmtt', 'lmtt', 'qcr'):
            tp[f'{{{STYLE_NS}}}font-name'] = 'Courier New'
        st = ET.SubElement(auto, f'{{{STYLE_NS}}}style', {
            f'{{{STYLE_NS}}}name': nm,
            f'{{{STYLE_NS}}}family': 'text'})
        ET.SubElement(st, f'{{{STYLE_NS}}}text-properties', tp)
        added += 1
    return added


def run(SRC, DST):
    zin = zipfile.ZipFile(SRC)
    content = _repair_content(zin.read('content.xml').decode('utf-8'))
    # ukuran gambar dari LaTeX: di STRING pra-parse (marker komentar harus
    # utuh; hasilnya komentar dibiarkan — strip defensif di akhir run()
    # membuangnya bersama marker lain).
    content, n_imgsize = _apply_latex_image_sizes(content)

    # Prefiks wajib dipristinakan SEBELUM serialisasi: content.xml buatan
    # make4ht tidak selalu mendeklarasikan fo: — tanpa ini ET menulis
    # "ns3:break-before" (namespace sah tapi membingungkan LibreOffice/Word).
    for prefix, uri in (
        ('office', OFFICE_NS), ('style', STYLE_NS), ('text', TEXT_NS),
        ('fo', FO_NS), ('table', TABLE_NS),
        ('draw', 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0'),
    ):
        ET.register_namespace(prefix, uri)
    for _, (prefix, uri) in ET.iterparse(io.StringIO(content), events=['start-ns']):
        ET.register_namespace(prefix, uri)

    root = parse_with_comments(content)
    office_text = root.find(f'.//{{{OFFICE_NS}}}text')
    if office_text is None:
        print('[fix_odt] <office:text> tidak ketemu — tidak ada yang diubah')
        return

    # ---- pass 0: ratakan text:p bersarang (sebelum marker: marker di dalam
    # paragraf inner lalu diklasifikasi terhadap paragrafnya sendiri).
    n_flat = _unwrap_nested_p(root)
    if n_flat:
        print(f'[fix_odt] ratakan p-dalam-p: {n_flat} (ODF melarang, '
              f'LibreOffice membuang paragraf dalam)')

    # ---- pass 0b: ratakan table:table di dalam list-item (persamaan
    # bernomor \begin{equation} dalam \item — LibreOffice membuangnya) ----
    n_eqtbl = _flatten_equation_tables(root)
    if n_eqtbl:
        print(f'[fix_odt] persamaan dalam item diratakan: {n_eqtbl} tabel '
              f'(ODF melarang table di list-item, LibreOffice membuangnya)')

    stats = dict(margin=0, align=0, brk=0, drop_inline=0, drop_vs=0,
                 hardened=0, comments=0)
    reg = StyleRegistry(root)

    # ---- pass A: buang SEMUA komentar; tandai \newpage di ujung paragraf ----
    # (komentar debug tex4ht 'l. N' ikut dibuang — parser lama juga membuang
    # semua komentar, jadi ini setara perilaku sebelumnya.)
    parent = {c: p for p in root.iter() for c in p}

    # Klasifikasi marker DI DALAM paragraf berdasar posisi (marker HCode polos
    # dari t2dcfg jatuh pada titik sisip aktual TeX):
    #   LEADING  (tanpa konten sebelum)  -> berlaku UNTUK BLOK INI
    #             (vs -> margin-top blok ini; align -> align blok ini + buka
    #              scope; brk -> break-before blok ini)
    #   TRAILING (tanpa konten sesudah)  -> berlaku UNTUK BLOK BERIKUTNYA
    #             (vs/brk -> pending; align:X -> buka scope; align:end ->
    #              tutup scope SETELAH blok ini)
    #   TENGAH   (konten dua sisi)       -> intra-baris (\\[X] dsb.) — buang
    # Sasaran marker = PARAGRAF LANGSUNG pembawanya (par). Jangan panjat ke
    # ancestor top-level: paragraf di dalam text:section (env center/quote)
    # atau list-item punya ancestor section/list — memakai ancestor sebagai
    # "blok" membuat SEMUA marker di dalamnya tersesat sebagai drop-inline
    # (skripsi uji: 794 marker align/vs lenyap padahal posisinya sah).
    leading = {}     # id(text:p/h) -> list marker utk blok itu
    open_scope = {}  # id(text:p/h) -> nilai align (buka di trailing blok ini)
    close_after = set()   # id(text:p/h) — align:end trailing: blok ini terakhir scope
    trailing_vs = {}      # id(blok) -> [pt] pending utk blok berikutnya
    trailing_brk = set()  # id() blok yang diakhiri <!--t2dbrk-->
    trailing_cols = {}    # id(blok) -> [(kind, ncols, sep_dxa)] utk blok berikutnya

    def _in_office_text(nd):
        """True bila `nd` berada di dalam subtree <office:text> (marker di
        luar itu — antara automatic-styles dan office:body — tak punya
        paragraf pembawa dan tidak pernah dibaca state machine pass B)."""
        cur = parent.get(nd)
        while cur is not None and cur is not root:
            if cur is office_text:
                return True
            cur = parent.get(cur)
        return False

    # text:p yang isinya HANYA marker: HCode di vmode memang melahirkan
    # paragraf kosong pembawa komentar (skripsi uji: +300 paragraf hampa).
    # Paragraf ini transparan — markernya masuk state machine pass B,
    # elemennya dibuang total (bukan sekadar dikosongkan).
    marker_only = set()
    n_reloc = 0
    for node in list(root.iter()):
        if node.tag is not ET.Comment:
            continue
        stats['comments'] += 1
        txt = node.text or ''
        par = parent.get(node)
        if par is None:
            continue
        if par is not office_text and not _in_office_text(node):
            # Marker DI LUAR <office:text>: tex4ht menutup semua elemen lebih
            # dulu saat marker dipancarkan di \begin{document} — t2ddoccols
            # (2 kolom tanpa \maketitle) jatuh ANTARA office:automatic-styles
            # dan office:body, tanpa paragraf pembawa. Dulu dihapus begitu
            # saja: doccols tak pernah sampai polish, dokumen 2 kolom tanpa
            # \maketitle tidak terdeteksi. Pindahkan ke AWAL office:text
            # agar state machine pass B membacanya (state seen/brk membuat
            # marker lain yang tercecer di situ jinak).
            _remove_keep_tail(par, node)
            if RE_T2D_ANY.search(txt):
                office_text.insert(n_reloc, node)
                n_reloc += 1
            continue
        if par is office_text:
            continue  # marker ANTAR blok — urusan state machine pass B
        if par.tag in CONTAINER_TAGS or par.tag == f'{{{TEXT_NS}}}list-item':
            # marker antar-blok DI DALAM kontainer (section/TOC/pustaka/
            # list-item) — DIBIARKAN agar walk() rekursif membacanya.
            # (Dulu masuk klasifikasi inline dan DIHAPUS di sini: scope
            # align yang dibuka di dalam env tak pernah tertutup di level
            # state — skripsi uji: \centering kepala bab melumuri seluruh
            # isi bab, semua Heading-2 jadi center padahal kiri di PDF.)
            continue
        if not RE_T2D_ANY.search(txt):
            _remove_keep_tail(par, node)
            continue
        if par.tag in CONTENT_TAGS and _is_marker_only(par):
            marker_only.add(id(par))
        is_head = _is_leading(par, node)
        is_tail = _is_trailing(par, node)
        block = par
        blk_ok = par.tag in CONTENT_TAGS
        m = RE_VS.search(txt)
        if m:
            val = _vs_value(m)
            if is_head and blk_ok:
                leading.setdefault(id(block), []).append(('vs', val))
            elif is_tail and blk_ok:
                trailing_vs.setdefault(id(block), []).append(val)
            else:
                stats['drop_inline'] += 1
        elif RE_ALIGN.search(txt):
            kind = RE_ALIGN.search(txt).group(1)
            if kind == 'end':
                if is_head and blk_ok:
                    close_after.discard(id(block))  # scope tutup sebelum blok ini
                    leading.setdefault(id(block), []).append(('alignend', None))
                elif is_tail and blk_ok:
                    close_after.add(id(block))
                else:
                    stats['drop_inline'] += 1
            else:
                if is_head and blk_ok:
                    leading.setdefault(id(block), []).append(('align', kind))
                elif is_tail and blk_ok:
                    open_scope[id(block)] = kind
                else:
                    stats['drop_inline'] += 1
        elif RE_BRK.search(txt):
            if is_head and blk_ok:
                leading.setdefault(id(block), []).append(('brk', None))
            elif is_tail and blk_ok:
                if blk_ok:
                    trailing_brk.add(id(block))
            else:
                stats['drop_inline'] += 1
        elif RE_COLS.search(txt):
            mc = RE_COLS.search(txt)
            ckind = 'doccols' if mc.group(1) else 'cols'
            cval = (ckind, int(mc.group(2)), int(round(float(mc.group(4)) * 20)))
            if is_head and blk_ok:
                leading.setdefault(id(block), []).append(('cols', cval))
            elif is_tail and blk_ok:
                trailing_cols.setdefault(id(block), []).append(cval)
            else:
                leading.setdefault(id(block), []).append(('cols', cval))
        _remove_keep_tail(par, node)

    if n_reloc:
        print(f'[fix_odt] marker di luar <office:text> dipindah ke awal teks: '
              f'{n_reloc} (dipancarkan tex4ht sebelum <office:text> dibuka)')

    # ---- pass B: state machine atas isi <office:text>, REKURSIF ----
    # Dua sumber marker BERGABUNG di sini: (a) komentar antar blok (anak
    # langsung wadah — state di bawah), (b) marker leading/trailing di dalam
    # paragraf (pass A). Glue LaTeX menjumlah, jadi vs dari kedua sumber
    # dijumlahkan sebelum ditanam sebagai margin-top.
    # Walker MENURUN ke text:section (env center/quote/float), text:list
    # (itemnya) dan table-of-content/bibliography: mayoritas \centering dan
    # \vspace dokumen nyata hidup DI DALAM environment tersebut — tanpa
    # rekursi markernya mati semua (skripsi uji: align=0, margin=7).
    # Marker sebelum blok konten PERTAMA dibuang: halaman 1 sudah mulai.
    state = {'vs': [], 'align': None, 'brk': False, 'seen': False, 'cols': []}
    CELL_TAG = f'{{{TABLE_NS}}}table-cell'
    LIST_ITEM_TAG = f'{{{TEXT_NS}}}list-item'
    BOOKMARK_TAG = f'{{{TEXT_NS}}}bookmark'

    def _plant_col_bookmarks(tgt, items):
        """Tanam <text:bookmark text:name="t2d(doc)?cols_N_SEP"/> di awal `tgt`
        agar bertahan melewati ekspor LibreOffice ODT->DOCX untuk dibaca polish."""
        if tgt is None or not items:
            return
        for ckind, ncols, sep_dxa in items:
            bm = ET.Element(BOOKMARK_TAG, {
                f'{{{TEXT_NS}}}name': f't2d{ckind}_{ncols}_{sep_dxa}',
            })
            if tgt.text:
                bm.tail = tgt.text
                tgt.text = None
            tgt.insert(0, bm)

    def target_of(el):
        """text:list tak menerima style paragraf — sasaran paragraf pertama."""
        if el.tag == f'{{{TEXT_NS}}}list':
            for p in el.iter(f'{{{TEXT_NS}}}p'):
                return p
            return None
        return el

    def consume(el):
        r"""Terapkan semua sumber marker pada blok konten `el`.

        Scope align = SATU state (`state['align']`) untuk SEMUA sumber
        marker: antar-blok (walk), leading/trailing paragraf (pass A),
        marker-only (absorb). Dulu tail align:end hanya menull-kan
        `intra_scope` padahal scope dibuka lewat `state['align']` — scope
        tak pernah tertutup dan \centering bocor lintas bab (semua
        Heading-2 skripsi uji jadi center padahal kiri di PDF)."""
        tgt = target_of(el)
        props = {}
        vs_vals = list(state['vs']) + [v for k, v in leading.get(id(el), [])
                                       if k == 'vs']
        col_vals = list(state['cols']) + [v for k, v in leading.get(id(el), [])
                                          if k == 'cols']
        blk_align = None
        for k, v in leading.get(id(el), []):
            if k == 'align':
                blk_align = v
            elif k == 'brk':
                if state['seen']:
                    props['break-before'] = 'page'
                    stats['brk'] += 1
            elif k == 'alignend':
                state['align'] = None   # penutup sebelum blok ini
        if blk_align:
            state['align'] = blk_align  # leading align juga membuka scope
        if state['seen']:
            if vs_vals:
                net = sum(vs_vals)
                if net >= 1.0:
                    props['margin-top'] = f'{round(net, 3)}pt'
                    stats['margin'] += 1
                else:
                    stats['drop_vs'] += 1
            if state['brk']:
                props.setdefault('break-before', 'page')
                stats['brk'] += 1
        state['seen'] = True
        if state['align']:
            props['text-align'] = state['align']
            stats['align'] += 1
        if tgt is not None:
            reg.apply(tgt, props)
            _plant_col_bookmarks(tgt, col_vals)
        state['vs'] = []
        state['brk'] = False
        state['cols'] = []
        # transisi scope dari marker TRAILING blok ini (berlaku blok berikut)
        if id(el) in open_scope:
            state['align'] = open_scope[id(el)]
        if id(el) in close_after:
            state['align'] = None

    def absorb_marker_only(el, container):
        """Paragraf hampa pembawa marker: markernya masuk state antar-blok,
        elemennya dibuang (HCode vmode t4ht melahirkannya otomatis)."""
        for k, v in leading.pop(id(el), []):
            if k == 'vs':
                state['vs'].append(v)
            elif k == 'align':
                state['align'] = v
            elif k == 'alignend':
                state['align'] = None
            elif k == 'brk':
                state['brk'] = True
            elif k == 'cols':
                state['cols'].append(v)
        trailing_vs.pop(id(el), None)
        trailing_brk.discard(id(el))
        trailing_cols.pop(id(el), None)
        open_scope.pop(id(el), None)
        close_after.discard(id(el))
        _remove_keep_tail(container, el)

    def walk(container):
        for el in list(container):
            if el.tag is ET.Comment:
                # komentar antar blok = marker
                txt = el.text or ''
                _remove_keep_tail(container, el)
                m = RE_VS.search(txt)
                if m:
                    state['vs'].append(_vs_value(m))
                    continue
                m = RE_ALIGN.search(txt)
                if m:
                    state['align'] = (None if m.group(1) == 'end'
                                      else m.group(1))
                    continue
                if RE_BRK.search(txt):
                    state['brk'] = True
                    continue
                m = RE_COLS.search(txt)
                if m:
                    ckind = 'doccols' if m.group(1) else 'cols'
                    state['cols'].append(
                        (ckind, int(m.group(2)), int(round(float(m.group(4)) * 20))))
                continue
            if el.tag in CONTENT_TAGS:
                if id(el) in marker_only:
                    absorb_marker_only(el, container)
                else:
                    consume(el)
                    # trailing marker milik blok ini -> pending blok konten
                    # BERIKUTNYA (\newpage tanpa blank line, glue sisa group)
                    for v in trailing_vs.pop(id(el), []):
                        state['vs'].append(v)
                    if id(el) in trailing_brk:
                        state['brk'] = True
                        trailing_brk.discard(id(el))
                    for cv in trailing_cols.pop(id(el), []):
                        state['cols'].append(cv)
                if el.tag == f'{{{TEXT_NS}}}list':
                    walk(el)   # marker di dalam item paragraf
                continue
            if el.tag in CONTAINER_TAGS or el.tag == LIST_ITEM_TAG:
                walk(el)       # section/TOC/pustaka/list-item
                continue
            # table & frame: tidak konsumsi pending

    walk(office_text)

    # ---- pass B2: buang paragraf hampa murni (tanpa anak, teks whitespace)----
    # Artefak rantai tex4ht/xtpipes pada dokumen besar (skripsi uji: ~450
    # paragraf '       ' di dalam section env center + ~70 di list-item).
    # LaTeX tidak bisa melahirkan paragraf whitespace-only — aman dibuang.
    # PARENT table:table-cell khusus: ODF mewajibkan >= 1 paragraf per sel —
    # buang paragraf whitespace hanya bila sel masih punya paragraf berkonten
    # (sisa wrapper hampa 'sty-11L' dari rata-p), sisakan 1 bila sel murni
    # hampa.
    for cell in list(root.iter(CELL_TAG)):
        ps = [q for q in cell if q.tag == TEXT_P]
        content = [q for q in ps if len(q) or (q.text or '').strip()]
        if content:
            victims = [q for q in ps if q not in content]
        elif len(ps) > 1:
            victims = ps[1:]
        else:
            victims = []
        for q in victims:
            _remove_keep_tail(cell, q)
    for p in list(root.iter(TEXT_P)):
        if len(p) or (p.text or '').strip():
            continue
        par = parent.get(p)
        if par is None or par.tag == CELL_TAG:
            continue
        _remove_keep_tail(par, p)

    # ---- pass C: harden heading (align ditanam cfg -> tiap text:h) ----
    aligns = planted_heading_aligns(zin.read('styles.xml'))
    if aligns:
        for h in root.iter(f'{{{TEXT_NS}}}h'):
            st = h.get(f'{{{TEXT_NS}}}style-name')
            if st in aligns:
                reg.apply(h, {'text-align': aligns[st]})
                stats['hardened'] += 1

    # ---- pass D: font Heading-1..4 pindah paragraph- -> text-properties ----
    styles_fixed, n_font = _fix_heading_fonts(zin.read('styles.xml'))

    # ---- lapis lama: bungkus inline yatim ----
    # Sekarang juga DI DALAM text:section: env center/quote jalur tex4ht
    # menjadi section berisi <text:p begin-env-p/> + SPAN YATIM + <text:p
    # end-env-p/> — section harus berisi blok (ODDF), tanpa dibungkus
    # LibreOffice membuang span-nya saat export DOCX.
    n_wrapped = 0
    kinds = set()

    def wrap_orphans(container):
        nonlocal n_wrapped
        runs = []

        def flush(next_block):
            nonlocal n_wrapped
            if not runs:
                return
            for el in runs:
                kinds.add(el.tag.split('}')[-1])
                # remove polos disengaja (bukan _remove_keep_tail): tail el
                # ikut terbawa saat el di-append ke paragraf pembungkus, jadi
                # teks yang mengikuti span yatim terselamatkan DI DALAM blok.
                container.remove(el)
            p = ET.Element(f'{{{TEXT_NS}}}p')
            for el in runs:
                p.append(el)
            if next_block is not None:
                container.insert(list(container).index(next_block), p)
            else:
                container.append(p)
            n_wrapped += len(runs)
            runs.clear()

        for el in list(container):
            if el.tag in BLOCK_TAGS:
                flush(el)
            else:
                runs.append(el)
        flush(None)

    wrap_orphans(office_text)
    for sec in list(root.iter(f'{{{TEXT_NS}}}section')):
        wrap_orphans(sec)

    # ---- pass E: style span TFM yang dipakai tapi tak terdefinisi ----
    n_span = _inject_missing_tfm_span_styles(root, zin.read('styles.xml'))
    if n_span:
        print(f'[fix_odt] style span TFM dibuatkan: {n_span} '
              f'(bold/italic/ukuran LaTeX dari nama font)')

    data = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    out = ET.tostring(root, encoding='unicode').encode('utf-8')
    data['content.xml'] = RE_T2D_BYTES.sub(b'', out)  # strip defensif sisa
    if styles_fixed:
        data['styles.xml'] = styles_fixed
    # MathML formula ter-embed (*-m*/content.xml dsb.): mrow kosong + <mo>
    # tunggal dibersihkan sebelum LibreOffice menerjemahkannya jadi eqArr.
    n_mrow = n_lone_mo = 0
    for name in list(data):
        if name.endswith('content.xml'):
            mxml, a, b = _clean_mathml(data[name].decode('utf-8'))
            if a or b:
                data[name] = mxml.encode('utf-8')
                n_mrow += a
                n_lone_mo += b
    with zipfile.ZipFile(DST, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in data.items():
            z.writestr(n, b)
    print(f'[fix_odt] native: margin={stats["margin"]} align={stats["align"]} '
          f'brk={stats["brk"]} hardened={stats["hardened"]} '
          f'(drop: inline={stats["drop_inline"]} vs={stats["drop_vs"]}, '
          f'komentar={stats["comments"]}); {n_wrapped} inline yatim dibungkus '
          f'(jenis: {sorted(kinds)})')
    if n_imgsize or n_eqtbl or n_font or n_mrow or n_lone_mo or n_span:
        print(f'[fix_odt] repair: gambar ukuran LaTeX={n_imgsize}, '
              f'persamaan-list={n_eqtbl}, font heading={n_font}, '
              f'mrow kosong={n_mrow}, mo tunggal={n_lone_mo}, '
              f'span TFM={n_span}')


def _is_marker_only(par):
    """True bila text:p tidak punya konten apa pun selain komentar marker
    (teks & tail whitespace saja, anak elemen semuanya komentar) — paragraf
    hampa yang dilahirkan t4ht untuk membawa HCode marker di vmode."""
    if (par.text or '').strip():
        return False
    for ch in par:
        if ch.tag is not ET.Comment:
            return False
        if (ch.tail or '').strip():
            return False
    return True


def _is_leading(par, node):
    """True bila tidak ada konten (teks / elemen) sebelum `node` di `par` —
    marker menempel di AWAL blok -> berlaku untuk blok ini."""
    if (par.text or '').strip():
        return False
    for ch in list(par)[:list(par).index(node)]:
        if ch.tag is not ET.Comment and ((ch.tail or '').strip() or True):
            return False
    return True


def _is_trailing(par, node):
    """True bila tidak ada konten (elemen / teks tail) setelah `node` di `par`
    — yakni marker memang menempel di ujung blok."""
    if (node.tail or '').strip():
        return False
    siblings = list(par)
    for ch in siblings[siblings.index(node) + 1:]:
        if ch.tag is not ET.Comment:
            return False
        if (ch.tail or '').strip():
            return False
    return True


def main(argv=None):
    a = sys.argv[1:] if argv is None else argv
    if len(a) < 2:
        sys.exit('pemakaian: fix_odt <in.odt> <out.odt>')
    run(a[0], a[1])


if __name__ == '__main__':
    main()
