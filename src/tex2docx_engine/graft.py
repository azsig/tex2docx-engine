r"""
graft_pdf_layout.py — Panen keputusan layout dari PDF hasil pdflatex (page-break oracle)
lalu tanam ke DOCX. PDF = ground truth dari page builder TeX yang asli; DOCX dari make4ht
berisi konten + struktur. Layer ini menyatukan keduanya: setiap batas halaman PDF
dicocokkan ke paragraf DOCX dan diberi page-break.
- Header/footer halaman dideteksi statistik (baris muncul di >=30% halaman) — template-agnostic
- Baris PDF di-strip SEBELUM dipotong (judul rata-tengah punya indentasi spasi di
  mode -layout; memotong dulu menghasilkan anchor sampah seperti 'ha')
- Anchor terlalu pendek tidak dipakai untuk pencocokan 'contains' (mencegah salah
  cocok ke sembarang paragraf)
- Break ditempel ke paragraf target; bila sebelumnya ada rangkaian JUDUL SECTION
  (dari .toc — mis. INTISARI yang dipindah polish ke depan blok judul), break naik
  ke rangkaian itu. Baris nama/NIM tanda tangan bukan judul section → tidak dilewati.
- ALIGNMENT oracle: tex4ht hanya meneruskan \\begin{center} (jadi style 'center');
  deklarasi \\centering di dalam env (intisari/abstract) HILANG di konversi. Maka
  perataan dibaca dari GEOMETRI baris PDF dalam SATUAN TITIK (pdftotext -bbox) —
  grid sel -layout skalanya bergantung ukuran font sehingga judul ber-font besar
  'salah pusat' versi sel padahal fisiknya rata tengah persis. Blok rata tengah =
  titik tengah baris mengelompok & tepi kiri menjauh dari margin; baris ber-celah
  antar-kata lebar (kolom tabel / nomor entri daftar di kanan) memisah blok, jadi
  judul di atas tabel tetap jadi blok sendiri. Bebas bahasa, bebas .cls, bebas kata.
  Dokumen 2 kolom: oracle SADAR-KOLOM (v0.5.2) — heading di tengah kolom kiri/
  kanan dihakimi terhadap pusat kolomnya SENDIRI (dulu alignment dimatikan total
  di 2 kolom karena teks kolom salah dikira center); area judul penuh = rangkaian
  kontigu baris menyeberang-mid (caption figure*/nomor footer tengah tidak lagi
  menelan seluruh halaman jadi area 'top').
- HEADER/FOOTER oracle (v0.5.2): running header/footer kelas APA PUN dipanen dari
  baris berulang zona atas/bawah PDF (efek, bukan nama makro) dan ditanam sebagai
  word/header*.xml + word/footer*.xml lengkap: nomor halaman jadi field PAGE
  (cached result = nomor PDF), posisi kiri/tengah/kanan terukur, varian halaman
  pertama -> titlePg, ganjil-genap beda -> evenAndOddHeaders, jarak w:header/
  w:footer dari posisi terukur. Nomor halaman DISTRIP sebelum normalisasi chrome
  — dulu baris header ber-nomor tak pernah terdeteksi berulang dan bocor ke
  anchor/alignment/vgap sebagai konten (dokumen 2 kolom kehilangan SEMUA anchor).
- ZONA CHROME GEOMETRIS dari probe (v0.6.0): body-top = 1in + \topmargin +
  \headheight + \headsep, body-bottom = body-top + \textheight — baris yang
  seluruhnya di luar rentang itu dan teksnya TAK ADA di badan DOCX = chrome,
  TANPA peduli repetisi. Membuka running header BEDA-PER-HALaman (\leftmark/
  \rightmark twoside, kemunculan 1x -> diputuskan per paritas jadi
  evenAndOddHeaders) sekaligus melindungi judul yang ditarik \vspace*{-...}
  melewati body-top (teksnya ada di DOCX -> bukan chrome). Probe absen ->
  perilaku repetisi lama apa adanya.
- WEIGHT oracle: bold judul dibaca dari NAMA FONT pdftohtml -xml (weight ada di
  nama PostScript: NimbusRomNo9L-Medi = bold-nya Times URW, *-Bold, CMBX*) —
  mapping style make4ht→docx kerap menjatuhkan bold judul. Bold ditanam pada
  paragraf yang terbukti rata tengah + cocok teksnya (>=60% lebar teks ber-font
  bold).
- VERTICAL-SPACE oracle: \\vskip/\\vspace/\\parskip juga HILANG (LibreOffice menulis
  w:before="0" literal di semua paragraf). Jarak vertikal diukur dari koordinat-y
  pdftotext -bbox: rata baris normal halaman = median jarak antar-baris; selisih
  di atas ambang = jarak yang disengaja -> ditanam sebagai w:spacing/@w:before.
  HIBRIDA native-menang (t2dcfg.cfg): paragraf yang sudah membawa w:before >= 1
  dari marker native TIDAK ditimpa dan 'after' pendahulunya tidak dinolkan —
  oracle hanya mengisi paragraf tanpa marker (\\addvspace, \\vfill, \\[X]
  intra-paragraf). LO menulis literal "0" bila tak ada -> >= 1 = pasti native.
  Baris PERTAMA tiap halaman di-skip (jaraknya ke header/top, bukan antar-paragraf;
  paginasinya sudah ditangani page-break oracle). Jarak sangat besar (>= 40pt)
  dilewati: biasanya area gambar/tabel yang tak punya teks di bbox. Pencarian
  paragraf penghasil baris PDF dibatasi jendela maju (120 paragraf) — teks label
  di dalam gambar TikZ tidak ada sebagai paragraf DOCX, dan tanpa jendela satu
  baris begitu bisa nyangkut di kecocokan jauh di depan (sel tabel) sehingga
  kursor melompat dan seluruh rentang halaman di antaranya kelewat oracle.
  Kursor juga diikat ke awal halaman: posisi paragraf pertama tiap halaman
  yang sudah ditemukan page-break oracle menjadi ikatan bawah, agar halaman
  tanpa celah terukur (daftar berjarak seragam) tidak membekukan kursor di
  dalamnya dan entri-entri daftar tertimpa w:before judul bab. Break halaman
  yang mendarat tepat di bawah gambar naik ke paragraf gambarnya — pdftotext
  tak membaca bitmap sehingga halaman berawalan gambar terbaca dari caption.
  Bonus dari koordinat-x: paragraf yang baris pertamanya mulai DI MARGIN
  (delta < 15pt) dipastikan tanpa w:firstLine — parindent nyata ~35pt —
  menggantikan detektor kata "kata kunci/keywords" yang lama.
Pemakaian: python3 graft_pdf_layout.py <oracle.pdf> <in.docx> <out.docx> [file.toc]
"""
import os
import re
import subprocess
import sys
import unicodedata
import zipfile
from collections import Counter


def _find_line_target(ln, para_texts, idxs, vcur, window=120):
    """Paragraf DOCX penghasil baris PDF `ln` — dicari MAJU TERBATAS dari
    kursor `vcur`. Teks di dalam gambar (mis. label kotak diagram TikZ ->
    SVG) tidak ada sebagai paragraf DOCX di sekitar kursor; pencarian tanpa
    batas membuat baris begitu nyangkut di paragraf jauh di depan (mis. sel
    tabel ber-teks sama) — kursor melompat ratusan paragraf dan seluruh
    rentang di antaranya kelewat oracle. 120 paragraf ~ beberapa halaman
    (jaring pengaman halaman beruntun tanpa celah terukur); lebih dari itu
    dianggap tak ada pasangannya (skip — kursor diam).
    Mengembalikan indeks J di idxs, atau None."""
    for j in range(vcur, min(vcur + window, len(idxs))):
        t = para_texts[idxs[j]]
        # dua arah: baris PDF bisa melebihi satu paragraf DOCX (sel tabel:
        # 'Pembimbing Utama : Dr. ...' = 3 sel) — cukup sel pertamanya awalan
        if t and (t == ln or (len(ln) >= 12 and
                              (t.startswith(ln[:16]) or
                               (len(t) >= 8 and ln.startswith(t[:16]))))):
            return j
    return None


def _drawing_above(j, segs, idxs, para_texts, max_back=3):
    """Paragraf gambar (<w:drawing>) TEPAT di atas `j`, atau None.

    pdftotext tidak membaca bitmap: halaman PDF berawalan gambar terbaca
    dari teks DI BAWAH gambar (caption) — break di caption memisahkan
    gambar dari caption-nya. DUA jebakan yang membuat versi lama salah:
    - prev_nonempty MELOMPATI paragraf gambar murni (teksnya kosong) —
      caption tak pernah "bertemu" gambar di bawahnya;
    - mundur 2 paragraf non-kosong dari halaman berikutnya bisa mendarat
      di LOGO HALAMAN JUDUL (paragraf teks byline di antaranya tak
      dianggap tembok) — break PERNYATAAN malah naik ke cover dan halaman
      judul terpotong setelah "SKRIPSI".
    Maka: mundur maksimal `max_back` paragraf APA PUN; berhenti di
    paragraf teks biasa (bukan caption), dan paragraf gambar hanya sah
    bila teksnya pendek (gambar murni / label subfigure)."""
    for q in range(j - 1, max(-1, j - max_back - 1), -1):
        raw = segs[idxs[q]][1]
        if '<w:drawing>' in raw:
            return q if len(para_texts[idxs[q]]) < 40 else None
        if para_texts[idxs[q]]:
            return None
    return None


def run(PDF, SRC, DST, TOC="", probe=None):

    def norm(s):
        s = unicodedata.normalize('NFKC', s)
        return re.sub(r'[\s­\-‐‑…·•.,;:!?"\'“”‘’«»()\[\]]+', '', s).lower()

    # ---------- 0. zona chrome GEOMETRIS dari probe (v0.6.0) ----------
    # body-top eksak = 1in + \topmargin + \headheight + \headsep; body-bottom
    # = body-top + \textheight. Baris yang SELURUHNYA di luar rentang itu tak
    # mungkin konten badan — kriteria lebih kuat dari repetisi dan membuka
    # running header BEDA-PER-HALaman (\leftmark/\rightmark twoside, paper
    # pendek) yang kemunculannya hanya 1x. Probe absen -> perilaku repetisi
    # lama apa adanya (fallback wajib).
    body_top = body_bot = None
    if probe:
        def ppt(key):
            raw = re.split(r'\s+(?:plus|minus)\b',
                           str(probe.get(key, '')).strip())[0]
            m = re.match(r'(-?[\d.]+)pt$', raw)
            return float(m.group(1)) if m else None

        _tmg, _hh, _hs = ppt('topmargin'), ppt('headheight'), ppt('headsep')
        _th, _ph = ppt('textheight'), ppt('paperheight')
        if None not in (_tmg, _hh, _hs, _th, _ph):
            bt = 72.27 + _tmg + _hh + _hs
            bb = bt + _th
            if 20 < bt < bb < _ph:
                body_top, body_bot = bt, bb

    # ---------- 1. Anchor batas halaman dari PDF (pdftotext, halaman dipisah \f) ----------
    raw = subprocess.run(['pdftotext', '-layout', PDF, '-'],
                         capture_output=True, text=True, check=True).stdout
    pages = [p for p in raw.split('\f') if p.strip()]
    total = len(pages)

    def _roman(n):
        """1..3999 -> romawi kecil (nomor halaman front matter skripsi)."""
        out = ''
        for v, s in ((1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'),
                     (100, 'c'), (90, 'xc'), (50, 'l'), (40, 'xl'),
                     (10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')):
            while n >= v:
                out += s
                n -= v
        return out

    def _strip_pageno(line, pno):
        """Buang token nomor halaman (angka/romawi yang cocok halaman `pno`)
        dari ujung kiri/kanan baris header/footer — nilainya berubah per
        halaman, tanpa ini baris running-header tak PERNAH terdeteksi
        'berulang' dan bocor ke anchor/alignment sebagai konten.
        Return (side|None, teks_tanpa_nomor)."""
        toks = line.split()
        want = {str(pno), str(pno + 1), _roman(pno), _roman(pno + 1)}
        n = len(toks)
        for side, idx in (('right', n - 1), ('left', 0)):
            # indeks ABSOLUT — idx negatif +1 (toks[-1+1:] = toks[0:]) malah
            # mengambil SELURUH baris pada baris nomor-tunggal
            if toks and toks[idx] in want:
                rest = toks[:idx] + toks[idx + 1:]
                return side, ' '.join(rest).strip()
        return None, line.strip()

    head_foot = Counter()
    page_lines = []
    for pno, p in enumerate(pages, 1):
        lines = [l for l in p.split('\n') if l.strip()]
        page_lines.append(lines)
        for l in lines[:2] + lines[-2:]:
            _, txt = _strip_pageno(l, pno)
            head_foot[norm(txt)] += 1
    # ambang 'berulang': >= 30% halaman (ceil) & >= 3 — KECUALI dokumen
    # 2 halaman: kemunculan 2x = 100% halaman (running header paper pendek —
    # mis. IEEE SENSORS JOURNAL... di KEDUA halaman; dulu ambang 3 membuat
    # header tak pernah terdeteksi: chrome kosong -> zona header kosong ->
    # header tak ditanam DAN anchor page-break hilang). Dokumen 1 halaman
    # sengaja tetap tanpa header: kemunculan tunggal tak bisa dibedakan dari
    # konten lewat repetisi (pemisahan zona geometris dari probe = rerencana
    # v0.6.0).
    min_rep = 2 if total == 2 else max(3, (total * 3 + 9) // 10)
    REPEATED = {t for t, c in head_foot.items() if t and c >= min_rep}

    def is_chrome(l):
        t = norm(l)
        return (not t) or (t in REPEATED) or re.fullmatch(r'[0-9ivxlcm]+', t)

    def chrome_ln(L, pno):
        """Chrome-check utk baris bbox: teks baris bbox masih MENGGANTUNG
        nomor halaman (norm-nya tak pernah cocok REPEATED yang sudah distrip)
        — strip dulu, lalu klasifikasi. Hanya untuk KLASIFIKASI; teks baris
        untuk pencocokan tetap L['t'] apa adanya. Dengan probe: baris yang
        seluruhnya di luar rentang badan (atas body-top / bawah body-bottom)
        dan teksnya TAK ADA di badan DOCX = chrome (running header beda-
        per-halaman pun kena; judul yang ditarik melewati body-top aman karena
        teksnya ada di DOCX)."""
        if is_chrome(L['t']) or is_chrome(_strip_pageno(L['t'], pno + 1)[1]):
            return True
        t = norm(L['t'])
        if t and body_top is not None and (
                L['y1'] <= body_top - 2 or L['y0'] >= body_bot + 2):
            return t not in para_norms
        return False

    anchors = []
    for pno in range(1, total):
        content = [l.strip() for l in page_lines[pno]
                   if not is_chrome(_strip_pageno(l, pno + 1)[1])]
        first = content[0] if content else ''
        second = content[1][:36] if len(content) > 1 else ''
        anchors.append((pno + 1, norm(first[:48]), norm(first[:24] + second)))

    # ---------- 2. Paragraf DOCX ----------
    zin = zipfile.ZipFile(SRC)
    data = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    doc = data['word/document.xml'].decode('utf-8')
    is_twocol = bool(re.search(r'<w:cols\b[^>]*\bw:num="[2-9]\d*"', doc))

    para_re = re.compile(r'<w:p\b[^>]*?(?:/>|>.*?</w:p>)', re.S)
    segs, last = [], 0
    for m in para_re.finditer(doc):
        segs.append(['text', doc[last:m.start()]])
        segs.append(['para', m.group(0)])
        last = m.end()
    segs.append(['text', doc[last:]])

    def ptext_raw(raw):
        t = raw.replace('</w:t>', ' </w:t>')
        t = re.sub(r'<[^>]+>', '', t)
        return t

    idxs = [i for i, (k, _) in enumerate(segs) if k == 'para']
    para_texts = {i: norm(ptext_raw(segs[i][1])) for i in idxs}
    para_raw = {i: ptext_raw(segs[i][1]).strip() for i in idxs}
    # teks paragraf DOCX (ternormalisasi) — pembeda chrome geometris: baris di
    # zona header/footer yang TEKSNYA ADA di badan DOCX adalah konten (judul
    # yang ditarik \vspace*{-...} melewati body-top), bukan running header
    para_norms = set(para_texts.values())
    # Pada dokumen 2 kolom (IEEEtran dsb.), paragraf berisi <w:sectPr>
    # memisahkan bagian header 1-kolom (judul/penulis) dari area 2-kolom.
    twocol_start_j = None
    if is_twocol:
        twocol_start_j = next(
            (j for j, seg_i in enumerate(idxs) if '<w:sectPr' in segs[seg_i][1]),
            0,
        )

    # judul section dari .toc → satu-satunya paragraf yang boleh dilewati walk-back
    def clean_title(t):
        t = re.sub(r'\\numberline\s*\{[^}]*\}', '', t)
        t = re.sub(r'\\(?:textit|textbf|emph|texttt)\s*\{([^{}]*)\}', r'\1', t)
        t = re.sub(r'\\[a-zA-Z@]+\*?', '', t)
        return re.sub(r'\s+', ' ', t.replace('{', '').replace('}', '')).strip()

    toc_titles = set()
    if TOC and os.path.isfile(TOC):
        txt = open(TOC, encoding='utf-8', errors='ignore').read()
        for m in re.finditer(r'\\contentsline\s*\{(\w+)\}\s*\{(.*?)\}\s*\{([^}]*)\}', txt, re.S):
            t = clean_title(m.group(2))
            if t:
                toc_titles.add(norm(t))

    # ---------- 3. Cocokkan anchor -> paragraf (monoton, maju) ----------
    def add_break(raw):
        if '<w:pageBreakBefore/>' in raw:
            return raw
        br = '<w:pageBreakBefore/>'
        if '<w:pPr' not in raw:
            m = re.search(r'<w:p\b[^>]*>', raw)
            return raw[:m.end()] + '<w:pPr>' + br + '</w:pPr>' + raw[m.end():]
        if '<w:pStyle' in raw:
            m = re.search(r'<w:pStyle[^>]*/>', raw)
            return raw[:m.end()] + br + raw[m.end():]
        m = re.search(r'<w:pPr[^>]*>', raw)
        return raw[:m.end()] + br + raw[m.end():]

    def prev_nonempty(j):
        for q in range(j - 1, -1, -1):
            if para_texts[idxs[q]]:
                return q
        return None

    def section_label(i):
        """Judul section (dari .toc bila tersedia) — BUKAN baris nama/NIM tanda tangan."""
        if toc_titles:
            t = para_texts[i]
            return t in toc_titles or re.sub(r'^bab[ivxlcm]+', '', t) in toc_titles
        t = para_raw[i]                       # fallback tanpa .toc: pendek + kapiral semua
        return len(para_texts[i]) < 40 and any(c.isalpha() for c in t) and t.upper() == t

    def attach(target_j):
        """Naikkan break melewati rangkaian judul section (maks 3 lompatan)
        tanpa break; break yang mendarat tepat di bawah gambar naik dulu ke
        paragraf gambar — gambar dan caption/teks pengikutnya tetap satu
        halaman."""
        j = target_j
        d = _drawing_above(j, segs, idxs, para_texts)
        if d is not None and 'pageBreakBefore' not in segs[idxs[d]][1]:
            j = d
        for _ in range(3):
            q = prev_nonempty(j)
            if (q is not None and section_label(idxs[q])
                    and 'pageBreakBefore' not in segs[idxs[q]][1]):
                j = q
            else:
                break
        segs[idxs[j]][1] = add_break(segs[idxs[j]][1])

    n_break = n_mid = n_miss = 0
    missed = []
    floors = {}     # nomor halaman PDF -> posisi paragraf awalnya (anchor)
    cursor = 0
    for page, anchor, anchor2 in anchors:
        if len(anchor) < 8:
            anchor = ''                        # judul 2 baris ("BAB II" saja) → andalkan gabungan
        use2 = (len(anchor2) >= max(16, len(anchor) + 4)) if anchor else (len(anchor2) >= 12)
        if not anchor and not use2:
            n_miss += 1
            missed.append(page)
            continue
        target = None
        for j in range(cursor, len(idxs)):
            t = para_texts[idxs[j]]
            if not t:
                continue
            if ((anchor and (t.startswith(anchor) or (len(anchor) >= 12 and anchor in t)))
                    or (use2 and (t.startswith(anchor2) or anchor2 in t))):
                target = j
                break
        if target is None:
            n_miss += 1
            missed.append(page)
            continue
        floors[page] = target    # awal halaman P — ikatan bawah kursor vgap
        if is_twocol and (twocol_start_j is None or target >= twocol_start_j):
            # Area 2 kolom: biarkan Word mengalirkan teks kolom kiri -> kanan
            # dan halaman berikutnya otomatis tanpa <w:pageBreakBefore/>.
            cursor = target
            continue
        tn = para_texts[idxs[target]]
        if (anchor and tn.startswith(anchor)) or (use2 and tn.startswith(anchor2)):
            attach(target)                     # batas = awal paragraf → persis
            n_break += 1
        else:
            q = prev_nonempty(target)          # batas di tengah: hanya selamat bila ada judul section
            if q is not None and section_label(idxs[q]):
                attach(q)
                n_break += 1
            else:
                n_mid += 1
        cursor = target

    # ---------- 4. ALIGNMENT + WEIGHT oracle (geometri baris PDF, satuan TITIK) ----------
    # Grid sel pdftotext -layout skalanya per-ukuran-font (judul ber-font besar =
    # sel lebih lebar) sehingga 'pusat' versi sel menyesatkan: judul DAFTAR TABEL
    # fisiknya rata tengah persis tapi mid-nya jauh dari pusat versi sel. Maka
    # perataan & pemisah tabel diukur di koordinat TITIK xMin/xMax (-bbox) yang
    # bebas skala. Dipakai juga oracle jarak vertikal (bagian 5).
    bbox = subprocess.run(['pdftotext', '-bbox', PDF, '-'],
                          capture_output=True, text=True, check=True).stdout
    def _group_words_to_lines(word_list):
        """Kelompokkan kata (x0, y0, x1, y1, w) ke baris berdasar overlap-y >= 40%."""
        lines = []
        for x0, y0, x1, y1, w in sorted(word_list, key=lambda t: (t[1], t[0])):
            if lines:
                L = lines[-1]
                ov = min(L['y1'], y1) - max(L['y0'], y0)
                if ov > 0.4 * min(L['y1'] - L['y0'], y1 - y0):
                    L['words'].append((x0, x1, w))
                    L['y0'] = min(L['y0'], y0)
                    L['y1'] = max(L['y1'], y1)
                    continue
            lines.append({'y0': y0, 'y1': y1, 'words': [(x0, x1, w)]})
        for L in lines:
            wsx = sorted(L['words'])
            L['x0'], L['x1'] = wsx[0][0], wsx[-1][1]
            L['t'] = ' '.join(w for _, _, w in wsx)
            L['gap'] = max((b[0] - a[1] for a, b in zip(wsx, wsx[1:])), default=0.0)
        return lines

    bpages, page_w, page_h = [], [], []
    for chunk in re.split(r'<page ', bbox)[1:]:
        mpw = re.match(r'width="([\d.]+)"\s+height="([\d.]+)"', chunk)
        pw_cur = float(mpw.group(1))
        page_w.append(pw_cur)
        page_h.append(float(mpw.group(2)))
        ws = re.findall(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" '
                        r'yMax="([\d.]+)">([^<]*)</word>', chunk)
        # Baris = kata dengan overlap vertikal >= 40% tinggi yang lebih pendek.
        # (Ambang selisih-y tetap menghancurkan baris ber-font campur: kata italic
        # di tengah teks regular punya yMin beda ~3.5pt dan terlempar jadi 'baris'
        # sendiri — menimbulkan lubang gap palsu di tengah paragraf.)
        words = [(float(a), float(b), float(c), float(d), e) for a, b, c, d, e in ws]
        if is_twocol:
            # Dokumen 2 kolom: pisahkan area judul penuh (melintasi tengah
            # halaman), kolom kiri, dan kolom kanan agar kata kolom kiri & kanan
            # pada y yang sama tidak tergabung jadi satu baris palsu selebar
            # halaman. Area judul = RANGKAIAN KONTIGU baris menyeberang-mid mulai
            # yang pertama (judul/author hal. 1) — dulu SEMUA baris menyeberang
            # dijumlahkan: caption figure* di tengah halaman / nomor footer
            # tengah ikut mengembangkan span hingga MENELAN SELURUH HALAMAN
            # jadi area 'top' (teks badan tak pernah masuk kolom).
            mid_x = pw_cur / 2.0
            raw_lines = _group_words_to_lines(words)
            span_y_max = -1.0
            for L in raw_lines:
                if not any(a < mid_x < b for a, b, _ in L['words']):
                    if span_y_max > 0:
                        break                     # rangkaian top putus
                    continue                      # belum masuk area top
                if span_y_max > 0 and L['y0'] > span_y_max + 60:
                    break                         # celah > 60pt = blok lain
                span_y_max = max(span_y_max, L['y1'])
            top_w = [w for w in words if w[3] <= span_y_max + 2] if span_y_max > 0 else []
            rest_w = [w for w in words if w[3] > span_y_max + 2] if span_y_max > 0 else words
            left_w = [w for w in rest_w if (w[0] + w[2]) / 2.0 < mid_x]
            right_w = [w for w in rest_w if (w[0] + w[2]) / 2.0 >= mid_x]
            lines = ([dict(L, col='top') for L in _group_words_to_lines(top_w)]
                     + [dict(L, col='left') for L in _group_words_to_lines(left_w)]
                     + [dict(L, col='right') for L in _group_words_to_lines(right_w)])
        else:
            lines = [dict(L, col='full') for L in _group_words_to_lines(words)]
        bpages.append(lines)

    # FONT oracle (pdftohtml -xml): weight bold ada di NAMA PostScript font yang
    # dipakai pdflatex menggambar baris — NimbusRomNo9L-Medi (Times-Bold URW),
    # LMRoman*-Bold, CMBX*. Mapping style make4ht->docx kerap menjatuhkan bold
    # judul; bold ditanam ulang dari bukti font PDF. Bebas kata.
    def font_is_bold(family):
        fam = re.sub(r'^[A-Z]{6}\+', '', family)    # buang prefix subset 'HRVNZZ+'
        return bool(re.search(r'(?:^|-)(?:medi(?:um)?|bold|semibold|demibold|'
                              r'extrabold|black|heavy)(?:$|-)|^cm(?:bx|bs)', fam, re.I))

    fpages = []                                     # per halaman: [(y_pt, lebar_pt, bold)]
    fonts = {}
    try:
        hxml = subprocess.run(['pdftohtml', '-xml', '-i', '-stdout', PDF],
                              capture_output=True, text=True, check=True).stdout
        for pno, chunk in enumerate(re.split(r'<page ', hxml)[1:]):
            if pno >= len(page_w):
                break
            scale = float(re.search(r'width="([\d.]+)"', chunk).group(1)) / page_w[pno]
            # id font GLOBAL: <fontspec> hanya dicetak pada halaman pertama
            # kemunculannya — akumulasi lintas halaman, jangan reset per chunk
            for i, f in re.findall(r'<fontspec id="(\d+)"[^>]*family="([^"]*)"',
                                   chunk):
                fonts[int(i)] = font_is_bold(f)
            fpages.append([(float(m.group(1)) / scale, float(m.group(2)) / scale,
                            fonts.get(int(m.group(3)), False))
                           for m in re.finditer(r'<text top="([\d.]+)" left="[\d.]+" '
                                                r'width="([\d.]+)" height="[\d.]+" '
                                                r'font="(\d+)"', chunk)])
    except Exception:
        fpages = []

    # \centering/\begin{center}/\hfill/macro apa pun dieksekusi engine -> baris hasilnya
    # rata tengah SECARA GEOMETRIS (titik). Blok = baris konten berurutan; baris
    # 'tabel/tab' (celah antar-kata >= 40pt: kolom tabel, nomor entri daftar di
    # kanan) MEMISAH blok — judul tepat di atas tabel tetap jadi blok sendiri.
    def set_center(raw):
        if '<w:numPr>' in raw or 'w:val="center"' in raw:
            return raw, False
        raw = re.sub(r'<w:jc [^>]*/>', '', raw)
        raw = re.sub(r'<w:ind [^>]*/>', '', raw)     # center: parindent tidak berlaku
        jc = '<w:jc w:val="center"/>'
        if '<w:pPr' not in raw:
            m = re.search(r'<w:p\b[^>]*>', raw)
            return raw[:m.end()] + '<w:pPr>' + jc + '</w:pPr>' + raw[m.end():], True
        m = re.search(r'<w:rPr[ />]|</w:pPr>', raw)
        pos = m.start() if m else raw.find('</w:pPr>')
        return raw[:pos] + jc + raw[pos:], True

    def set_bold(raw):
        """<w:b/> ke semua run paragraf (weight font PDF terbukti bold)."""
        cnt = [0]

        def repl(m):
            r = m.group(0)
            if '<w:b/>' in r:
                return r
            g = re.search(r'<w:rPr>(<w:rFonts[^>]*/>)?', r)
            if g:
                cnt[0] += 1
                return r[:g.end()] + '<w:b/>' + r[g.end():]
            g = re.match(r'<w:r\b[^>]*>', r)
            cnt[0] += 1
            return r[:g.end()] + '<w:rPr><w:b/></w:rPr>' + r[g.end():]

        new = re.sub(r'<w:r\b[^>]*>(?:(?!</w:r>).)*</w:r>', repl, raw, flags=re.S)
        return new, cnt[0] > 0

    def block_bold(pno, sb):
        """Rasio lebar teks ber-font bold pada blok (koordinat pdftohtml -> bbox)."""
        if pno >= len(fpages) or not fpages[pno]:
            return 0.0
        lo = min(L['y0'] for L in sb) - 6
        hi = max(L['y0'] for L in sb) + 6
        tot = bold = 0.0
        for top, width, isb in fpages[pno]:
            if lo <= top <= hi:
                tot += width
                bold += width if isb else 0.0
        return bold / tot if tot else 0.0

    n_center = n_bold = 0
    centered_log = []
    acur = 0
    # kolom teks GLOBAL (median antar halaman): margin per-halaman dari min/max
    # baris konten mudah bias — halaman daftar/tabel punya entri sampai ke kanan
    # sehingga pusatnya bergeser dan judulnya sendiri tampak 'tidak di tengah'.
    # Halaman badan dominan, mediannya stabil. Dokumen 2 kolom: statistik
    # PER-KOLOM terpisah — pusat halaman BUKAN pusat kolom; heading
    # 'I. INTRODUCTION' di tengah kolom kiri hanya dikenali terhadap pusat
    # kolomnya sendiri (dulu alignment oracle dimatikan total di 2 kolom
    # karena tanpa ini teks kolom kanan salah dikira center).
    def _median_cols(colname):
        pcs = []
        for pno, ln in enumerate(bpages):
            c = [L for L in ln
                 if L.get('col') == colname and not chrome_ln(L, pno)]
            if len(c) >= 3:
                cl = min(L['x0'] for L in c)
                cr = max(L['x1'] for L in c)
                pcs.append(((cl + cr) / 2, cr - cl))
        if not pcs:
            return None
        pcs.sort()
        return pcs[len(pcs) // 2]

    page_cols = []
    for pno, ln in enumerate(bpages):
        c = [L for L in ln if L.get('col', 'full') == 'full'
             and not chrome_ln(L, pno)]
        if len(c) >= 3:
            page_cols.append(((min(L['x0'] for L in c) + max(L['x1'] for L in c))
                              / 2, max(L['x1'] for L in c) - min(L['x0'] for L in c)))
    page_cols.sort()
    if page_cols:
        col_c, col_w = page_cols[len(page_cols) // 2]
    elif is_twocol and page_w:
        col_c, col_w = page_w[0] / 2.0, page_w[0] * 0.8   # pusat halaman
    else:
        col_c, col_w = 0.0, 1.0
    col_l = col_c - col_w / 2
    col_geo = ({'left': _median_cols('left'), 'right': _median_cols('right')}
               if is_twocol else {})
    for pno, lines in enumerate(bpages):
        content = [L for L in lines if not chrome_ln(L, pno)]
        if not content:
            continue
        blocks, cur = [], []
        for L in content:
            if L['gap'] >= 40:                      # tabel/tab: akhiri blok, buang baris
                if cur:
                    blocks.append(cur)
                cur = []
                continue
            cur.append(L)
        if cur:
            blocks.append(cur)
        for blk in blocks:
            # pecah sub-blok pada lonjakan mid (ganti kelompok perataan); baris
            # pendek yang diikuti jauh lebih lebar (judul DAFTAR GAMBAR <- entri
            # ber-leader); atau baris lebar yang diikuti baris pendek (blok surat
            # -> judul INTISARI). Kelompok perataan berganti di kedua arah.
            subs, sub, pm, pw = [], [], None, None
            for L in blk:
                w = L['x1'] - L['x0']
                mid = (L['x0'] + L['x1']) / 2
                if sub and ((pm is not None and abs(mid - pm) > 12) or
                            (pw is not None and pw < 0.45 * col_w and w > 1.8 * pw) or
                            (pw is not None and pw > 0.4 * col_w and w < 0.4 * col_w) or
                            (pw is not None and w < 0.45 * pw and w < 0.15 * col_w)):
                    subs.append(sub)
                    sub = []
                sub.append(L)
                pm, pw = mid, w
            if sub:
                subs.append(sub)
            for si, sb in enumerate(subs):
                # resolusi kolom sub-blok: semua baris HARUS satu kolom —
                # sub campur kiri/kanan/top (artefak penggabungan) tak dihakimi
                cols = {L.get('col', 'full') for L in sb}
                if len(cols) != 1:
                    continue
                ck = cols.pop()
                if ck in ('left', 'right'):
                    g = col_geo.get(ck)
                    if not g:
                        continue           # statistik kolom tak terbentuk
                    c_c, c_w = g
                elif ck == 'top':
                    c_c, c_w = page_w[pno] / 2.0, page_w[pno] * 0.8
                else:
                    c_c, c_w = col_c, col_w
                c_l = c_c - c_w / 2
                lefts = [L['x0'] - c_l for L in sb]
                mids = [(L['x0'] + L['x1']) / 2 for L in sb]
                med = sorted(mids)[len(mids) // 2]
                dev = max(abs(m - med) for m in mids)
                var = max(lefts) - min(lefts)
                maxw = max(L['x1'] - L['x0'] for L in sb)
                if dev > 4:
                    continue               # titik tengah tidak mengelompok (justify dsb.)
                if len(sb) == 1:
                    # baris tunggal harus SEMPIT & di pusat kolom. Baris rata
                    # tengah mustahil MULAI di dekat margin (x0 >= pusat - w/2),
                    # maka baris terakhir pendek paragraf rata-kiri yang kebetulan
                    # berakhir di pusat ditolak oleh syarat tepi kirinya.
                    if (maxw > 0.7 * c_w or abs(mids[0] - c_c) > 6
                            or lefts[0] < 0.12 * c_w):
                        continue
                else:
                    # blok ~ selebar kolom (>= 0.85 kolom) biasanya paragraf
                    # justify yang kebetulan mid-nya seimbang — tapi judul panjang
                    # yang benar-benar center presisi (mid == pusat kolom ±3pt di
                    # SEMUA barisnya) tetap boleh
                    tight = max(abs(m - c_c) for m in mids) <= 3
                    if (maxw > 0.85 * c_w and not tight) or abs(med - c_c) > 12:
                        continue
                    # baris di margin (indent kecil, varian sempit) = paragraf biasa
                    if min(lefts) <= 2 and var < 5:
                        continue
                    # rata tengah = tepi kiri bervariasi; blok sempit indent-stabil
                    # (mis. blok dedikasi di halaman judul) boleh bila jauh dari
                    # margin & mid-nya di sekitar pusat kolom
                    ok_narrow = (min(lefts) >= 25 and maxw <= 0.8 * c_w and
                                 abs(med - c_c) <= 12)
                    # judul lebar multi-baris (halaman judul): tepi kirinya nyaris
                    # seragam persis seperti justify, tapi mid-nya presisi di pusat
                    if not (var >= 5 or ok_narrow or (tight and min(lefts) > 2)):
                        continue
                # cocokkan: teks sub-blok, lalu GABUNGAN dengan sub-blok berikutnya
                # ("BAB II" + "TINJAUAN PUSTAKA" bisa terpecah oleh aturan lebar)
                tgt, blktext = None, ''
                nsub1 = len(norm(''.join(L['t'] for L in subs[si])))
                for take in (1, 2, 3):
                    if si + take > len(subs):
                        break
                    if take > 1 and nsub1 > 24:
                        break   # gabungan hanya untuk sub sangat pendek ('BAB II')
                    blktext = norm(''.join(L['t'] for s2 in subs[si:si + take]
                                           for L in s2))
                    if len(blktext) < 2:
                        continue           # 'by' (byline EN) tetap tertangkap via geometri
                    # jendela maju terbatas: urutan docx bisa beda dari PDF
                    # (front matter dipindah polish), tapi tidak ratusan paragraf —
                    # scan tanpa batas membuat satu salah-match melompatkan kursor
                    # jauh & meracuni semua halaman berikutnya
                    # pass 1 persis boleh jauh (judul asli bisa terdorong ratusan
                    # paragraf oleh entri daftar isi buatan polish); pass 2 prefix
                    # harus dekat — fuzzy, mudah salah sasaran. Pass 0 mundur:
                    # polish memindah INTISARI/ABSTRAK ke depan sehingga targetnya
                    # di belakang kursor — persis-sama aman dicari ke belakang.
                    for j in range(acur, min(acur + 600, len(idxs))):
                        if para_texts[idxs[j]] == blktext:
                            tgt = j
                            break
                    if tgt is None:
                        for j in range(acur - 1, -1, -1):
                            if para_texts[idxs[j]] == blktext:
                                tgt = j
                                break
                    if tgt is None:
                        for j in range(acur, min(acur + 80, len(idxs))):
                            t = para_texts[idxs[j]]
                            if t and len(blktext) >= 12 and (
                                    t.startswith(blktext[:16]) or
                                    blktext.startswith(t[:16])):
                                tgt = j
                                break
                    if tgt is not None:
                        break
                if tgt is None:
                    continue
                # make4ht memetakan \chapter ke paragraf bernomor (numPr) — pada
                # judul itu murni artefak struktur; buang agar bisa ditanam jc
                # (dan nomor tak di-drop numPr asli Word tak ikut tampil salah)
                segs[idxs[tgt]][1] = re.sub(
                    r'<w:numPr>.*?</w:numPr>|<w:numPr\s*/>', '',
                    segs[idxs[tgt]][1], flags=re.S)
                new, changed = set_center(segs[idxs[tgt]][1])
                if changed:
                    segs[idxs[tgt]][1] = new
                    n_center += 1
                    if len(centered_log) < 12:
                        centered_log.append(blktext[:34])
                if block_bold(pno, sb) >= 0.6:
                    new, ch = set_bold(segs[idxs[tgt]][1])
                    if ch:
                        segs[idxs[tgt]][1] = new
                        n_bold += 1
                acur = max(acur, tgt)   # match mundur tak menarik kursor mundur

    # ---------- 5. VERTICAL-SPACE oracle (jarak antar-baris dari koordinat-y PDF) ----------
    VGAP_MIN_PT, VGAP_MAX_PT = 6.0, 40.0

    def upsert_attr(raw, attr, tw):
        m = re.search(r'<w:spacing\b[^>]*/>', raw)
        if m:                                   # ubah nilai yang ada (mis. "0" dari LO)
            s = m.group(0)
            if f'{attr}="' in s:
                s = re.sub(attr + r'="\d+"', f'{attr}="{tw}"', s)
            else:
                s = s.replace('/>', f' {attr}="{tw}"/>')
            return raw[:m.start()] + s + raw[m.end():]
        el = f'<w:spacing {attr}="{tw}"/>'
        if '<w:pPr' not in raw:
            m = re.search(r'<w:p\b[^>]*>', raw)
            return raw[:m.end()] + '<w:pPr>' + el + '</w:pPr>' + raw[m.end():]
        # urutan skema pPr: spacing setelah pStyle/pageBreakBefore/tabs, sebelum ind/jc
        pos = None
        for pat in (r'<w:pStyle[^>]*/>', r'<w:pageBreakBefore[^>]*/>',
                    r'<w:tabs\b.*?</w:tabs>', r'<w:pPr[^>]*>'):
            for fm in re.finditer(pat, raw, re.S):
                if pos is None or fm.end() > pos:
                    pos = fm.end()
        return raw[:pos] + el + raw[pos:]

    # paragraf pertama di baris pertama sebuah tabel: XML antar-paragraf berisi <w:tbl>
    # yang belum tertutup. w:before di paragraf dalam sel TIDAK memberi jarak di atas
    # tabel di Word — jarak itu ditanam sebagai w:after paragraf terakhir sebelum tabel.
    tbl_first = {i for i in range(1, len(segs)) if segs[i][0] == 'para'
                 and '<w:tbl>' in segs[i - 1][1] and '</w:tbl>' not in segs[i - 1][1]}

    def strip_firstline(raw):
        """Buang w:firstLine/hanging dari w:ind (baris pertama paragraf terbukti
        mulai DI MARGIN menurut PDF — mis. baris kata kunci, bukan parindent)."""
        m = re.search(r'<w:ind\b[^>]*/>', raw)
        if not m or 'firstLine' not in m.group(0):
            return raw
        keep = [a for a in re.findall(r'w:\w+="[^"]*"', m.group(0))
                if not a.startswith('w:firstLine') and not a.startswith('w:hanging')]
        el = f'<w:ind {" ".join(keep)}/>' if keep else ''
        return raw[:m.start()] + el + raw[m.end():]

    # (geometri per-baris bpages sudah diurai di bagian 4 — dipakai ulang di sini)
    def has_native_before(raw):
        """True bila paragraf sudah membawa w:before native (marker t2dcfg ->
        fix_odt -> LibreOffice). LO menulis literal "0" bila tak ada, jadi nilai
        >= 1 = pasti hasil native. Native MENANG: oracle tak menimpanya."""
        m = re.search(r'<w:spacing\b[^>]*/>', raw)
        return bool(m and re.search(r'w:before="[1-9]\d*"', m.group(0)))

    n_vgap = n_vbig = n_native = 0
    vgap_log = []
    vcur = 0
    for pno, lines in enumerate(bpages):
        # kursor tak boleh tertinggal di halaman sebelumnya: halaman tanpa
        # satu pun celah >= 6pt (mis. DAFTAR ISI 63 entri berjarak seragam)
        # membekukan vcur di dalamnya; halaman-halaman berikut lalu mencari
        # target DI DALAM daftar itu dan menimpa entri daftar dengan
        # w:before judul bab (regresi v0.4.5). Awal halaman P dari oracle
        # page-break (bagian 3) menjadi ikatan bawah vcur.
        fl = floors.get(pno + 1, 0)
        if fl > vcur:
            vcur = fl
        content = [L for L in lines if not chrome_ln(L, pno)]
        if len(content) < 2:
            continue
        page_left = min(L['x0'] for L in content)   # margin kiri teks halaman ini
        gaps = [b['y0'] - a['y1'] for a, b in zip(content, content[1:])]
        normal = sorted(gaps)[len(gaps) // 2]   # rata baris normal halaman ini
        for a, b, g in zip(content, content[1:], gaps):
            extra = g - normal
            if extra < VGAP_MIN_PT:
                continue
            if extra >= VGAP_MAX_PT:
                n_vbig += 1                     # area gambar/tabel tanpa teks — tak terukur
                continue
            ln = norm(b['t'])
            if len(ln) < 2:
                continue                       # 'by' (abstract EN) tetap tertangkap via equality
            tgt = _find_line_target(ln, para_texts, idxs, vcur)
            if tgt is None:
                continue
            tw = int(round(extra * 20))
            if idxs[tgt] in tbl_first:
                q = prev_nonempty(tgt)          # jarak sebelum tabel -> w:after sebelumnya
                if q is not None:
                    segs[idxs[q]][1] = upsert_attr(segs[idxs[q]][1], 'w:after', tw)
            elif has_native_before(segs[idxs[tgt]][1]):
                # HIBRIDA native-menang: w:before sudah dari marker \vspace/\vskip
                # asli — jangan ditimpa oracle, dan 'after' pendahulu JANGAN
                # dinolkan (native before + after menjumlah, meniru \vspace +
                # \parskip LaTeX). Oracle tetap mengisi paragraf tanpa marker
                # (\addvspace, \vfill, \\[X] intra-paragraf).
                n_native += 1
            else:
                segs[idxs[tgt]][1] = upsert_attr(segs[idxs[tgt]][1], 'w:before', tw)
                # gap PDF = SATU jarak (semantik \vskip): milik 'before' paragraf
                # berikut — nol-kan 'after' pendahulunya agar tidak dobel (mis.
                # after=240 dari aturan surat typography + before terukur)
                q0 = prev_nonempty(tgt)
                if q0 is not None and q0 != tgt:
                    segs[idxs[q0]][1] = upsert_attr(segs[idxs[q0]][1], 'w:after', 0)
                # baris pertama paragraf mulai DI MARGIN (paragraf parindent nyata
                # mulai ~35pt dari margin) → firstLine tidak berlaku (mis. kata kunci)
                if b['x0'] - page_left < 15:
                    segs[idxs[tgt]][1] = strip_firstline(segs[idxs[tgt]][1])
            n_vgap += 1
            if len(vgap_log) < 10:
                vgap_log.append(f'{ln[:18]}(+{extra:.0f}pt)')
            vcur = tgt

    doc = ''.join(v for _, v in segs)

    # ---------- 6. PANEN HEADER/FOOTER + nomor halaman (field PAGE) ----------
    # Baris berulang di zona atas/bawah halaman = running header/footer kelas
    # APA PUN (\markboth, fancyhdr, scrlayer, macro .cls — dibaca dari EFEK
    # PDF, bukan nama makro). Nomor halaman dipisah dari teks lalu ditanam
    # ulang sebagai field PAGE (cached result = nomor PDF); posisi kiri/tengah/
    # kanan, varian halaman pertama (titlePg) dan ganjil-genap
    # (evenAndOddHeaders) diukur dari geometri, bukan dikonfigurasi. Ukuran
    # font header = tinggi baris terukur. Bila LibreOffice sudah membawa
    # header/footer sendiri, panenan dilewati (tidak menimpa).
    n_hf = 0
    hf_log = []
    if '<w:headerReference' not in doc and '<w:footerReference' not in doc:
        def esc(s):
            return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

        def zone(lines, where, pno):
            """Baris teks di ZONA header/footer. Dengan probe: batas GEOMETRIS
            (atas body-top / bawah body-bottom — baris di sana sudah dinyatakan
            chrome oleh chrome_ln bila teksnya tak ada di DOCX). Tanpa probe:
            fallback turunan konten (atas baris konten pertama / di bawah
            terakhir). pno WAJIB parameter — closure ke variabel loop lain
            mengambil nilai basi (sisa iterasi vgap = halaman terakhir)."""
            if body_top is not None:
                if where == 'top':
                    return [L for L in lines
                            if L['t'] and L['y1'] <= body_top - 2]
                return [L for L in lines if L['t'] and L['y0'] >= body_bot + 2]
            content = [L for L in lines if not chrome_ln(L, pno)]
            if not content:
                return []
            if where == 'top':
                lim = min(L['y0'] for L in content)
                return [L for L in lines if L['t'] and L['y1'] <= lim - 2]
            lim = max(L['y1'] for L in content)
            return [L for L in lines if L['t'] and L['y0'] >= lim + 2]

        def rec_of(pno, zl, where):
            """Resep satu halaman: teks (tanpa nomor), posisi nomor, perataan,
            tinggi baris (ukuran font), jarak dari tepi halaman."""
            if not zl:
                return {'text': '', 'side': None, 'align': 'left', 'h': 0.0,
                        'dist': None}
            text = ' '.join(L['t'] for L in zl).strip()
            side, txt = _strip_pageno(text, pno + 1)
            if txt and norm(txt) in para_norms:
                # teks ada di badan DOCX = KONTEN (judul yang ditarik
                # \\vspace*{-...} melewati body-top dsb.), bukan running
                # header — pelindung utama zona geometris
                return {'text': '', 'side': None, 'align': 'left', 'h': 0.0,
                        'dist': None}
            x0 = min(L['x0'] for L in zl)
            x1 = max(L['x1'] for L in zl)
            mid = (x0 + x1) / 2
            if not txt and re.fullmatch(
                    r'[\divxlcm\s]+', re.sub(r'\s+', '', text) or ' '):
                # baris nomor TUNGGAL — posisinya diukur dari geometri, bukan
                # dari posisi token (nomor tengah footer _strip_pageno
                # melabelinya 'right' karena token terakhir)
                side = 'center' if abs(mid - col_c) <= 18 else \
                    ('right' if mid > col_c else 'left')
            align = 'left'
            if txt and side == 'left':
                align = 'right'                  # teks di kanan, nomor di kiri
            elif txt and abs(mid - col_c) <= 18 and (x1 - x0) < 0.6 * col_w:
                align = 'center'
            elif not txt and side == 'right':
                align = 'right'
            elif not txt and side == 'center':
                align = 'center'
            if where == 'top':
                dist = zl[0]['y0']
            else:
                dist = page_h[pno] - max(L['y1'] for L in zl)
            return {'text': txt, 'side': side, 'align': align,
                    'h': max(L['y1'] - L['y0'] for L in zl),
                    'dist': max(240, min(3600, int(round(dist * 20))))}

        def variants(recs):
            """Klasifikasi varian terukur: default = mayoritas halaman BER-
            header (>= 30%); halaman 1 beda -> first (titlePg); mayoritas
            ganjil != mayoritas genap -> evenAndOddHeaders."""
            def k(r):
                return (norm(r['text']), r['side'] or '', r['align'])

            def maj(rs, lo):
                c = Counter(k(r) for r in rs)
                if not c:
                    return None
                mk, mc = c.most_common(1)[0]
                if mc < lo:
                    return None
                return next(r for r in rs if k(r) == mk)

            dflt = maj([r for r in recs if r['text'] or r['side']], min_rep)
            first = None
            if dflt is None:
                filled = [r for r in recs if r['text'] or r['side']]
                if not filled or total < 2:
                    return None
                # TANPA repetisi (header beda-per-halaman / paper pendek) —
                # kandidat sudah lolos dua saringan: zona GEOMETRIS (probe)
                # + teks tak-ada-di-badan-DOCX. Putusan per paritas.
                odd_f = maj(recs[0::2], 1)
                even_f = maj(recs[1::2], 1)
                odd_f = odd_f if (odd_f and (odd_f['text'] or odd_f['side'])) \
                    else None
                even_f = even_f if (even_f and (even_f['text']
                                                or even_f['side'])) else None
                if odd_f and even_f:
                    if k(odd_f) != k(even_f):
                        # \leftmark/\rightmark twoside -> evenAndOddHeaders
                        return {'dflt': odd_f, 'first': None, 'odd': odd_f,
                                'even': even_f, 'eo': True}
                    dflt = odd_f            # kedua paritas sama
                elif odd_f or even_f:
                    dflt = odd_f or even_f  # satu paritas ber-header saja
                else:
                    dflt = filled[0]        # teks tunggal lintas paritas
            first = recs[0] if k(recs[0]) != k(dflt) else None
            odd = maj(recs[2::2], max(2, int(total * 0.15)))
            even = maj(recs[1::2], max(2, int(total * 0.15)))
            eo = bool(odd and even and k(odd) != k(even))
            return {'dflt': dflt, 'first': first,
                    'odd': odd if eo else None, 'even': even if eo else None,
                    'eo': eo}

        hdr = variants([rec_of(p, zone(ln, 'top', p), 'top')
                        for p, ln in enumerate(bpages)])
        ftr = variants([rec_of(p, zone(ln, 'bottom', p), 'bottom')
                        for p, ln in enumerate(bpages)])

        sect_all = re.findall(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', doc, re.S)
        tabw = 0
        if sect_all:
            s0 = sect_all[-1]
            mpw = re.search(r'<w:pgSz[^>]*\bw:w="(\d+)"', s0)
            ml = re.search(r'\bw:left="(\d+)"', s0)
            mr = re.search(r'\bw:right="(\d+)"', s0)
            if mpw and ml and mr:
                tabw = int(mpw.group(1)) - int(ml.group(1)) - int(mr.group(1))

        def register(kind, idx, xml):
            name = f'word/{kind}{idx}.xml'
            data[name] = xml.encode('utf-8')
            ctype = ('application/vnd.openxmlformats-officedocument.'
                     f'wordprocessingml.{kind}+xml')
            ct = data['[Content_Types].xml'].decode('utf-8')
            if f'/{name}"' not in ct:
                ct = ct.replace('</Types>', f'<Override PartName="/{name}" '
                                f'ContentType="{ctype}"/></Types>')
                data['[Content_Types].xml'] = ct.encode('utf-8')
            rid = f'rIdT2d{kind[0]}{idx}'
            rels = data['word/_rels/document.xml.rels'].decode('utf-8')
            rels = rels.replace(
                '</Relationships>',
                f'<Relationship Id="{rid}" Type="http://schemas.'
                f'openxmlformats.org/officeDocument/2006/relationships/{kind}" '
                f'Target="{kind}{idx}.xml"/></Relationships>')
            data['word/_rels/document.xml.rels'] = rels.encode('utf-8')
            return rid

        RPR = lambda sz: (f'<w:rPr><w:rFonts w:ascii="Times New Roman" '
                          f'w:hAnsi="Times New Roman"/><w:sz w:val="{sz}"/>'
                          f'<w:szCs w:val="{sz}"/></w:rPr>')

        def hf_para(r, tabw):
            """Paragraf header/footer dari resep terukur — teks + field PAGE
            di posisi nomornya (tab kanan utk header klasik kiri+nomor).
            Resep kosong (halaman pertama tanpa header) -> <w:p/> hampa."""
            sz = max(12, min(28, int(round(r['h'] * 2)))) if r['h'] else 16
            page = (f'<w:fldSimple w:instr=" PAGE "><w:r>{RPR(sz)}'
                    f'<w:t>1</w:t></w:r></w:fldSimple>')
            ppr = ''
            if r['side'] == 'right' and tabw:
                ppr += f'<w:tabs><w:tab w:val="right" w:pos="{tabw}"/></w:tabs>'
            jc = {'center': '<w:jc w:val="center"/>',
                  'right': '<w:jc w:val="right"/>', 'left': ''}[r['align']]
            if jc:
                ppr += jc
            text_run = ('' if not r['text'] else
                        f'<w:r>{RPR(sz)}<w:t xml:space="preserve">'
                        f'{esc(r["text"])}</w:t></w:r>')
            tab_run = ('<w:r><w:tab/></w:r>'
                       if r['side'] == 'right' and r['text'] and tabw else '')
            if r['side'] == 'left':
                runs = page + text_run       # nomor kiri, teks mengikuti
            else:
                runs = text_run + tab_run + (page if r['side'] else '')
            if not runs:
                return '<w:p/>'
            return f'<w:p><w:pPr>{ppr}</w:pPr>{runs}</w:p>'

        def hf_xml(paras, kind):
            tag = 'hdr' if kind == 'header' else 'ftr'
            return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<w:{tag} xmlns:w="http://schemas.openxmlformats.org/'
                    f'wordprocessingml/2006/main">{"".join(paras)}</w:{tag}>')

        def add_titlepg(s):
            """titlePg = sesudah cols/formProt, sebelum vAlign/textDirection/
            docGrid (urutan skema CT_SectPr)."""
            if '<w:titlePg' in s:
                return s
            m = re.search(r'<w:(?:vAlign|noEndnote|textDirection|biDi|'
                          r'rtlGutter|docGrid|printerSettings)\b', s)
            at = m.start() if m else s.find('</w:sectPr>')
            return s[:at] + '<w:titlePg/>' + s[at:]

        plans = []
        for kind, var in (('header', hdr), ('footer', ftr)):
            if not var:
                continue
            specs = [('default', var['odd'] if var['eo'] else var['dflt'])]
            if var['eo']:
                specs.append(('even', var['even']))
            if var['first'] is not None:
                specs.append(('first', var['first']))
            refs = [(kind, typ, register(kind, i, hf_xml([hf_para(rec, tabw)],
                                                         kind)))
                    for i, (typ, rec) in enumerate(specs, 1)]
            plans.append((kind, refs, var))

        if plans:
            # namespace r wajib di root utk r:id headerReference
            if 'xmlns:r=' not in doc[:doc.find('<w:body>')]:
                doc = doc.replace(
                    '<w:document ',
                    '<w:document xmlns:r="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships" ', 1)

            def ins_refs(m):
                s = m.group(0)
                if '<w:headerReference' in s or '<w:footerReference' in s:
                    return s
                allr = ''.join(f'<w:{k}Reference w:type="{t}" r:id="{rid}"/>'
                               for k, t, rid in refs_all)
                # headerReference/footerReference = anak TERAWAL sectPr
                # (urutan skema CT_SectPr, sebelum footnotePr)
                start = s.index('>', s.index('<w:sectPr')) + 1
                return s[:start] + allr + s[start:]

            refs_all = [r for _, rs, _ in plans for r in rs]
            doc = re.sub(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', ins_refs, doc,
                         flags=re.S)

            # titlePg milik SECTION PEMBUKA (memuat halaman 1)
            if any(v['first'] is not None for _, _, v in plans):
                mfirst = re.search(r'<w:sectPr\b[^>]*>.*?</w:sectPr>', doc, re.S)
                doc = (doc[:mfirst.start()] + add_titlepg(mfirst.group(0))
                       + doc[mfirst.end():])

            # jarak header/footer pgMar = posisi terukur PDF
            for kind, var in (('header', hdr), ('footer', ftr)):
                if not var or var['dflt']['dist'] is None:
                    continue
                attr = f'w:{kind}'
                val = var['dflt']['dist']

                def upd(m):
                    s = m.group(0)
                    if f'{attr}="' in s:
                        return re.sub(attr + r'="\d+"', f'{attr}="{val}"', s)
                    return s.replace('/>', f' {attr}="{val}"/>')

                doc = re.sub(r'<w:pgMar\b[^>]*/>', upd, doc)

            # header ganjil != genap -> settings.xml evenAndOddHeaders
            # (sebelum w:compat bila ada — urutan skema CT_Settings)
            if any(v['eo'] for _, _, v in plans):
                st = data.get('word/settings.xml')
                if st is not None:
                    s = st.decode('utf-8')
                    if '<w:evenAndOddHeaders' not in s:
                        mc = re.search(r'<w:compat\b[^>]*/?>', s)
                        at = mc.start() if mc else s.rfind('</w:settings>')
                        s = s[:at] + '<w:evenAndOddHeaders/>' + s[at:]
                        data['word/settings.xml'] = s.encode('utf-8')

            n_hf = len(plans)
            hf_log = []
            for kind, var in (('header', hdr), ('footer', ftr)):
                if var:
                    varn = ' (+first)' if var['first'] is not None else ''
                    varn += ' (+even/odd)' if var['eo'] else ''
                    hf_log.append(f'{kind}: "{var["dflt"]["text"][:32]}"'
                                  f'{varn}')

    data['word/document.xml'] = doc.encode('utf-8')
    with zipfile.ZipFile(DST, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, b in data.items():
            z.writestr(n, b)

    print(f'[graft] PDF oracle: {total} halaman -> {total-1} batas')
    print(f'[graft] page-break ditanam : {n_break}')
    print(f'[graft] batas mid-paragraf : {n_mid} (dilewati — paragraf tidak dipotong)')
    print(f'[graft] tidak ketemu       : {n_miss} (halaman {missed})')
    print(f'[graft] rata tengah (PDF)  : {n_center} paragraf')
    print(f'[graft] judul bold (font)  : {n_bold} paragraf')
    if centered_log:
        print(f'[graft] contoh             : {", ".join(centered_log)}')
    print(f'[graft] jarak vertikal PDF : {n_vgap} paragraf '
          f'({n_native} native dibiarkan)')
    if vgap_log:
        print(f'[graft] contoh jarak       : {", ".join(vgap_log)}')
    print(f'[graft] jarak >= 40pt      : {n_vbig} dilewati (area gambar/tabel)')
    for line in hf_log:
        print(f'[graft] header/footer      : {line} (field PAGE dari oracle)')


def main(argv=None):
    a = sys.argv[1:] if argv is None else argv
    if len(a) < 3:
        sys.exit('pemakaian: graft <oracle.pdf> <in.docx> <out.docx> [file.toc]')
    run(a[0], a[1], a[2], a[3] if len(a) > 3 else '')

if __name__ == '__main__':
    main()
