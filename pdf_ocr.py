# -*- coding: utf-8 -*-
"""pdf_ocr.py — PDF を本文検索に載せる（テキスト抽出 ／ 画像PDFは OCR）。

ファイル一覧が吐いた PDF のパス一覧を受け取り、1本ずつ次を判定して処理する:
  digital … 既にテキストを持つ PDF → そのまま抜く（0.05秒前後）
  scan    … 画像だけの PDF        → OCR する（1ページ1.1秒前後・dpi200。ページを分けて同時に読む）

判定はページごと。文字の入ったページと画像のページが混ざった PDF は、画像のページだけ OCR する
（読んだページには印を残すので、文字の少ない写真のページを次の回にまた読むことはない）。
--window を付けると進み具合の小さな窓（中止ボタン付き）が出る。失敗が無ければ黙って閉じる。

読み取りは NDLOCR-Lite（国立国会図書館・CC BY 4.0・手元で動く）。このファイルの隣の ndlocr/ に
専用の venv（ndlocr-lite）と models/ を置く。4文字の言葉で探して当たる割合の実測（手元の文書）:
  横書き・スキャン風  NDLOCR-Lite 97%  / Tesseract 93%
  縦書き              NDLOCR-Lite 98%〜 / Tesseract 9%以下（列を横切って読んでしまう）
ndlocr/ が無いパソコンでは Tesseract（PyMuPDF 内蔵）で読む。

本文の置き場は2通り。既定（--index）を勧める:
  --index 索引.tsv … 全PDFの本文を索引1本に畳む。PDFごとの .txt を作らないので、
                     ファイル一覧に影のファイルが並ばない。grep はこの1本だけ読む。
  --txt-dir DIR    … 1本ずつ <元の名前>.pdf.txt を書く（外部ツールに食わせたいとき）。
  どちらも付けず --replace だけなら、本文は PDF 自身の中にだけ入る（.txt は作らない）。

索引の1行は「PDFパス <TAB> ページ <TAB> 本文」。ヒットした行だけで、どのPDFの
何ページかが分かる。先頭が「#」の行は各PDFの見出し（パスと更新日時）で、
これが差分判定の台帳を兼ねる（別の状態ファイルは持たない）。
PDF を読む必要はない ── テキスト層を足しても PDF は圧縮されたバイナリのままで、
中身はフォントのグリフ番号なので、grep からはどのみち読めない。

使い方:
  py pdf_ocr.py --list pdf一覧.txt --index 索引.tsv          # 索引を作る・更新する
  py pdf_ocr.py A.pdf B.pdf --index 索引.tsv                 # 直接指定
  py pdf_ocr.py --list pdf一覧.txt --dry-run                 # 判定だけ（内訳が出る）
  py pdf_ocr.py --list pdf一覧.txt --index 索引.tsv --replace # 原本も検索可能PDFに

--replace / --out-dir を付けると「Ctrl+F の効く PDF」も同じ一度の OCR で作る。
元のページに不可視の文字を重ねるだけなので、画質も容量もほぼ変わらない。

OCR の実体は3通り。既定は ndlocr/ があれば 1 つ目、無ければ 2 つ目:
  ndl      … NDLOCR-Lite。読み取り役を 2 つ立てたままにして、ページを順に渡す（起こすのは 1 回）。
  pymupdf  … PyMuPDF 内蔵の Tesseract。Ghostscript も ocrmypdf も要らない。
  ocrmypdf … 使い慣れている場合の代替（--engine ocrmypdf）。別途 Ghostscript が要る。

既定は非破壊で、PDF には一切触らず .txt だけを書く。
--replace は原本を書き換える。更新日時は os.utime で書き戻すので、ファイル一覧の
日付順は保たれる（ここを外すと10年分の時系列が一日で潰れる）。

言語データ(tessdata)の探し先は次の順。ASCII のみのパスに置くこと:
  1. 環境変数 TESSDATA_PREFIX
  2. このスクリプトの1つ上の tessdata/
  3. C:\\tmp\\tessdata
  4. C:\\Program Files\\Tesseract-OCR\\tessdata
※ MuPDF 内蔵の Tesseract は日本語を含むパスの tessdata を開けない。置き場所が
   非ASCII だった場合は %TEMP% に写してから使う（下の ascii_tessdata）。
"""
import argparse
import concurrent.futures as futures
import hashlib
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time

if sys.stdout is None:                      # pyw（窓だけで起こす）には出力先が無い
    sys.stdout = open(os.devnull, 'w', encoding='utf-8')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w', encoding='utf-8')
if sys.stdout.encoding and sys.stdout.encoding.lower() != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

_print_lock = threading.Lock()
_counter = {'n': 0}
LANG_FILES = ('jpn', 'jpn_vert', 'eng', 'osd')

NDL_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ndlocr')
NDL_PYTHON = os.path.join(NDL_DIR, 'venv', 'Scripts', 'python.exe')
NDL_MODELS = {
    'det_weights': 'deim-s-1024x1024-261124.onnx',
    'rec_weights30': 'parseq-ndl-24x256-30-tiny-499epoch-261124.onnx',
    'rec_weights50': 'parseq-ndl-24x384-50-tiny-278epoch-261124.onnx',
    'rec_weights': 'parseq-ndl-24x768-100-tiny-153epoch-261124.onnx',
}


OCR_MARK = 'PdfOcrDone'                     # 読んだページに残す印
_log = {'file': None}
_state = {'line': ''}                       # 窓に出す今の 1 行
_stop = threading.Event()                   # 中止
_children = set()                           # 動いている子プロセス
_lock_handle = []


class Cancelled(Exception):
    pass


def log_line(msg):
    with _print_lock:
        print(msg, flush=True)
        if _log['file']:
            _log['file'].write(msg + '\n')
            _log['file'].flush()


def take_lock():
    """原本を書き換える回は同時に 1 つだけ。先に動いていれば False。"""
    if os.name != 'nt':
        return True
    import ctypes
    k32 = ctypes.WinDLL('kernel32', use_last_error=True)
    k32.CreateMutexW.restype = ctypes.c_void_p
    handle = k32.CreateMutexW(None, False, 'Local\\pdf_ocr_replace')
    if ctypes.get_last_error() == 183:      # ERROR_ALREADY_EXISTS
        return False
    _lock_handle.append(handle)
    return True


def read_list(path):
    """パス一覧を読む。UTF-8(BOM可) → CP932 の順で試す。空行と # 始まりは無視。"""
    for enc in ('utf-8-sig', 'cp932'):
        try:
            with open(path, 'r', encoding=enc) as f:
                raw = f.read()
            break
        except UnicodeDecodeError:
            continue
    else:
        raise SystemExit(f'一覧ファイルの文字コードが読めません: {path}')
    out = []
    for line in raw.splitlines():
        line = line.strip().strip('"')
        if line and not line.startswith('#'):
            out.append(line)
    return out


def find_tessdata():
    here = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.environ.get('TESSDATA_PREFIX'),
                 os.path.join(here, 'tessdata'),               # 道具フォルダの中（引っ越しは丸ごと1個）
                 os.path.join(os.path.dirname(here), 'tessdata'),
                 r'C:\tmp\tessdata',
                 r'C:\Program Files\Tesseract-OCR\tessdata'):
        if cand and os.path.isdir(cand) and os.path.exists(os.path.join(cand, 'eng.traineddata')):
            return cand
    return None


def ascii_tessdata(path):
    """MuPDF 内蔵 Tesseract は非ASCIIパスの tessdata を開けない。必要なら %TEMP% に写す。"""
    if path is None or path.isascii():
        return path
    dst = os.path.join(tempfile.gettempdir(), 'pdf_ocr_tessdata')
    os.makedirs(dst, exist_ok=True)
    for name in LANG_FILES:
        src = os.path.join(path, name + '.traineddata')
        out = os.path.join(dst, name + '.traineddata')
        if os.path.exists(src) and not os.path.exists(out):
            shutil.copyfile(src, out)
    return dst


def txt_path_for(pdf, txt_dir):
    """既定は PDF の隣に <名前>.pdf.txt。--txt-dir 指定時はフルパスを # で畳んで置く。"""
    if not txt_dir:
        return pdf + '.txt'
    flat = os.path.abspath(pdf).replace(':', '').replace('\\', '#').replace('/', '#')
    return os.path.join(txt_dir, flat + '.txt')


def extract_text(pdf, min_chars):
    """既にテキストを持つか判定しつつ抜く。(本文, ページ数, テキストありか)。"""
    text, pages = '', 0
    try:
        import pymupdf
        with pymupdf.open(pdf) as doc:
            pages = doc.page_count
            text = '\f'.join(p.get_text().replace('\f', ' ') for p in doc)     # \f はページの区切り
    except ImportError:
        from pypdf import PdfReader
        reader = PdfReader(pdf)
        pages = len(reader.pages)
        chunks = []
        for page in reader.pages:
            try:
                chunks.append(page.extract_text() or '')
            except Exception:
                chunks.append('')
        text = '\f'.join(chunks)
    body = ''.join(text.split())
    return text, pages, (pages > 0 and len(body) >= min_chars * pages)


def pages_to_ocr(pdf, texts, min_chars):
    """OCR が要るページ（0 始まり）＝文字がほとんど無く、絵か線があり、まだ読んだ印が無い。"""
    need = [i for i, t in enumerate(texts) if len(''.join(t.split())) < min_chars]
    if not need:
        return []
    try:
        import pymupdf
    except ImportError:
        return need
    with open(pdf, 'rb') as f:
        data = f.read()
    with pymupdf.open(stream=data, filetype='pdf') as doc:
        return [i for i in need
                if doc.xref_get_key(doc[i].xref, OCR_MARK)[0] == 'null'
                and (doc[i].get_images() or doc[i].get_drawings())]


def restore_times(path, st):
    """更新日時に加えて「作成日時」も書き戻す。

    os.utime が触れるのは更新／アクセス日時だけで、作成日時は残らない。NTFS の
    トンネリングでたまたま維持されることがあるが、15秒の窓に依存する当てにならない
    挙動なので、Windows API (SetFileTime) で明示的に戻す。
    """
    os.utime(path, (st.st_atime, st.st_mtime))
    if os.name != 'nt':
        return
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.WinDLL('kernel32', use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD,
                                wintypes.HANDLE]
    k32.SetFileTime.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 3
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    handle = k32.CreateFileW(path, 0x100, 0, None, 3, 0x02000000, None)   # FILE_WRITE_ATTRIBUTES
    if handle == ctypes.c_void_p(-1).value:
        return
    try:
        val = int(st.st_ctime * 10_000_000) + 116444736000000000          # FILETIME は 1601 起点
        ft = wintypes.FILETIME(val & 0xFFFFFFFF, val >> 32)
        k32.SetFileTime(handle, ctypes.byref(ft), None, None)
    finally:
        k32.CloseHandle(handle)


def fingerprint(path, chunk=262144):
    """中身の指紋。サイズ＋先頭/末尾 256KB の SHA1。

    索引の鍵をパスにすると、PDF を動かしただけで作り直しになる。指紋で引けば
    移動・改名は「行き先の名札を書き替えるだけ」で済み、OCR は二度と走らない。
    全体を読まないので 20MB でも数ミリ秒。
    """
    size = os.path.getsize(path)
    h = hashlib.sha1(str(size).encode())
    with open(path, 'rb') as f:
        h.update(f.read(chunk))
        if size > chunk * 2:
            f.seek(-chunk, os.SEEK_END)
            h.update(f.read(chunk))
    return h.hexdigest()[:16]


def load_index(path):
    """索引を {PDFパス: [更新日時, [行], 指紋]} で読む。索引そのものが台帳を兼ねる。"""
    blocks = {}
    if not path or not os.path.exists(path):
        return blocks
    cur = None
    with open(path, 'r', encoding='utf-8', errors='replace') as f:
        for line in f:
            line = line.rstrip('\n')
            if line.startswith('#\t'):
                cols = line.split('\t')
                if len(cols) >= 3:
                    cur = cols[1]
                    blocks[cur] = [float(cols[2]), [], cols[3] if len(cols) > 3 else '']
                    continue
            if cur is not None and line:
                blocks[cur][1].append(line)
    return blocks


def save_index(path, blocks):
    tmp = path + '.new'
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(tmp, 'w', encoding='utf-8', newline='\n') as f:
        for pdf in sorted(blocks):
            mtime, lines, fp = blocks[pdf]
            f.write(f'#\t{pdf}\t{mtime}\t{fp}\n')   # 見出し行。検索には引っかからない
            for ln in lines:
                f.write(ln + '\n')
    os.replace(tmp, path)


def relabel(lines, old_pdf, new_pdf):
    """再利用する行の先頭（PDFパス欄）だけ新しい場所に書き替える。"""
    if old_pdf == new_pdf:
        return lines
    cut = len(old_pdf)
    return [new_pdf + ln[cut:] if ln.startswith(old_pdf) else ln for ln in lines]


CHUNK = 200


def _circled_map():
    """丸囲み数字 → 普通の数字の対応表を作る。

    OCR は算用数字をよく丸囲みと読み違える（実測: 「令和8年3月」→「令和⑧年③月」）。
    そのままだと「令和8年」で検索しても当たらないので、索引に載せる前に直す。
    """
    m = {ord('⓪'): '0'}
    for base, start, end in ((0x2460, 1, 20),      # ①〜⑳
                             (0x24EB, 11, 20),     # ⓫〜⓴（黒丸）
                             (0x2776, 1, 10),      # ❶〜❿
                             (0x2780, 1, 10),      # ➀〜➉
                             (0x278A, 1, 10),      # ➊〜➓
                             (0x3251, 21, 35),     # ㉑〜㉟
                             (0x32B1, 36, 50)):    # ㊱〜㊿
        for i, v in enumerate(range(start, end + 1)):
            m[base + i] = str(v)
    return m


CIRCLED = _circled_map()


def normalize(text):
    """索引・.txt に載せる前の文字直し。今は丸囲み数字を普通の数字に戻すだけ。"""
    return text.translate(CIRCLED)


def to_block(pdf, text):
    """本文を「PDFパス <TAB> ページ <TAB> 本文」の行に畳む。ヒット行だけで出所が分かる。

    元の改行をそのまま行にしてはいけない。HTML から起こしたレポート等は文字が1つずつ
    座標指定で置かれており、抜くと1文字ずつ改行が入る。そのまま索引にすると1文字1行になり、
    語をまたぐ検索が一切当たらなくなる（実測: 12ページで625行・平均5.0字・6割が1〜2字）。
    ページ単位で1本に繋いでから CHUNK 字で区切る。日本語に空白を挟むと語が割れて
    検索に当たらないので、繋ぎ目に空白を入れるのは英数字どうしのときだけ。
    """
    lines = []
    for no, page in enumerate(normalize(text).split('\f'), 1):
        buf = ''
        for ln in page.splitlines():
            ln = ' '.join(ln.split())
            if not ln:
                continue
            if buf and buf[-1].isascii() and buf[-1].isalnum() \
                    and ln[0].isascii() and ln[0].isalnum():
                buf += ' ' + ln
            else:
                buf += ln
        for i in range(0, len(buf), CHUNK):
            chunk = buf[i:i + CHUNK]
            if chunk:
                lines.append(f'{pdf}\t{no}\t{chunk}')
    return lines


def write_txt(path, text):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, 'w', encoding='utf-8', newline='\n') as f:
        f.write(normalize(text))


def ocr_range(pdf, numbers, lang, dpi, tessdata):
    """numbers のページ（0 始まり）を OCR して [[番号, 本文, [[x0, y0, x1, y1, 語], ...]], ...]。

    OCR の語座標は元ページの座標系で返るため、変換は要らない。子プロセスの中で動く。
    """
    import pymupdf
    with open(pdf, 'rb') as f:                     # パスの日本語を避けてバイト列で開く
        data = f.read()
    out = []
    with pymupdf.open(stream=data, filetype='pdf') as doc:
        for no in numbers:
            tp = doc[no].get_textpage_ocr(language=lang, dpi=dpi, full=True, tessdata=tessdata)
            out.append([no, tp.extractText().rstrip('\n'), [w[:5] for w in tp.extractWORDS()]])
    return out


def place_line(shape, page, x0, y0, x1, y1, text, vertical):
    """1 行ぶんの透明な文字を、行の枠の長さに合わせて置く。縦書きは上から下へ流す。

    枠は画面に出る向きの座標。回転しているページは元の向きに戻して置く。
    1 行を 1 回で置くので、検索では行の中の言葉が切れずに当たる。
    """
    import pymupdf
    w, h = x1 - x0, y1 - y0
    size = max(4.0, (w if vertical else h) * 0.85)
    natural = pymupdf.get_text_length(text, fontname='japan', fontsize=size)
    scale = (h if vertical else w) / natural if natural else 1.0
    start = pymupdf.Point(x0 + w * 0.15, y0) if vertical else pymupdf.Point(x0, y1 - h * 0.15)
    point = start * page.derotation_matrix
    rotate = (page.rotation + (270 if vertical else 0)) % 360
    matrix = pymupdf.Matrix(scale, 1) if rotate % 180 == 0 else pymupdf.Matrix(1, scale)
    shape.insert_text(point, text, fontsize=size, fontname='japan', render_mode=3,
                      rotate=rotate, morph=(point, matrix))


def embed_words(pdf, parts, pdf_out):
    """OCR で得た語を重ねて「検索可能PDF」を書く。これも子プロセスの中で動く。

    元のページはそのままに、同じ座標へ render_mode=3（不可視）で重ねるだけなので、
    画質も容量もほぼ変わらない（実測 13.4MB → 13.6MB）。全ページを焼き直す方式だと倍に膨らむ。
    OCR したページだけに重ね、読んだ印を残す。
    """
    import pymupdf
    with open(pdf, 'rb') as f:
        data = f.read()
    with pymupdf.open(stream=data, filetype='pdf') as doc:
        for no, _text, words in parts:
            page = doc[no]
            if words:
                shape = page.new_shape()           # 1ページ分をまとめて 1 回で書き込む
                for item in words:
                    if len(item) == 6:              # NDLOCR-Lite は行ごと
                        place_line(shape, page, *item)
                        continue
                    x0, y0, x1, y1, word = item
                    h = y1 - y0
                    shape.insert_text((x0, y1 - h * 0.15), word, fontsize=max(4.0, h * 0.85),
                                      fontname='japan', render_mode=3)
                shape.commit()
            doc.xref_set_key(page.xref, OCR_MARK, 'true')
        doc.save(pdf_out, garbage=3, deflate=True)


def ndl_missing():
    """NDLOCR-Lite の置き場に足りない物の名前。"""
    need = [NDL_PYTHON] + [os.path.join(NDL_DIR, 'models', n) for n in NDL_MODELS.values()]
    return [os.path.basename(p) for p in need if not os.path.exists(p)]


def ndl_server():
    """読み取り役（ndlocr の venv の python で動く）。モデルを 1 回読み、頼まれたページを読み続ける。

    受け取る 1 行: {"pdf", "page", "dpi"} ／ 返す 1 行: {"lines": [[x0, y0, x1, y1, 文字, 縦書き], ...]}
    座標は画面に出る向きのページ上の点。
    """
    out = os.fdopen(os.dup(sys.stdout.fileno()), 'w', encoding='utf-8')
    sys.stdout = sys.stderr                        # 部品の print が返事に混じらないように
    sys.stdin.reconfigure(encoding='utf-8')
    try:
        import numpy as np
        import ocr
        import pymupdf
        base = os.path.dirname(os.path.abspath(ocr.__file__))
        args = argparse.Namespace(
            det_classes=os.path.join(base, 'config', 'ndl.yaml'),
            rec_classes=os.path.join(base, 'config', 'NDLmoji.yaml'),
            det_score_threshold=0.2, det_conf_threshold=0.25, det_iou_threshold=0.2,
            det_overlap_threshold=0.9, device='cpu', enable_tcy=False,
            **{k: os.path.join(NDL_DIR, 'models', n) for k, n in NDL_MODELS.items()})
        detector = ocr.get_detector(args)
        readers = [ocr.get_recognizer(args=args, weights_path=w)
                   for w in (args.rec_weights30, args.rec_weights50, args.rec_weights)]
        broken = ''
    except Exception as e:
        broken = f'NDLOCR-Lite を起こせません（{type(e).__name__}: {e}）'
    for line in sys.stdin:
        try:
            if broken:
                raise RuntimeError(broken)
            ask = json.loads(line)
            with open(ask['pdf'], 'rb') as f:
                data = f.read()
            with pymupdf.open(stream=data, filetype='pdf') as doc:
                pix = doc[ask['page']].get_pixmap(dpi=ask['dpi'], colorspace=pymupdf.csRGB, alpha=False)
            img = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3).copy()
            found = ocr._run_ocr_on_image_array(detector, *readers, 'page.png', img, tempfile.gettempdir())
            k = 72 / ask['dpi']
            lines = [[t['x'] * k, t['y'] * k, (t['x'] + t['width']) * k, (t['y'] + t['height']) * k,
                      t['text'], t['is_vertical']]
                     for t in found['text_layer_lines'] if t['text']]
            reply = {'lines': lines}
        except Exception as e:
            reply = {'error': str(e) or type(e).__name__}
        out.write(json.dumps(reply, ensure_ascii=False) + '\n')
        out.flush()


class NdlPool:
    """立てた読み取り役を使い回す。最初に要るときに起こし、最後に閉じる。"""

    def __init__(self, size):
        self.idle = queue.Queue()
        self.all = []
        for _ in range(size):
            self.idle.put(None)

    def _start(self):
        p = subprocess.Popen([NDL_PYTHON, os.path.abspath(__file__), '--ndl-server'],
                             stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                             text=True, encoding='utf-8', errors='replace',
                             env=dict(os.environ, PYTHONUTF8='1'),
                             creationflags=getattr(subprocess, 'BELOW_NORMAL_PRIORITY_CLASS', 0)
                             | getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        self.all.append(p)
        _children.add(p)
        return p

    def read(self, pdf, no, dpi):
        p = self.idle.get()
        try:
            if _stop.is_set():
                raise Cancelled()
            if p is None or p.poll() is not None:
                p = self._start()
            try:
                p.stdin.write(json.dumps({'pdf': pdf, 'page': no, 'dpi': dpi}) + '\n')
                p.stdin.flush()
                reply = p.stdout.readline()
            except OSError:
                reply = ''
            if _stop.is_set():
                raise Cancelled()
            if not reply:
                raise RuntimeError('NDLOCR-Lite の読み取りが途中で落ちました')
            reply = json.loads(reply)
            if 'error' in reply:
                raise RuntimeError(reply['error'])
            return reply['lines']
        finally:
            self.idle.put(p)

    def close(self):
        for p in self.all:
            try:
                p.stdin.close()                    # 役は入力が尽きると終わる
                p.wait(timeout=10)
            except (OSError, subprocess.TimeoutExpired):
                kill_tree(p)
            _children.discard(p)


def kill_tree(p):
    """子とその子をまとめて止める（venv の python は、中でもう 1 つ python を起こす）。"""
    if os.name == 'nt' and p.poll() is None:
        subprocess.run(['taskkill', '/T', '/F', '/PID', str(p.pid)], capture_output=True,
                       creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    else:
        p.kill()


def read_with_ndl(pdf, opt, todo, tmpdir, total):
    """todo のページを読み取り役に配り、結果を parts に置く。"""
    runs = {opt.pool.submit(opt.ndl.read, pdf, no, opt.dpi): no for no in todo}
    found = {}
    name = os.path.basename(pdf)
    _state['line'] = f'{name}　画像のページを読み取り中 0/{len(todo)}'
    try:
        for run in futures.as_completed(runs):
            found[runs[run]] = run.result()
            _state['line'] = f'{name}　画像のページを読み取り中 {len(found)}/{len(todo)}'
            if len(found) % 8 == 0 and len(found) < len(todo):
                log_line(f"[{_counter['n'] + 1}/{total}] OCR 中 {len(found)}/{len(todo)} ページ  {pdf}")
    finally:
        for run in runs:                        # 1 つでも失敗したら、残りは始めない
            run.cancel()
        futures.wait(runs)
    pages = [[no, '\n'.join(t[4] for t in found[no]), found[no]] for no in todo]
    with open(os.path.join(tmpdir, f'{todo[0]}.json'), 'w', encoding='utf-8') as f:
        json.dump(pages, f, ensure_ascii=False)


def load_parts(folder):
    """子が置いた OCR の結果（<先頭ページ>.json）を、ページの順につなぐ。"""
    pages = []
    for name in sorted((n for n in os.listdir(folder) if n.endswith('.json')),
                       key=lambda n: int(n[:-5])):
        with open(os.path.join(folder, name), 'r', encoding='utf-8') as f:
            pages += json.load(f)
    return pages


def run_worker(args):
    """自分自身を子プロセスとして呼ぶ。失敗したら、子が最後に言った 1 行を添えて投げる。

    CPU を何個も使うので、優先度は一段下げておく（使う人のほかの仕事を重くしない）。
    """
    if _stop.is_set():
        raise Cancelled()
    p = subprocess.Popen([sys.executable, os.path.abspath(__file__)] + args,
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                         text=True, encoding='utf-8', errors='replace',
                         creationflags=getattr(subprocess, 'BELOW_NORMAL_PRIORITY_CLASS', 0)
                         | getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    _children.add(p)
    try:
        if _stop.is_set():
            kill_tree(p)
        _out, err = p.communicate()
    finally:
        _children.discard(p)
    if _stop.is_set():
        raise Cancelled()
    if p.returncode != 0:
        tail = [x for x in (err or '').strip().splitlines() if x.strip()]
        raise RuntimeError(tail[-1] if tail else 'OCR 失敗')


def ocr_pymupdf(pdf, txt, opt, todo, texts, total):
    """OCR は必ず別プロセスで回す。1 本の PDF の中のページも、分けて同時に読む。

    PyMuPDF が抱える Leptonica はスレッド安全でなく、同一プロセス内で並行させると
    "Attempt to use Leptonica from 2 threads at once!" で落ちる。プロセスを分ければ
    並列度はそのまま使えるので、自分自身を --worker-pdf 付きで呼び直す。
    Tesseract が C 側から吐く警告も、子の stderr ごと捨てられて画面が汚れない。
    子が落ちても、失敗になるのはその PDF だけで、ほかの PDF は進む。
    """
    tmpdir = tempfile.mkdtemp(prefix='pdfocr_')
    try:
        if opt.engine == 'ndl':
            read_with_ndl(pdf, opt, todo, tmpdir, total)
        else:
            step = min(8, -(-len(todo) // opt.jobs))    # 1 つの子が受け持つページ数
            runs = {}
            for k in range(0, len(todo), step):
                part = todo[k:k + step]
                cmd = ['--worker-pdf', pdf, '--pages', ','.join(map(str, part)), '--parts', tmpdir,
                       '--lang', opt.lang, '--dpi', str(opt.dpi)]
                if opt.tessdata:
                    cmd += ['--tessdata', opt.tessdata]
                runs[opt.pool.submit(run_worker, cmd)] = len(part)
            done = 0
            _state['line'] = f'{os.path.basename(pdf)}　画像のページを読み取り中 0/{len(todo)}'
            try:
                for run in futures.as_completed(runs):
                    run.result()
                    done += runs[run]
                    _state['line'] = f'{os.path.basename(pdf)}　画像のページを読み取り中 {done}/{len(todo)}'
                    if done < len(todo):
                        log_line(f"[{_counter['n'] + 1}/{total}] OCR 中 {done}/{len(todo)} ページ  {pdf}")
            finally:
                for run in runs:                        # 1 つでも失敗したら、残りは始めない
                    run.cancel()
                futures.wait(runs)
        for no, page_text, _words in load_parts(tmpdir):
            texts[no] = page_text
        text = '\f'.join(texts)
        if txt:
            write_txt(txt, text)
        if opt.replace or opt.out_dir:
            pdf_out = os.path.join(tmpdir, 'out.pdf')
            run_worker(['--worker-pdf', pdf, '--parts', tmpdir, '--pdf-out', pdf_out])
            if opt.replace:
                st = os.stat(pdf)
                shutil.copyfile(pdf_out, pdf + '.new')
                os.replace(pdf + '.new', pdf)
                restore_times(pdf, st)              # 作成日時・更新日時を書き戻す
            else:
                os.makedirs(opt.out_dir, exist_ok=True)
                shutil.copyfile(pdf_out, os.path.join(opt.out_dir, os.path.basename(pdf)))
        return len(''.join(text.split()))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def ocr_ocrmypdf(pdf, txt, lang, replace, out_dir):
    """ocrmypdf で OCR。検索可能PDFも作れるが Ghostscript が要る。"""
    tmpdir = tempfile.mkdtemp(prefix='pdfocr_')
    tmp_pdf = os.path.join(tmpdir, 'out.pdf')
    tmp_txt = os.path.join(tmpdir, 'out.txt')
    try:
        cmd = [sys.executable, '-m', 'ocrmypdf', '-l', lang, '--sidecar', tmp_txt,
               '--jobs', '1', '--quiet', '--skip-text', pdf, tmp_pdf]
        r = subprocess.run(cmd, capture_output=True, text=True,
                           encoding='utf-8', errors='replace')
        if r.returncode != 0:
            tail = (r.stderr or r.stdout or '').strip().splitlines()
            raise RuntimeError(tail[-1] if tail else 'ocrmypdf 失敗')
        text = ''
        if os.path.exists(tmp_txt):
            with open(tmp_txt, 'r', encoding='utf-8', errors='replace') as f:
                text = f.read()
        if txt:
            write_txt(txt, text)
        if replace:
            st = os.stat(pdf)
            shutil.copyfile(tmp_pdf, pdf + '.new')
            os.replace(pdf + '.new', pdf)
            restore_times(pdf, st)                      # 作成日時・更新日時を書き戻す
        elif out_dir:
            os.makedirs(out_dir, exist_ok=True)
            shutil.copyfile(tmp_pdf, os.path.join(out_dir, os.path.basename(pdf)))
        return len(''.join(text.split()))
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def is_fresh(pdf, txt, opt):
    """処理済みか。索引方式なら索引に記録した更新日時が台帳（別ファイルは持たない）。"""
    if opt.index:
        known = opt.known.get(pdf)
        return bool(known) and known[0] >= os.path.getmtime(pdf)
    return bool(txt) and os.path.exists(txt) and os.path.getmtime(txt) >= os.path.getmtime(pdf)


def _reuse(pdf, rec, opt):
    """指紋が索引にあれば、その本文をそのまま引き継ぐ（移動・改名の救済）。"""
    rec['fp'] = fingerprint(pdf)
    hit = opt.by_fp.get(rec['fp'])
    if not hit:
        return False
    old_pdf, lines = hit
    rec['lines'] = relabel(lines, old_pdf, pdf)
    return True


def process(pdf, opt, total):
    t0 = time.perf_counter()
    rec = {'path': pdf, 'kind': '', 'pages': 0, 'chars': 0, 'secs': 0.0, 'error': '',
           'text': None, 'lines': None, 'fp': ''}
    # --replace は文字が PDF 自身の中に入るので、隣に .txt を残さない（置き場を名指ししたときだけ書く）
    txt = None if opt.replace and not opt.txt_dir else txt_path_for(pdf, opt.txt_dir)
    try:
        if _stop.is_set():
            raise Cancelled()
        _state['line'] = os.path.basename(pdf)
        if not os.path.exists(pdf):
            rec['kind'], rec['error'] = 'error', 'ファイルがありません'
        elif not opt.force and is_fresh(pdf, txt, opt):
            rec['kind'] = 'skip'
        elif opt.index and not opt.force and _reuse(pdf, rec, opt):
            rec['kind'] = 'moved'                 # 中身は同じ＝OCR せずに名札だけ替える
        else:
            text, pages, _has = extract_text(pdf, opt.min_chars)
            rec['pages'] = pages
            texts = text.split('\f')
            todo = pages_to_ocr(pdf, texts, opt.min_chars) if pages else []
            if not todo:
                rec['kind'] = 'digital'
                rec['chars'] = len(''.join(text.split()))
                if opt.index:
                    rec['text'] = text
                elif txt and not opt.dry_run:
                    write_txt(txt, text)
            elif opt.dry_run:
                rec['kind'] = 'scan'
            elif not opt.engine:
                rec['kind'], rec['error'] = 'scan-skipped', opt.no_engine
            else:
                rec['ocr_pages'] = len(todo)
                if opt.engine == 'ocrmypdf':
                    rec['chars'] = ocr_ocrmypdf(pdf, txt, opt.lang, opt.replace, opt.out_dir)
                else:
                    rec['chars'] = ocr_pymupdf(pdf, txt, opt, todo, texts, total)
                rec['kind'] = 'ocr'
                if opt.index:                     # 索引方式では .txt を残さない
                    with open(txt, 'r', encoding='utf-8', errors='replace') as f:
                        rec['text'] = f.read()
                    os.remove(txt)
                if opt.replace:
                    rec['fp'] = fingerprint(pdf)  # 中身を入れ替えたので指紋も取り直す
    except Cancelled:
        rec['kind'] = 'cancel'
    except Exception as e:
        rec['kind'], rec['error'] = 'error', f'{type(e).__name__}: {e}'
    rec['secs'] = round(time.perf_counter() - t0, 2)

    with _print_lock:
        _counter['n'] += 1
        i = _counter['n']
    tag = {'digital': '抽出', 'ocr': 'OCR ', 'scan': 'scan', 'skip': '飛ばす',
           'moved': '移動', 'scan-skipped': 'OCR待', 'cancel': '中止', 'error': 'エラー'}.get(rec['kind'], rec['kind'])
    detail = f"p={rec['pages']}" if rec['pages'] else ''
    log_line(f"[{i}/{total}] {tag} {rec['secs']:7.2f}s {detail:>6} {pdf}"
             + (f"  << {rec['error']}" if rec['error'] else ''))
    return rec


def pick_engine(want):
    """使える OCR エンジンを決める。'' なら OCR できない。"""
    if want == 'ndl' or (want == 'auto' and os.path.isdir(NDL_DIR)):
        return '' if ndl_missing() else 'ndl'
    have_mu = False
    try:
        import pymupdf                                   # noqa: F401
        have_mu = True
    except ImportError:
        pass
    if have_mu and want != 'ocrmypdf':                   # 使わない方の有無は調べない（起こすだけで待つ）
        return 'pymupdf'
    have_ocrmypdf = False
    try:
        have_ocrmypdf = subprocess.run([sys.executable, '-m', 'ocrmypdf', '--version'],
                                       capture_output=True, text=True).returncode == 0
    except Exception:
        pass
    return 'ocrmypdf' if have_ocrmypdf and want != 'pymupdf' else ''


def show_window(work, total):
    """進み具合と中止の小さな窓。失敗が無ければ黙って閉じ、あれば名前と理由を残す。"""
    import tkinter as tk
    from tkinter import ttk
    bg, font = '#d6e8da', ('Yu Gothic UI', 11)
    root = tk.Tk()
    root.title('PDFを検索できるようにする')
    root.configure(bg=bg, padx=14, pady=10)
    root.resizable(False, False)
    root.attributes('-topmost', True)
    count = tk.Label(root, bg=bg, font=('Yu Gothic UI', 12, 'bold'), anchor='w', width=50)
    count.pack(fill='x')
    line = tk.Label(root, bg=bg, font=font, anchor='w', width=50)
    line.pack(fill='x', pady=(2, 6))
    bar = ttk.Progressbar(root, maximum=max(total, 1), length=480)
    bar.pack(fill='x')
    button = tk.Button(root, text='中　止', font=font, width=12)
    button.pack(anchor='e', pady=(8, 0))
    result = {}

    def job():
        try:
            result['recs'] = work()
        except BaseException as e:          # 窓の中で知らせる
            result['crash'] = f'{type(e).__name__}: {e}'

    def stop():
        _stop.set()
        button.configure(text='中止中…', state='disabled')
        for p in list(_children):
            kill_tree(p)

    def tick():
        if thread.is_alive():
            count.configure(text=f"{total} 件中 {_counter['n']} 件が終わりました")
            line.configure(text=_state['line'][-60:])
            bar['value'] = _counter['n']
            root.after(200, tick)
            return
        bad = [f"{os.path.basename(r['path'])} … "
               + ('PDF として開けません（壊れているか、PDF ではありません）'
                  if r['error'].startswith('FileDataError') else r['error'])
               for r in result.get('recs', []) if r['error']]
        if 'crash' in result:
            bad.append(result['crash'])
        if _stop.is_set() or not bad:
            root.destroy()
            return
        count.configure(text=f'読めなかった PDF が {len(bad)} 件あります')
        line.pack_forget()
        bar.pack_forget()
        box = tk.Listbox(root, font=font, width=60, height=min(len(bad), 12))
        for b in bad:
            box.insert('end', b)
        sx = tk.Scrollbar(root, orient='horizontal', command=box.xview)
        box.configure(xscrollcommand=sx.set)
        box.pack(fill='both', before=button, pady=(6, 0))
        sx.pack(fill='x', before=button)
        button.configure(text='閉じる', state='normal', command=root.destroy)
        root.protocol('WM_DELETE_WINDOW', root.destroy)
        root.geometry('')
        root.update_idletasks()
        place()

    def place():
        x = root.winfo_screenwidth() - root.winfo_reqwidth() - 40
        y = root.winfo_screenheight() - root.winfo_reqheight() - 110
        root.geometry(f'+{max(x, 0)}+{max(y, 0)}')

    button.configure(command=stop)
    root.protocol('WM_DELETE_WINDOW', stop)
    root.update_idletasks()
    place()
    thread = threading.Thread(target=job, daemon=True)
    thread.start()
    tick()
    root.mainloop()
    return 0


def tell(message):
    """窓で 1 言だけ知らせる（pyw で起こしたときは、これが無いと黙って終わる）。"""
    import tkinter as tk
    from tkinter import messagebox
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    messagebox.showwarning('PDFを検索できるようにする', message, parent=root)
    root.destroy()


def main():
    ap = argparse.ArgumentParser(description='PDF を本文検索に載せる（抽出 / OCR）')
    ap.add_argument('paths', nargs='*', help='PDF のパス（直接指定）')
    ap.add_argument('--list', dest='list_file', help='PDF のパス一覧（1行1件・UTF-8 か CP932）')
    ap.add_argument('--index', help='本文をこの索引1本に畳む（PDFごとの .txt を作らない）')
    ap.add_argument('--txt-dir', help='.txt の置き場（既定: PDF の隣）')
    ap.add_argument('--replace', action='store_true', help='検索可能PDFで原本を置換（更新日時は復元）')
    ap.add_argument('--out-dir', help='検索可能PDFの出力先（--replace と併用不可）')
    ap.add_argument('--force', action='store_true', help='.txt があっても作り直す')
    ap.add_argument('--jobs', type=int, default=0, help='同時に OCR するページの組の数（既定: CPU数の半分・最大16）')
    ap.add_argument('--engine', choices=('auto', 'ndl', 'pymupdf', 'ocrmypdf'), default='auto')
    ap.add_argument('--lang', default='jpn+eng', help='OCR 言語（既定 jpn+eng）')
    ap.add_argument('--dpi', type=int, default=200,
                    help='OCR 時の解像度（既定 200。実測で 200 が最良・300 より速くて精度も上）')
    ap.add_argument('--tessdata', help='言語データの置き場（既定は自動で探す）')
    ap.add_argument('--min-chars', type=int, default=20,
                    help='1ページあたりこれ未満なら画像PDF扱い（既定 20）')
    ap.add_argument('--log', help='実測ログ JSONL の出力先')
    ap.add_argument('--log-text', help='画面に出す行をこのファイルにも書く')
    ap.add_argument('--window', action='store_true', help='進み具合と中止の小さな窓を出す')
    ap.add_argument('--dry-run', action='store_true', help='判定だけして書き込まない')
    ap.add_argument('--extract-tsv', help='検索の瞬間用: 文字層だけ抜いてこの1本に書く'
                                          '（OCRなし・PDFに触らない・索引も作らない）')
    ap.add_argument('--ndl-server', action='store_true', help=argparse.SUPPRESS)   # 内部用: 読み取り役
    ap.add_argument('--worker-pdf', help=argparse.SUPPRESS)   # 内部用: 子プロセスの受け持ち
    ap.add_argument('--pages', help=argparse.SUPPRESS)        #   「0,3」＝そのページを OCR
    ap.add_argument('--parts', help=argparse.SUPPRESS)        #   OCR の結果の置き場（フォルダ）
    ap.add_argument('--pdf-out', help=argparse.SUPPRESS)      #   結果を重ねた PDF を書く
    opt = ap.parse_args()

    if opt.ndl_server:
        ndl_server()
        return 0

    if opt.worker_pdf:                                       # 子プロセスとして呼ばれた
        if opt.pdf_out:
            embed_words(opt.worker_pdf, load_parts(opt.parts), opt.pdf_out)
            return 0
        numbers = [int(n) for n in opt.pages.split(',')]
        td = ascii_tessdata(opt.tessdata or find_tessdata())
        with open(os.path.join(opt.parts, f'{numbers[0]}.json'), 'w', encoding='utf-8') as f:
            json.dump(ocr_range(opt.worker_pdf, numbers, opt.lang, opt.dpi, td), f)
        return 0

    if opt.replace and opt.out_dir:
        raise SystemExit('--replace と --out-dir は同時に指定できません')

    targets = list(opt.paths)
    if opt.list_file:
        targets += read_list(opt.list_file)
    targets = [t for t in targets if t.lower().endswith('.pdf')]
    if not targets:
        raise SystemExit('対象の PDF がありません（--list か パスを指定してください）')

    if opt.extract_tsv:
        # 検索の瞬間用の最速路: 文字層を抜くだけ（OCRなし・PDF無傷・状態ファイルなし）。
        # 出力は「PDFパス <TAB> ページ <TAB> 本文」——本文検索が読んで捨てる一時ファイル。
        n_ok = 0
        with open(opt.extract_tsv, 'w', encoding='utf-8', newline='\n') as f:
            for pdf in targets:
                try:
                    text, _pages, _has = extract_text(pdf, opt.min_chars)
                except Exception:
                    continue
                if text.strip():          # 一部のページだけ文字がある PDF も検索に載せる
                    n_ok += 1
                    for ln in to_block(pdf, text):
                        f.write(ln + '\n')
        log_line(f'--- {len(targets)} 件中 {n_ok} 件から文字層を抜きました ---')
        return 0

    if opt.replace and not take_lock():
        message = '前に撃った PDF の読み取りがまだ動いています。終わるか中止してから撃ってください。'
        if opt.window:
            tell(message)
            return 2
        raise SystemExit(message)
    if opt.log_text:
        _log['file'] = open(opt.log_text, 'w', encoding='utf-8')

    opt.known = load_index(opt.index) if opt.index else {}
    for p, v in opt.known.items():          # 指紋を持たない古い索引はここで埋める
        if not v[2] and os.path.exists(p):
            try:
                v[2] = fingerprint(p)
            except OSError:
                pass
    opt.by_fp = {v[2]: (p, v[1]) for p, v in opt.known.items() if v[2]}
    tmp_txt_dir = None
    if opt.index and not opt.dry_run:
        tmp_txt_dir = opt.txt_dir = tempfile.mkdtemp(prefix='pdfocr_txt_')
    opt.tessdata = ascii_tessdata(opt.tessdata or find_tessdata())
    opt.engine = '' if opt.dry_run else pick_engine(opt.engine)
    opt.no_engine = 'OCR の道具がありません（PyMuPDF が入っていません）'
    if not opt.engine and os.path.isdir(NDL_DIR) and ndl_missing():
        opt.no_engine = 'NDLOCR-Lite の部品が足りません（' + '、'.join(ndl_missing()) + '）'
    opt.ndl = NdlPool(2 if (os.cpu_count() or 4) >= 8 else 1) if opt.engine == 'ndl' else None
    if opt.engine == 'pymupdf' and not opt.tessdata:
        opt.engine = ''
        opt.no_engine = 'OCR の言語データ（tessdata）が見つかりません'
    jobs = opt.jobs = opt.jobs or max(1, min(16, (os.cpu_count() or 4) // 2))
    total = len(targets)

    head = f'対象 {total} 件 / 同時実行 {jobs}'
    if opt.dry_run:
        head += '  [dry-run]'
    elif opt.engine:
        head += f'  [OCR: {opt.engine} / {opt.lang} / dpi{opt.dpi}]'
    else:
        head += '  [OCR エンジンなし → 画像PDFは未処理]'
    if opt.replace:
        head += '  [原本を置換]'
    log_line(head)

    def work():
        t0 = time.perf_counter()
        try:
            with futures.ThreadPoolExecutor(max_workers=jobs) as ex, \
                    futures.ThreadPoolExecutor(max_workers=jobs) as opt.pool:
                recs = list(ex.map(lambda p: process(p, opt, total), targets))
        finally:
            if opt.ndl:
                opt.ndl.close()
            if tmp_txt_dir:
                shutil.rmtree(tmp_txt_dir, ignore_errors=True)
        elapsed = time.perf_counter() - t0

        if opt.index and not opt.dry_run:
            blocks = dict(opt.known)
            for r in recs:
                lines = r['lines']
                if lines is None and r['text'] is not None:
                    lines = to_block(r['path'], r['text'])
                if lines is None:
                    continue
                blocks[r['path']] = [os.path.getmtime(r['path']), lines,
                                     r['fp'] or fingerprint(r['path'])]
            for p in list(blocks):                       # 消えた PDF は索引からも落とす
                if not os.path.exists(p):
                    del blocks[p]
            save_index(opt.index, blocks)
            rows = sum(len(v[1]) for v in blocks.values())
            log_line(f'索引: {len(blocks)} 本 / {rows} 行 / '
                     f'{os.path.getsize(opt.index) / 1e6:.1f} MB  {opt.index}')

        tally = {}
        for r in recs:
            tally[r['kind']] = tally.get(r['kind'], 0) + 1
        ocr_pages = sum(r.get('ocr_pages', r['pages']) for r in recs
                    if r['kind'] in ('ocr', 'scan', 'scan-skipped'))
        ocr_secs = sum(r['secs'] for r in recs if r['kind'] == 'ocr')

        log_line('')
        log_line(f'--- {total} 件 / {elapsed:.1f} 秒 ---')
        for k in ('digital', 'ocr', 'moved', 'scan', 'scan-skipped', 'skip', 'cancel', 'error'):
            if tally.get(k):
                log_line(f'  {k:<13} {tally[k]:>5}')
        if ocr_pages:
            line = f'  OCR 対象ページ {ocr_pages}'
            if tally.get('ocr') and ocr_secs:
                done = sum(r['ocr_pages'] for r in recs if r['kind'] == 'ocr')
                if done:
                    line += f'（1ページ {elapsed / done:.2f} 秒）'
            log_line(line)

        if opt.log:
            with open(opt.log, 'a', encoding='utf-8') as f:
                for r in recs:
                    f.write(json.dumps({k: v for k, v in r.items() if k != 'text'},
                                       ensure_ascii=False) + '\n')
            log_line(f'  ログ追記: {opt.log}')

        return recs

    if opt.window:
        return show_window(work, total)
    return 1 if any(r['kind'] == 'error' for r in work()) else 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except BaseException as e:
        if '--window' in sys.argv and not (isinstance(e, SystemExit) and e.code in (0, 2, None)):
            tell(f'始められませんでした。\n{type(e).__name__}: {e}')
        raise
