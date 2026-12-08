# -*- coding: utf-8 -*-
r"""
書類の匿名化ツール (doc-anonymizer)

  対象 : PDF / Excel(.xlsx .xlsm) / PowerPoint(.pptx) / Word(.docx) / テキスト(.txt .csv .md)
  使い方: anonymize.bat にフォルダをドラッグ&ドロップ（またはダブルクリックしてパスを入力）
  コマンド: python anonymize.py <入力フォルダ> [出力フォルダ]
           出力フォルダを省略すると「<入力フォルダ>_匿名化」に作る
  置換ルール : このファイルと同じ場所の replace_list.txt
  消したい画像: remove_images フォルダに見本画像（ロゴなど）を入れると、
               PDF・Office内のそっくりな画像を白く塗りつぶす
  差し替え画像: replace_images フォルダに「logo.png」と「logo_差し替え.png」を入れると、
               logo.png とそっくりな画像を logo_差し替え.png に差し替える

元のファイルは一切変更しない。出力先に匿名化したコピーを作る。
"""
import os, re, sys, io, html, shutil, zipfile, time

HERE = os.path.dirname(os.path.abspath(__file__))
LIST_FILE = os.path.join(HERE, "replace_list.txt")
IMG_DIR = os.path.join(HERE, "remove_images")      # 見本と同じ画像を白で塗りつぶす
SWAP_DIR = os.path.join(HERE, "replace_images")    # 見本と同じ画像を別の画像に差し替える
SWAP_SUFFIXES = ("_差し替え", "_to")                # 差し替え先の画像のファイル名の末尾
DEFAULT_NAME_REPL = "氏名削除"

OFFICE_EXT = (".xlsx", ".xlsm", ".pptx", ".docx")
TEXT_EXT = (".txt", ".csv", ".md")
IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff")
SKIP_FILES = {"thumbs.db", "desktop.ini", ".ds_store"}

try:
    import pymupdf
except ImportError:
    try:
        import fitz as pymupdf
    except ImportError:
        sys.exit("pymupdf が入っていません。  pip install pymupdf pillow  を実行してください。")
from PIL import Image

# ------------------------------------------------------------------ 置換ルール
SP = r"(?:[ \u3000\t_]|%20)*"         # 半角/全角スペース・_・%20 のどれでも、無くてもよい
EDGE_B, EDGE_A = r"(?<![A-Za-z0-9])", r"(?![A-Za-z0-9])"


def literal_pattern(s):
    s = s.strip()
    pat = SP.join(re.escape(p) for p in re.split(r"[ 　]+", s))
    if re.match(r"[A-Za-z0-9]", s):
        pat = EDGE_B + pat
    if re.search(r"[A-Za-z0-9]$", s):
        pat += EDGE_A
    return pat


class Rule:
    def __init__(self, rx, repl, is_regex, lineno):
        self.rx, self.repl, self.is_regex, self.lineno = rx, repl, is_regex, lineno

    def fn(self, m):
        return m.expand(self.repl) if self.is_regex else self.repl


def load_rules():
    if not os.path.exists(LIST_FILE):
        sys.exit(f"置換リストが見つかりません: {LIST_FILE}\n"
                 "replace_list.example.txt をコピーして replace_list.txt を作ってください。")
    rules, section = [], None
    with open(LIST_FILE, encoding="utf-8-sig") as f:
        for no, line in enumerate(f, 1):
            s = line.strip()
            if not s or s.startswith("#"):
                continue
            if s.startswith("[") and s.endswith("]"):
                section = s[1:-1].strip()
                continue
            if "=>" in s:
                a, b = (x.strip() for x in s.split("=>", 1))
            elif section == "氏名":
                a, b = s, DEFAULT_NAME_REPL
            else:
                sys.exit(f"replace_list.txt の {no} 行目に「=>」がありません: {s}")
            if not a:
                continue
            try:
                if a.startswith("re:"):
                    rules.append(Rule(re.compile(a[3:]), b, True, no))
                else:
                    rules.append(Rule(re.compile(literal_pattern(a), re.I), b, False, no))
            except re.error as e:
                sys.exit(f"replace_list.txt の {no} 行目の正規表現が不正です: {e}")
    return rules


RULES = []
SAMPLES = []


def scrub(s):
    for r in RULES:
        s = r.rx.sub(r.fn, s)
    return s


# PC内のパス（ユーザー名などが入る）
PATH_RE = re.compile(r'file:/{2,3}[^"<>\s]*'
                     r'|(?<![A-Za-z])[A-Za-z]:\\[^"<>\r\n|]*'
                     r'|(?<![\w.])/(?:Users|users|home)/[^"<>\s]*'
                     r'|\\\\[^"<>\r\n|\\]+\\[^"<>\r\n|]*')   # \\サーバー\共有 のパス
PATH_REPL = "（パス削除）"

# ------------------------------------------------------------------ 画像（ロゴ等）
def gray_fp(im):
    if im.mode in ("RGBA", "LA", "P", "PA"):
        im = im.convert("RGBA")
        bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
        bg.alpha_composite(im)
        im = bg
    return (im.width / max(1, im.height), im.convert("L").resize((32, 32)).tobytes())


def open_image(path):
    im = Image.open(path)
    im.load()
    return im


def load_samples():
    """見本画像を読み込む。(縦横比, 縮小画素, 差し替え先の画像 or None=白) のリストを返す"""
    out, notes = [], []
    if os.path.isdir(IMG_DIR):
        for f in sorted(os.listdir(IMG_DIR)):
            try:
                out.append(gray_fp(open_image(os.path.join(IMG_DIR, f))) + (None,))
            except Exception:
                pass
    if os.path.isdir(SWAP_DIR):
        files = {os.path.splitext(f)[0]: f for f in os.listdir(SWAP_DIR)
                 if f.lower().endswith(IMG_EXT)}
        for stem, f in sorted(files.items()):
            if stem.endswith(SWAP_SUFFIXES):
                continue
            to = next((files[stem + sfx] for sfx in SWAP_SUFFIXES if stem + sfx in files), None)
            if to is None:
                notes.append(f"replace_images/{f} の差し替え先（{stem}_差し替え.png など）がないので白で塗りつぶします")
            try:
                new = open_image(os.path.join(SWAP_DIR, to)) if to else None
                out.append(gray_fp(open_image(os.path.join(SWAP_DIR, f))) + (new,))
            except Exception as e:
                notes.append(f"replace_images/{f} を読めませんでした: {e}")
    return out, notes


def find_sample(im):
    """見本のどれかとそっくりなら、その見本を返す"""
    if im.width < 16 or im.height < 16:
        return None
    a, px = gray_fp(im)
    for sa, spx, new in SAMPLES:
        if abs(a - sa) / sa < 0.06:
            if sum(abs(x - y) for x, y in zip(px, spx)) / len(px) < 14:
                return (new,)
    return None


def make_replacement(new, size):
    """元の画像と同じ大きさの画像を作る。差し替え先は縦横比を保って中央に置き、余白は白"""
    w, h = size
    canvas = Image.new("RGB", (w, h), "white")
    if new is None:
        return canvas
    n = new.convert("RGBA")
    scale = min(w / n.width, h / n.height)
    n = n.resize((max(1, round(n.width * scale)), max(1, round(n.height * scale))), Image.LANCZOS)
    canvas.paste(n, ((w - n.width) // 2, (h - n.height) // 2), n)
    return canvas


def swap_image_bytes(data, name):
    try:
        im = open_image(io.BytesIO(data))
    except Exception:
        return None
    hit = find_sample(im)
    if hit is None:
        return None
    out = make_replacement(hit[0], im.size)
    ext = os.path.splitext(name)[1]
    fmt = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF", ".bmp": "BMP",
           ".tif": "TIFF", ".tiff": "TIFF"}.get(ext, "PNG")
    b = io.BytesIO()
    out.save(b, fmt)
    return b.getvalue()


# ------------------------------------------------------------------ Office (xlsx/pptx/docx)
CORE_TAGS = ["dc:creator", "cp:lastModifiedBy", "dc:title", "dc:subject", "cp:keywords",
             "dc:description", "cp:category", "cp:contentStatus"]
APP_TAGS = ["Company", "Manager", "HyperlinkBase"]
FORMULA_RE = re.compile(r"(<f(?:\s[^>]*)?/>|<f(?:\s[^>]*)?>.*?</f>)", re.S)   # Excelの数式は触らない
TEXT_RE = re.compile(r">([^<]+)<")
ATTR_RE = re.compile(r'(\s(?:name|descr|title|tooltip|display|displayName|userId|alt|author|url)=")([^"]*)(")')


def clear_tags(t, tags):
    for tag in tags:
        t = re.sub(rf"<{tag}(\s[^>]*)?>.*?</{tag}>", rf"<{tag}\1></{tag}>", t, flags=re.S)
    return t


def xml_esc(s, attr=False):
    s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return s.replace('"', "&quot;") if attr else s


def scrub_value(raw, attr=False):
    plain = html.unescape(raw)
    new = scrub(PATH_RE.sub(PATH_REPL, plain))
    return raw if new == plain else xml_esc(new, attr)


def scrub_xml(t):
    parts = FORMULA_RE.split(t)
    for i in range(0, len(parts), 2):
        p = TEXT_RE.sub(lambda m: ">" + scrub_value(m.group(1)) + "<", parts[i])
        parts[i] = ATTR_RE.sub(lambda m: m.group(1) + scrub_value(m.group(2), True) + m.group(3), p)
    return "".join(parts)


def scrub_rels(t):
    def rep(m):
        target = html.unescape(m.group(2))
        bad = (PATH_RE.search(target) or scrub(target) != target
               or target.lower().startswith(("file:", "mailto:")))
        return m.group(1) + ("removed" if bad else m.group(2)) + m.group(3)
    t = re.sub(r'(Target=")([^"]*)("[^>]*TargetMode="External")', rep, t)
    t = re.sub(r'(TargetMode="External"[^>]*Target=")([^"]*)(")', rep, t)
    return t


def office_bytes(data, stat, depth=0):
    zin = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            name, low = it.filename, it.filename.lower()
            d = zin.read(name)
            if low.endswith((".xml", ".rels", ".vml")):
                try:
                    t = d.decode("utf-8")
                except UnicodeDecodeError:
                    t = None
                if t is not None:
                    if low == "docprops/core.xml":
                        t = clear_tags(t, CORE_TAGS)
                    elif low == "docprops/app.xml":
                        t = clear_tags(t, APP_TAGS)
                    if low.endswith(".rels"):
                        t = scrub_rels(t)
                    d = scrub_xml(t).encode("utf-8")
            elif low.endswith(OFFICE_EXT) and depth < 3:          # 埋め込まれたExcel等
                try:
                    d = office_bytes(d, stat, depth + 1)
                except Exception:
                    stat["warn"].append(f"埋め込みファイルを処理できませんでした: {name}")
            elif "/embeddings/" in low:
                stat["warn"].append(f"埋め込みオブジェクトは未処理です: {name}")
            elif "/media/" in low and low.endswith(IMG_EXT) and SAMPLES:
                nd = swap_image_bytes(d, low)
                if nd is not None:
                    d = nd
                    stat["images"] += 1
            zout.writestr(it, d)
    return buf.getvalue()


# ------------------------------------------------------------------ PDF
REDACT_KW = {"images": pymupdf.PDF_REDACT_IMAGE_NONE}
if hasattr(pymupdf, "PDF_REDACT_LINE_ART_NONE"):
    REDACT_KW["graphics"] = pymupdf.PDF_REDACT_LINE_ART_NONE


def rgb(c):
    return ((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255


def add_redact(page, rect, text, size, color):
    if text:
        page.add_redact_annot(rect, text=text, fontname="japan", fontsize=max(3, size),
                              fill=False, text_color=color)
    else:
        page.add_redact_annot(rect, fill=False)


def redact_page_once(page):
    """1行ずつ見て、ルールに当たる文字列を差し替える。フォントが途中で切り替わる行にも対応。"""
    n, seen = 0, set()
    for b in page.get_text("dict")["blocks"]:
        for line in b.get("lines", []):
            spans = line["spans"]
            if not spans:
                continue
            txt = "".join(sp["text"] for sp in spans)
            if not txt.strip() or scrub(txt) == txt:
                continue
            main = max(spans, key=lambda sp: len(sp["text"]))
            size, color = main["size"], rgb(main.get("color", 0))
            lbox = pymupdf.Rect(line["bbox"])
            done = False
            if lbox.width > 1:      # 一致した部分だけを差し替える
                targets = [(m.group(0), r.fn(m)) for r in RULES for m in r.rx.finditer(txt)]
                hits, ok = [], True
                for mt, rep in targets:
                    found = [q for q in page.search_for(mt.strip(), clip=lbox + (-1, -1, 1, 1))
                             if q.width > 1]
                    if not found:
                        ok = False
                        break
                    hits += [(q, rep) for q in found]
                if ok and hits:
                    for q, rep in hits:
                        key = (round(q.x0), round(q.y0), round(q.x1))
                        if key not in seen:
                            seen.add(key)
                            add_redact(page, q, rep, min(size * 0.85, q.height * 0.75), color)
                            n += 1
                    done = True
            if not done:            # 位置が取れないときは行ごと差し替える
                r = pymupdf.Rect(lbox)
                if r.width < 1:
                    r.x1 = r.x0 + max(1, len(txt)) * size * 0.5
                if r.height < 1:
                    r.y0 -= size * 0.5
                    r.y1 += size * 0.5
                add_redact(page, r, scrub(txt), size * 0.8, color)
                n += 1
    return n


def do_pdf(src, dst, stat):
    doc = pymupdf.open(src)
    if doc.needs_pass:
        raise RuntimeError("パスワード付きPDFのため処理できません")
    for page in doc:
        for _pass in range(3):          # 消し残し（二重に描かれた文字など）があれば繰り返す
            n = redact_page_once(page)
            if not n:
                break
            page.apply_redactions(**REDACT_KW)
            stat["pdf_hits"] += n
        for lk in page.get_links():
            u = lk.get("uri") or lk.get("file") or ""
            if u and (scrub(u) != u or PATH_RE.search(u) or u.lower().startswith(("file:", "mailto:"))):
                page.delete_link(lk)
        for a in list(page.annots() or []):
            try:
                c = a.info.get("content", "")
                a.set_info(title="", content=scrub(c) if c else c)
            except Exception:
                pass
    if SAMPLES:
        checked = set()
        for page in doc:
            for img in page.get_images(full=True):
                xref, w, h = img[0], img[2], img[3]
                if xref in checked or w < 16 or h < 16:
                    continue
                checked.add(xref)
                try:
                    pix = pymupdf.Pixmap(doc, xref)
                    if pix.colorspace and pix.colorspace.n > 3:
                        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                    im = Image.open(io.BytesIO(pix.tobytes("png")))
                    hit = find_sample(im)
                    if hit is not None:
                        b = io.BytesIO()
                        make_replacement(hit[0], (w, h)).save(b, "PNG")
                        page.replace_image(xref, stream=b.getvalue())
                        stat["images"] += 1
                except Exception:
                    pass
    if doc.embfile_count():
        stat["warn"].append(f"PDFに添付ファイルがあります（未処理）: {os.path.basename(src)}")
    doc.set_metadata({})
    try:
        doc.del_xml_metadata()
    except Exception:
        pass
    doc.save(dst, garbage=3, deflate=True)
    doc.close()


# ------------------------------------------------------------------ テキスト
def do_text(src, dst):
    raw = open(src, "rb").read()
    for enc in ("utf-8-sig" if raw.startswith(b"\xef\xbb\xbf") else "utf-8", "cp932"):
        try:
            t = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise RuntimeError("文字コードを判別できません")
    with open(dst, "w", encoding=enc, newline="") as f:
        f.write(scrub(PATH_RE.sub(PATH_REPL, t)))


# ------------------------------------------------------------------ 残存チェック
def extract_text(path):
    low = path.lower()
    if low.endswith(".pdf"):
        d = pymupdf.open(path)
        t = "\n".join(p.get_text() for p in d) + str(d.metadata)
        d.close()
        return t
    if low.endswith(OFFICE_EXT):
        z = zipfile.ZipFile(path)
        out = []
        for n in z.namelist():
            if not n.lower().endswith((".xml", ".rels", ".vml")):
                continue
            t = FORMULA_RE.sub("", z.read(n).decode("utf-8", "ignore"))   # セル番地(B12等)の誤検出を避ける
            out += [html.unescape(m.group(1)) for m in TEXT_RE.finditer(t)]
            out += [html.unescape(m.group(2)) for m in ATTR_RE.finditer(t)]
            out += [html.unescape(m) for m in re.findall(r'Target="([^"]*)"[^>]*TargetMode="External"', t)]
        return "\n".join(out)
    if low.endswith(TEXT_EXT):
        return open(path, "rb").read().decode("utf-8", "ignore")
    return ""


BAD_CH = re.compile(r'[<>:"/\\|?*]')


def scrub_name(n):
    return BAD_CH.sub("_", scrub(n)).strip() or "_"


def norm(p):
    return os.path.normcase(os.path.abspath(p))


def main():
    global RULES, SAMPLES
    args = sys.argv[1:]
    src = args[0] if args else input("匿名化するフォルダのパスを入力（ここにドラッグ&ドロップでも可）: ")
    src = os.path.abspath(src.strip().strip('"'))
    if not os.path.isdir(src):
        sys.exit(f"フォルダが見つかりません: {src}")
    dst = os.path.abspath(args[1].strip().strip('"')) if len(args) > 1 else src.rstrip("\\/") + "_匿名化"

    RULES = load_rules()
    SAMPLES, img_notes = load_samples()
    print(f"入力: {src}\n出力: {dst}\n置換ルール {len(RULES)} 件 / 見本画像 {len(SAMPLES)} 枚\n")
    for n in img_notes:
        print("※ " + n)

    skip_dirs = {norm(dst), norm(HERE)}
    files = []
    for root, dirs, fs in os.walk(src):
        dirs[:] = [d for d in dirs if norm(os.path.join(root, d)) not in skip_dirs]
        files += [os.path.join(root, f) for f in fs]

    stat = {"pdf_hits": 0, "images": 0, "warn": list(img_notes)}
    done, untouched, skipped, errors = [], [], [], []
    t0 = time.time()
    for i, s in enumerate(files, 1):
        rel = os.path.relpath(s, src)
        base = os.path.basename(s)
        low = base.lower()
        if low in SKIP_FILES or base.startswith("~$"):
            skipped.append(rel)
            continue
        rel_new = os.path.join(*[scrub_name(p) for p in rel.split(os.sep)])
        o = os.path.join(dst, rel_new)
        os.makedirs(os.path.dirname(o), exist_ok=True)
        tmp = o + ".part"
        print(f"[{i}/{len(files)}] {rel}", flush=True)
        try:
            if low.endswith(".pdf"):
                do_pdf(s, tmp, stat)
            elif low.endswith(OFFICE_EXT):
                with open(s, "rb") as f:
                    data = office_bytes(f.read(), stat)
                with open(tmp, "wb") as f:
                    f.write(data)
            elif low.endswith(TEXT_EXT):
                do_text(s, tmp)
            else:
                shutil.copy2(s, tmp)
                untouched.append(rel_new)
            os.replace(tmp, o)
            done.append((rel_new, o))
        except Exception as e:
            # レポートに元のファイル名・パスが残らないよう、匿名化後の名前と置換済みのメッセージを書く
            errors.append((rel_new, scrub(PATH_RE.sub(PATH_REPL, str(e)))))
            try:
                os.remove(tmp)
            except OSError:
                pass

    print("\n残っていないか確認中…", flush=True)
    leftovers = []
    for rel_new, o in done:
        try:
            t = extract_text(o)
        except Exception:
            continue
        hit = sorted({r.lineno for r in RULES if r.rx.search(t)})
        if hit:
            leftovers.append((rel_new, hit))

    lines = [f"匿名化レポート  {time.strftime('%Y-%m-%d %H:%M')}",
             f"処理したファイル: {len(done)}  / PDFの差し替え箇所: {stat['pdf_hits']}  / 塗りつぶし・差し替えた画像: {stat['images']}",
             f"所要時間: {time.time() - t0:.0f} 秒", ""]
    if errors:
        lines.append("■ 処理できず、出力していないファイル")
        lines += [f"  {r} : {e}" for r, e in errors] + [""]
    if leftovers:
        lines.append("■ まだ残っている可能性がある（replace_list.txt の何行目のルールに当たったか）")
        lines.append("  ※Excelの数式内・画像内の文字・分割されたテキストなどは自動で消せないことがある")
        lines += [f"  {r} : {', '.join(map(str, h))} 行目" for r, h in leftovers] + [""]
    if untouched:
        lines.append("■ 対応していない形式なので、そのままコピーしたファイル（中身を自分で確認すること）")
        lines += [f"  {r}" for r in untouched] + [""]
    if stat["warn"]:
        lines.append("■ 注意")
        lines += [f"  {w}" for w in sorted(set(stat["warn"]))] + [""]
    if skipped:
        lines.append(f"■ コピーしなかったファイル（Thumbs.db など）: {len(skipped)} 件")
    lines += ["", "※写真・画像の中の文字（看板・ステッカー、手書き等）は消えていないので、公開前に目で確認すること。"]
    report = "\n".join(lines)
    os.makedirs(dst, exist_ok=True)
    with open(os.path.join(dst, "匿名化レポート.txt"), "w", encoding="utf-8") as f:
        f.write(report)
    print("\n" + report)
    print(f"\n完了: {dst}")


if __name__ == "__main__":
    main()
