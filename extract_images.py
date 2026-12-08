# -*- coding: utf-8 -*-
r"""
見本画像の取り出しツール（remove_images / replace_images に入れる見本を用意するため）

  使い方: 画像取り出し.bat に PDF・PowerPoint・Excel・Word をドラッグ&ドロップ（複数可）
  結果  : このツールのフォルダの「取り出した画像\<ファイル名>」に、中の画像が全部入る
          （元ファイルの隣に置くと、匿名化するときにロゴ画像がそのまま出力にまぎれ込むので、
            匿名化ツールが読まないこのフォルダ側に置く）
          取り出した画像から消したいもの（ロゴなど）を remove_images か replace_images に移す

PDFは匿名化ツールが画像を見比べるときと同じ読み方で取り出すので、見本にすればそのまま一致する。
"""
import os, sys, zipfile

IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf")
OFFICE_EXT = (".pptx", ".xlsx", ".xlsm", ".docx")
OUT_ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "取り出した画像")


def from_pdf(path, out):
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    doc = pymupdf.open(path)
    done, n = set(), 0
    for page in doc:
        for img in page.get_images(full=True):
            xref = img[0]
            if xref in done:
                continue
            done.add(xref)
            try:
                pix = pymupdf.Pixmap(doc, xref)
                if pix.colorspace and pix.colorspace.n > 3:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                pix.save(os.path.join(out, f"p{page.number + 1}_{xref}.png"))
                n += 1
            except Exception as e:
                print(f"  （画像 {xref} は取り出せませんでした: {e}）")
    if n == 0:
        print("  画像が見つかりませんでした。ロゴが図形（線と塗り）で描かれている可能性があります。")
    return n


def from_office(path, out):
    n = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if "/media/" in name and name.lower().endswith(IMG_EXT):
                base = os.path.basename(name)
                with open(os.path.join(out, base), "wb") as f:
                    f.write(z.read(name))
                n += 1
    if n == 0:
        print("  画像が見つかりませんでした。")
    return n


def main():
    paths = [p.strip().strip('"') for p in sys.argv[1:]]
    if not paths:
        p = input("画像を取り出すファイルのパスを入力（ここにドラッグ&ドロップでも可）: ")
        paths = [p.strip().strip('"')]
    for path in paths:
        path = os.path.abspath(path)
        low = path.lower()
        if not os.path.isfile(path):
            print(f"ファイルが見つかりません: {path}")
            continue
        if not low.endswith((".pdf",) + OFFICE_EXT):
            print(f"対応していない形式です（PDF・pptx・xlsx・docx のみ）: {path}")
            continue
        out = os.path.join(OUT_ROOT, os.path.basename(path).replace(".", "_"))
        os.makedirs(out, exist_ok=True)
        print(f"{os.path.basename(path)} から取り出し中…")
        try:
            n = from_pdf(path, out) if low.endswith(".pdf") else from_office(path, out)
            print(f"  {n} 枚 → {out}")
        except Exception as e:
            print(f"  処理できませんでした: {e}")
    print("\n取り出した画像から、消したいもの（ロゴなど）を remove_images か replace_images に移してください。")


if __name__ == "__main__":
    main()
