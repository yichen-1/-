#!/usr/bin/env python3
"""把下载目录中的附件渲染成图片，集中到一个文件夹，文件名沿用源文件。

用途：下载后把 PDF / 图片类附件统一转成 PNG，放到「图片」子目录，
便于逐月对照核对、快速查找。图片名与下载文件名一致（多页自动加 _p1/_p2）。

用法：
  # 渲染某个下载目录（默认在目录下建「图片」子文件夹）
  python render_attachments.py --src-dir "D:/下载/山西"

  # 指定图片输出目录
  python render_attachments.py --src-dir "D:/下载/山西" --out-dir "D:/下载/山西/图片核对"

  # 控制清晰度（默认 2 倍，表格文字够清晰）
  python render_attachments.py --src-dir "D:/下载/山西" --zoom 2.5

  # 只要第一页
  python render_attachments.py --src-dir "D:/下载/山西" --first-page-only

依赖（二选一即可渲染 PDF）：pip install pymupdf  或  pip install pypdfium2
复制图片文件需要：pip install pillow
"""
import argparse
import glob
import shutil
import sys
from pathlib import Path

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".gif", ".tif", ".tiff"}
PDF_EXT = ".pdf"


def _get_pdf_engine():
    """返回 ('pymupdf'|'pypdfium2', 文档类)。两者都没有则返回 (None, None)。"""
    try:
        import fitz
        return "pymupdf", fitz
    except ImportError:
        pass
    try:
        import pypdfium2
        return "pypdfium2", pypdfium2
    except ImportError:
        return None, None


def render_pdf(src: Path, out_dir: Path, zoom: float = 2.0, first_only: bool = False):
    """把 PDF 每页渲染为 PNG，返回生成的文件名列表。"""
    engine, lib = _get_pdf_engine()
    if engine is None:
        raise RuntimeError("未安装 PDF 渲染库，请执行: python -m pip install pymupdf 或 pypdfium2")
    made = []
    if engine == "pymupdf":
        doc = lib.open(str(src))
        try:
            total = len(doc)
            pages = [0] if first_only else range(total)
            mat = lib.Matrix(zoom, zoom)
            for i in pages:
                pix = doc[i].get_pixmap(matrix=mat, alpha=False)
                suffix = "" if total == 1 else f"_p{i+1}"
                dest = out_dir / f"{src.stem}{suffix}.png"
                pix.save(str(dest))
                made.append(dest.name)
        finally:
            doc.close()
    else:  # pypdfium2
        pdf = lib.PdfDocument(str(src))
        try:
            total = len(pdf)
            pages = [0] if first_only else range(total)
            scale = zoom * 2  # pypdfium2 的 scale 基准为 72dpi，乘 2 对齐 pymupdf 的 2x 效果
            for i in pages:
                bitmap = pdf[i].render(scale=scale)
                pil = bitmap.to_pil()
                suffix = "" if total == 1 else f"_p{i+1}"
                dest = out_dir / f"{src.stem}{suffix}.png"
                pil.save(str(dest), "PNG")
                made.append(dest.name)
        finally:
            pdf.close()
    return made


def render_one(src: Path, out_dir: Path, zoom: float = 2.0, first_only: bool = False):
    """渲染单个附件（PDF 或图片）到 out_dir，返回生成的文件名列表。"""
    src = Path(src)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ext = src.suffix.lower()
    if ext == PDF_EXT:
        return render_pdf(src, out_dir, zoom, first_only)
    if ext in IMAGE_EXTS:
        from PIL import Image
        dest = out_dir / f"{src.stem}.png"
        if ext == ".png":
            if src.resolve() != dest.resolve():
                shutil.copy2(str(src), str(dest))
        else:
            with Image.open(str(src)) as im:
                im.convert("RGB").save(str(dest), "PNG")
        return [dest.name]
    return []


def main():
    ap = argparse.ArgumentParser(description="下载附件批量渲染为图片，集中文件夹便于核对")
    ap.add_argument("--src-dir", required=True, help="附件所在目录（会递归查找子目录中的文件）")
    ap.add_argument("--out-dir", default=None, help="图片输出目录，默认为 <src-dir>/图片")
    ap.add_argument("--zoom", type=float, default=2.0, help="PDF 渲染缩放倍数，默认 2.0")
    ap.add_argument("--first-page-only", action="store_true", help="只渲染 PDF 第一页")
    ap.add_argument("--recursive", action="store_true", help="递归查找子目录中的附件（默认只查顶层）")
    args = ap.parse_args()

    src_dir = Path(args.src_dir).expanduser()
    if not src_dir.is_dir():
        print(f"源目录不存在: {src_dir}", file=sys.stderr)
        sys.exit(2)

    out_dir = Path(args.out_dir).expanduser() if args.out_dir else src_dir / "图片"
    out_dir.mkdir(parents=True, exist_ok=True)

    pattern = "**/*" if args.recursive else "*"
    files = sorted(
        p for p in src_dir.glob(pattern)
        if p.is_file()
        and p.suffix.lower() in (IMAGE_EXTS | {PDF_EXT})
        and out_dir not in p.parents
    )

    ok = 0
    fail = 0
    print(f"源目录: {src_dir}")
    print(f"图片目录: {out_dir}")
    print(f"找到 {len(files)} 个附件")
    for f in files:
        # 跳过同名 _2 副本（下载去重产生的备份）
        if f.stem.endswith(tuple(f"_{k}" for k in range(2, 100))):
            continue
        try:
            made = render_one(f, out_dir, args.zoom, args.first_page_only)
            if made and all((out_dir / m).exists() for m in made):
                ok += 1
                if len(made) == 1:
                    print(f"  OK {f.name} -> {made[0]}")
                else:
                    print(f"  OK {f.name} -> {len(made)} 张图")
            else:
                fail += 1
                print(f"  FAIL {f.name}: 未生成图片")
        except Exception as e:
            fail += 1
            print(f"  FAIL {f.name}: {e}")

    print(f"\n完成: 成功 {ok}, 失败 {fail}, 图片目录 {out_dir}")


if __name__ == "__main__":
    main()
