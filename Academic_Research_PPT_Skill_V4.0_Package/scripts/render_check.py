"""渲染自检脚本：把 PPTX 转成逐页 PNG，供交付前按 qa-checklist 逐页肉眼检查。

用法：
  python scripts/render_check.py <文件.pptx> [输出目录] [--dpi 120] [--pages 1-5,12]

依赖：
  LibreOffice（soffice）转 PDF + pymupdf 转图片；缺 pymupdf 时保留 PDF 供查看。
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

SOFFICE_CANDIDATES = [
    r"C:/Program Files/LibreOffice/program/soffice.exe",
    r"C:/Program Files (x86)/LibreOffice/program/soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
]


def find_soffice() -> str:
    which = shutil.which("soffice") or shutil.which("libreoffice")
    if which:
        return which
    for p in SOFFICE_CANDIDATES:
        if Path(p).exists():
            return p
    sys.exit("未找到 LibreOffice (soffice)，请先安装 LibreOffice 或将其加入 PATH。")


def parse_pages(spec: str | None, total: int) -> list[int]:
    if not spec:
        return list(range(1, total + 1))
    result: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            for i in range(max(1, int(a)), min(total, int(b)) + 1):
                result.add(i)
        else:
            i = int(part)
            if 1 <= i <= total:
                result.add(i)
    return sorted(result)


def main():
    parser = argparse.ArgumentParser(description="PPTX 渲染为逐页 PNG 供视觉自检")
    parser.add_argument("pptx_file", help="待渲染的 .pptx 文件")
    parser.add_argument("outdir", nargs="?", default=None, help="输出目录（默认同目录下 render/）")
    parser.add_argument("--dpi", type=int, default=110, help="导出图片 DPI（默认 110）")
    parser.add_argument("--pages", default=None, help="仅渲染指定页，例如 1-5,29-40")
    args = parser.parse_args()

    src = Path(args.pptx_file).resolve()
    if not src.exists():
        sys.exit(f"文件不存在: {src}")
    outdir = Path(args.outdir).resolve() if args.outdir else src.parent / "render"
    outdir.mkdir(parents=True, exist_ok=True)

    soffice = find_soffice()
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(src)],
        check=True,
        capture_output=True,
    )
    pdf = outdir / (src.stem + ".pdf")
    if not pdf.exists():
        sys.exit(f"PDF 未生成: {pdf}")

    try:
        import pymupdf
    except ImportError:
        print(f"未安装 pymupdf，仅生成 PDF：{pdf}")
        return

    doc = pymupdf.open(pdf)
    total = doc.page_count
    target_pages = parse_pages(args.pages, total)
    for i in target_pages:
        page = doc[i - 1]
        pix = page.get_pixmap(dpi=args.dpi)
        png = outdir / f"{src.stem}_p{i:02d}.png"
        pix.save(png)
    doc.close()
    print(f"已输出 {len(target_pages)}/{total} 页 PNG 到 {outdir}")


if __name__ == "__main__":
    main()
