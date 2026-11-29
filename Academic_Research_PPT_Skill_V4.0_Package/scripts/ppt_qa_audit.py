"""交付前自动化 QA 体检脚本（对照 SKILL.md R1–R6 与 references/qa-checklist.md）。

用法：
  python scripts/ppt_qa_audit.py <文件.pptx> [--strict] [--content-start 12]

检查项：
  1. 字号下限（R6）：任何正文/表格文字 < 12pt 报 ERROR；
  2. 去 AI 味文案（R5）：黑话、空洞框架词、填充语报 ERROR；
  3. 扁平无阴影（R1）：非零主题 effectRef 或非空 effectLst 报 WARN；
  4. 画布越界：形状超出 13.333 × 7.5 in（容差 0.05in）报 ERROR；
  5. 中文字体规范：含中文的文本 run 缺少 <a:ea> 东亚字体声明报 WARN；
  6. 纵向铺满度（R3）：内容页最底端内容块距页脚（y=7.06）留白 > 1.25in（约 25%）报 WARN；
  7. 占位符清单（INFO）：汇总「待补充 / 替换 / 示意」页码，便于答辩前逐项替换真实数据。
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pptx
from pptx.oxml.ns import qn

BANNED_WORDS = [
    "赋能", "抓手", "闭环", "助力", "打造", "深耕", "护城河", "引领",
    "底层逻辑", "组合拳", "一盘棋", "三位一体", "四梁八柱", "痛点",
    "综上所述", "值得一提的是", "不难发现", "我们知道",
]

PLACEHOLDER_PATTERNS = ("待补充", "替换", "示意")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def iter_runs_with_context(slide):
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.text.strip():
                        yield "text", sh, r
        if sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            if r.text.strip():
                                yield "table", sh, r


def audit_pptx(path: Path, content_start: int = 1, skip_pages: set[int] | None = None) -> dict:
    prs = pptx.Presentation(path)
    sw = prs.slide_width.inches
    sh_slide = prs.slide_height.inches
    skip_pages = skip_pages or set()

    errors: list[str] = []
    warnings: list[str] = []
    placeholders: dict[int, list[str]] = {}

    for idx, slide in enumerate(prs.slides, start=1):
        # 1. Shape-level checks: bounds & shadows & vertical fill
        max_content_bottom = 0.0
        has_footer = False
        for sh in slide.shapes:
            left = sh.left.inches
            top = sh.top.inches
            w = sh.width.inches
            h = sh.height.inches
            rot = getattr(sh, "rotation", 0) or 0
            if abs((rot % 180) - 90) < 15:
                cx, cy = left + w / 2.0, top + h / 2.0
                left, top = cx - h / 2.0, cy - w / 2.0
                right, bottom = cx + h / 2.0, cy + w / 2.0
            else:
                right = left + w
                bottom = top + h

            if left < -0.05 or top < -0.05 or right > sw + 0.05 or bottom > sh_slide + 0.05:
                errors.append(f"p{idx:02d}: 形状越界 ({left:.2f},{top:.2f})→({right:.2f},{bottom:.2f})")

            # Shadow check
            p_style = sh._element.find(qn("p:style"))
            if p_style is not None:
                eff_ref = p_style.find(qn("a:effectRef"))
                if eff_ref is not None and eff_ref.get("idx") not in (None, "0"):
                    warnings.append(f"p{idx:02d}: 形状含主题投影 effectRef idx={eff_ref.get('idx')}")
            spPr = sh._element.find(qn("p:spPr"))
            if spPr is not None:
                eff = spPr.find(qn("a:effectLst"))
                if eff is not None and len(eff) > 0:
                    warnings.append(f"p{idx:02d}: 形状含自定义效果 <a:effectLst>")

            # Track content bottom (exclude footer band >= 7.00 and full-slide background rects)
            if top >= 6.98:
                has_footer = True
            elif bottom <= 7.02 and not (sh.width.inches > 13.0 and sh.height.inches > 7.0):
                if bottom > max_content_bottom:
                    max_content_bottom = bottom

        # R3 vertical fill check for content slides
        if idx >= content_start and idx not in skip_pages and has_footer and max_content_bottom > 0:
            gap = 7.06 - max_content_bottom
            if gap > 1.25:
                warnings.append(f"p{idx:02d}: 下半页留白偏大（最低内容底边 y={max_content_bottom:.2f}in，距页脚 {gap:.2f}in > 1.25in）")

        # 2. Text-level checks: font size, EA font, banned words, placeholders
        slide_texts: list[str] = []
        missing_ea = 0
        for kind, sh, r in iter_runs_with_context(slide):
            txt = r.text
            slide_texts.append(txt)
            if r.font.size is not None and r.font.size.pt < 12.0:
                errors.append(f"p{idx:02d} ({kind}): 字号低于 12pt ({r.font.size.pt:.1f}pt) -> {txt[:30]!r}")
            if CJK_RE.search(txt):
                rPr = r._r.find(qn("a:rPr"))
                if rPr is None or rPr.find(qn("a:ea")) is None:
                    missing_ea += 1

        if missing_ea > 0:
            warnings.append(f"p{idx:02d}: {missing_ea} 处中文文本缺少 <a:ea> 东亚字体声明")

        full_text = " ".join(slide_texts)
        for bw in BANNED_WORDS:
            if bw in full_text:
                errors.append(f"p{idx:02d}: 命中禁用黑话/套话 「{bw}」")

        found_ph = [p for p in PLACEHOLDER_PATTERNS if p in full_text]
        if found_ph:
            placeholders[idx] = found_ph

    return {
        "slides": len(prs.slides),
        "errors": errors,
        "warnings": warnings,
        "placeholders": placeholders,
    }


def main():
    parser = argparse.ArgumentParser(description="Academic PPT Skill 交付前自动化 QA 体检")
    parser.add_argument("pptx_file", help="待检查的 .pptx 文件路径")
    parser.add_argument("--content-start", type=int, default=2, help="从第几页开始检查 R3 纵向铺满（默认 2，模板库可设 12）")
    parser.add_argument("--strict", action="store_true", help="有 WARN 也返回非零退出码")
    args = parser.parse_args()

    src = Path(args.pptx_file).resolve()
    if not src.exists():
        sys.exit(f"文件不存在: {src}")

    res = audit_pptx(src, content_start=args.content_start)
    print(f"=== QA 体检报告：{src.name}（共 {res['slides']} 页） ===")
    print(f"ERROR: {len(res['errors'])}  |  WARN: {len(res['warnings'])}  |  含占位/示意标记页数: {len(res['placeholders'])}")

    if res["errors"]:
        print("\n[ERROR — 必须修复]")
        for e in res["errors"]:
            print(f"  - {e}")
    if res["warnings"]:
        print("\n[WARN — 建议修复]")
        for w in res["warnings"]:
            print(f"  - {w}")
    if res["placeholders"]:
        pages_str = ", ".join(f"p{k:02d}({'/'.join(v)})" for k, v in sorted(res["placeholders"].items()))
        print(f"\n[INFO — 交付真实汇报前需替换的占位/示意页]\n  {pages_str}")

    if res["errors"] or (args.strict and res["warnings"]):
        sys.exit(1)
    print("\n结论：自动化核验通过（仍需配合 render_check.py 逐页肉眼检查）。")


if __name__ == "__main__":
    main()
