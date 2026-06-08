"""
逐段导出 docx 文件的全部格式参数（12+ 维度），用于格式验收。

用途：工作流第 6.4 步 — 将输出文件的逐段格式参数与模板做 EMU 级精确 diff。
人眼无法分辨 0.74cm vs 0.85cm 的缩进差异、1.15 vs 1.5 的行距差异。
必须用脚本导出精确值后再 diff。

用法：
    python format_analyzer.py <论文文件.docx>

输出：每个段落的完整格式参数矩阵，包括：
    - 字体（中/西文）、字号、加粗、斜体
    - 对齐方式、首行缩进、左右缩进
    - 行距值与规则、段前段后间距
    - 图片/校徽的尺寸、名称、引用数
    - 页面边距
"""

import sys
from docx import Document


# EMU 转换常量
EMU_PER_CM = 360000
EMU_PER_PT = 12700
EMU_PER_INCH = 914400

# Word 命名空间
NSMAP = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
}


def fmt_emu(emu, unit='cm'):
    """格式化 EMU 值为可读字符串。"""
    if emu is None:
        return "None"
    if unit == 'cm':
        return f"{emu} ({emu / EMU_PER_CM:.3f}cm)"
    elif unit == 'pt':
        return f"{emu} ({emu / EMU_PER_PT:.1f}pt)"
    return str(emu)


def fmt_align(alignment):
    """格式化对齐方式。"""
    if alignment is None:
        return "None (inherit)"
    mapping = {0: 'LEFT', 1: 'CENTER', 2: 'RIGHT', 3: 'JUSTIFY'}
    return mapping.get(alignment, f"UNKNOWN({alignment})")


def fmt_ls_rule(rule):
    """格式化行距规则。"""
    if rule is None:
        return "None (inherit)"
    mapping = {0: 'SINGLE', 1: 'ONE_POINT_FIVE', 2: 'DOUBLE', 3: 'MULTIPLE'}
    return mapping.get(rule, f"UNKNOWN({rule})")


def analyze_drawings(paragraph):
    """分析段落中的图片/drawing 信息。"""
    drawings = paragraph._element.findall('.//{' + NSMAP['w'] + '}drawing')
    if not drawings:
        return

    for d in drawings:
        # 尺寸
        extents = d.findall('.//{' + NSMAP['wp'] + '}extent')
        for ext in extents:
            cx = int(ext.get('cx', 0))
            cy = int(ext.get('cy', 0))
            print(f"  Drawing: {cx / EMU_PER_CM:.1f}cm × {cy / EMU_PER_CM:.1f}cm")

        # 名称
        doc_prs = d.findall('.//{' + NSMAP['wp'] + '}docPr')
        for dp in doc_prs:
            print(f"  Drawing name: {dp.get('name', 'N/A')}")

        # 内嵌图片引用数
        blips = d.findall('.//{' + NSMAP['a'] + '}blip')
        print(f"  Blips (embedded images): {len(blips)}")


def analyze_paragraph(idx, paragraph):
    """分析单个段落的全部格式参数。"""
    text = paragraph.text[:80] if paragraph.text else "(empty)"
    fmt = paragraph.paragraph_format

    print(f"\n{'─' * 60}")
    print(f"P{idx}: \"{text}\"")
    print(f"{'─' * 60}")

    # 段落级格式
    print(f"  align          = {fmt_align(fmt.alignment)}")
    print(f"  first_indent   = {fmt_emu(fmt.first_line_indent, 'cm')}")
    print(f"  left_indent    = {fmt_emu(fmt.left_indent, 'cm')}")
    print(f"  right_indent   = {fmt_emu(fmt.right_indent, 'cm')}")
    print(f"  line_spacing   = {fmt.line_spacing}")
    print(f"  line_sp_rule   = {fmt_ls_rule(fmt.line_spacing_rule)}")
    print(f"  space_before   = {fmt_emu(fmt.space_before, 'pt')}")
    print(f"  space_after    = {fmt_emu(fmt.space_after, 'pt')}")

    # Run 级格式
    for j, run in enumerate(paragraph.runs):
        f = run.font
        print(f"  Run{j}: font(name={f.name}, eastAsia={f._element.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts}').get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', 'N/A') if f._element.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts}') is not None else 'N/A'}), "
              f"size={fmt_emu(f.size, 'pt')}, bold={f.bold}, italic={f.italic}")

        # 更简洁的 run 格式输出
        east_asia = 'N/A'
        rFonts = f._element.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts}')
        if rFonts is not None:
            east_asia = rFonts.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia', 'N/A')

        print(f"  Run{j}: font(name={f.name}, eastAsia={east_asia}), "
              f"size={fmt_emu(f.size, 'pt')}, bold={f.bold}, italic={f.italic}")

    # 图片/Drawing 分析
    analyze_drawings(paragraph)


def analyze_margins(doc):
    """分析页面边距。"""
    print(f"\n{'═' * 60}")
    print("PAGE MARGINS")
    print(f"{'═' * 60}")
    for i, section in enumerate(doc.sections):
        print(f"\n  Section {i}:")
        print(f"    top       = {fmt_emu(section.top_margin, 'cm')}")
        print(f"    bottom    = {fmt_emu(section.bottom_margin, 'cm')}")
        print(f"    left      = {fmt_emu(section.left_margin, 'cm')}")
        print(f"    right     = {fmt_emu(section.right_margin, 'cm')}")
        print(f"    page_w    = {fmt_emu(section.page_width, 'cm')}")
        print(f"    page_h    = {fmt_emu(section.page_height, 'cm')}")


def main():
    if len(sys.argv) < 2:
        print("用法: python format_analyzer.py <论文文件.docx>")
        sys.exit(1)

    filepath = sys.argv[1]
    print(f"分析文件: {filepath}")
    print(f"{'═' * 60}")

    doc = Document(filepath)

    # 分析每个段落
    for i, p in enumerate(doc.paragraphs):
        analyze_paragraph(i, p)

    # 分析页面边距
    analyze_margins(doc)

    print(f"\n{'═' * 60}")
    print(f"共计 {len(doc.paragraphs)} 个段落, {len(doc.sections)} 个节。")


if __name__ == '__main__':
    main()
