"""
从课程论文模板 docx 的文字中提取格式说明。

用途：工作流第 0.1 步 — 在搜索网络格式规范之前，
先读取模板文档中以文字形式写出的格式要求（如"正文宋体小四 1.5 倍行距"）。
模板文字写出的格式要求是最高优先级的格式依据。

用法：
    python format_keyword_extractor.py <模板文件.docx>
"""

import sys
import re
from docx import Document


# 格式相关关键词（中文排版常用术语）
FORMAT_KEYWORDS = [
    '字体', '字号', '宋体', '黑体', '楷体', 'Times New Roman',
    '行距', '倍行距', '单倍', '1.5倍', '2倍', '固定值',
    '页边距', '上边距', '下边距', '左边距', '右边距',
    '缩进', '首行缩进', '悬挂缩进', '字符',
    '加粗', '居中', '左对齐', '两端对齐', '右对齐',
    '段前', '段后', '间距',
    '小四', '四号', '五号', '三号', '小二', '小五',
    '标题', '正文', '摘要', '关键词', '参考文献',
    '封面', '目录', '页码', '页眉', '页脚',
    'pt', '磅', '厘米', 'cm', 'mm',
]


def extract_all_text(doc: Document) -> str:
    """从 docx 中提取所有段落、页眉、页脚的文本。"""
    all_text = []

    # 正文段落
    for p in doc.paragraphs:
        all_text.append(p.text)

    # 页眉 & 页脚
    for section in doc.sections:
        for p in section.header.paragraphs:
            all_text.append(p.text)
        for p in section.footer.paragraphs:
            all_text.append(p.text)

    # 文本框（如果存在）
    for element in doc.element.iter():
        if element.tag.endswith('}t'):  # w:t 元素
            pass  # 已通过 paragraphs 覆盖

    return '\n'.join(all_text)


def find_format_instructions(full_text: str) -> list[str]:
    """搜索包含格式关键词的文本行。"""
    found = []
    for line in full_text.split('\n'):
        line = line.strip()
        if not line:
            continue
        for kw in FORMAT_KEYWORDS:
            if kw in line:
                found.append(line)
                break
    return found


def main():
    if len(sys.argv) < 2:
        print("用法: python format_keyword_extractor.py <模板文件.docx>")
        sys.exit(1)

    filepath = sys.argv[1]
    doc = Document(filepath)

    full_text = extract_all_text(doc)
    instructions = find_format_instructions(full_text)

    print("=" * 60)
    print("模板中写出的格式说明（最高优先级）：")
    print("=" * 60)
    for i, ins in enumerate(instructions, 1):
        print(f"  {i}. {ins}")

    if not instructions:
        print("  （未找到明确的格式文字说明）")

    print()
    print(f"共找到 {len(instructions)} 条格式相关说明。")


if __name__ == '__main__':
    main()
