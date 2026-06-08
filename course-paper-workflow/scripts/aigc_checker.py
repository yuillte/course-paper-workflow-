"""
对论文正文进行 AIGC 写作风格自查——句式分布、禁用词、细节密度等。

用途：工作流内部的 AIGC 自查清单脚本。
检测维度包括：
    1. 禁用句式（"在当今时代背景下"等 AI 高频模板句）
    2. 句式长度分布（短/中/长句比例）
    3. 连续相近长度检测
    4. 第一人称使用频率
    5. 口语化表达覆盖
    6. 参考文献引用顺序
    7. 正文字数
    8. 具体细节密度（年份、金额、人名等硬细节）

用法：
    python aigc_checker.py <论文文件.docx>

注意：
    本脚本检测的是写作风格的"模板化程度"，而非判断文本是否由 AI 生成。
    写作风格越多样化、细节越具体，越接近人类的自然表达。
"""

import sys
import re
from docx import Document


# ── 禁用句式黑名单 ──────────────────────────────────────────
BANNED_PATTERNS = [
    ('在当今时代背景下', 'AI 高频模板句'),
    ('具有重要的理论意义和现实意义', 'AI 高频模板句'),
    ('随着.*的不断发展', 'AI 高频模板句（regex）'),
    ('对.*进行了深入的分析', 'AI 高频模板句（regex）'),
]

# ── 口语化表达词库 ──────────────────────────────────────────
COLLOQUIAL_PATTERNS = [
    '说白了', '反过来看', '说穿了', '结果呢', '但结果呢',
    '憋屈', '不意外', '怎么就这么难', '比登天还难',
    '站着说话不腰疼', '太残酷了', '脑子比身子慢',
    '连桌子都摆不平', '别想上菜了', '迟早的事',
    '基本盘是死的', '很难', '其实不意外',
]

# ── 标准过渡链（全篇连用视为模板化） ──────────────────────
TRANSITION_WORDS = ['首先', '其次', '再次', '此外', '综上所述', '总而言之', '由此可见']


def extract_body_text(doc: Document) -> str:
    """提取论文正文（跳过封面和参考文献之后的内容）。"""
    body_text = ''
    body_started = False
    ref_started = False

    for p in doc.paragraphs:
        text = p.text.strip()

        # 摘要之后视为正文开始
        if ('摘要' in text or '摘要：' in text) and '：' in text:
            body_started = True
            continue

        # 参考文献标题之后停止
        if text == '参考文献' or text.startswith('参考文献'):
            ref_started = True
            continue

        if body_started and not ref_started:
            body_text += text

    return body_text


def split_sentences(text: str) -> list[str]:
    """按中文标点分句。"""
    raw = re.split(r'[。！？；\n]', text)
    return [s.strip() for s in raw if len(s.strip()) > 1]


def check_banned_patterns(text: str) -> dict:
    """检查禁用句式。"""
    results = {}
    for pattern, description in BANNED_PATTERNS:
        matches = re.findall(pattern, text)
        results[description] = matches
    return results


def check_sentence_distribution(sentences: list[str]) -> dict:
    """分析句式长度分布。"""
    lengths = [len(s) for s in sentences]
    total = len(lengths) if lengths else 1

    short = sum(1 for l in lengths if l <= 8)
    medium = sum(1 for l in lengths if 9 <= l <= 24)
    long = sum(1 for l in lengths if l >= 25)

    # 检测连续 3 句以上长度相近（差异 < 5 字）
    consec_groups = 0
    i = 0
    while i < len(lengths) - 2:
        if (abs(lengths[i] - lengths[i + 1]) < 5 and
                abs(lengths[i + 1] - lengths[i + 2]) < 5):
            consec_groups += 1
            i += 3
        else:
            i += 1

    return {
        'total': total,
        'lengths': lengths,
        'short': short,
        'medium': medium,
        'long': long,
        'short_pct': short / total * 100,
        'medium_pct': medium / total * 100,
        'long_pct': long / total * 100,
        'consec_similar_groups': consec_groups,
    }


def check_first_person(text: str) -> list[str]:
    """检查第一人称使用。"""
    pattern = r'笔者|本文倾向于|个人判断|笔者觉得|笔者打算'
    return re.findall(pattern, text)


def check_colloquial(text: str) -> list[str]:
    """检查口语化表达覆盖。"""
    pattern = '|'.join(re.escape(w) for w in COLLOQUIAL_PATTERNS)
    return re.findall(pattern, text)


def check_citation_order(text: str) -> dict:
    """检查参考文献引用顺序（是否按首次出现顺序编号）。"""
    cits = re.findall(r'\[(\d+)\]', text)
    seen = []
    for c in cits:
        num = int(c)
        if num not in seen:
            seen.append(num)
    is_ordered = seen == sorted(seen) and seen == list(range(1, len(seen) + 1)) if seen else True
    return {
        'citations': cits,
        'order': seen,
        'is_ordered': is_ordered,
    }


def check_details_density(text: str) -> int:
    """检测具体细节密度（年份、金额、人名等硬细节）。"""
    detail_pattern = (
        r'\d{4}年|\d{2}年|'
        r'\d+万|\d+亿|\d+两|\d+道|\d+天|\d+人|'
        r'\d+％|\d+%|'
        r'\d+\.\d+亿|\d+\.\d+万'
    )
    return len(re.findall(detail_pattern, text))


def check_transition_chain(text: str) -> dict:
    """检测标准过渡词链式使用。"""
    found = {}
    for word in TRANSITION_WORDS:
        count = len(re.findall(re.escape(word), text))
        if count > 0:
            found[word] = count
    return found


def main():
    if len(sys.argv) < 2:
        print("用法: python aigc_checker.py <论文文件.docx>")
        sys.exit(1)

    filepath = sys.argv[1]
    doc = Document(filepath)
    body_text = extract_body_text(doc)
    sentences = split_sentences(body_text)

    print("=" * 60)
    print("AIGC 写作风格自查报告")
    print("=" * 60)

    # 1. 禁用句式
    print("\n── 1. 禁用句式检查 ──")
    banned = check_banned_patterns(body_text)
    all_clean = True
    for desc, matches in banned.items():
        if matches:
            all_clean = False
            print(f"  ⚠ FOUND ({len(matches)}): {desc}")
            for m in matches[:3]:
                print(f"      → \"{m}\"")
        else:
            print(f"  ✅ OK: {desc}")
    if all_clean:
        print("  结果：禁用句式零检出 ✅")

    # 2. 句式分布
    print("\n── 2. 句式分布 ──")
    dist = check_sentence_distribution(sentences)
    print(f"  总句数: {dist['total']}")
    print(f"  短句 ≤8字:      {dist['short']:4d} ({dist['short_pct']:.0f}%)  [建议 ~10%]")
    print(f"  中句 9-24字:    {dist['medium']:4d} ({dist['medium_pct']:.0f}%)  [建议 ~40%]")
    print(f"  长句 ≥25字:     {dist['long']:4d} ({dist['long_pct']:.0f}%)  [建议 ~50%]")
    if dist['consec_similar_groups'] > 0:
        print(f"  ⚠ 连续 3 句以上长度相近 (<5字差): {dist['consec_similar_groups']} 组")
    else:
        print(f"  ✅ 连续相近长度组: 0")

    # 3. 第一人称
    print("\n── 3. 第一人称 ──")
    fp = check_first_person(body_text)
    print(f"  出现次数: {len(fp)} (建议 2-4 次)")
    for f in fp:
        print(f"    → \"{f}\"")

    # 4. 口语化表达
    print("\n── 4. 口语化/非学术表达 ──")
    col = check_colloquial(body_text)
    print(f"  出现次数: {len(col)} (建议每 300 字至少 1 处)")
    target = max(1, len(body_text) // 300)
    if len(col) >= target:
        print(f"  ✅ 已达到建议密度 ({target} 处)")
    else:
        print(f"  ⚠ 未达建议密度 (当前 {len(col)}, 建议 ≥ {target})")
    for c in col[:10]:
        print(f"    → \"{c}\"")

    # 5. 引用顺序
    print("\n── 5. 参考文献引用顺序 ──")
    cit = check_citation_order(body_text)
    print(f"  引用标记: {cit['citations']}")
    print(f"  首次出现顺序: {cit['order']}")
    if cit['is_ordered']:
        print(f"  ✅ 按序排列")
    else:
        print(f"  ⚠ 未按首次出现顺序排列")

    # 6. 字数
    print(f"\n── 6. 正文字数 ──")
    print(f"  正文纯文字字数: {len(body_text)}")

    # 7. 细节密度
    print(f"\n── 7. 具体细节密度 ──")
    details = check_details_density(body_text)
    target_details = max(1, len(body_text) // 200)
    print(f"  硬细节数: {details} (建议每 200 字至少 1 个 = {target_details} 个)")
    if details >= target_details:
        print(f"  ✅ 已达到建议密度")
    else:
        print(f"  ⚠ 未达建议密度")

    # 8. 过渡词链
    print(f"\n── 8. 标准过渡词使用 ──")
    trans = check_transition_chain(body_text)
    if trans:
        total_trans = sum(trans.values())
        print(f"  过渡词总计: {total_trans} 次")
        for word, count in trans.items():
            print(f"    {word}: {count} 次")
        if total_trans > 5:
            print(f"  ⚠ 过渡词偏多，可能被识别为模板化写作")
    else:
        print(f"  未使用标准过渡链 ✅")

    print(f"\n{'=' * 60}")
    print("自查完成。以上均为风格参考指标，不代表 AIGC 检测结果。")


if __name__ == '__main__':
    main()
