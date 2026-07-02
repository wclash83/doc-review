#!/usr/bin/env python3
"""
审稿注入核心脚本 — review.py

核心策略：让代码做操作，让模型做判断。
模型只输出结构化 JSON 决策列表，代码负责精确 XML 操作。

功能：
  1. 读取审稿决策 JSON（遵循 review_schema.json）
  2. 对每条决策：
     a. 调用 comment.py 注入批注条目（操作 comments.xml 系列文件）
     b. 精细注入修订痕迹（操作 document.xml 中的文本内容）
     c. 注入批注范围标记（操作 document.xml 中的段落级标记）

处理顺序：先修订 → 后批注标记（修订会改变文本内容，批注标记需要基于修订后的文本定位）

用法：
  python review.py <unpacked_dir> <decisions_json> [--author NAME] [--initials XX] [--date DATE]
"""

import argparse
import json
import re
import sys
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

DOCX_PLUGIN_DIR = Path("/root/.codebuddy/plugins/marketplaces/codebuddy-plugins-official/plugins/docx/scripts")
sys.path.insert(0, str(DOCX_PLUGIN_DIR))
from comment import add_comment, _has_relationship, _has_content_type, _get_next_rid


def _ensure_comment_rels_and_content_types(unpacked_dir: Path) -> None:
    """
    确保 commentsExtended.xml, commentsIds.xml, commentsExtensible.xml
    的关系引用和内容类型都存在于 docx 包中。

    comment.py 的 _ensure_comment_relationships 只在首次添加批注时运行，
    且如果 comments.xml 关系已存在就直接返回，可能遗漏其他三个文件的关系。
    """
    import defusedxml.minidom

    rels_path = unpacked_dir / "word" / "_rels" / "document.xml.rels"
    ct_path = unpacked_dir / "[Content_Types].xml"

    # 关系文件中需要添加的三个条目
    extra_rels = [
        (
            "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
            "commentsExtended.xml",
        ),
        (
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
            "commentsIds.xml",
        ),
        (
            "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
            "commentsExtensible.xml",
        ),
    ]

    if rels_path.exists():
        next_rid = _get_next_rid(rels_path)
        dom = defusedxml.minidom.parseString(rels_path.read_text(encoding="utf-8"))
        root = dom.documentElement

        for rel_type, target in extra_rels:
            if not _has_relationship(rels_path, target):
                rel = dom.createElement("Relationship")
                rel.setAttribute("Id", f"rId{next_rid}")
                rel.setAttribute("Type", rel_type)
                rel.setAttribute("Target", target)
                root.appendChild(rel)
                next_rid += 1

        rels_path.write_bytes(dom.toxml(encoding="UTF-8"))

    # 内容类型文件中需要添加的三个条目
    extra_cts = [
        (
            "/word/commentsExtended.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
        ),
        (
            "/word/commentsIds.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml",
        ),
        (
            "/word/commentsExtensible.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml",
        ),
    ]

    if ct_path.exists():
        dom = defusedxml.minidom.parseString(ct_path.read_text(encoding="utf-8"))
        root = dom.documentElement

        for part_name, content_type in extra_cts:
            if not _has_content_type(ct_path, part_name):
                override = dom.createElement("Override")
                override.setAttribute("PartName", part_name)
                override.setAttribute("ContentType", content_type)
                root.appendChild(override)

        ct_path.write_bytes(dom.toxml(encoding="UTF-8"))


def load_decisions(decisions_path: Path) -> list:
    """加载并验证审稿决策 JSON"""
    with open(decisions_path, "r", encoding="utf-8") as f:
        decisions = json.load(f)
    if not isinstance(decisions, list):
        raise ValueError("决策 JSON 必须是数组")
    for d in decisions:
        for field in ["comment_id", "severity", "match_text", "comment_text", "suggestion"]:
            if field not in d:
                raise ValueError(f"决策 {d.get('comment_id', '?')} 缺少必需字段: {field}")
        if d["severity"] not in ("CRITICAL", "WARNING", "INFO"):
            raise ValueError(f"决策 {d['comment_id']} severity 无效: {d['severity']}")
        if "revision" in d:
            rev = d["revision"]
            if "old_text" not in rev or "new_text" not in rev:
                raise ValueError(f"决策 {d['comment_id']} revision 缺少字段")
            if rev["old_text"] == rev["new_text"]:
                raise ValueError(f"决策 {d['comment_id']} revision old/new 相同")
    return decisions


def _find_tag_start(xml: str, tag_name: str, before_pos: int) -> int | None:
    """
    在 xml 中从 before_pos 位置向前搜索指定的 XML 标签开始位置。

    精确匹配标签名，排除同前缀的其他标签。
    例如搜索 <w:r> 时排除 <w:rPr>, <w:rFonts>, <w:rStyle> 等。

    参数：
      tag_name: 要搜索的标签名（不含命名空间前缀的本地名称）
                例如 'r' 搜索 <w:r>, 'p' 搜索 <w:p>
      before_pos: 搜索到此位置之前

    返回：标签开始位置，或 None 如果未找到
    """
    # 构造正则：匹配 <w:tag_name> 或 <w:tag_name xxx>
    # 但不匹配 <w:tag_nameYYY（即标签名后面必须是非字母字符）
    pattern = re.compile(r'<w:' + tag_name + r'(?:\s[^>]*?)?>')

    # 从 before_pos 位置向前搜索
    # 找所有匹配，取最后一个在 before_pos 之前的
    for m in pattern.finditer(xml):
        if m.start() < before_pos:
            last_match = m
        else:
            break

    # 需要从后往前找，所以反向遍历
    # 更高效的方式：在 xml[:before_pos] 中找所有匹配，取最后一个
    matches = list(pattern.finditer(xml[:before_pos]))
    if matches:
        return matches[-1].start()
    return None


def inject_revision(document_xml: str, comment_id: int, old_text: str, new_text: str, author: str, date: str, del_id: int, ins_id: int) -> str:
    """
    精细修订注入：在 document.xml 中将 old_text 替换为 del+ins 标记组合。

    处理 <w:r> 中的 <w:t> 文本：
    1. 找到包含 old_text 的 <w:r>...</w:r> 整块
    2. 从中提取 <w:rPr> 格式属性
    3. 拆分 <w:t> 内容为 prefix + old_text + suffix
    4. 将原 <w:r> 替换为：
       - prefix_run（如 prefix 不为空）
       - <w:del> run 包含 old_text
       - <w:ins> run 包含 new_text
       - suffix_run（如 suffix 不为空）
    所有这些都是 <w:p> 的直接子元素级别。
    """
    text_pos = document_xml.find(old_text)
    if text_pos == -1:
        return document_xml

    # 向前搜索 <w:r>（使用精确标签匹配，排除 <w:rPr>, <w:rFonts> 等）
    r_start_pos = _find_tag_start(document_xml, 'r', text_pos)
    if r_start_pos is None:
        return document_xml

    # 向后搜索 </w:r>
    r_end_pos = document_xml.find("</w:r>", text_pos)
    if r_end_pos == -1:
        return document_xml
    r_end = r_end_pos + len("</w:r>")

    # 提取原 run 内容
    run_xml = document_xml[r_start_pos:r_end]

    # 提取 <w:rPr>
    rpr_match = re.search(r"<w:rPr>(.*?)</w:rPr>", run_xml, re.DOTALL)
    rpr = rpr_match.group(0) if rpr_match else ""

    # 提取 <w:t> 的完整文本和属性
    # 使用正则匹配 <w:t> 标签，注意 <w:t> 可能有属性如 xml:space="preserve"
    t_match = re.search(r"<w:t([^>]*>)(.*?)</w:t>", run_xml, re.DOTALL)
    if not t_match:
        return document_xml

    t_attrs_raw = t_match.group(1)  # 如 > 或 xml:space="preserve">
    t_content = t_match.group(2)    # 文本内容

    # 构造 <w:t> 的属性字符串（去掉 > 后面会补上）
    # t_attrs_raw 可能是 ">" 或 " xml:space=\"preserve\">"
    t_attr_str = t_attrs_raw.rstrip(">")

    # 拆分 t_content 为 prefix + old_text + suffix
    idx = t_content.find(old_text)
    if idx == -1:
        return document_xml  # 不应该在 <w:t> 中找不到 old_text

    prefix = t_content[:idx]
    suffix = t_content[idx + len(old_text):]

    # 构建替换块
    parts = []

    if prefix:
        t_attr = f'{t_attr_str}>'
        parts.append(f'<w:r>{rpr}<w:t{t_attr}{xml_escape(prefix)}</w:t></w:r>')

    parts.append(
        f'<w:del w:id="{del_id}" w:author="{xml_escape(author)}" w:date="{date}">'
        f'<w:r>{rpr}<w:delText xml:space="preserve">{xml_escape(old_text)}</w:delText></w:r>'
        f'</w:del>'
    )
    parts.append(
        f'<w:ins w:id="{ins_id}" w:author="{xml_escape(author)}" w:date="{date}">'
        f'<w:r>{rpr}<w:t xml:space="preserve">{xml_escape(new_text)}</w:t></w:r>'
        f'</w:ins>'
    )

    if suffix:
        t_attr = f'{t_attr_str}>'
        parts.append(f'<w:r>{rpr}<w:t{t_attr}{xml_escape(suffix)}</w:t></w:r>')

    replacement = "".join(parts)

    result = document_xml[:r_start_pos] + replacement + document_xml[r_end:]
    return result


def inject_comment_markers(document_xml: str, comment_id: int, search_text: str) -> str:
    """
    在 document.xml 中注入 commentRangeStart/End + commentReference 标记。

    关键约束：
    - OOXML Schema 要求段落元素顺序：<w:pPr> → 内容元素 → </w:p>
    - commentRangeStart 必须在 </w:pPr> 之后（如果段落有 pPr）
    - commentRangeEnd + reference 在 </w:p> 之前
    - 所有标记都是 <w:p> 的直接子元素

    策略：
    1. 找到包含 search_text 的段落
    2. 找到 </w:pPr> 位置（如有），在其后插入 commentRangeStart
    3. 在 </w:p> 前插入 commentRangeEnd + reference
    """
    pos = document_xml.find(search_text)
    if pos == -1:
        return document_xml

    # 找到包含此文本的 <w:p> 开始标签
    p_start_pos = _find_tag_start(document_xml, 'p', pos)
    if p_start_pos is None:
        return document_xml

    # 确认这是真正的 <w:p>（不是 <w:pPr>）
    tag_end_pos = document_xml.find(">", p_start_pos)
    if tag_end_pos == -1:
        return document_xml
    tag_text = document_xml[p_start_pos:tag_end_pos + 1]

    if "<w:pPr>" in tag_text or "<w:pPr " in tag_text:
        # 找到了 <w:pPr> 而不是 <w:p>，需要继续向前搜索
        p_start_pos = _find_tag_start(document_xml, 'p', p_start_pos)
        if p_start_pos is None:
            return document_xml

    # <w:p> 标签结束位置
    p_tag_end = document_xml.find(">", p_start_pos) + 1

    # 找到 </w:pPr> 位置（如有）
    # commentRangeStart 应插入到 </w:pPr> 之后
    ppr_close = document_xml.find("</w:pPr>", p_tag_end, pos)
    if ppr_close != -1 and ppr_close < pos:
        # 段落有 <w:pPr>，在 </w:pPr> 后插入 start marker
        insert_start_pos = ppr_close + len("</w:pPr>")
    else:
        # 段落没有 <w:pPr>，在 <w:p> 标签后直接插入
        insert_start_pos = p_tag_end

    # </w:p> 位置
    p_close = document_xml.find("</w:p>", pos)
    if p_close == -1:
        return document_xml

    start_marker = f'<w:commentRangeStart w:id="{comment_id}"/>'
    end_marker = f'<w:commentRangeEnd w:id="{comment_id}"/>'
    reference_run = (
        f'<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
        f'<w:commentReference w:id="{comment_id}"/></w:r>'
    )

    result = (
        document_xml[:insert_start_pos] +
        start_marker +
        document_xml[insert_start_pos:p_close] +
        end_marker +
        reference_run +
        document_xml[p_close:]
    )

    return result


def _find_paragraph_start(xml: str, pos: int) -> int | None:
    """
    从 pos 位置向前搜索真正的 <w:p> 开始标签（不是 <w:pPr> 或 <w:pStyle>）。
    使用精确标签名匹配。
    """
    p_start_pos = _find_tag_start(xml, 'p', pos)
    if p_start_pos is None:
        return None

    # 验证这不是 <w:pPr> 或 <w:pStyle>
    tag_end = xml.find(">", p_start_pos)
    if tag_end == -1:
        return None
    tag = xml[p_start_pos:tag_end + 1]

    if "<w:pPr>" in tag or "<w:pPr " in tag or "<w:pStyle" in tag:
        # 继续向前搜索
        return _find_paragraph_start(xml, p_start_pos)

    return p_start_pos


def generate_summary(decisions: list, skipped: list) -> str:
    """生成审稿摘要"""
    total = len(decisions)
    critical = sum(1 for d in decisions if d["severity"] == "CRITICAL")
    warning = sum(1 for d in decisions if d["severity"] == "WARNING")
    info = sum(1 for d in decisions if d["severity"] == "INFO")
    revisions = sum(1 for d in decisions if "revision" in d)
    skipped_count = len(skipped)

    lines = [
        "## 审稿注入摘要",
        "",
        "| 指标 | 数量 |",
        "|---|---|",
        f"| 成功注入批注 | {total - skipped_count} 条 |",
        f"| 匹配失败跳过 | {skipped_count} 条 |",
        f"| CRITICAL 级别 | {critical} 条 |",
        f"| WARNING 级别 | {warning} 条 |",
        f"| INFO 级别 | {info} 条 |",
        f"| 修订痕迹 | {revisions} 处 |",
    ]

    if skipped:
        lines.append("")
        lines.append("### 匹配失败列表")
        for s in skipped:
            mt = s['match_text'][:50] + "..." if len(s['match_text']) > 50 else s['match_text']
            lines.append(f"- 批注 #{s['comment_id']}：match_text `{mt}` 在 document.xml 中未找到")

    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="审稿注入核心脚本")
    parser.add_argument("unpacked_dir", help="解包后的 DOCX 目录路径")
    parser.add_argument("decisions_json", help="审稿决策 JSON 文件路径")
    parser.add_argument("--author", default="花叔 AI 审稿", help="批注/修订作者署名")
    parser.add_argument("--initials", default="花叔", help="批注作者缩写")
    parser.add_argument("--date", default="2025-01-01T00:00:00Z", help="修订日期（ISO 8601）")
    args = parser.parse_args()

    unpacked_dir = Path(args.unpacked_dir)
    decisions_path = Path(args.decisions_json)
    document_xml_path = unpacked_dir / "word" / "document.xml"

    decisions = load_decisions(decisions_path)
    print(f"加载了 {len(decisions)} 条审稿决策")

    if not document_xml_path.exists():
        print(f"错误：找不到 {document_xml_path}")
        sys.exit(1)
    document_xml = document_xml_path.read_text(encoding="utf-8")

    skipped = []
    next_del_id = 200
    next_ins_id = 300

    for d in decisions:
        cid = d["comment_id"]
        match_text = d["match_text"]
        comment_text = d["comment_text"]

        escaped_comment = xml_escape(comment_text)

        # 检查 match_text 是否在 document.xml 中
        if document_xml.find(match_text) == -1:
            print(f"⚠ 跳过批注 #{cid}：match_text 未找到")
            skipped.append(d)
            continue

        # 注入批注条目（comments.xml 系列，不改 document.xml）
        para_id, msg = add_comment(
            str(unpacked_dir), cid, escaped_comment, args.author, args.initials,
        )
        print(f"  批注 #{cid}: {msg}")

        # 先注入修订（如有）
        if "revision" in d:
            old_text = d["revision"]["old_text"]
            new_text = d["revision"]["new_text"]

            if document_xml.find(old_text) != -1:
                document_xml = inject_revision(
                    document_xml, cid, old_text, new_text,
                    args.author, args.date, next_del_id, next_ins_id
                )
                next_del_id += 1
                next_ins_id += 1
                print(f"  修订 #{cid}: `{old_text[:30]}...` → `{new_text[:30]}...`")
            else:
                print(f"⚠ 跳过修订 #{cid}：old_text 未找到")

        # 后注入批注标记
        # 如果 match_text 已被修订替换，用 revision.new_text 定位
        search_text = match_text
        if document_xml.find(search_text) == -1:
            if "revision" in d:
                search_text = d["revision"]["new_text"]
            if document_xml.find(search_text) == -1:
                print(f"⚠ 批注标记 #{cid} 注入失败：无法定位")
                continue

        document_xml = inject_comment_markers(document_xml, cid, search_text)

    document_xml_path.write_text(document_xml, encoding="utf-8")
    print(f"\n✅ document.xml 已更新（写入 {len(document_xml)} 字符）")

    # 确保所有 comment 相关文件的关系和内容类型都存在
    # comment.py 的 _ensure_comment_relationships 可能只添加了 comments.xml
    # 需要补充 commentsExtended.xml, commentsIds.xml, commentsExtensible.xml
    _ensure_comment_rels_and_content_types(unpacked_dir)

    summary = generate_summary(decisions, skipped)
    print(summary)

    summary_path = unpacked_dir / "review_summary.md"
    summary_path.write_text(summary, encoding="utf-8")
    print(f"\n摘要已保存到 {summary_path}")


if __name__ == "__main__":
    main()
