#!/usr/bin/env python3
"""Add precise comments to patent DOCX — pure zipfile/ETree approach, no comments part hackery."""
import zipfile, shutil, re, copy
from pathlib import Path
from lxml import etree
from datetime import date

W  = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
OP = 'http://schemas.openxmlformats.org/package/2006/relationships'
OX = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

W_NS   = f'{{{W}}}'
OX_NS  = f'{{{OX}}}'
OP_NS  = f'{{{OP}}}'
OX_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# ─── Paragraph search ───────────────────────────────────────────────────────

def para_contains(para_text, keywords):
    for kw in keywords:
        if kw in para_text:
            return True, kw
    return False, None

# ─── Build comments.xml ─────────────────────────────────────────────────────

def build_comments_xml(comments_list):
    """Build a complete w:comments XML document. comments_list = list of (id, author, date, text)"""
    root = etree.fromstring(
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
    )
    for cid, author, date_str, text in comments_list:
        comment = etree.SubElement(root, f'{W_NS}comment')
        comment.set(f'{W_NS}id', str(cid))
        comment.set(f'{W_NS}author', author)
        comment.set(f'{W_NS}date', date_str)
        comment.set(f'{W_NS}initials', 'PA')

        p = etree.SubElement(comment, f'{W_NS}p')
        pPr = etree.SubElement(p, f'{W_NS}pPr')
        pStyle = etree.SubElement(pPr, f'{W_NS}pStyle')
        pStyle.set(f'{W_NS}val', 'CommentText')

        # Word stores multiline comments with multiple runs; we collapse to one run
        r = etree.SubElement(p, f'{W_NS}r')
        rPr = etree.SubElement(r, f'{W_NS}rPr')
        rStyle = etree.SubElement(rPr, f'{W_NS}rStyle')
        rStyle.set(f'{W_NS}val', 'CommentReference')
        t = etree.SubElement(r, f'{W_NS}t')
        t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

# ─── Annotate document.xml ──────────────────────────────────────────────────

def add_comment_markers_to_xml(doc_xml_bytes, para_annotations):
    """
    doc_xml_bytes: raw bytes of word/document.xml
    para_annotations: list of (para_idx_0based, comment_id, comment_text_for_ref)
    Returns modified doc_xml_bytes.
    """
    parser = etree.XMLParser(remove_blank_text=False)
    tree = etree.fromstring(doc_xml_bytes, parser)

    # Build paragraph index
    all_paras = tree.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')

    # For each annotation, find the paragraph and add markers
    for (para_idx, comment_id) in para_annotations:
        if para_idx >= len(all_paras):
            continue
        para = all_paras[para_idx]

        # Insert commentRangeStart at the beginning
        cs = etree.Element(f'{W_NS}commentRangeStart')
        cs.set(f'{W_NS}id', str(comment_id))
        para.insert(0, cs)

        # Append commentRangeEnd + commentReference run at the end
        ce = etree.Element(f'{W_NS}commentRangeEnd')
        ce.set(f'{W_NS}id', str(comment_id))
        para.append(ce)

        ref_run = etree.SubElement(para, f'{W_NS}r')
        rPr = etree.SubElement(ref_run, f'{W_NS}rPr')
        rStyle = etree.SubElement(rPr, f'{W_NS}rStyle')
        rStyle.set(f'{W_NS}val', 'CommentReference')
        comment_ref = etree.SubElement(ref_run, f'{W_NS}commentReference')
        comment_ref.set(f'{W_NS}id', str(comment_id))

    return etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)

# ─── Update [Content_Types].xml ──────────────────────────────────────────────

CT_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="comments" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
    '</Types>'
)

def add_comments_content_type(content_types_xml_bytes):
    parser = etree.XMLParser(remove_blank_text=False)
    tree = etree.fromstring(content_types_xml_bytes, parser)

    # Already has comments type?
    for child in tree:
        if child.get('Extension') == 'comments':
            return content_types_xml_bytes  # already present

    # Add Override for comments
    override = etree.SubElement(tree, '{http://schemas.openxmlformats.org/package/2006/content-types}Override')
    override.set('PartName', '/word/comments.xml')
    override.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml')

    return etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)

# ─── Update document.xml.rels ──────────────────────────────────────────────

def add_comments_rel(rels_xml_bytes):
    parser = etree.XMLParser(remove_blank_text=False)
    tree = etree.fromstring(rels_xml_bytes, parser)

    # Check if already has comments rel
    for child in tree:
        if 'comments' in child.get('Target', '').lower():
            return rels_xml_bytes  # already present

    # Find next rId
    max_id = 0
    for child in tree:
        rid = child.get('Id', '')
        if rid.startswith('rId'):
            try:
                num = int(rid[3:])
                max_id = max(max_id, num)
            except ValueError:
                pass

    new_rel = etree.SubElement(tree, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
    new_rel.set('Id', f'rId{max_id + 1}')
    new_rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments')
    new_rel.set('Target', 'comments.xml')

    return etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)

# ─── Main ───────────────────────────────────────────────────────────────────

def main():
    input_path  = Path('/Users/mike/.openclaw/workspace/patent/交底书.docx')
    output_path = Path('/Users/mike/.openclaw/workspace/patent/output/交底书_带批注.docx')
    output_path.parent.mkdir(parents=True, exist_ok=True)

    date_str = '2026-05-15'

    # ── Load source DOCX paragraph texts ──
    with zipfile.ZipFile(str(input_path), 'r') as z:
        doc_xml_bytes = z.read('word/document.xml')
        content_types_bytes = z.read('[Content_Types].xml')
        rels_bytes = z.read('word/_rels/document.xml.rels')
        all_files = {name: z.read(name) for name in z.namelist()}

    # ── Read paragraph texts for search ──
    parser = etree.XMLParser(remove_blank_text=False)
    doc_tree = etree.fromstring(doc_xml_bytes, parser)
    all_paras = doc_tree.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')

    para_texts = [''.join(t.text or '' for t in p.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')) for p in all_paras]

    # ── Findings: (para_hint_idx, search_keywords, comment_text) ──
    findings = [
        (3,  ['Al、Ga原子会向高阻Si衬底扩散'],
             '[D1-高] 创新点形成机理描述不充分\n\n问题：仅说明"Al/Ga与N离子反应"，未解释N型施主补偿P型受主的物理机制（载流子浓度、能带弯曲、耗尽层形成）。\n建议：补充N离子注入形成N型层的物理机理描述，说明浅施主能级位置和载流子补偿效果。'),

        (66, ['30GHz', 'RF损耗', '-2.2dB'],
             '[D1-高] 效果数据测试条件信息缺失\n\n问题："优化后样品在30GHz时损耗可降低至-2.2dB/mm"——对比样品名称、测试条件（温度、样品厚度、CPW结构尺寸）、测量方法未说明。\n建议：补充测试条件和对比基准样品信息，明确CPW结构尺寸、衬底厚度、测试温度等参数。'),

        (2,  ['本发明要解决'],
             '[D1-中] 三个创新点逻辑关系不明确\n\n问题：问题1强调"降低射频损耗"，问题2强调"晶格质量较高"，问题3强调"工艺简单"，三者是否存在权衡关系未说明。\n建议：明确三个技术效果之间的关系，是同时满足还是有主次之分。'),

        (32, ['上电极200W', '下电极5-10W'],
             '[D2-高] ICP功率参数范围选择依据未说明\n\n问题："上电极200W，下电极5-10W"——5-10W的下限与上限相差一倍，缺乏参数选择依据。\n建议：补充参数优化实验数据或文献依据，说明上下电极功率比例对N离子注入剂量和分布的影响。'),

        (3,  ['受主型杂质', '空穴层', '寄生导电沟道'],
             '[D2-中] P型空穴层形成机理描述偏简略\n\n问题：仅描述"Al、Ga原子向高阻Si衬底扩散，形成受主型杂质"，但Al/Ga在Si中是替位式还是间隙式扩散、受主能级位置未说明。\n建议：补充Al/Ga在Si中的扩散机制和受主电离特性的简要说明。'),

        (67, ['工艺简单', '可重复性'],
             '[D2-中] 工艺可重复性缺乏数据支撑\n\n问题："工艺简单且具有较高的可重复性"缺乏数据支撑，未给出工艺窗口和成品率数据。\n建议：补充工艺参数窗口范围和多批次实验的成品率或RF损耗标准差数据。'),

        (54, ['上电极功率200W', '下电极功率5-10W', 'N2气体流量为90sccm'],
             '[D4-中] 处理条件参数不完整\n\n问题：仅给出"上电极功率200W，下电极功率5-10W，N2气体流量为90sccm"，但缺少注入时间、腔室压力、脉冲/连续模式、离子能量等关键参数。\n建议：补充完整的工艺参数清单，并说明参数上限和下限的依据。'),

        (56, ['主要工艺步骤', '选用Si（111）衬底'],
             '[D4-中] 工艺步骤层级关系不清晰\n\n问题：主要工艺步骤（4步）与详细描述（7大步骤+多个子步骤）的层级关系不清晰，可能导致保护范围理解歧义。\n建议：明确主要步骤作为独立权利要求，详细步骤作为从属权利要求或说明书实施例。'),

        (29, ['S21', '真空分子泵'],
             '[D6-高] ICP注入步骤缺少注入时间参数\n\n问题：S21-S25详细描述了真空度、气体流量、功率，但完全未提及注入持续时间。\n建议：补充注入时间参数，并说明其对N离子剂量（面密度）的影响，以及与下电极功率的配合关系。'),

        (35, ['S31', 'MOCVD工艺', '反应室温度为900'],
             '[D6-中] AlN成核层缺少总厚度目标\n\n问题：S31-S34描述了低温6-12min、高温24-48min的生长时间，但未给出最终的AlN成核层总厚度目标。\n建议：补充AlN成核层的目标厚度范围，以及低温/高温各占比例对结晶质量的影响。'),
    ]

    # ── Resolve paragraph positions ──
    print('=== Resolving paragraph positions ===')
    resolved = []  # [(para_idx, comment_id, comment_text)]

    for hint_idx, keywords, comment_text in findings:
        found_idx = None
        matched_kw = None
        search_from = max(0, hint_idx - 5)
        search_to   = min(len(para_texts), hint_idx + 30)

        for i in range(search_from, search_to):
            if para_contains(para_texts[i], keywords)[0]:
                found_idx = i
                matched_kw = keywords[0]
                break

        if found_idx is None:
            if 0 <= hint_idx < len(para_texts) and para_texts[hint_idx].strip():
                found_idx = hint_idx
                matched_kw = keywords[0]
            else:
                print(f'  SKIP: {keywords[0]}...')
                continue

        resolved.append((found_idx, matched_kw, comment_text))
        print(f'  [{found_idx}] "{matched_kw[:30]}" → {comment_text[:50]}...')

    print(f'\n=== Annotating {len(resolved)} positions ===')

    # ── Build comments XML ──
    comments_list = [
        (i, 'Patent Advice Agent', date_str, text)
        for i, (_, _, text) in enumerate(resolved)
    ]
    comments_xml = build_comments_xml(comments_list)

    # ── Annotate document.xml ──
    para_annotations = [(idx, i) for i, (idx, _, _) in enumerate(resolved)]
    annotated_doc_xml = add_comment_markers_to_xml(doc_xml_bytes, para_annotations)

    # ── Update content types and rels ──
    updated_content_types = add_comments_content_type(content_types_bytes)
    updated_rels = add_comments_rel(rels_bytes)

    # ── Write output DOCX ──
    output_files = dict(all_files)
    output_files['word/document.xml'] = annotated_doc_xml
    output_files['word/comments.xml']  = comments_xml
    output_files['[Content_Types].xml'] = updated_content_types
    output_files['word/_rels/document.xml.rels'] = updated_rels

    with zipfile.ZipFile(str(output_path), 'w', zipfile.ZIP_DEFLATED) as zout:
        for fname, fdata in output_files.items():
            zout.writestr(fname, fdata)

    print(f'\nDone. {len(resolved)} comments added.')
    print(f'Output: {output_path}')


if __name__ == '__main__':
    main()