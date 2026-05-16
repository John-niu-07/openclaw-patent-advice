#!/usr/bin/env python3
"""Generate patent advice report as DOCX from markdown source."""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from pathlib import Path
from datetime import date

def set_cell_shading(cell, color_hex):
    """Set cell background color."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def add_styled_paragraph(doc, text, bold=False, size=11, color=None, space_before=0, space_after=6):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    return p

def add_info_row(doc, label, value):
    p = doc.add_paragraph()
    run_label = p.add_run(f"{label}：")
    run_label.bold = True
    run_label.font.size = Pt(11)
    run_value = p.add_run(value)
    run_value.font.size = Pt(11)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)

def create_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = h
        hdr[i].paragraphs[0].runs[0].bold = True
        hdr[i].paragraphs[0].runs[0].font.size = Pt(10)
        set_cell_shading(hdr[i], '2F5496')
        hdr[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    # Data
    for ri, row in enumerate(rows):
        cells = table.rows[ri + 1].cells
        for ci, val in enumerate(row):
            cells[ci].text = str(val)
            cells[ci].paragraphs[0].runs[0].font.size = Pt(9)
            if ri % 2 == 0:
                set_cell_shading(cells[ci], 'D6DCE5')
    return table

def main():
    output = Path('/Users/mike/.openclaw/workspace/patent/output/patent_advice_report.docx')
    doc = Document()

    # Page setup
    section = doc.sections[0]
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    # Title
    title = doc.add_heading('专利交底书修改意见报告', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)
    title.runs[0].font.size = Pt(22)

    # Basic info block
    doc.add_paragraph()
    info_items = [
        ("文件名", "交底书.docx"),
        ("分析日期", "2026-05-15"),
        ("分析维度", "创新点、技术描述、公式、权利要求、术语一致性、实施例、摘要"),
        ("专利类型", "发明专利"),
    ]
    for label, value in info_items:
        add_info_row(doc, label, value)

    doc.add_paragraph()

    # Executive summary
    doc.add_heading('执行摘要', level=1)
    p = doc.add_paragraph(
        '本交底书针对"基于ICP-氮离子注入的低损耗Si基GaN生长技术"，技术问题清晰（Al/Ga扩散导致Si衬底形成P型空穴层→射频损耗增大），'
        '解决方案明确（ICP-N离子注入形成N型施主层补偿P型受主），技术效果有量化数据支撑。'
    )
    p.paragraph_format.space_after = Pt(6)

    # Summary table
    summary_data = [
        ("高优先级", "4", "D4（无正式权利要求书）、D1（创新点机理不充分）、D2（参数依据缺失）、D6（缺少注入时间参数）"),
        ("中优先级", "9", "D1（创新点逻辑关系）、D2（P型形成机理）、D2（可重复性数据）、D4（参数不完整）、D4（步骤层级）、D6（膜厚参数）、D6（边界条件）、D7（缺少摘要章节）"),
        ("低优先级", "1", "D5（衬底描述用语不统一）"),
    ]
    create_table(doc, ["优先级", "问题数量", "主要问题"], summary_data)
    doc.add_paragraph()

    # Section divider
    doc.add_heading('详细分析', level=1)

    # D1
    doc.add_heading('D1: 创新点识别', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('基本清晰')

    doc.add_heading('发现的问题', level=3)
    d1_rows = [
        ("高", "第1节", "创新点形成机理描述不充分", "补充N型补偿物理机理说明"),
        ("高", "第6节/优点b", "效果数据测试条件信息缺失", "补充测试条件和对比基准样品信息"),
        ("中", "第1节", "三个创新点逻辑关系不明确", "明确三者主次关系和相互影响"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d1_rows)
    doc.add_paragraph()

    # D2
    doc.add_heading('D2: 技术描述', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('基本完整')

    doc.add_heading('发现的问题', level=3)
    d2_rows = [
        ("高", "第4节/S2", "ICP功率参数范围选择依据未说明", "补充参数优化依据或文献来源"),
        ("中", "第1节", "P型空穴层形成机理描述偏简略", "补充Al/Ga在Si中的受主电离特性说明"),
        ("中", "第6节/优点c", "工艺可重复性缺乏数据支撑", "补充多批次实验成品率和参数窗口数据"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d2_rows)
    doc.add_paragraph()

    # D3
    doc.add_heading('D3: 公式分析', level=2)
    p = doc.add_paragraph('全文未出现数学公式，本维度不适用。综合评级：低风险。')
    doc.add_paragraph()

    # D4
    doc.add_heading('D4: 权利要求', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('不完整（无正式权利要求书）')

    doc.add_heading('发现的问题', level=3)
    d4_rows = [
        ("高", "第5节/关键点和保护点", "无正式权利要求书，保护点未结构化", "将关键点和保护点转化为标准权利要求书格式"),
        ("中", "第5节/保护点3", "处理条件参数不完整", "补充完整工艺参数清单（注入时间、离子能量等）"),
        ("中", "第5节/主要工艺步骤", "工艺步骤层级关系不清晰", "明确主要步骤（4步）与详细步骤（7步）的保护关系"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d4_rows)
    doc.add_paragraph()

    # D5
    doc.add_heading('D5: 术语一致性', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('基本一致')

    doc.add_heading('发现的问题', level=3)
    d5_rows = [
        ('低', '全文', '衬底电阻特性描述用语不统一（4种表述混用）', "统一使用'高阻Si衬底'作为标准表述"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d5_rows)
    doc.add_paragraph()

    # D6
    doc.add_heading('D6: 实施例', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('基本充分')

    doc.add_heading('发现的问题', level=3)
    d6_rows = [
        ("高", "第4节/S21-S25", "ICP注入步骤缺少注入时间参数", "补充注入时间及N离子剂量控制依据"),
        ("中", "第4节/S31-S34", "AlN成核层缺少总厚度目标", "补充目标厚度范围和低温/高温比例依据"),
        ("中", "全文", "缺少失败模式和边界条件实施例", "补充参数边界条件和容差范围说明"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d6_rows)
    doc.add_paragraph()

    # D7
    doc.add_heading('D7: 摘要', level=2)
    p = doc.add_paragraph()
    p.add_run('综合评级：').bold = True
    p.add_run('基本规范')

    doc.add_heading('发现的问题', level=3)
    d7_rows = [
        ("中", "无独立摘要章节", "文档缺少按专利规范撰写的独立摘要", "按不超过300字要求撰写独立摘要章节"),
    ]
    create_table(doc, ["优先级", "位置", "问题简述", "修改建议"], d7_rows)
    doc.add_paragraph()

    # Summary table - full
    doc.add_heading('修改意见汇总表', level=1)
    full_rows = [
        ("高", "D4", "第5节", "无正式权利要求书，保护点未结构化", "将关键点和保护点转化为标准权利要求书格式"),
        ("高", "D1", "第1节", "创新点形成机理描述不充分", "补充N型补偿物理机理说明"),
        ("高", "D2", "第4节/S2", "ICP功率参数范围选择依据未说明", "补充参数优化依据或文献来源"),
        ("高", "D6", "第4节/S21-S25", "ICP注入步骤缺少注入时间参数", "补充注入时间及N离子剂量控制依据"),
        ("中", "D1", "第1节", "三个创新点逻辑关系不明确", "明确三者主次关系和相互影响"),
        ("中", "D2", "第1节", "P型空穴层形成机理描述偏简略", "补充Al/Ga在Si中的受主电离特性说明"),
        ("中", "D2", "第6节/优点c", "工艺可重复性缺乏数据支撑", "补充多批次实验成品率和参数窗口数据"),
        ("中", "D4", "第5节/保护点3", "处理条件参数不完整", "补充完整工艺参数清单"),
        ("中", "D4", "第5节/主要工艺步骤", "工艺步骤层级关系不清晰", "明确主要步骤与详细步骤的保护关系"),
        ("中", "D6", "第4节/S31-S34", "AlN成核层缺少总厚度目标", "补充目标厚度范围和低温/高温比例依据"),
        ("中", "D6", "全文", "缺少失败模式和边界条件实施例", "补充参数边界条件和容差范围说明"),
        ("中", "D7", "无独立摘要", "缺少按专利规范撰写的独立摘要", "按不超过300字要求撰写独立摘要"),
        ('低', 'D5', '全文', '衬底描述用语不统一（4种表述混用）', "统一使用'高阻Si衬底'表述"),
        ("高", "D1", "第6节/优点b", "效果数据测试条件信息缺失", "补充测试条件和对比基准样品信息"),
    ]
    create_table(doc, ["优先级", "维度", "位置", "问题简述", "修改建议"], full_rows)
    doc.add_paragraph()

    # Next steps
    doc.add_heading('下一步行动建议', level=1)

    doc.add_heading('优先行动（高优先级）', level=2)
    steps_h = [
        '【D4】将第5节的"关键点和保护点"转化为标准权利要求书格式。建议：独立权利要求覆盖ICP-N注入步骤+N型补偿机理+抑制P型沟道；MOCVD外延步骤作为另一独立权利要求；从属权利要求覆盖具体参数范围。',
        '【D1】补充N型补偿物理机理描述：N离子注入Si后形成浅施主能级，在高温MOCVD过程中扩散进来的Al/Ga受主被N施主补偿，形成耗尽层而非导电沟道。',
        '【D2+D6】补充ICP工艺参数（尤其是注入时间）的优化依据，以及下电极功率5-10W范围的边界效果说明。',
    ]
    for i, s in enumerate(steps_h, 1):
        p = doc.add_paragraph()
        p.add_run(f"{i}. ").bold = True
        p.add_run(s)
        p.paragraph_format.space_after = Pt(6)

    doc.add_heading('次优先行动（中优先级）', level=2)
    steps_m = [
        "【D6】补充AlN成核层厚度目标、GaN各层的厚度范围。",
        "【D7】按专利局规范撰写独立摘要章节（技术问题+技术手段+技术效果+主要特征，不超过300字）。",
        "【D6】补充至少一个参数边界/失败模式的实施例说明。",
        "【D1】补充测试条件（CPW结构尺寸、样品厚度、测试温度）和对比样品信息。",
    ]
    for i, s in enumerate(steps_m, 1):
        p = doc.add_paragraph()
        p.add_run(f"{i}. ").bold = True
        p.add_run(s)
        p.paragraph_format.space_after = Pt(6)

    doc.add_heading('优化建议（低优先级）', level=2)
    steps_l = ["【D5】全文统一'高阻Si衬底'表述，消除混用。"]
    for i, s in enumerate(steps_l, 1):
        p = doc.add_paragraph()
        p.add_run(f"{i}. ").bold = True
        p.add_run(s)
        p.paragraph_format.space_after = Pt(6)

    doc.add_paragraph()
    doc.add_paragraph('*本报告由 OpenClaw Patent Advice Skill 自动生成，分析结果仅供参考，最终决策由代理人和发明人共同做出。*').paragraph_format.space_before = Pt(12)

    doc.save(output)
    print(f"DOCX report saved: {output}")

if __name__ == "__main__":
    main()