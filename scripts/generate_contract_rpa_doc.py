"""Generate the Green Town contract-management RPA requirements DOCX.

The script builds a formatted Word document for the "合同应收计划配置流程"
requirements note.  It is intentionally portable: by default it writes to the
current working directory, and optional screenshots can be supplied through a
JSON mapping instead of hard-coded local Windows clipboard paths.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Mapping

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

OUT_NAME = "绿管合同管理RPA_合同应收计划配置流程需求说明_V0.1_待确认.docx"
FLOW_NAME = "绿管合同管理RPA_流程图_V01.png"

NAVY, BLUE, TEXT, MUTED = "1F4D78", "2E74B5", "222222", "666666"
LIGHT_BLUE, PALE_YELLOW, PALE_RED, PALE_GREEN = "E8EEF5", "FFF7E6", "FCE8E6", "EAF4EA"

IMAGE_CAPTIONS = {
    "basic": "图 2  CPMS 测试页面：合同信息确认、服务终止后未售货值计费规则、合同预估货值",
    "fees": "图 3  CPMS 测试页面：合同涉及费项勾选",
    "payment_list": "图 4  CPMS 测试页面：按费用科目查看和新增收款计划",
    "payment_node": "图 5  CPMS 测试页面：工程节点类收款计划示例",
    "payment_cycle": "图 6  CPMS 测试页面：固定周期类收款计划示例",
    "deduct": "图 7  CPMS 测试页面：抵扣规则配置",
    "deduct_limit": "图 8  CPMS 测试页面：抵扣计划选择与单次抵扣上限",
    "overall": "图 9  CPMS 测试页面：全盘结算规则清单与校验信息",
}


def set_font(run, size=None, bold=None, color=None, italic=None):
    run.font.name = "Microsoft YaHei"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Microsoft YaHei")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Microsoft YaHei")
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if italic is not None:
        run.italic = italic


def shade(table_cell, color):
    tc_pr = table_cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), color)


def set_cell_width(table_cell, dxa):
    tc_pr = table_cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(dxa))
    tc_w.set(qn("w:type"), "dxa")
    tc_mar = tc_pr.find(qn("w:tcMar"))
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for name, value in (("top", 80), ("bottom", 80), ("start", 120), ("end", 120)):
        node = tc_mar.find(qn(f"w:{name}"))
        if node is None:
            node = OxmlElement(f"w:{name}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def geometry(table, widths):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    ind = tbl_pr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        tbl_pr.append(ind)
    ind.set(qn("w:w"), "120")
    ind.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        grid.append(grid_col)
    for row in table.rows:
        for i, table_cell in enumerate(row.cells):
            set_cell_width(table_cell, widths[i])
            table_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def write_cell(table_cell, value, size=9.1, bold=False, color=TEXT):
    table_cell.text = ""
    paragraph = table_cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.08
    run = paragraph.add_run(str(value))
    set_font(run, size, bold, color)


def add_table(doc, headers, rows, widths, font_size=9.1):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    geometry(table, widths)
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    node = OxmlElement("w:tblHeader")
    node.set(qn("w:val"), "true")
    tr_pr.append(node)
    for i, header in enumerate(headers):
        shade(table.rows[0].cells[i], LIGHT_BLUE)
        write_cell(table.rows[0].cells[i], header, font_size, True, NAVY)
    for values in rows:
        row = table.add_row()
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for i, value in enumerate(values):
            write_cell(row.cells[i], value, font_size)
    return table


def para(doc, text="", size=10.5, bold=False, color=TEXT, before=0, after=6, align=None, italic=False):
    paragraph = doc.add_paragraph()
    if align is not None:
        paragraph.alignment = align
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = 1.1
    run = paragraph.add_run(text)
    set_font(run, size, bold, color, italic)
    return paragraph


def heading(doc, text, level=1):
    paragraph = doc.add_paragraph(style=f"Heading {level}")
    run = paragraph.add_run(text)
    set_font(run, {1: 16, 2: 13, 3: 12}[level], True, {1: BLUE, 2: BLUE, 3: NAVY}[level])
    return paragraph


def bullet(doc, text):
    paragraph = doc.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing = 1.1
    run = paragraph.add_run(text)
    set_font(run, 10.1, False, TEXT)
    return paragraph


def callout(doc, label, text, fill=PALE_YELLOW):
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    geometry(table, [9360])
    table_cell = table.cell(0, 0)
    shade(table_cell, fill)
    table_cell.text = ""
    paragraph = table_cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(1)
    paragraph.paragraph_format.space_after = Pt(1)
    run = paragraph.add_run(label + "：")
    set_font(run, 10.3, True, NAVY)
    run = paragraph.add_run(text)
    set_font(run, 10.3, False, TEXT)
    para(doc, "", after=1)


def code(doc, text):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.left_indent = Inches(0.12)
    paragraph.paragraph_format.right_indent = Inches(0.12)
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.0
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), "F5F5F5")
    paragraph._p.get_or_add_pPr().append(shd)
    run = paragraph.add_run(text)
    set_font(run, 8.35, False, "333333")


def add_caption(doc, text):
    return para(doc, text, 9, False, MUTED, after=6, align=WD_ALIGN_PARAGRAPH.CENTER)


def add_image(doc, path, caption):
    image_path = Path(path)
    if not image_path.exists():
        para(doc, f"[截图文件缺失：{image_path.name}]", 9.5, False, "9B1C1C")
        return
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.add_run().add_picture(str(image_path), width=Inches(6.6))
    add_caption(doc, caption)


def create_flow_chart(path: Path):
    from PIL import Image, ImageDraw, ImageFont

    width, height = 1800, 460
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    try:
        title_font = ImageFont.truetype("msyh.ttc", 32)
        body_font = ImageFont.truetype("msyh.ttc", 25)
    except OSError:
        title_font = ImageFont.load_default()
        body_font = ImageFont.load_default()

    boxes = [
        (45, 150, 345, 330, "源库取数\necology10"),
        (470, 150, 770, 330, "清洗转换\n字段/单位/日期"),
        (895, 150, 1195, 330, "CPMS 页面录入\n步骤 1-4"),
        (1320, 150, 1620, 330, "clm 库回查\n对账与异常"),
    ]
    draw.text((45, 40), "绿管合同管理 RPA 流程（待测试环境和样本配对后执行）", font=title_font, fill="#1F4D78")
    for x1, y1, x2, y2, label in boxes:
        draw.rounded_rectangle((x1, y1, x2, y2), radius=18, fill="#E8EEF5", outline="#2E74B5", width=4)
        for i, line in enumerate(label.split("\n")):
            bbox = draw.textbbox((0, 0), line, font=body_font)
            text_x = x1 + (x2 - x1 - (bbox[2] - bbox[0])) / 2
            text_y = y1 + 48 + i * 46
            draw.text((text_x, text_y), line, font=body_font, fill="#1F4D78")
    for i in range(3):
        x = boxes[i][2] + 30
        y = 240
        draw.line((x, y, x + 55, y), fill="#2E74B5", width=6)
        draw.polygon([(x + 55, y), (x + 33, y - 13), (x + 33, y + 13)], fill="#2E74B5")
    img.save(path)


def load_images(mapping_file: Path | None) -> Mapping[str, str]:
    if not mapping_file:
        return {}
    with mapping_file.open("r", encoding="utf-8") as file:
        data = json.load(file)
    return {key: str(value) for key, value in data.items()}


def build_document(output: Path, image_paths: Mapping[str, str]) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    flow = output.parent / FLOW_NAME
    create_flow_chart(flow)

    doc = Document()
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Inches(0.75), Inches(0.7)
    sec.left_margin, sec.right_margin = Inches(0.75), Inches(0.75)
    sec.header_distance, sec.footer_distance = Inches(0.3), Inches(0.32)

    for name, size, color, before, after in [
        ("Normal", 10.5, TEXT, 0, 6),
        ("Heading 1", 16, BLUE, 12, 6),
        ("Heading 2", 13, BLUE, 10, 5),
        ("Heading 3", 12, NAVY, 8, 4),
        ("List Bullet", 10.1, TEXT, 0, 4),
    ]:
        style = doc.styles[name]
        style.font.name = "Microsoft YaHei"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.1
    doc.styles["Heading 1"].font.bold = True
    doc.styles["Heading 2"].font.bold = True
    doc.styles["Heading 3"].font.bold = True

    header = sec.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_font(header.add_run("绿管合同管理 RPA｜合同应收计划配置流程需求说明 V0.1"), 8.5, False, MUTED)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(footer.add_run("待客户确认版｜2026-07-17"), 8.5, False, MUTED)

    para(doc, "绿管合同管理 RPA 项目", 12, True, BLUE, after=4, align=WD_ALIGN_PARAGRAPH.CENTER)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(8)
    set_font(title.add_run("合同应收计划配置流程需求说明"), 24, True, NAVY)
    para(doc, "版本：V0.1（待客户确认）｜日期：2026 年 7 月 17 日", 11, False, MUTED, after=24, align=WD_ALIGN_PARAGRAPH.CENTER)
    callout(doc, "文档定位", "本版基于已提供的字段说明、流程方案和 CPMS 测试页面截图整理。用于确认 RPA 的业务范围、页面录入规则、数据查询方式及当前测试依赖；不将尚未配对的环境和缺失字段规则视为已确认需求。")

    heading(doc, "记录更改历史")
    add_table(doc, ["版本", "日期", "说明", "状态"], [("V0.1", "2026-07-17", "根据客户提供的文档、压缩包字段说明、数据库核查结果及 CPMS 测试页面截图形成初稿。", "待客户确认")], [1100, 1400, 5550, 1310], 9.2)

    heading(doc, "1. 流程概览")
    add_table(doc, ["项目", "需求说明"], [
        ("流程名称", "合同应收计划配置流程"),
        ("流程目标", "从泛微 ecology10 读取 AI 解析后的代建合同数据，清洗并转换后录入 CPMS 合同管理系统，最终回查 clm 目标库。"),
        ("涉及系统", "源：泛微 ecology10；目标：CPMS 合同管理系统页面及 clm 数据库。"),
        ("覆盖页面", "1. 合同信息确认；2. 收款明细配置；3. 抵扣规则配置；4. 全盘结算规则配置。"),
        ("输入/输出", "输入：合同主表、项目补充信息、收款条款、结算规则及可选明细；输出：CPMS 测试环境中已保存的合同计划配置和回查对账结果。"),
        ("触发方式", "待确认。建议按客户指定合同清单触发，先进行数据完整性校验，再执行录入。"),
        ("处理原则", "生产源库只读；录入仅限客户确认的 CPMS 测试环境；字段缺失、项目/节点不可选、金额不一致时进入异常清单，不自行填默认值。"),
    ], [2050, 7310], 9.2)

    heading(doc, "2. 业务流程")
    heading(doc, "2.1 流程图", 2)
    add_image(doc, str(flow), "图 1  合同应收计划配置 RPA 主流程")
    heading(doc, "2.2 业务流程描述", 2)
    para(doc, "RPA 以一份源合同为处理单位。先读取合同基础信息、项目/分期/业态、费用科目、收款条款和结算规则；再按 CPMS 页面规则进行字段转换、金额重算和可选项匹配；页面保存后，按合同编号及有效版本回查 clm 目标库，输出通过、待确认和异常项。", 10.4)
    bullet(doc, "合同信息确认是后续配置前提：项目、签约日期、服务周期、分期/业态、费用科目需先完成或被识别为异常。")
    bullet(doc, "收款计划按“费用科目 + 收款条件 + 分期/业态/期数”拆分为页面计划；每一行确认保存后，才新增下一行。")
    bullet(doc, "抵扣规则、服务终止后未售货值规则、全盘结算规则均为可选模块：源数据为空时允许跳过。")
    callout(doc, "当前测试前提", "需客户提供成对的测试环境或一份可回放的完整源合同，并确保该合同对应的项目、分期/业态和工程节点可以在 CPMS 测试环境选择。", PALE_RED)

    heading(doc, "3. 流程操作步骤详解")
    heading(doc, "3.1 步骤 0：源数据读取与预校验", 2)
    add_table(doc, ["检查项", "读取方式", "RPA 处理要求"], [
        ("合同基础信息", "uf_djhtqc1：合同编号、合同名称、签约日期、服务周期等。", "合同编号、名称、签约日期、服务周期、项目为新建合同的关键前提；缺失则不进入页面录入。"),
        ("项目补充信息", "uf_djhtqc12446：通过 FORM_DATA_ID 关联读取项目名称、项目编号。", "项目必须能匹配 CPMS 测试环境中可选择的项目。"),
        ("收款/结算条款", "uf_sktksjk、uf_djfjsgzsjk：通过源合同编号 clm_contr_no 与 htbh 关联。", "按条款逐行转换，不能按主表长数字 ID 关联。"),
        ("可选明细", "按 FORM_DATA_ID 查询产品/业态、不可售类型、未售货值规则等表。", "项目补充信息通常必查；其他明细仅在本次测试包含对应页面模块时读取。"),
    ], [1700, 3350, 4310], 9.0)
    para(doc, "源合同定位及条款读取示例：", 10.3, True, NAVY, after=3)
    code(doc, """-- :source_contract_code 替换为选定源合同编号
SELECT c.ID, c.FORM_DATA_ID, c.clm_contr_no, c.clm_contr_name,
       c.clm_sign_date, c.htfwqsj, p.xmmc, p.xmbh
FROM ecology10.uf_djhtqc1 c
LEFT JOIN ecology10.uf_djhtqc12446 p ON p.FORM_DATA_ID = c.FORM_DATA_ID
WHERE BINARY c.clm_contr_no = BINARY :source_contract_code;

SELECT * FROM ecology10.uf_sktksjk
WHERE BINARY htbh = BINARY :source_contract_code ORDER BY ID;
SELECT * FROM ecology10.uf_djfjsgzsjk
WHERE BINARY htbh = BINARY :source_contract_code ORDER BY ID;""")

    sections = [
        ("3.2 步骤 1：合同信息确认", "basic"),
        ("3.3 步骤 1：合同涉及费项", "fees"),
        ("3.4 步骤 2：收款明细配置", "payment_list"),
        ("3.5 步骤 2：工程节点和固定周期两类页面", "payment_node"),
    ]
    for title_text, image_key in sections:
        heading(doc, title_text, 2)
        if image_key in image_paths:
            add_image(doc, image_paths[image_key], IMAGE_CAPTIONS[image_key])
        else:
            para(doc, f"[未提供截图：{image_key}]", 9.5, False, "9B1C1C")

    if "payment_cycle" in image_paths:
        add_image(doc, image_paths["payment_cycle"], IMAGE_CAPTIONS["payment_cycle"])
    add_table(doc, ["计费模式", "页面公式", "源字段"], [
        ("费率模式", "计费基数 × 费率÷100 × 调整系数÷100 × 收款比例÷100 + 调整项", "计费基数、fl（费率）、dzxs（调整系数）、skbl（收款比例）、dzx（调整项）。"),
        ("费额模式", "费额 × 调整系数÷100 × 收款比例÷100 + 调整项", "fe（费额）、dzxs、skbl、dzx。"),
    ], [1700, 4050, 3610], 9.0)
    para(doc, "已确认的收款条件编码：0 固定周期、1 工程节点、2 销售节点、3 回款节点、4 去化率节点、5 其他；jffs=0 为费率模式，jffs=1 为费额模式。", 9.8, False, MUTED)

    heading(doc, "3.6 步骤 3：抵扣规则配置（可选）", 2)
    for image_key in ("deduct", "deduct_limit"):
        if image_key in image_paths:
            add_image(doc, image_paths[image_key], IMAGE_CAPTIONS[image_key])
    para(doc, "源数据存在抵扣规则时，RPA 填写规则名称和条款说明，选择用于抵扣的预付款计划，并配置客户确认的抵扣上限。源数据为空时跳过该模块。抵扣对象必须来自本合同已成功保存的收款计划。", 10.3)

    heading(doc, "3.7 步骤 4：全盘结算规则配置（可选）", 2)
    if "overall" in image_paths:
        add_image(doc, image_paths["overall"], IMAGE_CAPTIONS["overall"])
    para(doc, "源结算规则存在时，按费用科目、计费基数、费率/费额、计费比例、调整项新增结算行；相同计费条件下的分期/业态可按业务规则合并选择。源数据为空时跳过。页面保存即可，本流程不自动提交审批。", 10.3)

    heading(doc, "3.8 步骤 5：保存、回查与结果输出", 2)
    add_table(doc, ["动作", "RPA 要求", "校验结果"], [
        ("页面保存", "各模块逐行确认后保存；记录目标合同编号、页面状态、收款计划版本和异常信息。", "保存失败、必填校验、下拉项不可选均记录截图和原因。"),
        ("目标库回查", "按目标合同编号查询合同、预估货值、费项、收款计划、抵扣/结算/未售规则；收款计划取有效最新版本。", "检查记录数、字段值、日期、比例、金额公式结果。"),
        ("对账输出", "输出源数据—页面—目标库三方对账表。", "标记通过、待客户确认、无法映射、系统保存异常。"),
    ], [1800, 4200, 3360], 9.0)
    code(doc, """-- CPMS 测试库回查（:target_contract_code 替换为录入后的合同编号）
SELECT * FROM clm.t_contract_info WHERE contract_code = :target_contract_code;
SELECT * FROM clm.t_contract_estimate_value WHERE contract_code = :target_contract_code ORDER BY id;
SELECT * FROM clm.t_contract_involves_fees WHERE contract_code = :target_contract_code ORDER BY id;
SELECT * FROM clm.t_invoice_plan_order
WHERE contract_code = :target_contract_code AND is_deleted = 0
ORDER BY update_time DESC, id;""")

    heading(doc, "4. 流程稳定性、异常处理与待确认事项")
    add_table(doc, ["场景", "RPA 处理", "需客户确认"], [
        ("源合同基础字段为空", "不创建或不提交该合同，输出缺失字段清单。", "缺签约日期、服务周期、项目等字段时是人工补录、默认值还是退回源系统。"),
        ("目标项目/分期/业态/节点不可选", "记录源值、页面可选项和截图，暂停相应行。", "测试环境需准备何种主数据；是否允许映射到替代项目/节点。"),
        ("金额计算不一致", "按源字段公式重算，保留源值、页面值、目标库值和差异。", "金额舍入规则、调整项口径及差异容忍度。"),
        ("重复或历史版本", "不覆盖已有数据；使用独立测试合同或新版本，并取 update_time 最新的有效记录回查。", "测试合同命名规则、是否允许删除/回滚。"),
        ("环境不成对", "只输出设计和分模块验证结果，不出具端到端通过结论。", "提供泛微测试数据或一份完整可回放合同，并确认 CPMS 测试项目。"),
    ], [2200, 3450, 3710], 8.85)
    callout(doc, "本版需求的验收前提", "客户确认环境配对、完整测试合同、CPMS 测试项目/节点/分期业态、缺失字段规则、测试写入与回查权限后，RPA 才可执行可复现的“取数 → 清洗 → 页面录入 → 目标库核对”测试。", PALE_GREEN)

    heading(doc, "5. 确认意见")
    para(doc, "本需求说明书为 V0.1 待确认版。客户确认后，将据此形成字段映射明细、测试数据集、RPA 流程开发清单及测试用例。", 10.4)
    add_table(doc, ["确认方", "确认意见", "签字/日期"], [("甲方", "", ""), ("乙方", "", "")], [1500, 5000, 2860], 9.2)

    doc.save(output)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate the contract-management RPA requirements DOCX.")
    parser.add_argument("--output", type=Path, default=Path(OUT_NAME), help="Output .docx path.")
    parser.add_argument("--images", type=Path, help="Optional JSON mapping of screenshot keys to image paths.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    build_document(args.output, load_images(args.images))
    print(args.output)


if __name__ == "__main__":
    main()
