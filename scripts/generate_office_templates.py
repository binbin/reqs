#!/usr/bin/env python3
"""生成需求工程 Excel 台账与 Word 获取记录模板。"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = ROOT / "output"
EXCEL_PATH = OUTPUT_DIR / "需求获取台账.xlsx"
WORD_DIR = OUTPUT_DIR / "word-templates"

# 各阶段配置：sheet 名、获取方法、对应 Word 模板编号
PHASES: list[dict[str, Any]] = [
    {
        "sheet": "业务需求获取",
        "methods": ["高层访谈", "联合需求计划", "业务制度调研"],
        "templates": {"高层访谈": "R01", "联合需求计划": "R02", "业务制度调研": "R03"},
        "default_objects": "领导、部门负责人、业务主管",
    },
    {
        "sheet": "BPM现状分析",
        "methods": ["参与业务实践", "流程建模"],
        "templates": {
            "参与业务实践": "R04",
            "流程建模": "R09",
        },
        "default_objects": "一线岗位、办事窗口（BPM 现状分析）",
    },
    {
        "sheet": "用户需求获取",
        "methods": ["用户访谈", "现场观察"],
        "templates": {"用户访谈": "R05", "现场观察": "R04"},
        "default_objects": "经办员、群众（现状痛点）",
    },
    {
        "sheet": "BPR目标流程设计",
        "methods": ["研讨会", "头脑风暴", "联合需求计划"],
        "templates": {"研讨会": "R10", "头脑风暴": "R10", "联合需求计划": "R02"},
        "default_objects": "业务骨干、流程专家",
    },
    {
        "sheet": "用户需求确认",
        "methods": ["用户访谈", "问卷调查", "原型法"],
        "templates": {"用户访谈": "R05", "问卷调查": "R06", "原型法": "R07"},
        "default_objects": "经办员、群众、企业用户（目标业务）",
    },
    {
        "sheet": "系统需求获取",
        "methods": ["需求推导", "专家访谈", "原型评审", "技术分析"],
        "templates": {
            "需求推导": "—",
            "专家访谈": "R08",
            "原型评审": "R07",
            "技术分析": "R08",
        },
        "default_objects": "架构师、开发、运维、安全专家",
    },
]

STATUS_OPTIONS = ["计划中", "进行中", "已完成", "已归档"]
PRIORITY_OPTIONS = ["高", "中", "低"]

LEDGER_HEADERS = [
    "序号",
    "记录编号",
    "获取方法",
    "模板编号",
    "活动日期",
    "地点/形式",
    "记录人",
    "主要对象",
    "Word记录文件",
    "状态",
    "关联需求编号",
    "内容摘要",
    "备注",
]

RTM_HEADERS = [
    "序号",
    "业务需求(BR)",
    "用户需求获取(UR-A)",
    "用户需求确认(UR-T)",
    "系统需求(SR)",
    "获取方法",
    "来源记录编号",
    "汇总文档",
    "定义文档",
    "设计模块",
    "测试用例",
    "验收状态",
    "备注",
]

HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def _style_header_row(worksheet: Any, row: int, col_count: int) -> None:
    for col in range(1, col_count + 1):
        cell = worksheet.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def _set_column_widths(worksheet: Any, widths: list[float]) -> None:
    for index, width in enumerate(widths, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = width


def _add_list_validation(
    worksheet: Any,
    cell_range: str,
    options: list[str],
) -> None:
    formula = f'"{",".join(options)}"'
    validation = DataValidation(type="list", formula1=formula, allow_blank=True)
    validation.error = "请从下拉列表中选择"
    validation.errorTitle = "输入无效"
    worksheet.add_data_validation(validation)
    validation.add(cell_range)


def _add_range_validation(
    worksheet: Any,
    cell_range: str,
    sheet_name: str,
    start_row: int,
    end_row: int,
    column: str = "A",
) -> None:
    formula = f"'{sheet_name}'!${column}${start_row}:${column}${end_row}"
    validation = DataValidation(type="list", formula1=formula, allow_blank=True)
    validation.error = "请从下拉列表中选择"
    validation.errorTitle = "输入无效"
    worksheet.add_data_validation(validation)
    validation.add(cell_range)


def build_data_dictionary_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("数据字典", 0)
    sheet.sheet_state = "hidden"
    row = 1
    for phase in PHASES:
        sheet.cell(row=row, column=1, value=f"{phase['sheet']}_方法")
        row += 1
        start = row
        for method in phase["methods"]:
            sheet.cell(row=row, column=1, value=method)
            row += 1
        phase["_dict_start"] = start
        phase["_dict_end"] = row - 1
        row += 1

    status_row = 1
    sheet.cell(row=status_row, column=3, value="状态选项")
    for index, status in enumerate(STATUS_OPTIONS, start=2):
        sheet.cell(row=index, column=3, value=status)
    sheet.cell(row=1, column=5, value="优先级选项")
    for index, priority in enumerate(PRIORITY_OPTIONS, start=2):
        sheet.cell(row=index, column=5, value=priority)


def build_overview_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("总览", 1)
    sheet["A1"] = "需求获取台账 — 使用说明"
    sheet["A1"].font = Font(bold=True, size=14)
    instructions = [
        "",
        "【咨询方法论】业务需求 → BPM（现状分析）→ 用户需求获取（现状痛点）→ BPR（目标流程设计）→ 用户需求确认（目标业务）→ 系统需求",
        "",
        "1. 各阶段 Sheet 用于登记每次需求获取活动，「获取方法」列使用下拉选择。",
        "2. 选择获取方法后，「模板编号」列填写对应 Word 模板（见数据字典映射）。",
        "3. 每次获取活动：复制 word-templates 目录下对应模板，按 Rxx-日期-序号 命名保存。",
        "4. 在「Word记录文件」列填写实际 Word 文件路径或文件名。",
        "5. 「需求跟踪矩阵」Sheet 维护 BR→UR-A→UR-T→SR 全链路追溯。",
        "",
        "阶段与模板对应：",
        "  业务需求：高层访谈→R01 | 联合需求计划→R02 | 业务制度调研→R03",
        "  BPM（现状分析）：参与业务实践→R04 | 流程建模→R09",
        "  用户需求获取（现状痛点）：用户访谈→R05 | 现场观察→R04",
        "  BPR（目标流程设计）：研讨会/头脑风暴→R10 | 联合需求计划→R02",
        "  用户需求确认（目标业务）：用户访谈→R05 | 问卷调查→R06 | 原型法→R07",
        "  系统需求：专家访谈/技术分析→R08 | 原型评审→R07 | 需求推导→汇总文档",
        "",
        "编号规则：UR-AS-IS=用户需求获取（现状痛点）| UR-TO-BE=用户需求确认（目标业务）",
    ]
    for index, line in enumerate(instructions, start=2):
        sheet.cell(row=index, column=1, value=line)
    sheet.column_dimensions["A"].width = 80


def build_phase_sheet(workbook: Workbook, phase: dict[str, Any]) -> None:
    sheet = workbook.create_sheet(phase["sheet"])
    sheet["A1"] = f"{phase['sheet']} — 获取活动登记"
    sheet["A1"].font = Font(bold=True, size=12)
    sheet["A2"] = f"主要对象：{phase['default_objects']}"
    sheet["A2"].font = Font(color="666666")

    header_row = 4
    for col, header in enumerate(LEDGER_HEADERS, start=1):
        sheet.cell(row=header_row, column=col, value=header)
    _style_header_row(sheet, header_row, len(LEDGER_HEADERS))

    data_start = header_row + 1
    data_end = 200
    _add_range_validation(
        sheet,
        f"C{data_start}:C{data_end}",
        "数据字典",
        phase["_dict_start"],
        phase["_dict_end"],
    )
    _add_list_validation(sheet, f"J{data_start}:J{data_end}", STATUS_OPTIONS)

    template_map = phase["templates"]
    example_methods = phase["methods"]
    for row_offset, method in enumerate(example_methods[:3], start=0):
        row = data_start + row_offset
        sheet.cell(row=row, column=1, value=row_offset + 1)
        sheet.cell(row=row, column=2, value=f"{template_map[method]}-YYYYMMDD-00{row_offset + 1}")
        sheet.cell(row=row, column=3, value=method)
        sheet.cell(row=row, column=4, value=template_map[method])
        sheet.cell(row=row, column=8, value=phase["default_objects"])
        sheet.cell(row=row, column=9, value=f"word-templates/{template_map[method]}-*.docx")
        sheet.cell(row=row, column=10, value="计划中")

    _set_column_widths(
        sheet,
        [6, 18, 14, 10, 12, 14, 10, 18, 28, 10, 16, 24, 16],
    )
    sheet.freeze_panes = "A5"


def build_rtm_sheet(workbook: Workbook) -> None:
    sheet = workbook.create_sheet("需求跟踪矩阵")
    sheet["A1"] = "需求跟踪矩阵（RTM）"
    sheet["A1"].font = Font(bold=True, size=12)
    header_row = 3
    for col, header in enumerate(RTM_HEADERS, start=1):
        sheet.cell(row=header_row, column=col, value=header)
    _style_header_row(sheet, header_row, len(RTM_HEADERS))

    examples = [
        ("BR-002", "UR-AS-IS-002", "UR-TO-BE-001", "SR-F-001", "用户访谈", "R05-YYYYMMDD-001", "S04", "D02/D03"),
        ("BR-002", "—", "UR-TO-BE-005", "SR-F-002", "原型评审", "R07-YYYYMMDD-001", "S05", "D03"),
        ("—", "—", "—", "SR-NF-P-001", "专家访谈", "R08-YYYYMMDD-001", "S05", "D03"),
    ]
    for row_offset, example in enumerate(examples, start=4):
        sheet.cell(row=row_offset, column=1, value=row_offset - 3)
        for col_offset, value in enumerate(example, start=2):
            sheet.cell(row=row_offset, column=col_offset, value=value)
        sheet.cell(row=row_offset, column=12, value="待验收")

    _add_list_validation(sheet, f"L4:L200", STATUS_OPTIONS)
    _set_column_widths(sheet, [6, 14, 16, 16, 14, 12, 18, 10, 12, 12, 12, 10, 16])
    sheet.freeze_panes = "A4"


def build_excel() -> Path:
    workbook = Workbook()
    if workbook.active:
        workbook.remove(workbook.active)

    build_data_dictionary_sheet(workbook)
    build_overview_sheet(workbook)
    for phase in PHASES:
        build_phase_sheet(workbook, phase)
    build_rtm_sheet(workbook)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workbook.save(EXCEL_PATH)
    return EXCEL_PATH


# ---------- Word 模板生成 ----------


def _set_doc_default_font(document: Document, font_name: str = "宋体", size: int = 11) -> None:
    style = document.styles["Normal"]
    style.font.name = font_name
    style.font.size = Pt(size)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def _add_title(document: Document, title: str, subtitle: str) -> None:
    heading = document.add_heading(title, level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = document.add_paragraph(subtitle)
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.size = Pt(10)
    sub.runs[0].font.color.rgb = RGBColor(0x66, 0x66, 0x66)
    document.add_paragraph()


def _add_section_heading(document: Document, text: str) -> None:
    document.add_heading(text, level=1)


def _add_kv_table(document: Document, rows: list[tuple[str, str]]) -> None:
    table = document.add_table(rows=len(rows), cols=2)
    table.style = "Table Grid"
    for index, (key, value) in enumerate(rows):
        table.rows[index].cells[0].text = key
        table.rows[index].cells[1].text = value
        for cell in table.rows[index].cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(10)
    document.add_paragraph()


def _add_grid_table(
    document: Document,
    headers: list[str],
    empty_rows: int = 3,
) -> None:
    table = document.add_table(rows=1 + empty_rows, cols=len(headers))
    table.style = "Table Grid"
    header_cells = table.rows[0].cells
    for index, header in enumerate(headers):
        header_cells[index].text = header
        for paragraph in header_cells[index].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.size = Pt(10)
    document.add_paragraph()


def _add_bullet_list(document: Document, items: list[str]) -> None:
    for item in items:
        document.add_paragraph(item, style="List Number")
    document.add_paragraph()


def _add_placeholder(document: Document, label: str, lines: int = 3) -> None:
    document.add_paragraph(f"{label}：")
    for _ in range(lines):
        document.add_paragraph("_" * 60)
    document.add_paragraph()


def _add_signature_table(document: Document) -> None:
    _add_section_heading(document, "签字确认")
    _add_grid_table(
        document,
        ["角色", "姓名", "签字", "日期"],
        empty_rows=2,
    )


def build_r01(document: Document) -> None:
    _add_title(document, "R01 高层访谈记录", "适用阶段：业务需求获取 | 获取方式：高层访谈")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R01-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("访谈日期", ""),
            ("访谈地点", ""),
            ("记录人", ""),
            ("审核人", ""),
        ],
    )
    _add_section_heading(document, "访谈对象")
    _add_grid_table(document, ["姓名", "职务/角色", "所属部门", "联系方式"])
    _add_section_heading(document, "访谈目的")
    _add_placeholder(document, "说明本次访谈要澄清的业务目标、战略方向或管理诉求", 2)
    _add_section_heading(document, "访谈提纲")
    _add_bullet_list(
        document,
        [
            "当前业务/管理的主要痛点是什么？",
            "组织/部门的战略目标是什么？",
            "有哪些 KPI 或量化指标要求？",
            "有哪些政策、法规或上级要求必须满足？",
            "对信息化/数字化建设的期望是什么？",
            "项目成功的标准是什么？",
        ],
    )
    _add_section_heading(document, "访谈记录 — 当前痛点")
    _add_grid_table(document, ["编号", "痛点描述", "影响范围", "优先级"])
    _add_section_heading(document, "访谈记录 — 战略目标")
    _add_grid_table(document, ["编号", "目标描述", "时间范围", "可量化指标"])
    _add_section_heading(document, "访谈记录 — KPI 与指标要求")
    _add_grid_table(document, ["编号", "指标名称", "现状值", "目标值", "测量方式"])
    _add_section_heading(document, "访谈记录 — 政策与合规要求")
    _add_grid_table(document, ["编号", "政策/法规名称", "关键要求摘要", "对本项目的影响"])
    _add_section_heading(document, "初步业务需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "来源（访谈原话摘要）", "优先级"])
    _add_section_heading(document, "待跟进事项")
    _add_grid_table(document, ["事项", "负责人", "计划完成日期"])
    _add_signature_table(document)


def build_r02(document: Document) -> None:
    _add_title(document, "R02 联合需求计划会议记录", "适用阶段：业务需求确认 / BPR 研讨 | 获取方式：联合需求计划")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R02-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("会议主题", ""),
            ("会议日期", ""),
            ("会议地点/形式", ""),
            ("主持人", ""),
            ("记录人", ""),
        ],
    )
    _add_section_heading(document, "参会人员")
    _add_grid_table(document, ["姓名", "角色", "所属部门", "职责"], empty_rows=4)
    _add_section_heading(document, "会议目标")
    _add_placeholder(document, "例：统一多部门业务目标；确认建设范围", 2)
    _add_section_heading(document, "议程")
    _add_grid_table(document, ["序号", "议题", "预计时长", "主讲人"])
    _add_section_heading(document, "讨论记录")
    for topic in ["议题一", "议题二"]:
        document.add_heading(topic, level=2)
        _add_placeholder(document, "讨论要点", 2)
        _add_placeholder(document, "各方意见", 2)
        _add_placeholder(document, "结论", 1)
    _add_section_heading(document, "达成共识的业务目标")
    _add_grid_table(document, ["编号", "目标描述", "责任部门", "备注"])
    _add_section_heading(document, "待决事项与分歧")
    _add_grid_table(document, ["编号", "分歧点", "各方立场", "决策方式", "截止日期"])
    _add_section_heading(document, "行动项")
    _add_grid_table(document, ["编号", "行动内容", "负责人", "截止日期", "状态"])
    _add_section_heading(document, "初步需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "提出人/部门", "优先级"])
    _add_signature_table(document)


def build_r03(document: Document) -> None:
    _add_title(document, "R03 业务制度调研记录", "适用阶段：业务需求获取 | 获取方式：业务制度调研")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R03-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("调研日期", ""),
            ("调研人", ""),
            ("审核人", ""),
        ],
    )
    _add_section_heading(document, "调研范围")
    _add_placeholder(document, "说明本次调研覆盖的业务领域、部门或事项", 2)
    _add_section_heading(document, "制度文件清单")
    _add_grid_table(
        document,
        ["序号", "文件名称", "文号/版本", "发布机构", "生效日期", "获取方式"],
    )
    _add_section_heading(document, "关键条款摘录")
    _add_grid_table(document, ["条款编号", "原文摘要", "业务含义", "对系统的要求"], empty_rows=5)
    _add_section_heading(document, "合规要求汇总")
    _add_grid_table(document, ["编号", "合规要求描述", "来源文件", "约束类型"])
    _add_section_heading(document, "业务流程规程要点")
    _add_grid_table(document, ["业务事项", "规程步骤摘要", "时限要求", "审批层级", "备注"])
    _add_section_heading(document, "初步业务需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "法规/制度依据", "优先级"])


def build_r04(document: Document) -> None:
    _add_title(
        document,
        "R04 现场观察记录",
        "适用阶段：BPM 现状分析 | 获取方式：参与业务实践（现场观察）",
    )
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R04-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("观察日期", ""),
            ("观察时段", ""),
            ("观察地点", ""),
            ("观察人", ""),
            ("被观察岗位/场景", ""),
        ],
    )
    _add_section_heading(document, "观察目的")
    _add_placeholder(document, "例：了解退休窗口受理全流程，识别系统切换与纸质流转堵点", 2)
    _add_section_heading(document, "观察环境描述")
    _add_kv_table(
        document,
        [
            ("岗位设置", ""),
            ("使用工具/系统", ""),
            ("日均业务量", ""),
            ("参与角色", ""),
        ],
    )
    _add_section_heading(document, "时间线记录")
    _add_grid_table(
        document,
        ["时刻", "角色", "动作描述", "使用工具/系统", "耗时", "备注"],
        empty_rows=6,
    )
    _add_section_heading(document, "流程步骤摘要")
    _add_placeholder(document, "步骤 1 → 步骤 2 → 步骤 3", 4)
    _add_section_heading(document, "发现的问题")
    _add_grid_table(
        document,
        ["编号", "问题描述", "类型", "发生环节", "频率", "严重程度"],
    )
    _add_section_heading(document, "系统与工具使用情况")
    _add_grid_table(document, ["系统/工具名称", "用途", "切换次数", "痛点"])
    _add_section_heading(document, "用户未主动提及的发现")
    _add_grid_table(document, ["编号", "发现", "可能影响"])
    _add_section_heading(document, "初步流程问题清单（供 S02 汇总）")
    _add_grid_table(document, ["问题编号", "问题描述", "所属流程环节", "建议后续动作"])


def build_r05(document: Document) -> None:
    _add_title(
        document,
        "R05 用户访谈记录",
        "适用阶段：用户需求获取（现状痛点）/ 用户需求确认（目标业务） | 获取方式：用户访谈",
    )
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R05-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("访谈日期", ""),
            ("访谈方式", "面对面 / 电话 / 视频"),
            ("记录人", ""),
            ("适用层次", "用户需求获取（现状痛点） / 用户需求确认（目标业务）"),
        ],
    )
    _add_section_heading(document, "访谈对象")
    _add_kv_table(
        document,
        [
            ("姓名/代号", ""),
            ("用户类型", "一线经办员 / 群众 / 企业 HR / 管理人员 / 其他"),
            ("所属部门/单位", ""),
            ("工作年限/使用经验", ""),
            ("日均业务量", ""),
        ],
    )
    _add_section_heading(document, "访谈目的")
    _add_placeholder(document, "", 2)
    _add_section_heading(document, "访谈提纲")
    _add_bullet_list(
        document,
        [
            "您日常主要处理哪些工作/事项？",
            "完整流程是怎样的？哪一步最费时间？",
            "目前使用哪些系统？有什么不便？",
            "理想情况下希望系统帮您做什么？",
            "有没有经常出错或重复劳动的环节？",
        ],
    )
    _add_section_heading(document, "工作任务描述")
    _add_placeholder(document, "用户希望完成什么工作", 3)
    _add_section_heading(document, "当前工作流程")
    _add_placeholder(document, "", 4)
    _add_section_heading(document, "痛点与困难")
    _add_grid_table(document, ["编号", "痛点描述", "发生频率", "影响程度", "原话引用"])
    _add_section_heading(document, "期望与建议")
    _add_grid_table(document, ["编号", "期望描述", "优先级（用户自评）"])
    _add_section_heading(document, "初步需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "需求层次", "来源"])
    _add_signature_table(document)


def build_r06(document: Document) -> None:
    _add_title(document, "R06 问卷调查记录", "适用阶段：用户需求确认（目标业务） | 获取方式：问卷调查")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R06-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("调查主题", ""),
            ("调查周期", ""),
            ("设计人", ""),
            ("分析人", ""),
        ],
    )
    _add_section_heading(document, "目标人群")
    _add_kv_table(
        document,
        [
            ("用户群体", ""),
            ("预估总量", ""),
            ("抽样方式", ""),
            ("目标样本量", ""),
            ("实际回收量", ""),
            ("有效样本量", ""),
            ("回收率", ""),
        ],
    )
    _add_section_heading(document, "问卷结构")
    _add_grid_table(document, ["题号", "题型", "题目摘要", "选项", "对应分析维度"], empty_rows=5)
    _add_section_heading(document, "关键题目统计结果")
    _add_placeholder(document, "粘贴统计表或描述主要发现", 4)
    _add_section_heading(document, "分析结论 — 高频需求")
    _add_grid_table(document, ["排名", "功能/需求", "支持率", "需求编号建议"])
    _add_section_heading(document, "初步需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "数据依据", "优先级建议"])


def build_r07(document: Document) -> None:
    _add_title(
        document,
        "R07 原型评审记录",
        "适用阶段：用户需求确认（目标业务） / 系统需求细化 | 获取方式：原型法 / 原型评审",
    )
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R07-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("评审日期", ""),
            ("原型版本", ""),
            ("原型工具", "Axure / 墨刀 / Figma"),
            ("主持人", ""),
            ("记录人", ""),
        ],
    )
    _add_section_heading(document, "评审范围")
    _add_grid_table(document, ["模块/页面", "原型链接/文件", "评审重点"], empty_rows=3)
    _add_section_heading(document, "参会人员")
    _add_grid_table(document, ["姓名", "角色", "用户类型/技术角色"], empty_rows=4)
    _add_section_heading(document, "评审反馈记录")
    _add_grid_table(
        document,
        ["编号", "页面/模块", "反馈类型", "问题/建议描述", "提出人", "优先级", "处理意见"],
        empty_rows=6,
    )
    _add_section_heading(document, "确认的设计决策")
    _add_grid_table(document, ["编号", "决策内容", "决策依据"])
    _add_section_heading(document, "细化的系统需求")
    _add_grid_table(document, ["需求编号", "需求描述", "类型", "来源页面"])
    _add_section_heading(document, "用户需求确认条目")
    _add_grid_table(document, ["需求编号", "需求描述", "来源反馈编号"])
    _add_signature_table(document)


def build_r08(document: Document) -> None:
    _add_title(document, "R08 专家访谈记录", "适用阶段：系统需求获取 | 获取方式：专家访谈 / 技术分析")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R08-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("访谈日期", ""),
            ("记录人", ""),
        ],
    )
    _add_section_heading(document, "访谈对象")
    _add_grid_table(
        document,
        ["姓名", "专家领域", "所属部门/单位", "联系方式"],
        empty_rows=2,
    )
    _add_section_heading(document, "访谈目的")
    _add_placeholder(document, "例：明确性能、安全、国产化适配、接口集成等系统级约束", 2)
    _add_section_heading(document, "性能需求")
    _add_grid_table(document, ["编号", "需求描述", "指标值", "测量条件", "优先级"])
    _add_section_heading(document, "安全需求")
    _add_grid_table(document, ["编号", "需求描述", "标准/依据", "优先级"])
    _add_section_heading(document, "集成与接口需求")
    _add_grid_table(document, ["编号", "需求描述", "对接系统", "协议/方式", "优先级"])
    _add_section_heading(document, "部署与运维需求")
    _add_grid_table(document, ["编号", "需求描述", "约束说明", "优先级"])
    _add_section_heading(document, "技术分析备忘")
    _add_grid_table(document, ["分析项", "现状", "结论/约束"], empty_rows=4)
    _add_section_heading(document, "初步系统需求条目")
    _add_grid_table(document, ["需求编号", "需求描述", "类型（功能/非功能）", "来源"])


def build_r09(document: Document) -> None:
    _add_title(
        document,
        "R09 BPM 现状流程建模记录",
        "适用阶段：BPM 现状分析 | 获取方式：流程建模",
    )
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R09-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("流程名称", ""),
            ("建模日期", ""),
            ("建模人", ""),
            ("审核人", ""),
            ("建模工具", "BPMN 2.0 / Visio / draw.io"),
        ],
    )
    _add_section_heading(document, "流程概述")
    _add_kv_table(
        document,
        [
            ("流程目的", ""),
            ("触发条件", ""),
            ("结束条件", ""),
            ("涉及角色", ""),
            ("涉及系统", ""),
            ("平均耗时", ""),
            ("平均办理周期", ""),
        ],
    )
    _add_section_heading(document, "信息来源")
    _add_grid_table(document, ["来源类型", "编号/描述"], empty_rows=3)
    _add_section_heading(document, "AS-IS 流程步骤明细")
    _add_grid_table(
        document,
        [
            "步骤号",
            "步骤名称",
            "执行角色",
            "输入",
            "输出",
            "使用系统",
            "平均耗时",
            "是否瓶颈",
        ],
        empty_rows=6,
    )
    _add_section_heading(document, "问题与堵点标注")
    _add_grid_table(
        document,
        ["步骤号", "问题描述", "问题类型", "严重程度", "问题编号"],
    )
    _add_section_heading(document, "流程指标（现状）")
    _add_grid_table(
        document,
        ["指标", "现状值", "数据来源"],
        empty_rows=4,
    )
    _add_placeholder(document, "AS-IS 流程图（可粘贴图片或注明文件路径）", 2)


def build_r10(document: Document) -> None:
    _add_title(document, "R10 BPR 研讨记录", "适用阶段：BPR 流程重组 | 获取方式：研讨会 / 头脑风暴")
    _add_section_heading(document, "基本信息")
    _add_kv_table(
        document,
        [
            ("记录编号", "R10-YYYYMMDD-序号"),
            ("项目名称", ""),
            ("研讨主题", ""),
            ("研讨日期", ""),
            ("主持人", ""),
            ("记录人", ""),
        ],
    )
    _add_section_heading(document, "前置输入")
    _add_grid_table(document, ["文档", "编号", "关键结论摘要"], empty_rows=3)
    _add_section_heading(document, "业务目标约束")
    _add_grid_table(document, ["目标", "现状", "目标值"], empty_rows=3)
    _add_section_heading(document, "参会人员")
    _add_grid_table(document, ["姓名", "角色", "所属部门"], empty_rows=4)
    _add_section_heading(document, "现状问题回顾（来自 BPM）")
    _add_grid_table(document, ["问题编号", "问题描述", "根因分析"], empty_rows=4)
    _add_section_heading(document, "重组思路 — Eliminate / Simplify / Automate / Integrate")
    _add_grid_table(
        document,
        ["策略", "原步骤/割裂点", "方案", "所需能力", "决策"],
        empty_rows=5,
    )
    _add_section_heading(document, "TO-BE 流程草案")
    _add_placeholder(document, "步骤 1 → 步骤 2 → …", 5)
    _add_section_heading(document, "预期效果对比")
    _add_grid_table(document, ["指标", "AS-IS", "TO-BE", "改善幅度"])
    _add_section_heading(document, "BPR → 用户需求确认映射")
    _add_grid_table(
        document,
        ["BPR 设计点", "产生的用户需求（目标业务）", "用户角色", "优先级"],
        empty_rows=5,
    )
    _add_section_heading(document, "风险与阻力")
    _add_grid_table(document, ["风险/阻力", "影响", "应对策略"])
    _add_signature_table(document)


WORD_BUILDERS: dict[str, Any] = {
    "R01-高层访谈记录": build_r01,
    "R02-JRP-JAD会议记录": build_r02,
    "R03-业务制度调研记录": build_r03,
    "R04-现场观察记录": build_r04,
    "R05-用户访谈记录": build_r05,
    "R06-问卷调查记录": build_r06,
    "R07-原型评审记录": build_r07,
    "R08-专家访谈记录": build_r08,
    "R09-BPM现状流程建模记录": build_r09,
    "R10-BPR研讨记录": build_r10,
}


def build_word_templates() -> list[Path]:
    WORD_DIR.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for filename, builder in WORD_BUILDERS.items():
        document = Document()
        _set_doc_default_font(document)
        sections = document.sections
        for section in sections:
            section.top_margin = Cm(2.5)
            section.bottom_margin = Cm(2.5)
            section.left_margin = Cm(2.8)
            section.right_margin = Cm(2.8)
        builder(document)
        path = WORD_DIR / f"{filename}.docx"
        document.save(path)
        paths.append(path)
    return paths


RECORDS_DIR = OUTPUT_DIR / "word-records" / "人社退休一件事"
PROJECT_NAME = "人社智能化服务平台（退休一件事）"

SAMPLE_LEDGER: dict[str, list[list[Any]]] = {
    "业务需求获取": [
        [
            1,
            "R01-20250615-001",
            "高层访谈",
            "R01",
            "2025-06-15",
            "局长办公室",
            "张三",
            "局领导",
            "word-records/人社退休一件事/R01-20250615-001.docx",
            "已完成",
            "BR-001,BR-002",
            "退休办理压缩至5天；减少跑腿50%",
            "",
        ],
        [
            2,
            "R02-20250620-001",
            "联合需求计划",
            "R02",
            "2025-06-20",
            "会议室",
            "李四",
            "多部门骨干",
            "word-records/人社退休一件事/R02-20250620-001.docx",
            "已完成",
            "BR-002",
            "统一退休一件事建设范围",
            "",
        ],
    ],
    "BPM现状分析": [
        [
            1,
            "R04-20250701-001",
            "参与业务实践",
            "R04",
            "2025-07-01",
            "退休窗口",
            "王五",
            "窗口经办员",
            "word-records/人社退休一件事/R04-20250701-001.docx",
            "已完成",
            "BPM-ISS-001,002",
            "7环节3系统2次纸质流转，耗时20天",
            "",
        ],
        [
            2,
            "R09-20250705-001",
            "流程建模",
            "R09",
            "2025-07-05",
            "—",
            "赵六",
            "流程分析师",
            "word-records/人社退休一件事/R09-20250705-001.docx",
            "已完成",
            "BPM-ISS-001",
            "AS-IS 退休办理流程 BPMN",
            "",
        ],
    ],
    "用户需求获取": [
        [
            1,
            "R05-20250702-001",
            "用户访谈",
            "R05",
            "2025-07-02",
            "社保科",
            "王五",
            "退休审核经办员",
            "word-records/人社退休一件事/R05-20250702-001.docx",
            "已完成",
            "UR-AS-IS-001,002",
            "档案核对最费时间；5系统切换（现状痛点）",
            "",
        ],
    ],
    "BPR目标流程设计": [
        [
            1,
            "R10-20250710-001",
            "研讨会",
            "R10",
            "2025-07-10",
            "会议室",
            "李四",
            "业务骨干",
            "word-records/人社退休一件事/R10-20250710-001.docx",
            "已完成",
            "UR-TO-BE-001~006",
            "TO-BE 3天；电子调档+AI审核+自动测算",
            "",
        ],
    ],
    "用户需求确认": [
        [
            1,
            "R05-20250715-001",
            "用户访谈",
            "R05",
            "2025-07-15",
            "群众代表座谈",
            "王五",
            "办事群众",
            "word-records/人社退休一件事/R05-20250715-002.docx",
            "已完成",
            "UR-TO-BE-004,005,006",
            "在线申请、养老金试算、进度查询（目标场景）",
            "",
        ],
        [
            2,
            "R07-20250720-001",
            "原型法",
            "R07",
            "2025-07-20",
            "线上评审",
            "张三",
            "经办员+群众",
            "word-records/人社退休一件事/R07-20250720-001.docx",
            "已完成",
            "UR-TO-BE-001,SR-F-001",
            "审核工作台单屏完成调档+审核",
            "",
        ],
    ],
    "系统需求获取": [
        [
            1,
            "R08-20250725-001",
            "专家访谈",
            "R08",
            "2025-07-25",
            "信息中心",
            "钱七",
            "架构师、安全专家",
            "word-records/人社退休一件事/R08-20250725-001.docx",
            "已完成",
            "SR-NF-P-001,S-001",
            "3秒响应；1000并发；等保二级",
            "",
        ],
        [
            2,
            "—-20250728-001",
            "需求推导",
            "—",
            "2025-07-28",
            "—",
            "张三",
            "需求分析师",
            "—",
            "已完成",
            "SR-F-001~007",
            "由 S04 用户需求汇总推导",
            "见 summary/S05",
        ],
    ],
}

SAMPLE_RTM = [
    [1, "BR-002", "UR-AS-IS-002", "UR-TO-BE-001", "SR-F-001", "用户访谈", "R05-20250702-001", "S04", "D02/D03", "档案集成", "TC-001", "待验收", ""],
    [2, "BR-002", "—", "UR-TO-BE-005", "SR-F-002", "原型评审", "R07-20250720-001", "S05", "D03", "待遇测算", "TC-003", "待验收", ""],
    [3, "BR-001", "—", "UR-TO-BE-006", "SR-F-004", "用户访谈", "R05-20250715-002", "S04", "D02/D03", "通知", "TC-004", "待验收", ""],
    [4, "—", "—", "—", "SR-NF-P-001", "专家访谈", "R08-20250725-001", "S05", "D03", "全局", "TC-NF-001", "待验收", ""],
]


def _fill_kv_cells(document: Document, values: dict[str, str]) -> None:
    for table in document.tables:
        for row in table.rows:
            if len(row.cells) >= 2 and row.cells[0].text.strip() in values:
                row.cells[1].text = values[row.cells[0].text.strip()]


def _fill_grid_row(
    document: Document,
    table_index: int,
    row_index: int,
    values: list[str],
) -> None:
    if table_index >= len(document.tables):
        return
    table = document.tables[table_index]
    if row_index >= len(table.rows):
        return
    for col_index, value in enumerate(values):
        if col_index < len(table.rows[row_index].cells):
            table.rows[row_index].cells[col_index].text = value


def build_sample_records() -> list[Path]:
    RECORDS_DIR.mkdir(parents=True, exist_ok=True)
    samples: list[tuple[str, str, dict[str, str], int | None, list[str] | None]] = [
        (
            "R01-20250615-001.docx",
            "R01-高层访谈记录",
            {
                "记录编号": "R01-20250615-001",
                "项目名称": PROJECT_NAME,
                "访谈日期": "2025-06-15",
                "访谈地点": "局长办公室",
                "记录人": "张三",
                "审核人": "李四",
            },
            5,
            ["P-001", "退休办理周期长，群众不满意", "全市", "高"],
        ),
        (
            "R02-20250620-001.docx",
            "R02-JRP-JAD会议记录",
            {
                "记录编号": "R02-20250620-001",
                "项目名称": PROJECT_NAME,
                "会议主题": "退休一件事建设范围确认",
                "会议日期": "2025-06-20",
                "会议地点/形式": "三楼会议室 / 线下",
                "主持人": "李四",
                "记录人": "张三",
            },
            7,
            ["G-001", "退休办理时间压缩至5天", "社保科", ""],
        ),
        (
            "R04-20250701-001.docx",
            "R04-现场观察记录",
            {
                "记录编号": "R04-20250701-001",
                "项目名称": PROJECT_NAME,
                "观察日期": "2025-07-01",
                "观察时段": "09:00-12:00",
                "观察地点": "政务服务大厅退休窗口",
                "观察人": "王五",
                "被观察岗位/场景": "退休受理与审核",
            },
            6,
            ["09:00", "群众", "提交材料", "—", "15min", ""],
        ),
        (
            "R05-20250702-001.docx",
            "R05-用户访谈记录",
            {
                "记录编号": "R05-20250702-001",
                "项目名称": PROJECT_NAME,
                "访谈日期": "2025-07-02",
                "访谈方式": "面对面",
                "记录人": "王五",
                "适用层次": "用户需求获取（现状痛点）",
                "姓名/代号": "经办员A",
                "用户类型": "一线经办员",
                "所属部门/单位": "社保科",
            },
            8,
            ["UP-001", "档案核对最费时间", "每天", "高", "要在5个系统间切换"],
        ),
        (
            "R05-20250715-002.docx",
            "R05-用户访谈记录",
            {
                "记录编号": "R05-20250715-002",
                "项目名称": PROJECT_NAME,
                "访谈日期": "2025-07-15",
                "访谈方式": "座谈",
                "记录人": "王五",
                "适用层次": "用户需求确认（目标业务）",
                "姓名/代号": "群众代表",
                "用户类型": "群众",
                "所属部门/单位": "—",
            },
            8,
            ["UE-001", "希望能在线预估养老金", "高"],
        ),
        (
            "R07-20250720-001.docx",
            "R07-原型评审记录",
            {
                "记录编号": "R07-20250720-001",
                "项目名称": PROJECT_NAME,
                "评审日期": "2025-07-20",
                "原型版本": "v0.3",
                "原型工具": "Figma",
                "主持人": "张三",
                "记录人": "王五",
            },
            5,
            ["FB-001", "审核工作台", "布局", "希望单屏完成调档+审核", "经办员", "高", "采纳"],
        ),
        (
            "R08-20250725-001.docx",
            "R08-专家访谈记录",
            {
                "记录编号": "R08-20250725-001",
                "项目名称": PROJECT_NAME,
                "访谈日期": "2025-07-25",
                "记录人": "钱七",
            },
            2,
            ["SR-NF-P-001", "页面响应时间", "≤3秒", "95%请求", "高"],
        ),
        (
            "R09-20250705-001.docx",
            "R09-BPM现状流程建模记录",
            {
                "记录编号": "R09-20250705-001",
                "项目名称": PROJECT_NAME,
                "流程名称": "退休办理 AS-IS",
                "建模日期": "2025-07-05",
                "建模人": "赵六",
                "审核人": "李四",
                "建模工具": "draw.io",
                "流程目的": "职工退休待遇核定与发放",
                "平均办理周期": "20个工作日",
            },
            4,
            ["1", "受理", "窗口", "申请材料", "受理回执", "系统A", "30min", "否"],
        ),
        (
            "R10-20250710-001.docx",
            "R10-BPR研讨记录",
            {
                "记录编号": "R10-20250710-001",
                "项目名称": PROJECT_NAME,
                "研讨主题": "退休办理 TO-BE 流程设计",
                "研讨日期": "2025-07-10",
                "主持人": "李四",
                "记录人": "张三",
            },
            8,
            ["电子档案自动调阅", "一键调档", "经办员", "高"],
        ),
    ]

    paths: list[Path] = []
    for filename, template_key, kv_values, grid_table_idx, grid_row in samples:
        template_path = WORD_DIR / f"{template_key}.docx"
        output_path = RECORDS_DIR / filename
        document = Document(str(template_path))
        _fill_kv_cells(document, kv_values)
        if grid_table_idx is not None and grid_row is not None:
            _fill_grid_row(document, grid_table_idx, 1, grid_row)
        document.save(output_path)
        paths.append(output_path)
    return paths


def populate_sample_ledger() -> None:
    workbook = load_workbook(EXCEL_PATH)
    for sheet_name, rows in SAMPLE_LEDGER.items():
        sheet = workbook[sheet_name]
        for row_offset, row_data in enumerate(rows):
            row_num = 5 + row_offset
            for col_offset, value in enumerate(row_data, start=1):
                sheet.cell(row=row_num, column=col_offset, value=value)

    rtm = workbook["需求跟踪矩阵"]
    for row_offset, row_data in enumerate(SAMPLE_RTM):
        row_num = 4 + row_offset
        for col_offset, value in enumerate(row_data, start=1):
            rtm.cell(row=row_num, column=col_offset, value=value)

    workbook.save(EXCEL_PATH)


def main() -> None:
    excel_path = build_excel()
    word_paths = build_word_templates()
    sample_paths = build_sample_records()
    populate_sample_ledger()

    print(f"Excel: {excel_path}")
    print(f"Word 模板: {len(word_paths)} 个 → {WORD_DIR}")
    print(f"示例记录: {len(sample_paths)} 个 → {RECORDS_DIR}")
    for path in sample_paths:
        print(f"  {path.name}")
    print(f"\n共生成 1 个 Excel、{len(word_paths)} 个 Word 模板、{len(sample_paths)} 份示例记录。")


if __name__ == "__main__":
    main()
