#!/usr/bin/env python3
"""
从客户 SOW 文档（.docx / .pdf）中提炼关键技术要求，并输出 Excel 表格。

默认行为：
1. 仅提取“系统功能范围 / 数据范围 / 集成范围 / 其他工作范围 / 项目实施要求 / 项目技术要求”等关键技术要求；
2. 一行只保留一条可评审、可验证的要求；
3. 如果提供模板 Excel，则保留表头与评审列，只重写数据区；
4. 如果不提供模板，则生成一个通用评审表。

示例：
    python3 extract_sow.py input.docx output.xlsx
    python3 extract_sow.py input.docx output.xlsx --template template.xlsx --sheet Sheet1
    python3 extract_sow.py input.pdf output.xlsx --template template.xlsx --json-output requirements.json
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from collections import defaultdict
from copy import copy
from dataclasses import asdict, dataclass
from typing import Iterable, Optional


def check_deps(input_path: str) -> None:
    missing: list[str] = []

    try:
        import openpyxl  # noqa: F401
    except ImportError:
        missing.append("openpyxl")

    suffix = os.path.splitext(input_path)[1].lower()
    if suffix == ".docx":
        try:
            import docx  # noqa: F401
        except ImportError:
            missing.append("python-docx")
    elif suffix == ".pdf":
        try:
            import pdfplumber  # noqa: F401
        except ImportError:
            missing.append("pdfplumber")

    if missing:
        print(f"缺少依赖: {', '.join(sorted(set(missing)))}")
        print(f"请运行: pip install {' '.join(sorted(set(missing)))}")
        sys.exit(1)


HEADING_STYLE_RE = re.compile(r"^Heading\s+(\d+)$", re.IGNORECASE)
NUMBERED_HEADING_RE = re.compile(r"^(?P<num>\d+(?:\.\d+)+)\s*(?P<title>.+)$")
DIRECT_ITEM_RE = re.compile(r"^\s*(?P<num>\d+)[.)．、]\s*(?P<body>.+)$")
PLAIN_BULLET_RE = re.compile(r"^\s*(?:[-•●·▪◦]|[A-Za-z][.)])\s*(?P<body>.+)$")

INCLUDE_NUMBER_RE = re.compile(r"^(?:1\.4\.2(?:\.\d+)*|1\.4\.4|1\.4\.5|1\.4\.6|2\.2\.1|2\.2\.2)\b")
INCLUDE_KEYWORDS = (
    "系统功能范围",
    "功能范围",
    "技术要求",
    "实施要求",
    "系统数据范围",
    "数据范围",
    "系统集成范围",
    "集成范围",
    "其他工作范围",
    "非功能要求",
    "安全要求",
    "性能要求",
    "项目实施前提",
    "项目实施范围",
    "项目实施过程范围",
    "项目实施业务功能范围",
    "项目目标",
    "项目概述",
    "项目实施准备及分工",
    "项目内容",
    "项目基础要求",
    "项目技术指标",
    "项目功能清单",
    "项目定制化内容",
    "系统技术架构",
    "应用功能结构",
    "智能体平台功能交付",
    "ADP系统包含的功能",
    "智能体核心工作范围",
    "需求调研和方案设计",
    "数据对接",
    "主要智能体功能",
    "交付范围",
    "项目交付件",
    "交付件清单",
    "项目交付清单",
    "项目验收标准",
    "软件验收标准",
    "系统功能验收",
    "软件过程文档验收标准",
    "项目系统维护",
    "项目实施的保障措施",
    "保障措施",
    "TI-ONE功能交付",
)
EXCLUDE_KEYWORDS = (
    "文档签署页",
    "文档控制",
    "关于本工作说明书的说明",
    "目录",
    "项目背景",
    "术语定义",
    "项目启动",
    "需求分析",
    "方案设计",
    "系统开发",
    "系统测试",
    "上线准备",
    "上线推广",
    "项目交付成果",
    "项目计划及时间进度表",
    "项目验收标准及验收程序",
    "项目验收标准",
    "项目验收程序",
    "附录",
)
SHORT_HEADING_KEYWORDS = (
    "项目实施前提",
    "项目实施范围",
    "项目实施组织范围",
    "项目实施过程范围",
    "项目实施业务功能范围",
    "项目目标",
    "项目概述",
    "项目实施准备及分工",
    "项目内容",
    "项目基础要求",
    "项目技术指标",
    "项目功能清单",
    "项目定制化内容",
    "供应商和上汽集团的职责",
    "供应商的职责",
    "上汽集团的职责",
    "项目交付件",
    "交付件清单",
    "项目交付清单",
    "项目验收标准",
    "项目系统维护",
    "项目实施的保障措施",
    "系统技术架构",
    "应用功能结构",
    "智能体平台功能交付",
    "ADP系统包含的功能",
    "智能体核心工作范围",
    "需求调研和方案设计",
    "数据对接",
    "主要智能体功能",
    "交付范围",
    "软件验收标准",
    "系统功能验收",
    "软件过程文档验收标准",
    "TI-ONE功能交付",
    "账号打通",
    "前端定制",
    "权限控制",
    "SAIC能力复用",
    "历史数据迁移",
    "日志管理功能",
    "平台运营看板",
)
REQUIREMENT_HINTS = (
    "支持",
    "实现",
    "提供",
    "具备",
    "保证",
    "保障",
    "要求",
    "必须",
    "至少",
    "允许",
    "对接",
    "部署",
    "迁移",
    "创建",
    "配置",
    "展示",
    "定制",
    "打通",
    "接入",
    "隔离",
    "查看",
    "安排",
    "交付",
    "维护",
    "培训",
    "设计",
    "开发",
    "测试",
    "集成",
)
STRONG_REQUIREMENT_HINTS = (
    "支持",
    "实现",
    "提供",
    "具备",
    "保证",
    "保障",
    "要求",
    "必须",
    "至少",
    "允许",
    "对接",
    "部署",
    "迁移",
    "接入",
    "交付",
    "维护",
    "培训",
    "集成",
)
TABLE_ACTION_PREFIXES = (
    "支持",
    "设置",
    "设定",
    "编辑",
    "查看",
    "勾选",
    "选择",
    "打开",
    "关闭",
    "开启",
    "提供",
    "使用",
    "创建",
    "删除",
    "发布",
    "切换",
    "接入",
    "对接",
    "自定义",
    "可以设置",
    "可选择",
)
COMMON_TABLE_HEADER_TERMS = {
    "序号",
    "产品",
    "部署产品",
    "模块名称",
    "功能模块",
    "子模块",
    "能力模块",
    "功能点",
    "功能描述",
    "模块说明",
    "描述",
    "说明",
    "服务说明",
    "备注",
    "配置",
    "数量",
    "数量/规模",
    "服务器台数（台）",
    "交付物名称",
    "交付物类别",
    "交付物内容",
    "介质形式",
    "期限",
    "验收项",
    "验收内容",
    "验收方法",
    "主要内容",
    "内容",
    "类别",
}
REQUIREMENT_REGEXES = (
    re.compile(r"(?:需要|需由|需将|需提供|需支持|需保证|应当|应支持|应提供|应保证|应满足|应具备|不得|仅能|无需|不允许)"),
)
AUTO_NUMBER_PARAGRAPH_PREFIXES = ("2.2.1",)
LABEL_SECTION_PREFIXES = ("2.2.2",)
GENERAL_LABEL_SECTION_KEYWORDS = (
    "项目内容",
    "项目定制化内容",
    "项目技术指标",
    "项目功能清单",
    "项目交付件",
    "交付件清单",
    "项目系统维护",
)
NON_REQUIREMENT_PATTERNS = (
    re.compile(r"^本项目说明书及公司（以下称为供应商）对完成本项目说明书中任务的预计均基于下述前提"),
    re.compile(r"^考虑到当前AI应用正在向全公司各领域全面推广"),
    re.compile(r"^通过“大模型\+零代码工作流\+知识引擎”一体化智能体开发平台"),
    re.compile(r"^其中20个普通AI业务流场景搭建，参考场景如下"),
    re.compile(r"^8\. 合同付款和付款日程$"),
)


@dataclass
class Block:
    kind: str
    text: str
    level: Optional[int] = None
    style: str = ""
    cells: tuple[str, ...] = ()
    table_headers: tuple[str, ...] = ()


@dataclass
class RequirementItem:
    seq: int
    category: str
    subcategory: str
    description: str
    source_columns: tuple[str, ...] = ()
    source_headers: tuple[str, ...] = ()
    source_row: tuple[str, ...] = ()


@dataclass
class HeadingEntry:
    level: int
    text: str


# -----------------------------
# 文本与结构工具
# -----------------------------
def normalize_text(text: str) -> str:
    text = text.replace("\u3000", " ")
    text = text.replace("\xa0", " ")
    text = text.replace("􀁠", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s*\n\s*", "\n", text)
    return text.strip()


def heading_info(text: str) -> tuple[Optional[str], Optional[str], int]:
    m = NUMBERED_HEADING_RE.match(normalize_text(text))
    if not m:
        return None, None, 0
    number = m.group("num")
    title = normalize_text(m.group("title"))
    return number, title, len(number.split("."))


def looks_like_heading(style_name: str, text: str) -> tuple[bool, Optional[int]]:
    style_name = (style_name or "").strip()
    m = HEADING_STYLE_RE.match(style_name)
    if m:
        return True, int(m.group(1))

    number, _title, segments = heading_info(text)
    if number and segments >= 2 and len(text) <= 80:
        return True, min(segments, 6)

    normalized = normalize_text(text).rstrip("：:")
    if (
        normalized
        and len(normalized) <= 24
        and not re.search(r"[。；;，,]", normalized)
        and any(keyword == normalized or keyword in normalized for keyword in SHORT_HEADING_KEYWORDS)
    ):
        if style_name.lower().startswith("list"):
            return True, 2
        return True, 5

    return False, None


def is_relevant_heading(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False
    if any(keyword in text for keyword in EXCLUDE_KEYWORDS):
        return False
    if INCLUDE_NUMBER_RE.match(text):
        return True
    return any(keyword in text for keyword in INCLUDE_KEYWORDS)


def get_current_category(stack: list[HeadingEntry]) -> Optional[str]:
    numbered = []
    for entry in stack:
        number, _title, segments = heading_info(entry.text)
        if number and segments in (3, 4):
            numbered.append((segments, entry.text))

    if numbered:
        return numbered[-1][1]

    relevant = [entry.text for entry in stack if is_relevant_heading(entry.text)]
    return relevant[-1] if relevant else None


def get_current_subcategory(stack: list[HeadingEntry], category: Optional[str], label: Optional[str]) -> Optional[str]:
    if label:
        return label
    if not category:
        return None

    cat_num, _cat_title, cat_segments = heading_info(category)
    if cat_num:
        for entry in reversed(stack):
            number, _title, segments = heading_info(entry.text)
            if number and segments > cat_segments:
                return entry.text
    return category


def in_relevant_scope(stack: list[HeadingEntry]) -> bool:
    return any(is_relevant_heading(entry.text) for entry in stack)


def seems_subcategory_label(category: str, text: str, block_kind: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False

    normalized = text.rstrip("：:")
    number, _title, _segments = heading_info(category)
    if number and any(number.startswith(prefix) for prefix in LABEL_SECTION_PREFIXES):
        if block_kind != "list":
            return False
        if re.search(r"[：:；;。,.，]", text):
            return False
        return len(text) <= 16

    if any(keyword in category for keyword in GENERAL_LABEL_SECTION_KEYWORDS):
        if len(normalized) > 20:
            return False
        if re.search(r"[。；;，,]", normalized):
            return False
        if text.endswith(("：", ":")):
            return True
        return block_kind in {"list", "paragraph"} and not has_requirement_signal(text)

    return False


def has_requirement_signal(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False
    if DIRECT_ITEM_RE.match(text) or PLAIN_BULLET_RE.match(text):
        return True
    if any(hint in text for hint in REQUIREMENT_HINTS):
        return True
    return any(pattern.search(text) for pattern in REQUIREMENT_REGEXES)


def normalize_direct_item(text: str) -> Optional[str]:
    text = normalize_text(text)
    m = DIRECT_ITEM_RE.match(text)
    if m:
        return f"{m.group('num')}. {normalize_text(m.group('body'))}"
    m = PLAIN_BULLET_RE.match(text)
    if m:
        return normalize_text(m.group("body"))
    return None


def should_skip_requirement_text(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return True
    return any(pattern.search(text) for pattern in NON_REQUIREMENT_PATTERNS)


def auto_number_text(index: int, text: str, category: str) -> str:
    text = normalize_text(text)
    number, _title, _segments = heading_info(category)
    if number and any(number.startswith(prefix) for prefix in AUTO_NUMBER_PARAGRAPH_PREFIXES):
        return f"{index}) {text}"
    return f"{index}. {text}"


def format_label(index: int, text: str) -> str:
    return f"{index})\t{normalize_text(text)}"


def has_strong_requirement_signal(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False
    if any(hint in text for hint in STRONG_REQUIREMENT_HINTS):
        return True
    return any(pattern.search(text) for pattern in REQUIREMENT_REGEXES)



def starts_with_table_action(text: str) -> bool:
    text = normalize_text(text)
    return any(text.startswith(prefix) for prefix in TABLE_ACTION_PREFIXES)



def looks_like_table_label(text: str) -> bool:
    text = normalize_text(text).rstrip("：:")
    if not text:
        return False
    if text in COMMON_TABLE_HEADER_TERMS:
        return True
    if len(text) > 16:
        return False
    if re.search(r"[，。；;：:\n]", text):
        return False
    if has_strong_requirement_signal(text):
        return False
    if starts_with_table_action(text) and len(text) >= 8:
        return False
    return True



def looks_like_hardware_spec(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False
    if len(text) < 16:
        return False
    if text.count("/") + text.count("*") < 3:
        return False
    return bool(re.search(r"[A-Za-z0-9]", text)) and len(re.findall(r"[\u4e00-\u9fff]", text)) <= 6



def is_table_header_row(cells: Iterable[str]) -> bool:
    normalized_cells = [normalize_text(cell).rstrip("：:") for cell in cells if normalize_text(cell)]
    if len(normalized_cells) < 2:
        return False
    if any(
        (has_strong_requirement_signal(cell) or starts_with_table_action(cell)) and cell not in COMMON_TABLE_HEADER_TERMS
        for cell in normalized_cells
    ):
        return False
    if any(re.search(r"\d", cell) for cell in normalized_cells):
        return False
    if any(len(cell) > 20 for cell in normalized_cells):
        return False
    return all(looks_like_table_label(cell) for cell in normalized_cells)



def score_table_description_candidate(text: str, idx: int, total: int) -> int:
    text = normalize_text(text)
    if not text or should_skip_requirement_text(text):
        return -10_000

    score = 0
    if has_strong_requirement_signal(text):
        score += 100
    elif starts_with_table_action(text):
        score += 55
    elif has_requirement_signal(text) and len(text) >= 12:
        score += 35

    if len(text) >= 18:
        score += 35
    elif len(text) >= 10:
        score += 15

    if re.search(r"[，。；;：:（）()、%0-9]", text):
        score += 20

    if idx == total - 1:
        score += 8

    if looks_like_table_label(text):
        score -= 60
    if looks_like_hardware_spec(text):
        score -= 45
    if len(text) <= 6:
        score -= 15

    return score



def split_table_row_content(cells: Iterable[str]) -> tuple[str, tuple[str, ...]]:
    normalized_cells = tuple(normalize_text(cell) for cell in cells if normalize_text(cell))
    if not normalized_cells:
        return "", ()
    if len(normalized_cells) == 1:
        cell = normalized_cells[0]
        if has_strong_requirement_signal(cell) or starts_with_table_action(cell) or len(cell) >= 18:
            return cell, ()
        return "", ()

    last_cell = normalized_cells[-1]
    leading_cells = normalized_cells[:-1]
    if leading_cells and sum(1 for cell in leading_cells if looks_like_table_label(cell)) >= len(leading_cells) - 1:
        if not should_skip_requirement_text(last_cell):
            last_score = score_table_description_candidate(last_cell, len(normalized_cells) - 1, len(normalized_cells))
            if last_score >= 40:
                return last_cell, leading_cells

    scored_candidates = [
        (score_table_description_candidate(cell, idx, len(normalized_cells)), idx, cell)
        for idx, cell in enumerate(normalized_cells)
    ]
    best_score, best_idx, description = max(scored_candidates, key=lambda item: item[0])
    if best_score < 40:
        return "", normalized_cells

    source_columns = tuple(
        cell for idx, cell in enumerate(normalized_cells) if idx != best_idx
    )
    return description, source_columns


def has_named_source_columns(item: RequirementItem) -> bool:
    return bool(item.source_headers and item.source_row and len(item.source_headers) == len(item.source_row))



def collect_source_headers(requirements: Iterable[RequirementItem]) -> list[str]:
    headers: list[str] = []
    seen: set[str] = set()
    for item in requirements:
        if not has_named_source_columns(item):
            continue
        for header in item.source_headers:
            normalized = normalize_text(header)
            if not normalized or normalized in seen:
                continue
            seen.add(normalized)
            headers.append(normalized)
    return headers



def max_source_columns(requirements: Iterable[RequirementItem]) -> int:
    return max((len(item.source_columns) for item in requirements if not has_named_source_columns(item)), default=0)



def dedupe_requirements(items: Iterable[RequirementItem]) -> list[RequirementItem]:
    seen: set[tuple[str, str, str, tuple[str, ...], tuple[str, ...], tuple[str, ...]]] = set()
    result: list[RequirementItem] = []
    for item in items:
        key = (item.category, item.subcategory, item.description, item.source_columns, item.source_headers, item.source_row)
        if key in seen:
            continue
        seen.add(key)
        result.append(item)
    for idx, item in enumerate(result, start=1):
        item.seq = idx
    return result


# -----------------------------
# DOCX / PDF 抽取
# -----------------------------
def read_docx_blocks(filepath: str) -> list[Block]:
    from docx import Document
    from docx.document import Document as DocumentCls
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def iter_block_items(parent):
        if isinstance(parent, DocumentCls):
            parent_elm = parent.element.body
            parent_obj = parent
        else:
            parent_elm = parent._tc
            parent_obj = parent

        for child in parent_elm.iterchildren():
            if isinstance(child, CT_P):
                yield Paragraph(child, parent_obj)
            elif isinstance(child, CT_Tbl):
                yield Table(child, parent_obj)

    doc = Document(filepath)
    blocks: list[Block] = []

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            raw_text = block.text or ""
            text = normalize_text(raw_text)
            if not text:
                continue

            style_name = block.style.name if block.style else ""
            if style_name.lower().startswith("toc"):
                continue

            is_heading, level = looks_like_heading(style_name, text)
            if is_heading:
                blocks.append(Block(kind="heading", text=text, level=level, style=style_name))
                continue

            kind = "list" if style_name.lower().startswith("list") else "paragraph"
            blocks.append(Block(kind=kind, text=text, style=style_name))
            continue

        table_headers: tuple[str, ...] = ()
        seen_table_data = False
        for row in block.rows:
            cell_texts = tuple(normalize_text(cell.text) for cell in row.cells if normalize_text(cell.text))
            if not cell_texts:
                continue
            if not seen_table_data and not table_headers and is_table_header_row(cell_texts):
                table_headers = tuple(text.rstrip("：:") for text in cell_texts)
                continue
            merged = " | ".join(cell_texts)
            description, _source_columns = split_table_row_content(cell_texts)
            if description or has_requirement_signal(merged):
                seen_table_data = True
                blocks.append(
                    Block(
                        kind="table_row",
                        text=merged,
                        style="table",
                        cells=cell_texts,
                        table_headers=table_headers,
                    )
                )

    return blocks


def read_pdf_blocks(filepath: str) -> list[Block]:
    import pdfplumber

    blocks: list[Block] = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            for raw_line in text.splitlines():
                line = normalize_text(raw_line)
                if not line:
                    continue
                if NUMBERED_HEADING_RE.match(line):
                    _number, _title, segments = heading_info(line)
                    blocks.append(Block(kind="heading", text=line, level=min(max(segments, 1), 6), style="pdf-heading"))
                elif DIRECT_ITEM_RE.match(line) or PLAIN_BULLET_RE.match(line):
                    blocks.append(Block(kind="list", text=line, style="pdf-list"))
                else:
                    blocks.append(Block(kind="paragraph", text=line, style="pdf-paragraph"))
    return blocks


# -----------------------------
# 需求提炼
# -----------------------------
def extract_requirements(blocks: list[Block]) -> list[RequirementItem]:
    stack: list[HeadingEntry] = []
    requirements: list[RequirementItem] = []
    numbered_bullet_counters: dict[str, int] = defaultdict(int)
    label_counters: dict[str, int] = defaultdict(int)
    current_label_by_category: dict[str, str] = {}

    for block in blocks:
        if block.kind == "heading":
            level = block.level or 1
            while stack and stack[-1].level >= level:
                stack.pop()
            stack.append(HeadingEntry(level=level, text=block.text))
            continue

        if not in_relevant_scope(stack):
            continue

        category = get_current_category(stack)
        if not category:
            continue

        text = normalize_text(block.text)
        if not text:
            continue

        if seems_subcategory_label(category, text, block.kind):
            normalized_label = text.rstrip("：:").strip()
            number, _title, _segments = heading_info(category)
            if number and any(number.startswith(prefix) for prefix in LABEL_SECTION_PREFIXES):
                label_counters[category] += 1
                current_label_by_category[category] = format_label(label_counters[category], normalized_label)
            else:
                current_label_by_category[category] = normalized_label
            continue

        label = current_label_by_category.get(category)
        subcategory = get_current_subcategory(stack, category, label)
        if not subcategory:
            subcategory = category

        if block.kind == "table_row":
            description, source_columns = split_table_row_content(block.cells or (text,))
            if not description:
                continue
            if not should_skip_requirement_text(description):
                requirements.append(
                    RequirementItem(
                        0,
                        category,
                        subcategory,
                        description,
                        source_columns,
                        block.table_headers,
                        block.cells or (),
                    )
                )
            continue

        direct_item = normalize_direct_item(text)
        if direct_item and DIRECT_ITEM_RE.match(text):
            if not should_skip_requirement_text(direct_item):
                requirements.append(RequirementItem(0, category, subcategory, direct_item))
            continue

        if block.kind == "list":
            if direct_item and not DIRECT_ITEM_RE.match(text):
                numbered_bullet_counters[category] += 1
                description = auto_number_text(numbered_bullet_counters[category], direct_item, category)
            else:
                numbered_bullet_counters[category] += 1
                description = auto_number_text(numbered_bullet_counters[category], text, category)
            if not should_skip_requirement_text(description):
                requirements.append(RequirementItem(0, category, subcategory, description))
            continue

        number, _title, _segments = heading_info(category)
        if number and any(number.startswith(prefix) for prefix in AUTO_NUMBER_PARAGRAPH_PREFIXES):
            numbered_bullet_counters[category] += 1
            description = auto_number_text(numbered_bullet_counters[category], text, category)
            if not should_skip_requirement_text(description):
                requirements.append(RequirementItem(0, category, subcategory, description))
            continue

        if label and has_requirement_signal(text):
            if not should_skip_requirement_text(text):
                requirements.append(RequirementItem(0, category, subcategory, text))
            continue

        if has_requirement_signal(text) and not should_skip_requirement_text(text):
            requirements.append(RequirementItem(0, category, subcategory, text))

    return dedupe_requirements(requirements)


# -----------------------------
# Excel 写入
# -----------------------------
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

GREEN_FILL = PatternFill("solid", fgColor="A9D08E")
BLUE_FILL = PatternFill("solid", fgColor="99DDFF")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
HEADER_FONT = Font(name="等线", bold=True, size=10)
BODY_FONT = Font(name="等线", size=10)
WRAP_ALIGN = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
DEFAULT_REVIEW_COLUMNS = [
    {"header": "评审综合结论\n（PM填写）", "sub": ""},
    {"header": "评审综合建议\n（PM填写）", "sub": ""},
    {"header": "责任方", "sub": ""},
]


def copy_row_style(ws, source_row: int, target_row: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.font:
            dst.font = copy(src.font)
        if src.fill:
            dst.fill = copy(src.fill)
        if src.border:
            dst.border = copy(src.border)
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.protection:
            dst.protection = copy(src.protection)


def clear_data_area(ws, start_row: int) -> None:
    ranges = list(ws.merged_cells.ranges)
    for merged in ranges:
        if merged.min_row >= start_row:
            ws.unmerge_cells(str(merged))

    for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.value = None


def set_header_cell(cell, value: str, fill: PatternFill) -> None:
    cell.value = value
    cell.font = HEADER_FONT
    cell.fill = fill
    cell.alignment = CENTER_ALIGN
    cell.border = THIN_BORDER


def prepare_template_source_columns(ws, extra_source_cols: int) -> int:
    source_start_col = ws.max_column + 1
    if extra_source_cols <= 0:
        return source_start_col

    for idx in range(extra_source_cols):
        col_idx = source_start_col + idx
        set_header_cell(ws.cell(1, col_idx), "" if idx else "原表格拆列", GREEN_FILL)
        set_header_cell(ws.cell(2, col_idx), f"来源表格列{idx + 1}", GREEN_FILL)
        ws.column_dimensions[get_column_letter(col_idx)].width = 18

    if extra_source_cols > 1:
        ws.merge_cells(
            start_row=1,
            start_column=source_start_col,
            end_row=1,
            end_column=source_start_col + extra_source_cols - 1,
        )

    return source_start_col



def format_compact_description(req: RequirementItem) -> str:
    labeled_parts: list[tuple[str, str]] = []

    if has_named_source_columns(req):
        for header, value in zip(req.source_headers, req.source_row):
            normalized_value = normalize_text(value)
            normalized_header = normalize_text(header).rstrip("：:")
            if normalized_value and normalized_header:
                labeled_parts.append((normalized_header, normalized_value))

    normalized_description = normalize_text(req.description)
    if normalized_description:
        labeled_parts.append(("需求描述", normalized_description))

    if not has_named_source_columns(req):
        for idx, value in enumerate(req.source_columns, start=1):
            normalized_value = normalize_text(value)
            if normalized_value:
                labeled_parts.append((f"来源表格列{idx}", normalized_value))

    if not labeled_parts:
        return normalized_description

    merged_parts: list[list[object]] = []
    value_to_index: dict[str, int] = {}
    for label, value in labeled_parts:
        if value in value_to_index:
            labels = merged_parts[value_to_index[value]][0]
            if label not in labels:
                labels.append(label)
            continue
        value_to_index[value] = len(merged_parts)
        merged_parts.append([[label], value])

    if len(merged_parts) == 1 and merged_parts[0][0] == ["需求描述"]:
        return str(merged_parts[0][1])

    return "\n".join(f"{' / '.join(part[0])}：{part[1]}" for part in merged_parts)



def write_generic_workbook(
    output_path: str,
    requirements: list[RequirementItem],
    review_columns: list[dict],
    compact_description: bool = False,
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    if compact_description:
        desc_col = 4
        review_start_col = 5

        set_header_cell(ws.cell(1, 1), "序号", GREEN_FILL)
        set_header_cell(ws.cell(1, desc_col), "招标文件要求", GREEN_FILL)
        set_header_cell(ws.cell(2, 2), "需求大类", GREEN_FILL)
        set_header_cell(ws.cell(2, 3), "需求子类", GREEN_FILL)
        set_header_cell(ws.cell(2, desc_col), "需求描述", GREEN_FILL)
        ws.merge_cells("A1:A2")

        for idx, col_def in enumerate(review_columns):
            col_idx = review_start_col + idx
            set_header_cell(ws.cell(1, col_idx), col_def.get("header", f"评审{idx + 1}"), BLUE_FILL)
            sub = col_def.get("sub", "")
            if sub:
                set_header_cell(ws.cell(2, col_idx), sub, BLUE_FILL)
            else:
                ws.merge_cells(start_row=1, start_column=col_idx, end_row=2, end_column=col_idx)

        ws.cell(2, 1).fill = GREEN_FILL
        ws.cell(2, 1).border = THIN_BORDER

        max_col = max(desc_col, review_start_col + len(review_columns) - 1)
        write_rows(
            ws,
            requirements,
            start_row=3,
            max_col=max_col,
            desc_col=desc_col,
            compact_description=compact_description,
        )

        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 22
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions[get_column_letter(desc_col)].width = 100
        for i in range(len(review_columns)):
            ws.column_dimensions[get_column_letter(review_start_col + i)].width = 18
        ws.freeze_panes = f"{get_column_letter(review_start_col)}3"
        wb.save(output_path)
        return

    named_source_headers = collect_source_headers(requirements)
    named_source_start_col = 4
    desc_col = named_source_start_col + len(named_source_headers)
    extra_source_cols = max_source_columns(requirements)
    source_start_col = desc_col + 1
    review_start_col = source_start_col + extra_source_cols
    requirement_end_col = source_start_col + extra_source_cols - 1 if extra_source_cols > 0 else desc_col

    set_header_cell(ws.cell(1, 1), "序号", GREEN_FILL)
    for col in range(named_source_start_col, requirement_end_col + 1):
        set_header_cell(ws.cell(1, col), "" if col != named_source_start_col else "招标文件要求", GREEN_FILL)
    set_header_cell(ws.cell(2, 2), "需求大类", GREEN_FILL)
    set_header_cell(ws.cell(2, 3), "需求子类", GREEN_FILL)
    for idx, header in enumerate(named_source_headers):
        set_header_cell(ws.cell(2, named_source_start_col + idx), header, GREEN_FILL)
    set_header_cell(ws.cell(2, desc_col), "需求说明", GREEN_FILL)
    for idx in range(extra_source_cols):
        set_header_cell(ws.cell(2, source_start_col + idx), f"来源表格列{idx + 1}", GREEN_FILL)

    ws.merge_cells("A1:A2")
    if requirement_end_col > named_source_start_col:
        ws.merge_cells(start_row=1, start_column=named_source_start_col, end_row=1, end_column=requirement_end_col)

    for idx, col_def in enumerate(review_columns):
        col_idx = review_start_col + idx
        set_header_cell(ws.cell(1, col_idx), col_def.get("header", f"评审{idx + 1}"), BLUE_FILL)
        sub = col_def.get("sub", "")
        if sub:
            set_header_cell(ws.cell(2, col_idx), sub, BLUE_FILL)
        else:
            ws.merge_cells(start_row=1, start_column=col_idx, end_row=2, end_column=col_idx)

    ws.cell(2, 1).fill = GREEN_FILL
    ws.cell(2, 1).border = THIN_BORDER

    max_col = max(requirement_end_col, review_start_col + len(review_columns) - 1)
    write_rows(
        ws,
        requirements,
        start_row=3,
        max_col=max_col,
        desc_col=desc_col,
        extra_source_cols=extra_source_cols,
        source_start_col=source_start_col,
        named_source_headers=named_source_headers,
        named_source_start_col=named_source_start_col,
    )

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 25
    for idx in range(len(named_source_headers)):
        ws.column_dimensions[get_column_letter(named_source_start_col + idx)].width = 18
    ws.column_dimensions[get_column_letter(desc_col)].width = 80
    for idx in range(extra_source_cols):
        ws.column_dimensions[get_column_letter(source_start_col + idx)].width = 18
    for i in range(len(review_columns)):
        ws.column_dimensions[get_column_letter(review_start_col + i)].width = 18
    ws.freeze_panes = f"{get_column_letter(review_start_col)}3"

    wb.save(output_path)



def write_rows(
    ws,
    requirements: list[RequirementItem],
    start_row: int,
    max_col: int,
    desc_col: int = 4,
    extra_source_cols: int = 0,
    source_start_col: int = 5,
    named_source_headers: Optional[list[str]] = None,
    named_source_start_col: int = 4,
    compact_description: bool = False,
) -> None:
    data_rows = len(requirements)
    if data_rows == 0:
        return

    named_source_headers = named_source_headers or []
    named_source_col_map = {
        normalize_text(header): named_source_start_col + idx for idx, header in enumerate(named_source_headers)
    }

    if ws.max_row < start_row + data_rows - 1 and ws.max_row >= start_row:
        source_style_row = start_row
        for row in range(ws.max_row + 1, start_row + data_rows):
            copy_row_style(ws, source_style_row, row, max_col)

    category_ranges: dict[str, list[int]] = {}
    subcategory_ranges: dict[tuple[str, str], list[int]] = {}

    for idx, req in enumerate(requirements, start=0):
        row = start_row + idx
        req.seq = idx + 1

        ws.cell(row, 1, req.seq)
        ws.cell(row, 2, req.category)
        ws.cell(row, 3, req.subcategory)
        if compact_description:
            ws.cell(row, desc_col, format_compact_description(req))
        else:
            if has_named_source_columns(req):
                for header, value in zip(req.source_headers, req.source_row):
                    col_idx = named_source_col_map.get(normalize_text(header))
                    if col_idx:
                        ws.cell(row, col_idx, value)
            ws.cell(row, desc_col, req.description)
            for source_idx in range(extra_source_cols):
                value = None
                if not has_named_source_columns(req) and source_idx < len(req.source_columns):
                    value = req.source_columns[source_idx]
                ws.cell(row, source_start_col + source_idx, value)

        for col in range(1, max_col + 1):
            cell = ws.cell(row, col)
            if col == 1:
                cell.alignment = CENTER_ALIGN
            else:
                cell.alignment = WRAP_ALIGN
            if not cell.font:
                cell.font = BODY_FONT
            if not cell.border or cell.border == Border():
                cell.border = THIN_BORDER

        category_ranges.setdefault(req.category, [row, row])[1] = row
        subcategory_ranges.setdefault((req.category, req.subcategory), [row, row])[1] = row

    for category, (start, end) in category_ranges.items():
        if end > start:
            ws.merge_cells(start_row=start, start_column=2, end_row=end, end_column=2)
    for (_category, _subcategory), (start, end) in subcategory_ranges.items():
        if end > start:
            ws.merge_cells(start_row=start, start_column=3, end_row=end, end_column=3)



def write_template_workbook(template_path: str, output_path: str, requirements: list[RequirementItem], sheet_name: Optional[str], start_row: int) -> None:
    if os.path.abspath(template_path) != os.path.abspath(output_path):
        shutil.copy2(template_path, output_path)

    wb = load_workbook(output_path)
    ws = wb[sheet_name] if sheet_name else wb.active

    extra_source_cols = max_source_columns(requirements)
    source_start_col = prepare_template_source_columns(ws, extra_source_cols)
    clear_data_area(ws, start_row)
    required_last_row = start_row + len(requirements) - 1
    if ws.max_row > required_last_row:
        ws.delete_rows(required_last_row + 1, ws.max_row - required_last_row)

    max_col = max(ws.max_column, source_start_col + extra_source_cols - 1)
    write_rows(
        ws,
        requirements,
        start_row=start_row,
        max_col=max_col,
        extra_source_cols=extra_source_cols,
        source_start_col=source_start_col,
    )
    if not ws.freeze_panes:
        ws.freeze_panes = f"E{start_row}"

    wb.save(output_path)


# -----------------------------
# CLI
# -----------------------------
def parse_review_columns(review_columns: Optional[str]) -> list[dict]:
    if not review_columns:
        return DEFAULT_REVIEW_COLUMNS
    with open(review_columns, "r", encoding="utf-8") as f:
        payload = json.load(f)
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict) and isinstance(payload.get("review_columns"), list):
        return payload["review_columns"]
    raise ValueError("review_columns JSON 必须是数组，或包含 review_columns 数组的对象")


def dump_json(requirements: list[RequirementItem], output_path: str) -> None:
    payload = [asdict(item) for item in requirements]
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def main() -> None:
    parser = argparse.ArgumentParser(description="从 SOW 文档中提炼关键技术要求并输出 Excel")
    parser.add_argument("input_file", help="输入的 SOW 文档路径（.docx 或 .pdf）")
    parser.add_argument("output_file", help="输出的 Excel 路径（.xlsx）")
    parser.add_argument("--template", help="Excel 模板路径；提供后将保留模板表头与评审列", default=None)
    parser.add_argument("--sheet", help="目标工作表名称；默认使用活动工作表", default=None)
    parser.add_argument("--start-row", type=int, default=3, help="数据起始行，默认 3")
    parser.add_argument("--review-columns", help="仅在不使用模板时生效；JSON 文件，定义附加评审列")
    parser.add_argument("--compact-description", action="store_true", help="仅在不使用模板时生效；将原表多列内容按标签整合进单列“需求描述”")
    parser.add_argument("--json-output", help="将提取结果额外导出为 JSON，便于人工复核")
    args = parser.parse_args()

    if not os.path.exists(args.input_file):
        print(f"❌ 输入文件不存在: {args.input_file}")
        sys.exit(1)
    if args.template and not os.path.exists(args.template):
        print(f"❌ 模板文件不存在: {args.template}")
        sys.exit(1)

    check_deps(args.input_file)

    suffix = os.path.splitext(args.input_file)[1].lower()
    if suffix == ".docx":
        blocks = read_docx_blocks(args.input_file)
    elif suffix == ".pdf":
        blocks = read_pdf_blocks(args.input_file)
    else:
        print(f"❌ 不支持的文件格式: {suffix}，仅支持 .docx 和 .pdf")
        sys.exit(1)

    requirements = extract_requirements(blocks)
    if not requirements:
        print("❌ 未提取到任何关键技术要求，请检查文档结构或调整输入文档")
        sys.exit(1)

    output_dir = os.path.dirname(os.path.abspath(args.output_file))
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    if args.template:
        write_template_workbook(args.template, args.output_file, requirements, args.sheet, args.start_row)
    else:
        review_columns = parse_review_columns(args.review_columns)
        write_generic_workbook(
            args.output_file,
            requirements,
            review_columns,
            compact_description=args.compact_description,
        )

    if args.json_output:
        dump_json(requirements, args.json_output)

    print(f"✅ 已输出 Excel: {args.output_file}")
    print(f"   共提炼 {len(requirements)} 条关键技术要求")
    if args.json_output:
        print(f"   JSON 明细: {args.json_output}")


if __name__ == "__main__":
    main()
