from __future__ import annotations

import argparse
import json
import math
import re
from collections import Counter, OrderedDict
from copy import copy
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel


ROOT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_TEMPLATE = ROOT_DIR / "assets" / "template.xlsx"
HEADER_END_ROW = 5
BLOCK_TEMPLATE_START_ROW = 7
BLOCK_SIZE = 6
FOOTER_TEMPLATE_ROW = 25
DATE_OFFSET_DAYS = 10
MAX_GOAL_BLOCKS_WITH_MIN_WEIGHT = 20

ACTION_KEYWORDS = (
    "上线",
    "提测",
    "优化",
    "开发",
    "对接",
    "更新",
    "测试",
    "联调",
    "整理",
    "新增",
    "完成",
    "支持",
    "推进",
    "修复",
    "统计",
    "查询",
    "归档",
    "推送",
    "评审",
    "部署",
)
GENERIC_TOPIC_KEYWORDS = ("项目建设", "平台运维", "技术部", "数字技术部", "业务支撑", "公共优化", "模块迭代", "日常迭代")
RESULT_KEYWORDS = ("上线", "提测", "完成", "通过", "联调", "部署", "更新", "交付", "修复")
NAME_SPLIT_RE = re.compile(r"[、,，/；;\s]+")


@dataclass(frozen=True)
class GoalRule:
    key: str
    keywords: tuple[str, ...]
    annual_title: str
    target: str
    definition: str
    base_weight: int


@dataclass(frozen=True)
class Detection:
    sheet_name: str
    date_col: int
    person_col: int
    candidate_rows: int


@dataclass(frozen=True)
class TaskItem:
    source_row: int
    source_topic: str
    task: str
    result: str
    due_date: date


@dataclass
class GoalGroup:
    key: str
    annual_title: str
    target: str
    definition: str
    base_weight: int
    tasks: list[TaskItem]
    confidence: str
    source_topics: list[str]


RULES: tuple[GoalRule, ...] = (
    GoalRule(
        key="auth",
        keywords=("统一身份认证", "统一登录", "账号统一"),
        annual_title="统一身份认证：实现多平台统一登录",
        target="实现多平台统一登录",
        definition="上线时间",
        base_weight=15,
    ),
    GoalRule(
        key="workbench",
        keywords=("统一工作台", "统一待办", "单点登录"),
        annual_title="统一工作台：实现统一待办和单点登录",
        target="实现统一待办和单点登录",
        definition="提测/上线时间",
        base_weight=20,
    ),
    GoalRule(
        key="platform_iter",
        keywords=("平台日常迭代", "公共优化", "库存台账", "审核意见", "流程审批", "流程日志"),
        annual_title="平台迭代：完成日常功能迭代优化",
        target="完成日常功能迭代优化",
        definition="上线时间",
        base_weight=10,
    ),
    GoalRule(
        key="contract",
        keywords=("合同管理", "收款管理", "付款管理", "收票明细", "合规性"),
        annual_title="合同管理：优化合同管理功能",
        target="优化合同管理功能",
        definition="上线时间",
        base_weight=10,
    ),
    GoalRule(
        key="databoard",
        keywords=("数据看板", "数据中心", "回款数据", "合同额", "开票", "净利润", "查询条件"),
        annual_title="数据看板：完善数据统计和查询功能",
        target="完善数据统计和查询功能",
        definition="上线时间",
        base_weight=10,
    ),
    GoalRule(
        key="erp_integration",
        keywords=("数据接入", "业务数据对接", "主数据", "数据方案"),
        annual_title="ERP数据接入：完成业务数据对接",
        target="完成业务数据对接",
        definition="方案评审通过时间",
        base_weight=15,
    ),
    GoalRule(
        key="form_dev",
        keywords=("表单", "选拔", "内部讲师", "人力资源"),
        annual_title="表单开发：完成人力资源相关表单开发",
        target="完成人力资源相关表单开发",
        definition="上线时间",
        base_weight=10,
    ),
    GoalRule(
        key="kingdee",
        keywords=("金蝶", "云星空", "员工对接", "供应商管理"),
        annual_title="金蝶对接：完成金蝶相关模块迭代",
        target="完成金蝶相关模块迭代",
        definition="上线时间",
        base_weight=10,
    ),
    GoalRule(
        key="bidding",
        keywords=("招投标", "省平台", "数据推送"),
        annual_title="招投标平台运维：完成省平台接口更新",
        target="完成省平台接口更新和数据推送",
        definition="完成时间",
        base_weight=10,
    ),
)


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return " ".join(value.replace("\u3000", " ").split()).strip()
    return str(value).strip()


def excel_value_to_date(value: Any, fallback_year: int | None = None) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        try:
            return from_excel(value).date()
        except Exception:
            return None

    text = normalize_text(value)
    if not text:
        return None

    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue

    match = re.fullmatch(r"(?:(\d{4})年)?(\d{1,2})月(\d{1,2})日", text)
    if match:
        year = int(match.group(1) or fallback_year or date.today().year)
        return date(year, int(match.group(2)), int(match.group(3)))
    return None


def format_short_date(value: date) -> str:
    return f"{value.month}月{value.day}日"


def parse_names(value: Any) -> list[str]:
    text = normalize_text(value)
    if not text:
        return []

    names: list[str] = []
    for part in NAME_SPLIT_RE.split(text):
        cleaned = re.sub(r"^[^\u4e00-\u9fff]+|[^\u4e00-\u9fff]+$", "", part)
        if re.fullmatch(r"[\u4e00-\u9fff]{2,4}", cleaned):
            names.append(cleaned)
    return names


def infer_year(plan_path: Path, explicit_year: int | None) -> int:
    if explicit_year is not None:
        return explicit_year
    match = re.search(r"(20\d{2})", plan_path.name)
    if match:
        return int(match.group(1))
    return date.today().year


def infer_quarter(plan_path: Path, explicit_quarter: int | None) -> int:
    if explicit_quarter is not None:
        return explicit_quarter
    match = re.search(r"([1-4])季度", plan_path.name)
    if match:
        return int(match.group(1))
    return ((date.today().month - 1) // 3) + 1


def build_merged_lookup(sheet) -> dict[tuple[int, int], Any]:
    lookup: dict[tuple[int, int], Any] = {}
    for merged_range in sheet.merged_cells.ranges:
        value = sheet.cell(merged_range.min_row, merged_range.min_col).value
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for col in range(merged_range.min_col, merged_range.max_col + 1):
                lookup[(row, col)] = value
    return lookup


def expanded_cell_value(sheet, lookup: dict[tuple[int, int], Any], row: int, col: int) -> Any:
    return lookup.get((row, col), sheet.cell(row, col).value)


def detect_sheet_and_columns(workbook, fallback_year: int) -> Detection:
    best: Detection | None = None

    for sheet in workbook.worksheets:
        lookup = build_merged_lookup(sheet)
        date_scores: dict[int, int] = {}
        person_scores: dict[int, int] = {}

        for col in range(1, sheet.max_column + 1):
            date_score = 0
            person_score = 0
            for row in range(1, sheet.max_row + 1):
                value = expanded_cell_value(sheet, lookup, row, col)
                if excel_value_to_date(value, fallback_year=fallback_year):
                    date_score += 1
                names = parse_names(value)
                if names:
                    person_score += len(names) + (2 if len(names) > 1 else 0)
            date_scores[col] = date_score
            person_scores[col] = person_score

        date_candidates = [col for col, score in date_scores.items() if score > 0]
        person_candidates = [col for col, score in person_scores.items() if score > 0]
        if not date_candidates or not person_candidates:
            continue

        date_col = max(date_candidates, key=lambda col: (date_scores[col], -col))
        person_col = max(
            [col for col in person_candidates if col != date_col] or person_candidates,
            key=lambda col: (person_scores[col], col),
        )

        candidate_rows = 0
        for row in range(1, sheet.max_row + 1):
            due_date = excel_value_to_date(expanded_cell_value(sheet, lookup, row, date_col), fallback_year=fallback_year)
            names = parse_names(expanded_cell_value(sheet, lookup, row, person_col))
            if due_date and names:
                candidate_rows += 1

        current = Detection(
            sheet_name=sheet.title,
            date_col=date_col,
            person_col=person_col,
            candidate_rows=candidate_rows,
        )
        if best is None or (current.candidate_rows, current.date_col, current.person_col) > (
            best.candidate_rows,
            best.date_col,
            best.person_col,
        ):
            best = current

    if best is None:
        raise ValueError("未识别到可用的完成日期列和负责人列。")
    return best


def is_generic_topic(text: str, repeat_count: int) -> bool:
    if not text:
        return True
    if repeat_count >= 3 and any(keyword in text for keyword in GENERIC_TOPIC_KEYWORDS):
        return True
    return len(text) <= 4 and all(keyword not in text for keyword in ACTION_KEYWORDS)


def action_score(text: str, repeat_count: int) -> int:
    score = min(len(text), 30)
    if any(keyword in text for keyword in ACTION_KEYWORDS):
        score += 20
    if any(keyword in text for keyword in GENERIC_TOPIC_KEYWORDS):
        score -= 15
    if repeat_count >= 2 and len(text) <= 18:
        score -= 8
    if len(text) > 80:
        score -= 5
    if len(text) > 40:
        score -= 12
    if len(text) > 20 and any(keyword in text for keyword in ("目前", "由于", "需要", "需", "开始", "进行")):
        score -= 10
    return score


def choose_task_cell(text_cells: list[tuple[int, str]], repeated_texts: Counter[str]) -> tuple[int, str]:
    chosen = max(
        text_cells,
        key=lambda item: (
            action_score(item[1], repeated_texts[item[1]]),
            item[0],
        ),
    )
    chosen_index = text_cells.index(chosen)
    if chosen_index < len(text_cells) - 1:
        next_cell = text_cells[chosen_index + 1]
        if is_generic_topic(chosen[1], repeated_texts[chosen[1]]) and len(next_cell[1]) >= 6:
            return next_cell
    return chosen


def infer_result_text(task_text: str, explicit_result: str) -> str:
    if explicit_result:
        return explicit_result
    mapping = (
        ("评审", "评审通过"),
        ("提测", "提测完成"),
        ("联调", "联调完成"),
        ("上线", "功能上线"),
        ("修复", "修复完成"),
        ("部署", "部署完成"),
        ("对接", "对接完成"),
        ("开发", "开发完成"),
        ("新增", "开发完成"),
        ("测试", "测试完成"),
        ("更新", "更新完成"),
    )
    for keyword, result in mapping:
        if keyword in task_text:
            return result
    return "按计划完成"


def infer_definition(task_text: str) -> str:
    if any(keyword in task_text for keyword in ("评审", "方案")):
        return "方案评审通过时间"
    if any(keyword in task_text.lower() for keyword in ("bug",)):
        return "问题关闭时间"
    if any(keyword in task_text for keyword in ("上线", "提测", "联调", "部署")):
        return "提测/上线时间"
    return "完成时间"


def fallback_goal_title(topic_hint: str, task_text: str) -> tuple[str, str]:
    summary = normalize_text(topic_hint)
    if not summary or any(keyword in summary for keyword in GENERIC_TOPIC_KEYWORDS):
        summary = re.split(r"[：:，,（(]", task_text)[0]
    summary = summary[:20] if len(summary) > 20 else summary
    if "：" in summary or ":" in summary:
        annual_title = summary
    else:
        annual_title = f"{summary}：完成季度交付"
    target = summary.split("：", 1)[-1].split(":", 1)[-1] if ("：" in annual_title or ":" in annual_title) else summary
    return annual_title, target


def match_rule(topic_hint: str, task_text: str, result_text: str) -> GoalRule | None:
    matches: list[tuple[float, GoalRule]] = []
    for rule in RULES:
        score = 0.0
        for keyword in rule.keywords:
            if keyword in topic_hint:
                score += 2 + len(keyword) / 10
            if keyword in task_text:
                score += 3 + len(keyword) / 10
                if task_text.find(keyword) <= 6:
                    score += 2
            if keyword in result_text:
                score += 1 + len(keyword) / 10
        if score > 0:
            matches.append((score, rule))
    if not matches:
        return None
    matches.sort(key=lambda item: (item[0], item[1].base_weight), reverse=True)
    return matches[0][1]


def extract_relevant_groups(
    plan_path: Path,
    person_name: str,
    department: str,
    year: int,
    quarter: int,
) -> dict[str, Any]:
    workbook = load_workbook(plan_path, data_only=True)
    detection = detect_sheet_and_columns(workbook, fallback_year=year)
    sheet = workbook[detection.sheet_name]
    lookup = build_merged_lookup(sheet)
    repeated_texts = Counter(
        normalize_text(expanded_cell_value(sheet, lookup, row, col))
        for row in range(1, sheet.max_row + 1)
        for col in range(1, sheet.max_column + 1)
    )

    groups: OrderedDict[str, GoalGroup] = OrderedDict()
    warnings: list[str] = []
    skipped_rows: list[dict[str, Any]] = []

    for row in range(1, sheet.max_row + 1):
        due_date = excel_value_to_date(
            expanded_cell_value(sheet, lookup, row, detection.date_col),
            fallback_year=year,
        )
        if due_date is None:
            continue

        assignees = parse_names(expanded_cell_value(sheet, lookup, row, detection.person_col))
        if person_name not in assignees:
            continue

        text_cells = []
        for col in range(1, sheet.max_column + 1):
            if col in {detection.date_col, detection.person_col}:
                continue
            text = normalize_text(expanded_cell_value(sheet, lookup, row, col))
            if text:
                text_cells.append((col, text))

        if not text_cells:
            skipped_rows.append({"row": row, "reason": "缺少任务文本"})
            continue

        task_col, task_text = choose_task_cell(text_cells, repeated_texts)
        left_cells = [(col, text) for col, text in text_cells if col < task_col]
        right_cells = [(col, text) for col, text in text_cells if col > task_col]
        topic_hint = ""
        for col, text in reversed(left_cells):
            if not is_generic_topic(text, repeated_texts[text]):
                topic_hint = text
                break
        explicit_result = right_cells[0][1] if right_cells else ""
        result_text = infer_result_text(task_text, explicit_result)

        rule = match_rule(topic_hint, task_text, result_text)
        if rule is not None:
            key = rule.key
            annual_title = rule.annual_title
            target = rule.target
            definition = rule.definition
            base_weight = rule.base_weight
            confidence = "high"
        else:
            annual_title, target = fallback_goal_title(topic_hint, task_text)
            key = re.sub(r"[^a-z0-9]+", "-", annual_title.lower().encode("ascii", "ignore").decode("ascii")).strip("-")
            key = key or f"group-{row}"
            definition = infer_definition(task_text)
            base_weight = 10
            confidence = "medium"
            warnings.append(f"第 {row} 行未命中内置规则，使用了通用归组：{annual_title}")

        if key not in groups:
            groups[key] = GoalGroup(
                key=key,
                annual_title=annual_title,
                target=target,
                definition=definition,
                base_weight=base_weight,
                tasks=[],
                confidence=confidence,
                source_topics=[],
            )

        groups[key].tasks.append(
            TaskItem(
                source_row=row,
                source_topic=topic_hint,
                task=task_text,
                result=result_text,
                due_date=due_date,
            )
        )
        if topic_hint and topic_hint not in groups[key].source_topics:
            groups[key].source_topics.append(topic_hint)

    expanded_groups = split_groups_if_needed(list(groups.values()), warnings)
    weights = allocate_weights(expanded_groups)

    preview_groups = []
    for group, weight in zip(expanded_groups, weights, strict=True):
        due_date = max(item.due_date for item in group.tasks)
        preview_groups.append(
            {
                "key": group.key,
                "annual_title": group.annual_title,
                "target": group.target,
                "definition": group.definition,
                "weight": f"{weight}%",
                "challenge": format_short_date(due_date - timedelta(days=DATE_OFFSET_DAYS)),
                "standard": format_short_date(due_date),
                "minimum": format_short_date(due_date + timedelta(days=DATE_OFFSET_DAYS)),
                "due_date": due_date.isoformat(),
                "confidence": group.confidence,
                "source_topics": group.source_topics,
                "tasks": [
                    {
                        "source_row": item.source_row,
                        "task": item.task,
                        "result": item.result,
                        "due_date": format_short_date(item.due_date),
                    }
                    for item in sorted(group.tasks, key=lambda task: (task.due_date, task.source_row))
                ],
            }
        )

    return {
        "meta": {
            "name": person_name,
            "department": department,
            "year": year,
            "quarter": quarter,
            "source_file": str(plan_path),
            "sheet_name": detection.sheet_name,
            "detected_columns": {
                "date": get_column_letter(detection.date_col),
                "assignee": get_column_letter(detection.person_col),
            },
        },
        "groups": preview_groups,
        "warnings": sorted(set(warnings)),
        "skipped_rows": skipped_rows,
    }


def split_groups_if_needed(groups: list[GoalGroup], warnings: list[str]) -> list[GoalGroup]:
    expanded: list[GoalGroup] = []
    for group in groups:
        task_chunks = [group.tasks[index : index + BLOCK_SIZE] for index in range(0, len(group.tasks), BLOCK_SIZE)]
        if len(task_chunks) > 1:
            warnings.append(f"{group.annual_title} 子任务超过 {BLOCK_SIZE} 条，已自动拆分为 {len(task_chunks)} 个目标块。")
        for index, chunk in enumerate(task_chunks, start=1):
            suffix = "" if index == 1 else f"（续{index - 1}）"
            expanded.append(
                GoalGroup(
                    key=f"{group.key}-{index}",
                    annual_title=f"{group.annual_title}{suffix}",
                    target=group.target,
                    definition=group.definition,
                    base_weight=max(5, math.ceil(group.base_weight / len(task_chunks) / 5) * 5),
                    tasks=list(chunk),
                    confidence=group.confidence,
                    source_topics=group.source_topics,
                )
            )
    return [group for group in expanded if group.tasks]


def allocate_weights(groups: list[GoalGroup]) -> list[int]:
    if not groups:
        raise ValueError("未识别到任何可写入的目标块。")
    if len(groups) > MAX_GOAL_BLOCKS_WITH_MIN_WEIGHT:
        raise ValueError("目标块数量超过 20 个，无法保证每块至少 5% 权重。请先缩减或合并。")

    target_units = 20
    min_units = 1
    base_weights = [max(5, group.base_weight) for group in groups]
    base_sum = sum(base_weights)
    desired = [target_units * weight / base_sum for weight in base_weights]
    units = [max(min_units, math.floor(value)) for value in desired]

    while sum(units) < target_units:
        candidates = sorted(
            range(len(groups)),
            key=lambda index: (desired[index] - units[index], desired[index], -index),
            reverse=True,
        )
        units[candidates[0]] += 1

    while sum(units) > target_units:
        candidates = [index for index in range(len(groups)) if units[index] > min_units]
        if not candidates:
            break
        candidates.sort(key=lambda index: (units[index] - desired[index], units[index], -index), reverse=True)
        units[candidates[0]] -= 1

    return [unit * 5 for unit in units]


def copy_sheet_settings(source_sheet, target_sheet) -> None:
    target_sheet.sheet_format.defaultColWidth = source_sheet.sheet_format.defaultColWidth
    target_sheet.sheet_format.defaultRowHeight = source_sheet.sheet_format.defaultRowHeight
    target_sheet.sheet_format.baseColWidth = source_sheet.sheet_format.baseColWidth
    target_sheet.sheet_properties = copy(source_sheet.sheet_properties)
    target_sheet.page_margins = copy(source_sheet.page_margins)
    target_sheet.page_setup = copy(source_sheet.page_setup)
    target_sheet.print_options = copy(source_sheet.print_options)
    target_sheet.freeze_panes = source_sheet.freeze_panes
    target_sheet.sheet_view.showGridLines = source_sheet.sheet_view.showGridLines
    target_sheet.sheet_view.zoomScale = source_sheet.sheet_view.zoomScale
    target_sheet.sheet_view.zoomScaleNormal = source_sheet.sheet_view.zoomScaleNormal
    for key, dimension in source_sheet.column_dimensions.items():
        target = target_sheet.column_dimensions[key]
        target.width = dimension.width
        target.hidden = dimension.hidden
        target.bestFit = dimension.bestFit
        target.outlineLevel = dimension.outlineLevel
        target.collapsed = dimension.collapsed


def copy_range(
    source_sheet,
    target_sheet,
    source_start: int,
    source_end: int,
    target_start: int,
    *,
    copy_values: bool,
) -> None:
    for offset, source_row in enumerate(range(source_start, source_end + 1)):
        target_row = target_start + offset
        target_sheet.row_dimensions[target_row].height = source_sheet.row_dimensions[source_row].height
        for column in range(1, source_sheet.max_column + 1):
            source_cell = source_sheet.cell(source_row, column)
            target_cell = target_sheet.cell(target_row, column)
            target_cell._style = copy(source_cell._style)
            target_cell.number_format = source_cell.number_format
            target_cell.protection = copy(source_cell.protection)
            target_cell.alignment = copy(source_cell.alignment)
            target_cell.font = copy(source_cell.font)
            target_cell.fill = copy(source_cell.fill)
            target_cell.border = copy(source_cell.border)
            if copy_values:
                target_cell.value = source_cell.value


def add_shifted_merges(target_sheet, source_ranges: list[str], row_shift: int) -> None:
    for source_range in source_ranges:
        start, end = source_range.split(":")
        start_column = "".join(filter(str.isalpha, start))
        start_row = int("".join(filter(str.isdigit, start)))
        end_column = "".join(filter(str.isalpha, end))
        end_row = int("".join(filter(str.isdigit, end)))
        shifted = f"{start_column}{start_row + row_shift}:{end_column}{end_row + row_shift}"
        target_sheet.merge_cells(shifted)


def build_template_workbook(goal_count: int, template_path: Path) -> tuple[Workbook, Any]:
    source_workbook = load_workbook(template_path)
    source_sheet = source_workbook[source_workbook.sheetnames[0]]
    target_workbook = Workbook()
    target_sheet = target_workbook.active
    target_sheet.title = source_sheet.title

    copy_sheet_settings(source_sheet, target_sheet)
    copy_range(source_sheet, target_sheet, 1, HEADER_END_ROW, 1, copy_values=True)

    header_merges = [
        str(item)
        for item in source_sheet.merged_cells.ranges
        if int("".join(filter(str.isdigit, str(item).split(":")[0]))) <= HEADER_END_ROW
    ]
    block_merges = [
        str(item)
        for item in source_sheet.merged_cells.ranges
        if BLOCK_TEMPLATE_START_ROW
        <= int("".join(filter(str.isdigit, str(item).split(":")[0])))
        <= BLOCK_TEMPLATE_START_ROW + BLOCK_SIZE - 1
    ]
    footer_merges = [
        str(item)
        for item in source_sheet.merged_cells.ranges
        if int("".join(filter(str.isdigit, str(item).split(":")[0]))) == FOOTER_TEMPLATE_ROW
    ]

    for merged in header_merges:
        target_sheet.merge_cells(merged)

    for block_index in range(goal_count):
        target_row = 6 + block_index * BLOCK_SIZE
        copy_range(
            source_sheet,
            target_sheet,
            BLOCK_TEMPLATE_START_ROW,
            BLOCK_TEMPLATE_START_ROW + BLOCK_SIZE - 1,
            target_row,
            copy_values=False,
        )
        add_shifted_merges(target_sheet, block_merges, target_row - BLOCK_TEMPLATE_START_ROW)

    footer_row = 6 + goal_count * BLOCK_SIZE
    copy_range(source_sheet, target_sheet, FOOTER_TEMPLATE_ROW, FOOTER_TEMPLATE_ROW, footer_row, copy_values=True)
    add_shifted_merges(target_sheet, footer_merges, footer_row - FOOTER_TEMPLATE_ROW)
    return target_workbook, target_sheet


def fill_header(sheet, meta: dict[str, Any]) -> None:
    sheet.cell(2, 2).value = f"润世华集团  {meta['year']}年  第{meta['quarter']}季度目标计划表"
    sheet.cell(3, 2).value = f"部门：{meta['department']}                    姓名：{meta['name']}                    岗位："


def clear_block(sheet, start_row: int) -> None:
    for row in range(start_row, start_row + BLOCK_SIZE):
        for column in range(8, 12):
            sheet.cell(row, column).value = None
    for column in range(2, 8):
        sheet.cell(start_row, column).value = None
    sheet.cell(start_row + 2, 7).value = None
    sheet.cell(start_row + 4, 7).value = None


def fill_goal_block(sheet, block_index: int, group: dict[str, Any]) -> None:
    start_row = 6 + (block_index - 1) * BLOCK_SIZE
    clear_block(sheet, start_row)

    sheet.cell(start_row, 2).value = block_index
    sheet.cell(start_row, 3).value = group["annual_title"]
    sheet.cell(start_row, 4).value = group["target"]
    sheet.cell(start_row, 5).value = group["definition"]
    sheet.cell(start_row, 6).value = group["weight"]
    sheet.cell(start_row, 7).value = f"挑战值：{group['challenge']}"
    sheet.cell(start_row + 2, 7).value = f"达标值：{group['standard']}"
    sheet.cell(start_row + 4, 7).value = f"底线值：{group['minimum']}"

    for item_index, task in enumerate(group["tasks"][:BLOCK_SIZE], start=1):
        row = start_row + item_index - 1
        sheet.cell(row, 8).value = f"{block_index}.{item_index}"
        sheet.cell(row, 9).value = task["task"]
        sheet.cell(row, 10).value = task["result"]
        sheet.cell(row, 11).value = task["due_date"]


def build_from_preview(preview: dict[str, Any], output_path: Path, template_path: Path) -> Path:
    groups = [group for group in preview["groups"] if group.get("tasks")]
    workbook, sheet = build_template_workbook(len(groups), template_path)
    fill_header(sheet, preview["meta"])
    for index, group in enumerate(groups, start=1):
        fill_goal_block(sheet, index, group)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def save_json(data: dict[str, Any], path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
    return path


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        return json.load(handle)


def build_preview_summary(preview: dict[str, Any]) -> str:
    meta = preview["meta"]
    lines = [
        f"姓名：{meta['name']}",
        f"部门：{meta['department']}",
        f"来源工作表：{meta['sheet_name']}",
        f"识别列：完成日期 {meta['detected_columns']['date']}，负责人 {meta['detected_columns']['assignee']}",
        "",
        "目标预览：",
    ]
    for index, group in enumerate(preview["groups"], start=1):
        lines.append(
            f"{index}. {group['annual_title']} | {group['weight']} | 挑战 {group['challenge']} / 达标 {group['standard']} / 底线 {group['minimum']}"
        )
        for task in group["tasks"]:
            lines.append(f"   - 行 {task['source_row']}：{task['task']} -> {task['result']} ({task['due_date']})")
    if preview["warnings"]:
        lines.extend(["", "警告：", *[f"- {item}" for item in preview["warnings"]]])
    if preview["skipped_rows"]:
        lines.extend(["", "跳过行：", *[f"- 第 {item['row']} 行：{item['reason']}" for item in preview["skipped_rows"]]])
    return "\n".join(lines)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="预览并生成季度目标计划表")
    subparsers = parser.add_subparsers(dest="command", required=True)

    preview_parser = subparsers.add_parser("preview", help="从部门计划生成预览 JSON")
    preview_parser.add_argument("--department-plan", type=Path, required=True)
    preview_parser.add_argument("--name", required=True)
    preview_parser.add_argument("--department", default="数字技术部")
    preview_parser.add_argument("--year", type=int)
    preview_parser.add_argument("--quarter", type=int)
    preview_parser.add_argument("--output", type=Path, required=True)

    build_parser = subparsers.add_parser("build", help="根据预览 JSON 生成 Excel")
    build_parser.add_argument("--preview", type=Path, required=True)
    build_parser.add_argument("--output", type=Path, required=True)
    build_parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)

    return parser.parse_args()


def main() -> None:
    args = parse_args()

    if args.command == "preview":
        year = infer_year(args.department_plan, args.year)
        quarter = infer_quarter(args.department_plan, args.quarter)
        preview = extract_relevant_groups(
            plan_path=args.department_plan,
            person_name=args.name,
            department=args.department,
            year=year,
            quarter=quarter,
        )
        save_json(preview, args.output)
        print(build_preview_summary(preview))
        print(f"\n预览 JSON 已写入：{args.output}")
        return

    if args.command == "build":
        preview = load_json(args.preview)
        output = build_from_preview(preview, args.output, args.template)
        print(f"目标计划表已生成：{output}")
        return

    raise ValueError(f"不支持的命令：{args.command}")


if __name__ == "__main__":
    main()
