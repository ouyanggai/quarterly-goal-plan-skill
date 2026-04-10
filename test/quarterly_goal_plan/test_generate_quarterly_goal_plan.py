from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook


REPO_ROOT = Path(__file__).resolve().parents[2]
MODULE_PATH = REPO_ROOT / "skills" / "quarterly-goal-plan" / "scripts" / "generate_quarterly_goal_plan.py"

spec = importlib.util.spec_from_file_location("generate_quarterly_goal_plan", MODULE_PATH)
module = importlib.util.module_from_spec(spec)
assert spec.loader is not None
sys.modules[spec.name] = module
spec.loader.exec_module(module)


def build_department_plan(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "部门计划"

    sheet["A1"] = "数字技术部建设"
    sheet.merge_cells("A1:A4")
    sheet["B1"] = "统一身份认证"
    sheet.merge_cells("B1:B2")
    sheet["C1"] = "统一身份认证登录平台上线"
    sheet["D1"] = "完成全量账号权限验证并上线"
    sheet["E1"] = 46150
    sheet["F1"] = "张三、李四"

    sheet["C2"] = "统一身份认证回归测试"
    sheet["D2"] = "测试完成"
    sheet["E2"] = 46152
    sheet["F2"] = "张三"

    sheet["B3"] = "合同管理模块迭代"
    sheet.merge_cells("B3:B4")
    sheet["C3"] = "合规性手续文件归档优化"
    sheet["D3"] = "功能上线"
    sheet["E3"] = 46172
    sheet["F3"] = "张三、王五"

    sheet["C4"] = "付款管理新增收票明细功能"
    sheet["D4"] = "功能上线"
    sheet["E4"] = 46174
    sheet["F4"] = "王五"

    sheet["B5"] = "噪声行"
    sheet["C5"] = "无负责人"
    sheet["D5"] = "忽略"
    sheet["E5"] = 46180
    workbook.save(path)


class QuarterlyGoalPlanScriptTest(unittest.TestCase):
    def test_preview_detects_columns_and_groups(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            plan_path = Path(temp_dir) / "2026年2季度计划.xlsx"
            build_department_plan(plan_path)

            preview = module.extract_relevant_groups(
                plan_path=plan_path,
                person_name="张三",
                department="数字技术部",
                year=2026,
                quarter=2,
            )

            self.assertEqual(preview["meta"]["detected_columns"]["date"], "E")
            self.assertEqual(preview["meta"]["detected_columns"]["assignee"], "F")
            self.assertEqual(len(preview["groups"]), 2)
            self.assertEqual(
                [group["annual_title"] for group in preview["groups"]],
                [
                    "统一身份认证：实现多平台统一登录",
                    "合同管理：优化合同管理功能",
                ],
            )
            self.assertEqual(preview["groups"][0]["challenge"], "4月30日")
            self.assertEqual(preview["groups"][0]["standard"], "5月10日")
            self.assertEqual(preview["groups"][0]["minimum"], "5月20日")
            self.assertEqual(len(preview["skipped_rows"]), 0)

    def test_build_generates_workbook_without_empty_goal_blocks(self) -> None:
        preview = {
            "meta": {
                "name": "张三",
                "department": "数字技术部",
                "year": 2026,
                "quarter": 2,
            },
            "groups": [
                {
                    "annual_title": "统一身份认证：实现多平台统一登录",
                    "target": "实现多平台统一登录",
                    "definition": "上线时间",
                    "weight": "50%",
                    "challenge": "4月28日",
                    "standard": "5月8日",
                    "minimum": "5月18日",
                    "tasks": [
                        {"task": "统一身份认证登录平台上线", "result": "功能上线", "due_date": "5月8日"},
                        {"task": "统一身份认证回归测试", "result": "测试完成", "due_date": "5月10日"},
                    ],
                },
                {
                    "annual_title": "空目标",
                    "target": "空目标",
                    "definition": "完成时间",
                    "weight": "50%",
                    "challenge": "5月20日",
                    "standard": "5月30日",
                    "minimum": "6月9日",
                    "tasks": [],
                },
            ],
            "warnings": [],
            "skipped_rows": [],
        }

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "张三-2季度目标计划表.xlsx"
            module.build_from_preview(preview, output_path, module.DEFAULT_TEMPLATE)

            workbook = load_workbook(output_path)
            sheet = workbook[workbook.sheetnames[0]]

            self.assertEqual(sheet.cell(2, 2).value, "润世华集团  2026年  第2季度目标计划表")
            self.assertIn("姓名：张三", sheet.cell(3, 2).value)
            self.assertEqual(sheet.cell(6, 3).value, "统一身份认证：实现多平台统一登录")
            self.assertEqual(sheet.cell(12, 2).value, "      上级签字/日期：                                                    本人签字/日期：")
            self.assertIsNone(sheet.cell(12, 3).value)
            self.assertEqual(sheet.max_row, 12)

    def test_preview_command_round_trip(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            plan_path = Path(temp_dir) / "2026年2季度计划.xlsx"
            preview_path = Path(temp_dir) / "preview.json"
            build_department_plan(plan_path)

            preview = module.extract_relevant_groups(
                plan_path=plan_path,
                person_name="张三",
                department="数字技术部",
                year=2026,
                quarter=2,
            )
            module.save_json(preview, preview_path)
            loaded = module.load_json(preview_path)
            self.assertEqual(loaded["meta"]["name"], "张三")
            self.assertEqual(len(loaded["groups"][0]["tasks"]), 2)


if __name__ == "__main__":
    unittest.main()
