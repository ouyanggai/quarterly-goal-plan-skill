---
name: quarterly-goal-plan
description: Generate a quarterly goal plan workbook from a department Excel file with a built-in template. Use when Codex needs to preview, confirm, optimize, or generate a 数字技术部季度目标计划表; when the user provides a 部门计划 Excel and a person name; or when the task requires preserving a fixed goal-plan template format without relying on a personal-plan file.
---

# Quarterly Goal Plan

用内置模板和用户提供的部门计划 Excel，先预览再生成季度目标计划表。不要依赖个人计划文件，不要写入空目标块，不要破坏模板格式。

## Workflow

1. 先向用户确认两项信息：
   - 姓名
   - 部门计划 Excel 文件
2. 如用户未提供部门名称、年份、季度，优先从文件名推断；仍缺失时再询问。
3. 运行预览命令，生成预览 JSON：

```bash
python3 skills/quarterly-goal-plan/scripts/generate_quarterly_goal_plan.py preview \
  --department-plan /abs/path/to/部门计划.xlsx \
  --name 张三 \
  --department 数字技术部 \
  --year 2026 \
  --quarter 2 \
  --output /abs/path/to/preview.json
```

4. 读取预览 JSON，先向用户展示：
   - 识别到的工作表、完成日期列、负责人列
   - 识别出的目标块
   - 每个目标块的子任务、挑战值、达标值、底线值
   - 被跳过的异常行和拆分提示
5. 允许用户调整预览内容。优先直接修改预览 JSON，再进入最终生成。
6. 用户确认后再生成 Excel：

```bash
python3 skills/quarterly-goal-plan/scripts/generate_quarterly_goal_plan.py build \
  --preview /abs/path/to/preview.json \
  --output /abs/path/to/张三-2季度目标计划表.xlsx
```

## Rules

- 模板固定使用 `assets/template.xlsx`
- 日期型目标必须按“达标值当天、前 10 天、后 10 天”推导
- 空目标块一律跳过
- 子任务超过 6 条时拆分成多个目标块
- 如果自动识别不稳，优先让用户在预览阶段修正，而不是直接写表

读取 [references/mapping-rules.md](./references/mapping-rules.md) 了解归组和日期规则。

## Resources

### scripts/

- `generate_quarterly_goal_plan.py`
  - `preview`：识别列、抽取任务、归组、生成预览 JSON
  - `build`：按预览 JSON 严格写入模板

### references/

- `mapping-rules.md`
  - 归组优先级
  - 日期推导
  - 模板写入约束

### assets/

- `template.xlsx`
  - 固定模板
  - 只能复用格式，不能改结构
