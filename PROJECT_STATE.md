# PROJECT_STATE — 饮食健身每日结算 Skill (skill-meal-guide)

> 最后更新：2026-12-14 | 当前状态：活跃 | 最近执行 Agent：WorkBuddy / Antigravity

## 1. 路径与仓库
- **Git 仓库根目录（代码与规则正本）**：`E:\workbuddy-Video pictures\meal-guide-skill`
- **个人饮食工作簿存放区（隐私数据，禁入 Git）**：`E:\antigravity\饮食健身计划重构\out\My-meal-guide.v2.xlsx`
- **GitHub 仓库**：`https://github.com/xjl261124-lgtm/skill-meal-guide`
- **自测与校验命令**：
  - `python "E:\workbuddy-Video pictures\meal-guide-skill\scripts\selftest.py"`
  - `python "E:\workbuddy-Video pictures\meal-guide-skill\scripts\format_check.py" --workbook "E:\antigravity\饮食健身计划重构\out\My-meal-guide.v2.xlsx"`

## 2. 目标与不可违背的铁律
- **核心定位**：科学减脂与运动营养每日结算 Skill（v2 规范），精确处理食品库宏量计算、运动热量分档吃回、7 日滑动均重动态 BMR 及过劳熔断预警。
- **架构与安全红线**：
  - 个人真实体重与饮食记录 `.xlsx` / `.csv` 必须保持在 `.gitignore` 排除状态，绝不提交进公开仓库（仅保留 `examples/workbook-sample.xlsx` 示例表）。
  - 任何公式或渲染逻辑改动后，`scripts/selftest.py` 42 项自测必须 100% 通过。
  - 空食品库条目必须显式抛 `FoodIncomplete` 拦截，严禁静默当 0 或脱离食品库估算。

## 3. 已完成进度与关键决定
- 完成 v2 全部 7 大重构机制（分档运动吃回封顶 `+350 kcal`、跑步日扣除重叠步数防断崖、7 日均重算 BMR、过劳红黄灯熔断、空值拦截、固定 8 行含合计表渲染、工作簿「训练计划」表规范）。
- 自测 `42/42 PASS`，格式检查全绿；另在 `E:\antigravity\饮食健身计划重构\out\` 产出了跨平台适配提示词。

## 4. 已知问题与外部阻塞
- 暂无。

## 5. 下一步任务单
- [ ] 日常结算中若扩充食品库校验或新运动折算系数，同步补充 `selftest.py` 用例并推送到 GitHub。
