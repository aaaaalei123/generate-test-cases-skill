# Excel 项目模板

按项目切换导出规则。每个 JSON 文件是一套表头 + 字段填充规则。

## 目录

| 模板 ID | 文件 | 说明 |
|---------|------|------|
| `one-crc` | `one-crc.json` | One CRC 项目功能用例（15 列，表头在第 1 行） |
| `one-crc-scenario` | `one-crc-scenario.json` + `one-crc-scenario.xlsx` | One CRC 场景用例测试汇总表（9 列：测试编号→…→注意事项→sow功能序号；无场景归属；优先级不加底色；第 1 行合并大标题，表头在第 2 行） |
| `_default` | `_default.json` | 通用默认；新项目可复制改造 |

## 如何切换

1. 在 `.memory/project-context.json` 设置：
   ```json
   "excel_template": "one-crc"
   ```
2. 或对 AI 说：`切换 Excel 模板为 one-crc` / `使用默认 Excel 模板`
3. 导出时脚本参数：`--template-id one-crc`

## 新增项目模板

1. 复制 `_default.json` 为 `你的项目id.json`
2. 修改 `id` / `display_name` / `field_rules`（尤其是 `项目` 常量、留空字段、测试集规则）
3. 把 `project-context.json` 的 `excel_template` 改成新 id

## field_rules 常用 mode

| mode | 含义 |
|------|------|
| `seq` | 序号 1,2,3…；可加 `prefix` / `separator` / `digits`（如 `SC-001`） |
| `const` | 固定值 `value` |
| `empty` | 始终留空 |
| `from` | 从 JSON 字段读取（`keys`）；可 `fallback` / `fallback_const` |
| `suite` | `{req_name}/{module}`；可去时间戳/版本号 |
| `module` | 取 `模块` 数组的某一层：`level` = `first` / `last` / 下标 / `all`（`all` 时按 `join` 连接） |
| `steps` | 步骤编号+操作+输入数据 |
| `expected` | 预期结果 |
| `explicit_only` | 仅显式字段，不自动拼装 |
| `comment_auto` | 注释自动拼前置条件/设计方法 |
| `date` | 日期，`format=YYYYMMDD` |

## 表格级可选配置

除 `columns` / `widths` / `field_rules` 外，模板还支持以下顶层键（缺省时保持旧行为）：

| 键 | 说明 |
|----|------|
| `sheet_title` | 工作表名称，默认 `测试用例` |
| `xlsx_template` | 同目录下的 xlsx 样式基底文件名；存在时基于它填充，完整保留原表配色与格式 |
| `header_row` | 表头所在行号，默认 `1`；数据从 `header_row + 1` 开始写 |
| `title_row` | 合并大标题行：`{enabled, row, pattern, fill, font_color, font_size, bold, height}`，`pattern` 支持 `{req_name}` |
| `header_style` | 表头样式：`{fill, font_color, font_size, bold, height, wrap_text}` |
| `freeze_panes` | 冻结位置，默认 `A{数据起始行}` |
| `data_validation` | 列名 → 下拉枚举数组，如 `{"优先级": ["P0","P1"]}` |
| `priority_colors` | 是否按 P0-P3 给优先级单元格上色，默认 `true` |
