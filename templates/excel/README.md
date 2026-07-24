# Excel 项目模板

按项目切换导出规则。每个 JSON 文件是一套表头 + 字段填充规则。

## 目录

| 模板 ID | 文件 | 说明 |
|---------|------|------|
| `one-crc` | `one-crc.json` | One CRC 项目（当前福特客服辅助） |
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
| `seq` | 序号 1,2,3… |
| `const` | 固定值 `value` |
| `empty` | 始终留空 |
| `from` | 从 JSON 字段读取（`keys`）；可 `fallback` / `fallback_const` |
| `suite` | `{req_name}/{module}`；可去时间戳/版本号 |
| `steps` | 步骤编号+操作+输入数据 |
| `expected` | 预期结果 |
| `explicit_only` | 仅显式字段，不自动拼装 |
| `comment_auto` | 注释自动拼前置条件/设计方法 |
| `date` | 日期，`format=YYYYMMDD` |
