# 1.7.0 → 1.8.0 无损迁移对应表

基线：`a2b3e1efe90e926142564039a3b8a1c0c1820da0`。下列原位置均为 `skills/mathtype-for-office/SKILL.md` 的完整二级段落，新位置相对同一 skill。原始文本、原 16 个接口、参考文件前缀及受保护引擎哈希记录在 `fixtures/skill-migration-1.7.0.json`；测试按精确文本及行为分别检查，不依赖 Git 历史读取正文。

| 原位置 | 新位置 | 必要适配及原因 | 验证覆盖 |
|---|---|---|---|
| `按实际任务选入口` | `references/task-routing.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Non-negotiable invariants` | `references/common-workflow.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Terminal selection` | `references/terminal-selection.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Working copies and outputs` | `references/common-workflow.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Word equation creation and replacement` | `references/word-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `PowerPoint equation creation and replacement` | `references/powerpoint-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Visio drawing workflow` | `references/visio-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `MCP tools` | `references/mcp-tools.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Manifest decisions` | `references/common-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Numbering and reference policy` | `references/word-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Local tasks supplied with the skill` | `references/local-commands.md` | 追加 1.8.0 接入说明，保留原 CLI 参数、示例及 1.7.0 历史描述 | 原段落精确包含、引用闭合 |
| `Editing existing documents` | `references/word-workflow.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Advanced ribbon operations` | `references/word-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `PowerPoint boundary` | `references/powerpoint-workflow.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Validation gates` | `references/common-workflow.md` | 整段原样移动 | 原段落精确包含、引用闭合 |
| `Failure handling` | `references/common-workflow.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |
| `Reference routing` | `references/reference-index.md` | 相对引用随正文移入 references，去掉一层 references/ 前缀 | 原段落精确包含、引用闭合 |

原简介、上游链接、作者及许可证保留于总入口；四个入口的描述按宿主区分，版本更新至 1.8.0。总入口通过专项入口和自身内置参考文档保留旧显式调用与独立 `.skill` 包回退。

独立路由评估指出新入口可能使既有能力边界不够明显，因此仅在新入口追加说明：PPT 仍按整页居中，框高度不等于内部字号；跨软件路由不新增任意 Visio OLE 直接转换算法。这两项说明对应原引擎边界，未改变或删减原工作流。

另标记一项既有调用说明冲突：原 PPT/Visio 正文谈及 `backend`，但原 16 个 MCP schema 没有该参数。现仅追加传输层说明，明确 MCP 省略该参数沿用 `auto`，需要强制后端时使用既有 CLI `-Backend`；原文与原 schema 均保留，不改变后端选择逻辑。

既有 10 份参考文档保持原路径和完整原文前缀；宿主正文以追加方式搬入。新增 MCP 调用说明追加在原说明之后，保留 CLI 示例。旧“本地任务不新增 MCP”说明标注为 1.7.0 历史限定，不改变原 CLI 行为。

原 16 个工具的 schema 和 annotations 保持相同；Word 校验工具仅将描述中的 simple 限定改为现有章节能力说明。CLI 仅更新模块说明，执行实现不变；生成、编号、修复、预览、批量与 Office 防护引擎保持原内容，runtime 仅更新版本号。

原测试断言涉及正文位置时改读迁入文件；原 16 工具封闭集合更新为明确 19 工具及原接口兼容性断言。上游评测输入、预期和历史记录保持哈希相同。结构、正文完整性、独立行为评估及实际 Office 验收分别记录于本轮验收报告。

## 1.8.1 授权的窄范围修正

原始上游复核后，用户要求完善三项发现。本补丁仅修正两个函数与三条参考表格行，精确 before/after 和原因保存在 fixtures/preservation-corrections-1.8.1.json。完整性测试先反向还原这五个明确修正，再与原 1.7 正文/引擎哈希比较；没有重置旧快照、删断言或放开整份文件的保护。

新增的输出协作段落完整恢复上游8条适用规则，名称由 mathtype-for-word 适配为 mathtype-for-office，补充已有授权、用户指定文件名、视觉证据与恢复检查点的保护。原共享工作副本两条规则和17个迁入段落继续保留。旧编号说明仅改为现行模板/章节规则；域更新仍是相同两轮刷新、相同保存重开流程，增加真实状态与错误报告。MCP 工具数和输入 schema 不变。
