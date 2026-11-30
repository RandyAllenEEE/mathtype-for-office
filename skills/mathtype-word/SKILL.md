---
name: mathtype-word
description: Word DOCX 中的 MathType 公式创建与局部替换、原生右编号、段落和编号样式、动态引用及批量恢复。用户明确 Word、DOCX 或原生编号引用时使用。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.8.1
---

# MathType for Word

沿用 [MathType for Word 上游](https://github.com/felimet/mathtype-for-word)及本插件已验证流程。完整原正文与参考资料保存在同插件 `mathtype-for-office/references/`，按任务读取；不依赖源码仓库或固定安装版本目录。

## 执行流程

1. 使用 `probe_mathtype_word`，读取[共同约束](../mathtype-for-office/references/common-workflow.md)和[终端要求](../mathtype-for-office/references/terminal-selection.md)，沿用本任务已通过的探测。
2. 按[完整 Word 工作流](../mathtype-for-office/references/word-workflow.md)执行创建、标记、局部替换、编号引用、域更新及批量恢复；[任务选择规则](../mathtype-for-office/references/task-routing.md)保留原任务边界。
3. 编号和样式任务先调用 `inspect_mathtype_word_numbering(document_path)`，按[编号与引用](../mathtype-for-office/references/numbering-and-references.md)解析模板。冲突或分章规则不明确时向用户确认；保留公式内部样式。编号与引用在同一流程验证。
4. 清单和学术排版分别参考[结构与示例](../mathtype-for-office/references/workflow-and-schema.md)和[学术公式规则](../mathtype-for-office/references/academic-equation-style.md)。批量任务仅最终文件完整预览一次；局部任务只修改指定范围。
5. 按[视觉验收](../mathtype-for-office/references/visual-verification.md)实际读取保存重开的页面和公式图，再调用 `record_mathtype_visual_review`。分别报告机器验证、实际审阅、未覆盖项。

工具参数与兼容回退见[MCP 工具](../mathtype-for-office/references/mcp-tools.md)及[本地命令](../mathtype-for-office/references/local-commands.md)。失败处理见[共同约束](../mathtype-for-office/references/common-workflow.md)，其他资料见[参考索引](../mathtype-for-office/references/reference-index.md)。

刷新域后同时读取原生 `validation` 和[域更新诊断](../mathtype-for-office/references/numbering-and-references.md#word-field-update-diagnostics-181)。若返回 `ok: false`、`fields_update.ok: false` 或非零 `fields_update_result`，报告具体范围及原始状态，保存的副本仅供诊断，不宣称更新完成，也不扩大范围去修复无关域。
