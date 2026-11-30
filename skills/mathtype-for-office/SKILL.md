---
name: mathtype-for-office
description: 处理 MathType 任务的兼容总入口；软件尚不明确、涉及多个 Office 软件或用户显式调用旧入口时使用。按附件和任务转入 Word、PowerPoint 或 Visio 专项 skill，并保留独立安装时的完整工作流。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.8.1
---

# MathType for Office

用本机 `mathtype-for-office` MCP 生成桌面 MathType 7 可编辑的公式对象。输出放入本次工作副本。上游与更新依据见 [MathType for Word 仓库](https://github.com/felimet/mathtype-for-word) 和 [上游 Skill](https://github.com/felimet/mathtype-for-word/blob/v1.4.3/skills/mathtype-for-word/SKILL.md)。

## 路由与兼容

从附件扩展名和任务判断宿主，能判断时直接进入专项入口，无需重复询问。软件明确时使用专项 skill；同一任务只加载相关宿主资料。显式 `$mathtype-for-office` 继续完成原有任务。

| 任务 | 专项 skill | 独立安装或专项入口不可用时的完整流程 |
|---|---|---|
| Word DOCX 公式、原生右编号、段落与编号样式、引用、批量恢复 | `mathtype-word` | [Word 工作流](references/word-workflow.md) |
| PowerPoint PPTX 公式创建、定位、尺寸、验收 | `mathtype-powerpoint` | [PowerPoint 工作流](references/powerpoint-workflow.md) |
| Visio VSDX 插入、扫描、指定公式修复、布局保护 | `mathtype-visio` | [Visio 插入](references/visio-workflow.md)与[定点修复](references/visio-repair.md) |
| 跨软件 | 按宿主分别使用上述入口 | 分别执行相应流程；逐个宿主验证、预览和实际审图 |

选定入口后读取[完整任务选择规则](references/task-routing.md)、[共同约束与失败处理](references/common-workflow.md)及[终端要求](references/terminal-selection.md)。任务涉及修复或编号检查时优先使用[19 个 MCP 工具](references/mcp-tools.md)，[本地命令](references/local-commands.md)继续兼容。

按宿主执行保存重开与[视觉验收](references/visual-verification.md)，实际读图后记录哈希绑定的审阅结论。导出成功仍为待审阅。所有既有专题资料可从[参考索引](references/reference-index.md)访问；独立 `.skill` 包内保留上述完整工作流。

跨软件路由组合既有宿主流程，不增加“已有 Visio OLE 直接转换至 Word/PPT”的通用转换能力。先核对权威 TeX/MathML 或其他现有受支持输入；缺少可用输入时说明具体缺项。开发阶段的跨宿主复制测试不能当作日常转换工具或交付路径。

独立 `.skill` 保留完整说明和包内引用，但不包含 Office 执行 runtime；执行仍需已注册的 MathType MCP 或完整插件运行层，按[安装说明](references/installation-matrix.md)核验依赖。
