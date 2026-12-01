---
name: mathtype-powerpoint
description: PowerPoint PPTX 的 MathType 创建、原位转 PPT 公式或字符文本、形状定位和布局验收。用于 PPT 公式任务。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.8.2
---

# MathType for PowerPoint

沿用 [MathType for Word 上游](https://github.com/felimet/mathtype-for-word)及本插件已验证流程。完整原正文与参考资料保存在同插件 `mathtype-for-office/references/`，按任务读取；不依赖源码仓库或固定安装版本目录。

要求原位转换、保留外框或调整组内公式时，进入[原生公式转换与原位替换](../mathtype-for-office/references/equation-conversion.md)，用幻灯片和形状 ID 路径选择目标。下方创建流程适用于按整页居中的标记框渲染。

## 执行流程

1. 使用 `probe_mathtype_powerpoint`，读取[共同约束](../mathtype-for-office/references/common-workflow.md)和[终端要求](../mathtype-for-office/references/terminal-selection.md)。
2. 按[完整 PowerPoint 工作流与边界](../mathtype-for-office/references/powerpoint-workflow.md)准备独立文本框标记和清单。优先已验证的原生后端；保留完整回退与原生尺寸规则、整页居中约束和用户已有会话保护。
3. 使用 `render_mathtype_powerpoint_presentation`，按[清单结构](../mathtype-for-office/references/workflow-and-schema.md)和[学术公式规则](../mathtype-for-office/references/academic-equation-style.md)校验内容。Word 原生编号引用任务转入 `mathtype-word`。
4. 按[视觉验收](../mathtype-for-office/references/visual-verification.md)读取保存重开后的整页与公式图，核对位置、尺寸、字符和裁切，再记录实际审阅；分别报告机器与视觉结果。

工具参数与兼容回退见[MCP 工具](../mathtype-for-office/references/mcp-tools.md)及[本地命令](../mathtype-for-office/references/local-commands.md)。失败处理见[共同约束](../mathtype-for-office/references/common-workflow.md)，其他资料见[参考索引](../mathtype-for-office/references/reference-index.md)。

`render_mathtype_powerpoint_presentation` 按整页水平居中，沿用标记框的纵向位置。`height_points` 控制 OLE 框高度。原位任务由共用替换入口处理，按原形状外框验收。
