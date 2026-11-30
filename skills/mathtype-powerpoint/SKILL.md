---
name: mathtype-powerpoint
description: PowerPoint PPTX 中可编辑 MathType 原生公式的创建、替换、定位、尺寸保护和视觉验收。用户明确 PPT、PPTX、幻灯片公式时使用。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.8.1
---

# MathType for PowerPoint

沿用 [MathType for Word 上游](https://github.com/felimet/mathtype-for-word)及本插件已验证流程。完整原正文与参考资料保存在同插件 `mathtype-for-office/references/`，按任务读取；不依赖源码仓库或固定安装版本目录。

## 执行流程

1. 使用 `probe_mathtype_powerpoint`，读取[共同约束](../mathtype-for-office/references/common-workflow.md)和[终端要求](../mathtype-for-office/references/terminal-selection.md)。
2. 按[完整 PowerPoint 工作流与边界](../mathtype-for-office/references/powerpoint-workflow.md)准备独立文本框标记和清单。优先已验证的原生后端；保留完整回退与原生尺寸规则、整页居中约束和用户已有会话保护。
3. 使用 `render_mathtype_powerpoint_presentation`，按[清单结构](../mathtype-for-office/references/workflow-and-schema.md)和[学术公式规则](../mathtype-for-office/references/academic-equation-style.md)校验内容。Word 原生编号引用任务转入 `mathtype-word`。
4. 按[视觉验收](../mathtype-for-office/references/visual-verification.md)读取保存重开后的整页与公式图，核对位置、尺寸、字符和裁切，再记录实际审阅；分别报告机器与视觉结果。

工具参数与兼容回退见[MCP 工具](../mathtype-for-office/references/mcp-tools.md)及[本地命令](../mathtype-for-office/references/local-commands.md)。失败处理见[共同约束](../mathtype-for-office/references/common-workflow.md)，其他资料见[参考索引](../mathtype-for-office/references/reference-index.md)。

迁移后的能力边界仍以完整工作流为准：PPT 公式按整页水平居中，沿用标记框的纵向位置；`height_points` 控制 OLE 框高度，不代表公式内部字号。用户要求保持任意原位或原字号时，先核对原位置、框尺寸及字号并说明该限制，不能仅凭自然尺寸或高度参数声称已满足；范围与布局要求无法满足时不直接生成改变位置的结果。
