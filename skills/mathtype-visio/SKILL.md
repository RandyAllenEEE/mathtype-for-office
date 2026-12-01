---
name: mathtype-visio
description: Visio VSDX 的 MathType 插入、组内定位、原位转带格式的图形文本及 OLE 定点修复。用于 Visio 公式和显示缓存任务。
license: MIT
metadata:
  author: Jia-Ming Zhou (Felimet)
  version: 1.8.1
---

# MathType for Visio

沿用 [MathType for Word 上游](https://github.com/felimet/mathtype-for-word)及本插件已验证流程。完整原正文与参考资料保存在同插件 `mathtype-for-office/references/`，按任务读取；不依赖源码仓库或固定安装版本目录。

将已有 MathType 转为图形字符文本，或在指定形状原位替换 LaTeX 时，进入[原生公式转换与原位替换](../mathtype-for-office/references/equation-conversion.md)。使用页 ID 和完整形状路径，核对外框、旋转及连线。显示缓存故障沿用定点修复。

## 执行流程

1. 新建/插入或修复前使用 `probe_mathtype_visio`，读取[共同约束](../mathtype-for-office/references/common-workflow.md)和[终端要求](../mathtype-for-office/references/terminal-selection.md)。仅扫描时直接使用离线 `scan_mathtype_visio_equations(drawing_path)`，不启动 Office 或安装 PowerShell。
2. 插入任务完整执行[Visio 插入工作流](../mathtype-for-office/references/visio-workflow.md)，使用原生生成与现有清单校验；保留位置、尺寸及指定输出。
3. 已有错乱公式完整执行[Visio 定点修复](../mathtype-for-office/references/visio-repair.md)。扫描后只选择用户指定或确认的 `page_id`、完整 `shape_path` 与 `native_sha256`；调用 `repair_mathtype_visio_drawing`，传源哈希、明确 targets 和独立输出路径。一次调用等待现有修复与检查结束。
4. 对象框本身损坏时确认目标尺寸或正常参照；哈希过期、不支持、不可恢复或无法保留布局时按原失败流程处理。完整保留 ShapeID、尺寸、位置、旋转、翻转、几何公式、分组和连接，不扩大修复范围。
5. 依[视觉验收](../mathtype-for-office/references/visual-verification.md)实际查看原显示、新生成参考和保存重开结果，审阅所选公式及页面布局，再记录哈希绑定结果；其他已有异常单列。缺少真实故障文件时不宣称已根治宿主缺陷。

工具参数与兼容回退见[MCP 工具](../mathtype-for-office/references/mcp-tools.md)及[本地命令](../mathtype-for-office/references/local-commands.md)。失败处理见[共同约束](../mathtype-for-office/references/common-workflow.md)，其他资料见[参考索引](../mathtype-for-office/references/reference-index.md)。
