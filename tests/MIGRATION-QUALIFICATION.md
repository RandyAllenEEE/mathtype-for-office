# 1.8.0 迁移验收

基线为 `a2b3e1efe90e926142564039a3b8a1c0c1820da0`，本轮仅做 MCP 接入与 skills 完整迁移。实际环境：MathType 7.8.2.441、Office/Visio 2024 x64，Office build 16.0.20527.20150，PowerShell 7.6.9、Python 3.14。

迁移覆盖见 [对应表](SKILL-MIGRATION.md)；原始正文和接口快照为 [1.7.0 基线](fixtures/skill-migration-1.7.0.json)。本轮保留生成、编号引用、批量、修复、预览、安全与上游评测逻辑。正文完整性、打包结构、独立路由评估、实际宿主行为及视觉审阅分别验收。

## 内容、接口与结构

精确比对确认 17 个完整原段落均有可访问新位置，10 份原参考保留完整原文前缀，12 个受保护引擎文件与基线一致，上游评测输入、预期和历史记录不变。原 16 个工具的 schema/annotations 相同，只有 Word 校验器的旧 simple 描述作必要适配。CLI 执行函数不变。

最终执行 tests/run-tests.ps1：144 项测试，138 通过、6 按环境条件跳过，无失败；PowerShell 全量语法检查通过。跳过项为 1 项需单独启用的 live probe 测试和 5 项依赖非 Store PowerShell 安装档的安装器测试。真实三宿主 probe 已在下列 MCP/Office 回归单独执行。原始日志为 final-unit-tests.log。

真实 stdio initialize/tools/list 发现 1.8.0 与 19 个工具；三个新工具均已实际调用。新增适配层 8 项测试覆盖离线扫描、共享实现、清单转换与清理、严格参数、过期哈希、重复目标、不支持原生数据、现有输出保护及批量互斥；另有真实 stdio 的离线扫描和错误返回测试。Word 检查及 Visio 扫描的 MCP/CLI 结果对同一文件精确相同。

四个 skill 均通过 skill-creator 的 quick_validate（Windows 下使用 python -X utf8）。完整插件与独立 .skill 解压后本地引用闭合，独立包可从总入口到达所有迁入流程。独立评估的七类路由、局部范围及能力边界见 [路由记录](SKILL-ROUTING-REVIEW.md)；它是静态操作推演，不冒充真实附件行为。

## 实际 Office 回归

入口：先执行 create-office-task-fixtures.ps1，再执行 run_live_migration.py --work <绝对测试目录>。测试目录为 mathtype-for-word-workspace/release-1.8，原始 JSON、诊断和图像保留在该忽略目录，不随插件发布。

| 检查 | 实际结果 |
|---|---|
| Word 真实检查点恢复 | 第一批已生成并保存后，在两次受保护会话之间中断；由另一个 MCP 进程从第二批继续，完成三公式和三引用，未重复章节边界。 |
| 原生章节编号与前向引用 | (2.1)、(2.2)、(3.1)；三条引用显示与实际书签相同。继续运行原生 MathType 插入编号得到 (3.2)。 |
| 移动后的域更新 | 检出保存缓存过期，更新后目标及引用显示一致；未扁平化原生域或 OLE。 |
| 起始值、章/节与附录 | (BB.2.V)、(BB.2.VI)、(BB.3.VIII)，跨批次引用一致；窄表格的连续右编号 (1) 正常。 |
| PPT 既有原生路径 | native，无回退；保存重开后 Equation.DSMT4、MathML、居中及机器图像检查通过，未修改原生尺寸生成逻辑。 |
| Visio 三类注入故障 | 无 TeX 注释的空白、挤左和裁切；三个新 MCP 修复均使用 native_mtef_rebuild，无 Word/剪贴板。 |
| Visio 分组与布局 | 仅选择 shape_path [100,101,1]；原生哈希、几何值/公式、旋转分组、其他公式和连接关系保持。 |
| Visio 保存重开 | 每种故障完成三轮冷启动保存重开；与新生成参考的显示比较正常。共享资源隔离、重复/过期/不支持目标由保留测试和适配测试覆盖。 |
| 用户已有会话 | 原可见 Word PID 44064 及原隐藏 MathType PID 22352 均保留；测试完成无新增 Word/PPT/Visio 遗留进程。用户配置哈希仍为 87E459F0A1D67523C73723562A9EF20551DC7FEEF930FB3A2D7CE14F1A310268。 |

首次测试脚本把 batch_size=1 的三公式加三引用漏计成三批；产品实际已完成六批。现已将验收断言修正为六批，并从哈希验证的完成报告继续后续测试，未更改批量引擎或通过删除断言规避失败。

## 实际视觉审阅

Codex 已用 view_image 实际读取 Word 章节/窄表格/附录页面和公式图、PPT 页面及公式图、Visio 原空白/挤左/裁切图、新生成参考、三轮重开后的页面/公式及对照图。所选分式恢复为 (a+b)/(c+d)，无挤左或裁切，分组旋转与连接保持；Word 右编号和前向引用可见且一致。

通过 MCP record_mathtype_visual_review 写入 10 份文件哈希绑定的通过记录：Word 三类、PPT 一类、Visio 发布结果三类及三轮重开结果三类。Visio 发布结果与实际读过的冷启动图片逐字节哈希相同，等价关系另存 visual-review-results.json。机器报告仍保留导出当时 pending 状态；后续审阅记录单独证明实际视觉通过，不把渲染成功改写为自动审阅成功。

## 覆盖边界与发布验证

未收到用户真实故障文件；空白、挤左和裁切为开发注入样本。背景宿主导出不是屏幕截图，不保证任意后续 Visio 编辑均不会触发软件缺陷。其他软件版本、任意 PPT 原字号/原位保留、Visio OLE 通用跨宿主直转均未新增承诺。独立包仍需 MCP/runtime；局部 Word 的 OMath 和既有模板路径限制保持并单列。

设计依据为 [OpenAI skills 文档](https://learn.chatgpt.com/docs/build-skills)及 [MCP 2025-11-25 tools 规范](https://modelcontextprotocol.io/specification/2025-11-25/server/tools)：入口按宿主职责区分、按需加载完整参考、严格输入及只读/写入注解、文本与 structuredContent 保持一致。这些组织要求未用于删减既有正文。

Git 推送、安装提交、启用版本、实际四 skill/19 工具发现及安装目录调用验证作为发布后的单独记录，不用源码目录握手替代运行层激活检查。
