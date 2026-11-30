## 按实际任务选入口

Word 任务先用 `probe_mathtype_word`，PPT 任务先用 `probe_mathtype_powerpoint`，Visio 任务先用 `probe_mathtype_visio`，同一任务复用已通过的探测结果。本地探测优先读取 Windows 为 `Equation.DSMT4` 注册的 MathType 可执行文件。若未就绪，查看返回的实际路径、加载的模板与对应应用的就绪项。

| 任务 | 处理方式 |
|---|---|
| 在 Word 里把某个公式改成可编辑对象 | 先用 `probe_mathtype_word`。已有唯一标记时直接准备清单。普通文本先 `scan_mathtype_candidates` 定位，再 `mark_mathtype_document` 在副本标记目标文字。只处理用户指定的式子及其指定引用。 |
| 核对原有公式、修复移动公式后失效的编号 | 只核验时用 `validate_mathtype_word_document`。刷新域时给 `update_mathtype_word_fields` 明确的副本输出路径，再逐条核对正文显示号与目标书签，尤其是引用位于公式之前的情况。 |
| 将论文中的公式放入组会 PPT | 先核原页的式号、上下标和字体含义，例如区分正序上标与加号。准备内容等价的 TeX 与 Presentation MathML，调用 `probe_mathtype_powerpoint` 后按下方 PPT 流程操作。桥接程序按**整页宽度**居中。必须保持双栏栏内位置的版面，应在编辑前说明这个限制。 |
| 修复 Visio 中已错乱的公式 | 先读 [Visio 定点修复](visio-repair.md)，用本地命令扫描并定位用户指定的对象，再修复、预览和实际审图。保留位置、尺寸、分组与连接关系。 |
| 编排 Word 原生右编号及样式 | 先读 [编号与引用](numbering-and-references.md)，检查模板规则；有歧义时确认章节边界，再准备 `word_options`。 |
| 按原稿编号引用来源 | 论文原式号用于溯源，新增的 Word 动态编号由当前文档决定。优先沿用模板中一致的原生编号规则，歧义时确认；新文档默认 `(1)`、`(2)`。 |

局部公式替换保留周围文字、母版和图表。新撰写或明确要求润色时，再用学术排版指南完善公式引出语、定义和单位。定页模板还要复核编号宏插入的空段、分页和右侧式号位置。

<!-- Complete 1.7.0 SKILL.md sections retained from a2b3e1e; relative links adapted. -->
