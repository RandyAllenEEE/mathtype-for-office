# 三种 Office 文档的公式扫描、导出和替换

## 先定位，再确认

1. 用 `scan_mathtype_equations(input_path)` 读 DOCX、PPTX 或 VSDX。扫描直接读文档包。返回文档 `source_sha256`、对象 `id`、`native_sha256` 或 `text_sha256`。按位置和版式区分重复公式。
2. 导出或预检已有 MathType 时，用 `export_mathtype_equations`，传绝对 `input_path`、`source_sha256`、`targets` 和目标格式。每个目标复制 `id` 和 `native_sha256`。选择 `mathml`、`omml` 或 `formatted_text`。翻译直接使用对象中的 MTEF，`items[].suitable` 表示该目标格式是否适用。
3. 格式替换前向用户确认目标格式和对象范围。可以选行内、可表达为字符的公式，或指定对象。Word 同时列出涉及的式号、书签和引用。PPT 或 Visio 对位置、框尺寸要求严格时，用 `replace_mathtype_equations` 的 `dry_run: true` 预检写回和保存重开，再确认范围。
4. 用 `replace_mathtype_equations` 提交已确认的目标，传独立 `output_path` 和目标格式。LaTeX 目标记录复制 `id` 和 `text_sha256`。只有空 `{{MATH:id}}` 标记还需要在目标记录传 `tex`。工具校验源哈希和对象哈希，完全通过后才发布副本。输入变化时重新扫描。

德尔塔、字母和数值可作为普通字符保存，并有显式正斜体、粗体、上下标属性。分式、矩阵和共用底符的上下标等结构，在 `formatted_text` 预检中列为不适用。遇到超框或其他不能保留的布局，先报告具体对象，由用户选择留在原格式或调整范围。

Word 正文要求维持正常行高时，按[保留行高的行内公式文本化流程](word-workflow.md#line-height-preserving-inline-text)判断候选、写入字符格式并验收实际行高。

## 宿主写回

| 宿主 | 目标格式 | 定位与验收 |
|---|---|---|
| Word | LaTeX → `mathtype`，MathType → `omml`／`formatted_text` | 定位文档部件和段落内的对象或字串。迁移选中编号公式的 Word 序列、书签及引用，检查保存重开并刷新的显示值。部分替换保留共用计数器。 |
| PowerPoint | LaTeX → `mathtype`，MathType → `omml`／`formatted_text` | 定位幻灯片 ID 和组内形状 ID 路径。LaTeX 转换保留原 ID 的透明外框，OLE 按原生比例放在框内，公式动画随 OLE 迁移。检查旋转、顺序和动画目标。 |
| Visio | LaTeX → `mathtype`，MathType → `formatted_text` | 定位页面 ID 和组内形状路径。保护外框、旋转、ShapeID、连接关系和保留的 ShapeSheet 公式。原位写回支持可安全改变类型的叶形状。 |

PPT 和 Visio 的 LaTeX 输入使用仅有一个公式或标记的独立形状。Windows 上的 MathType SDK 用于原生数据翻译。OMML 输出还需本机 Office 的转换样式表。

确认返回的 `native_reopen` 后，用 `preview_mathtype_office_document` 打开最终页面和相关公式区域，核对字符样式、位置、字号和裁切。写回结果的 `visual_review: pending` 表示尚待实际审图。验证证据随具体输出报告。
