# 1.6.0 直接后端与视觉验收记录

日期：2026-11-30。以下为本机实测；其他软件版本、Office build、32 位环境尚未覆盖。

## 环境与启用条件

| 项目 | 实测值 |
|---|---|
| MathType | 7.8.2.441，桌面版 |
| PowerPoint、Word、Visio | Office/Visio 2024 x64，16.0.20527.20150 |
| MathType API | 注册安装目录下的 `System/64/MT6.dll` |
| DLL SHA-256 | `5d6c11c233349bf9d7b2608de63acaf773af7100cd4eedd5e3523a427a53258a` |

[资格配置](../config/native-backends.json)分别绑定宿主、MathType 版本、Office build、调用进程位数及 DLL 哈希。`auto` 在以上环境采用 `native`，本轮未发生自动回退；显式 `word_bridge` 另行通过验证。未知环境的 `auto` 返回回退原因，`native` 拒绝执行。写入或验证失败不会更换后端继续生成。

## 直接生成与保存重开

| 宿主 | 生成路径 | 样例 | 冷启动重开 | 自动检查 | Codex 审图 |
|---|---|---:|---:|---|---|
| PowerPoint | AddOLEObject → MathType API → Save/Close | 8 | 3 轮 | 通过，无图形警告 | 通过 |
| Visio | InsertObject(noShow) → MathType API → Save/Close | 8 | 3 轮 | 通过，无图形警告 | 通过 |

样例包含单符号、上下标、分式、分式根号、矩阵、粗体重音、多行公式，以及 PPT 显式 36 pt 高度。Visio 使用原生尺寸。每个样例占一页，保存重开后逐页和逐公式检查内容、间距、上下标、重音、裁切及位置。

三轮的全部公式 MTEF 哈希和 PNG 图像哈希保持一致。Visio 的生成前后 MTEF 哈希也一致。没有新可见 MathType 编辑窗口；直接生成不调用 Word、不使用剪贴板，原有 Word 进程基线保持。

最终文件 SHA-256：

- PPTX：`f71527ba16230c5eebc99c9e27fc22757ca0ef06a9c1ee1ee029358c6b9da26b`
- VSDX：`c92101c511ca8500654664dcb6e71bf36352dba4a1c3beb460b769105b4f703d`
- 清单：`23a31bc8a9bdafdd73581032a251c6be664a1daf5569439e363b01452bc032f0`

本机完整证据保存在仓库忽略目录 `mathtype-for-word-workspace/release-powerpoint/` 和 `release-visio/`：`generation.json`、`qualification.json`、三组 `reopen-N/review.json`、整页图、公式图及比较图。每条视觉结论绑定其文档、清单和图像哈希；导出成功本身不会自动写入视觉通过。

## 正式接口、Word 与复制回归

正式 PPT/Visio 渲染接口的 `auto`、显式 `word_bridge` 共 4 组均通过，额外覆盖 RMSE 公式及嵌套分式。生成后保存重开、原生数据检查及全部页面/公式审图均通过，预览无警告。本机证据：`mathtype-for-word-workspace/backends-5/backends.json`。

Word 原有集成回归通过：6 个公式、3 个原生编号、2 个动态引用，精确行距、网格和表格行高修复，以及 8 段分批生成。中断恢复由自动测试覆盖。最终代码又执行一次单批生成和完整预览，自动检查与审图通过。最终 Word SHA-256 为 `8606c0883b990308abcf37fa17260873835aa7290379eba8581be140a4415415`；证据为 `mathtype-for-word-workspace/final-word-render.json` 和 `final-word-review/review.json`。

开发用跨软件复制覆盖 6 个单公式方向及 2 个 Visio 整图方向：

| 复制对象 | 方向 | 实际对象类型 | 保存重开 |
|---|---|---|---|
| 单公式 | Word、PPT、Visio 两两互复制，共 6 组 | Equation.DSMT4 | 图像一致、内容审阅通过 |
| 含公式 Visio 整图 | Visio → Word、PPT，共 2 组 | Visio.Drawing.15 | 图像一致、整图审阅通过 |

复制前后允许报告宿主边框、空白和缩放差异，未以拉伸归一化消除差异。自动对比将差异保留为待审问题；Codex 实际读取对照图后记录结论。整图是嵌入式 Visio 容器，不能计为直接嵌入的 MathType 对象，也未声称单独核验容器内的所有原生公式。证据：`mathtype-for-word-workspace/interop-final/interop.json`。日常生成不执行这些复制测试。

## 回归中修正的问题

- Visio 在 MathType 提交之前给出的 extent 可能仍属于空对象。保存并关闭 MathType 后重新取得标准 COM 接口，再读取原生尺寸，避免分数线被空对象宽度拉长。
- PPT 同时设置原生宽高前须解除比例锁，设置后再锁定；仅在清单明确指定时改变高度。
- 显式 OLE 粘贴的 ShapeRange 在本机出现重复指向同一对象的项目。兼容后端改为枚举新加入的页面对象并按 ID 去重，避免误删及释放所选公式。
- Word→Visio 保存改变了 Equation Native 的 28 字节 OLE 封装保留字段，MTEF 部分完全相同。分别记录完整流哈希和全部 MTEF 字节的哈希；只有封装字段变化不会误判内容损坏。
- PowerPoint Shape.Export 的缩放参数以点为单位，默认对应 96 DPI；Slide.Export 参数为像素。EMF 栅格化改按 `.01 mm` 物理 frame 计算，保留边框和空白。
- Visio 页 EMF 会裁去纸张空白。主要整页验收采用 PDF 页，另保留 drawing views 以检查纸外内容。

内容测试会区分字符相同的分式、上标和下标，并覆盖允许的等价包装。图形测试注入空白、挤左、裁切和位移，确认检查能够发现；文件、清单或图像变化使既有结论失效。原有 Office 超时、文件占用、剪贴板竞争及分批恢复检查保留。

自动测试共 118 项：启用实际 MCP 三宿主探测后，113 通过，5 跳过。跳过项涉及独立安装 PowerShell 的安装器签名/归档测试，本机仅提供 Codex runtime 中的 PowerShell。全部 PowerShell 脚本解析通过。

另通过包内关系表，将公式 ID 与实际保存的 OLE 部件、MTEF 哈希及 TeX 对应；不依赖 TeX 文字相同来猜测对象归属。测试覆盖三种文档、相同 TeX 对应不同数据、重复 AlternateContent 及 ID 冲突。以上最终文件的全部公式均通过此项核验。

## 复现

在独立测试时段运行；冷启动测试要求 PPT 已关闭，不会自动关闭用户窗口。

```powershell
python -m pip install -r requirements-visual.txt
python tests/run_live_visual.py --application powerpoint --work-dir <新的绝对测试目录>
python tests/run_live_visual.py --application visio --work-dir <另一新的绝对测试目录>
python tests/run_live_backends.py --work-dir <新的绝对测试目录>
python tests/run_live_interop.py --word <测试DOCX> --powerpoint <测试PPTX> --visio <测试VSDX> --work-dir <新的绝对测试目录>
pwsh -NoProfile -File tests/run-tests.ps1
```

测试程序只产生机器检查与待审图像；重新认证仍须实际读图、记录通过结论，再更新资格配置。视觉依赖不会由插件静默安装。

## 范围与来源

这些检查验证后台宿主导出，不是屏幕截图。没有用户原始“内容挤左”的故障文件；未宣称 Visio 的原始兼容缺陷已经根治，也未覆盖未来任意双击编辑。

- [WIRIS：Visio 中公式错乱](https://docs.wiris.com/en_US/editing-formatting-equations/equations-are-scrambled-in-microsoft-visio)
- [Microsoft：PPT AddOLEObject](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shapes.addoleobject)
- [Microsoft：Visio InsertObject](https://learn.microsoft.com/en-us/office/vba/api/visio.page.insertobject)
- [Microsoft：Shape.Export 的参数与 DPI](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.export)
