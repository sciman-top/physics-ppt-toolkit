# 公式 GoldSet 编制 SOP（MathType/OLE 迁移批次）

版本：v1.0
更新时间：2026-09-14
上游文档：[`公式处理说明.md`](公式处理说明.md)（原上游《公式OLE转换执行计划》已于 2026-10-10 归档，git 历史可取回）

## 1. 目的与边界

GoldSet 是 OLE→原生公式迁移的**人工审定 canonical 源**：每一行把一个（或一组）`Equation.DSMT4` OLE 对象绑定到白名单公式名、证据图和目标样式。`Export-FormulaOleMapping.ps1` 只接受 `ReviewStatus=Approved` 的行，且 `SourceFormulaText` 必须精确命中当前 config 白名单。

- AI 视觉只能产出 `Draft` 草稿；草稿与定稿必须分离（不得由同一会话自我验收）。
- 全程不写 PPTX；写回只发生在后续 `Apply-FormulaOmmlForOle.ps1` 的独立副本步骤。

## 2. 文件与列契约

CSV 文件（UTF-8 BOM），列与 `Export-FormulaOleMapping.ps1` 校验一致：

| 列 | 必填 | 说明 |
|---|---|---|
| ReviewStatus | 是 | `Draft` 或 `Approved`；只有 `Approved` 进入映射 |
| Slide | 是 | 1 起始的页码（演示顺序） |
| ShapeIds | 是 | 该页内公式载体形状 id，分号分隔（多 OLE 合并一条公式时用；动画绑定组合并会被 `OleTimingDangling` 拒绝）。可寻址载体：`MathTypeOle`（Equation OLE 块）、`FormulaImage`（启发式公式图）、`Picture`（顶层图片，无内容断言——"这是公式 X"的判定完全来自本表转录+白名单命中+独立定稿，映射对其不做 embedding 指纹校验） |
| WhitelistName | 是 | 必须是 config `formulaWhitelist` 中已存在的 `name` |
| SourceFormulaText | 是 | 从裁剪图转录的线性文本；`Test-FormulaWhitelistMatch` 必须以该文本命中 `WhitelistName` 对应规则 |
| SizePt | 是 | 8–96 整数；可用裁剪清单的 `SuggestedSizePt` 作起点，由 judge 视觉验收定版。注意 `SuggestedSizePt` 是整块位图内容高度的换算值（不是 OMML 基准字号），且**换算规则按公式结构分两族（2026-11-30 定版）**：① 含分式（`m:f`）的片段排版高度≈基准字号×2.24（PowerPoint `TextRange.BoundHeight` 实测），选值须保证 `字号×2.24 ≤ 原 OLE 包围盒高`，否则批次 size-fit 步骤会按实测再收缩；② **无分式的行内片段**（如 `W=Pt`、`UI`、`P=UI`）字形高≈基准字号×0.66，选值≈`SuggestedSizePt/0.66`（再受 `包围盒高/1.2` 约束）——**不得对行内公式套用 2.24 比例**（18.2 v8 曾把 6 处行内公式按分式比例定稿，字号只剩作者视觉的一半：s4/s12 `W=Pt` 19pt、s15 `UI`/`P=UI` 18pt、s9 23pt、s37 实际电功率链 22pt）。批次新增 `mapping-size-gate` 步按此规则拦截违规行（证据 `formula-ole-size-gate-report.csv`），`formula-omml-inline-size-calibration.csv` 记录 apply 后的行内校准 |
| MainColorHex | 是 | 6 位十六进制，无 # |
| SubColorHex | 否 | 中文下标色；空则同主色 |
| Note | 否 | 复核提示（如"黄框主式"） |
| EvidencePath | 是 | 证据图路径，分号分隔；至少包含裁剪图 + 整页图，文件必须存在 |

## 3. 编制流程

1. **盘点**：`Export-FormulaCarrierInventory.ps1 -InputPath <链头PPTX> -OutputDir <版本目录>/00_检查报告/inventory`，得到 `formula-carrier-inventory.json`。
2. **渲染**：`Export-PptxVisualAudit.ps1 -InputPath <链头PPTX> -OutputDir <版本目录>/00_检查报告/before-audit`，得到 `pages/slide-NNN.png`。
3. **裁剪**：`Export-FormulaOleCrops.ps1 -CarrierInventoryJson <inventory.json> -PagesDir <before-audit/pages> -OutputDir <版本目录>/00_检查报告/crops`，得到 `ole-crops/*.png` 与 `ole-crops.csv`（含 `SuggestedSizePt` 建议列）。
4. **AI 草拟（Draft）**：执行 agent 逐张读取裁剪图，填 `WhitelistName/SourceFormulaText/颜色/Note`，`SizePt` 取 `SuggestedSizePt`，`ReviewStatus=Draft`。
5. **独立定稿（Approved）**：**另一个** agent 或人工对照裁剪图与整页图逐条核验转录与公式名，确认无误后改 `ReviewStatus=Approved`。同一会话不得自我验收。
6. **白名单不命中时**：不批准。走 `Export-FormulaWhitelistSuggestions.ps1` 证据整理 → 人工确认后在 config `formulaWhitelist` 晋升（含 `targetUnicodeMath` canonical，书写遵守《公式处理说明》§4.1）→ 重跑本流程。
7. **映射**：`Export-FormulaOleMapping.ps1 -CarrierInventoryJson <inventory.json> -GoldSetCsv <goldset.csv> -OutputDir <版本目录>/00_检查报告`。2026-09-14 起小结页不再例外，不排任何页型。
8. **写回批次内建 size-fit 守卫**（2026-10-21 定版）：`Invoke-FormulaOleBatch.ps1` 在 apply 之后用 PowerPoint 实测每个 `FormulaOmml` 形状的排版文本高度，超出原 OLE 包围盒（+2pt 容差）的按纯函数 `Get-OmmlFormulaFitSizePt` 半磅步进收缩，并等比重写该形状全部 `sz`（下标 0.72 比例与 800 下限保持）；两轮后仍溢出则整批失败。逐形状证据在 `00_检查报告/formula-ole-size-fit-report.csv`。背景：16.3 slide17 的分式堆叠曾超出贴页顶包围盒，分子被页缘裁切。
9. **行内校准与墨迹碰撞守卫**（2026-11-30 定版，18.2 v8 三类缺陷驱动）：批次在 size-fit 前对无分式行先做行内字号校准（`Get-FormulaOmmlInlineCalibrationSizePt`，半磅步进，证据 `formula-omml-inline-size-calibration.csv`）；size-fit 后新增 `collision-guard` 步——OLE 位图墨迹带白边而原生文本填满原框架，作者按位图贴排的邻接形状会被原生墨迹撞上（18.2 v8：s15 等号被分式线划穿、s37 额定电流链压住"解:"），守卫实测每条公式的墨迹矩形（BoundWidth/Height，居中锚定）对照同页兄弟矩形，**我方形状**先水平让位（页缘受限则半磅缩，仍不行整批失败），证据 `formula-omml-collision-report.csv`。全链白名单公式阶段（`Invoke-PhysicsPptWorkflow.ps1`）配套 **shrink-only 墨迹守卫**（作者形状永不移动；证据 `15_公式OMML审查/<stem>/formula-omml-ink-guard.csv`），其契约有三条硬边界（18.2 v9 六跑实战定版）：①**按 (页, cNvPr id) 定位**——作者文本框名全册通用且同页重复（s37 十来个 "Text Box 5"），按名定位会把无辜邻居全测一遍（apply 报告 Details 带 `shapeId=`）；②**只收 X 轴绑定**的墨迹增宽（s37 R= 芯片类），**Y 轴侵入保持已验收占位不缩**——OMML 行高略大于作者矩形内衬是 v7 起判官通过的外观，为它收缩会把 38pt 均匀公式栈缩成 24/38 相间的明显不均（v9 第五跑实证后回退）；③**无文字作者标注豁免**（红 ✗、下划线、图片是作者故意叠在公式上的教学标记，不是碰撞目标）。

## 4. 拒绝与降级语义（自动，不可绕过）

| 现象 | 结果 |
|---|---|
| ReviewStatus 非 Approved | 行被拒（`ReviewStatus must be Approved`） |
| SourceFormulaText 未命中指定白名单规则 | 行被拒 |
| 页码/形状 id 不在盘点或非 MathTypeOle | 行被拒 |
| 证据文件缺失 | 行被拒 |
| OLE 内容指纹缺少 SourceFormulaText 声明的中文字符 | 行被拒（`OLE content fingerprint mismatch`；映射读取 MathType embedding 的 UTF-16LE 字符做交叉验证，防裁剪图-形状错标——2026-09-17 slide16 sh13/sh16 对调事故后加入）。`FormulaImage`/`Picture` 载体无 embedding 可指纹，不做此校验，错标防线=裁剪图+整页图证据+独立定稿 |
| 多 OLE 合并且次形状有动画绑定 | 写回阶段 `OleTimingDangling` 拒绝，保留 MathType |
| 任何一行被拒 | `Export-FormulaOleMapping.ps1` 整体 Failed（有 error 即 throw） |

## 5. 样例

见 [`examples/fixtures/formula-goldset.sample.csv`](../../examples/fixtures/formula-goldset.sample.csv)。真实批次样例参考 14.1 v38 的 `00_检查报告/formula-ole-goldset-manifest.json` 与 `formula-ole-mapping.csv`。
