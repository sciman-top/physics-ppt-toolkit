# Physics PPT Toolkit

面向初中物理课件的 PowerPoint 规范化、公式审查与导出工具包。

A Windows toolkit for normalizing, auditing, and exporting junior-high physics PowerPoint lessons.

本项目用于在 Windows + Microsoft PowerPoint 环境下，对既有物理课件进行低风险、可回滚、可验证的批量处理。核心目标是统一样式、保留教学内容、输出可复核结果，而不是静默改写课件内容。

核心原则：**只统一样式，不修改教学内容和对象位置。**

产品边界、默认样式、目标架构、分阶段路线图和 AI 编码任务清单统一维护在 [`docs/产品需求与工程路线图.md`](docs/产品需求与工程路线图.md)。该文档是默认主线的单一事实源；白名单文本公式转 OMML 与自动视觉修复是仅有的显式非默认能力，OCR、媒体优化和 AI 清晰化链已于 2026-10-10 归档（git 历史可取回）。

---

## 个人规范资产分层地图

本项目将教师的初中物理课件个人规范沉淀为 6 类职责正交的长期资产（单源驱动、互不越权）：

| 资产分层 | 仓库落点 | 唯一职责 | 维护原则 |
|---|---|---|---|
| **① 机读规范真源** | `config/physics-ppt-rules.json`<br>`config/physics-ppt-style.config.json`<br>`config/physics-symbols.json` | 唯一定义 18 条规则编号、样式参数、GB/T 3102 符号表与豁免边界 | 改规范只改这里；严禁零消费者假真源 |
| **② 自动派生文档与模板** | `docs/规范规则覆盖索引.md`<br>`templates/physics-16x9.potx` | 供人类查阅的规则参数总表 & 新课件源头母版 | 由 `pptkit export-rules-doc` / `export-template` 自动生成，门禁校验防漂移 |
| **③ 确定性 OpenXML 引擎** | `src/PptKit.Core` / `src/PptKit.Cli` | 五态合规审计（`lint`）、计划生成（`plan`）、受控改写（`apply`）与品牌刷新（`brand-refresh`） | `.NET 10 + OpenXML`，全链三阶段写回已默认零 COM 化 |
| **④ 编排、只读渲染盒与一键入口** | `tools/Invoke-PhysicsPptWorkflow.ps1`<br>`一键*.cmd`（含 `一键五态合规体检.cmd`） | 串联全链 `PptKit` 三阶段写回、PowerPoint 只读导出 PDF/PNG、`odiff` 差分与终态阻断打包 | PowerPoint COM 收敛为只读渲染盒与 `-LegacyComEngine` 应急回退；`vba/` 与 PS 5.1 冻结新增 |
| **⑤ 回归样本与测试门禁** | `src/PptKit.Tests`（xUnit 反例与防漂移套件）<br>`examples/fixtures/`<br>`tools/Test-ToolkitFiles.ps1` | 用真实故障反例证明检查器会拦错、改写具幂等性且不破坏不变量 | 每次修完新故障必须沉淀反例样本与单测 |
| **⑥ AI 技能与经验台账** | `.agents/skills/physics-ppt-*/SKILL.md`<br>`docs/工程经验教训与反模式库.md`<br>`docs/产品需求与工程路线图.md` | 教 AI 走受控入口、解释五态报告、执行视觉 QA 并规避历史反模式 | Skill 引导流程不替代门禁；经验教训持续归档 |

---

## 目录结构

```text
physics-ppt-toolkit/
├─ README.md / AGENTS.md / CLAUDE.md
├─ docs/                                  规范、架构、SOP 与经验反模式库
│  ├─ 产品需求与工程路线图.md            产品边界单一事实源
│  ├─ 规范规则覆盖索引.md                自动派生规则总表（由 pptkit export-rules-doc 生成）
│  ├─ 工程经验教训与反模式库.md          历史踩坑与复发防线台账
│  ├─ 架构审查与规范落实重构.md          统一架构演进记录
│  ├─ 初中物理PPT统一排版规范.md
│  ├─ 使用方法.md
│  ├─ 自动化边界与风险控制.md
│  ├─ 编码与兼容性规范.md
│  ├─ PPT母版制作说明.md
│  ├─ GitHub远端迁移说明.md
│  └─ 公式三篇（处理说明 / GoldSet编制SOP / MTEF公式解析可行性评估）
├─ config/
│  ├─ physics-ppt-style.config.json       样式运行配置（含公式白名单与安全开关）
│  ├─ physics-symbols.json                GB/T 3102 物理量与单位正斜体真源
│  └─ physics-ppt-rules.json              统一可执行规则注册表
├─ src/                                   .NET 10 + OpenXML 统一核心（PptKit.Core / PptKit.Cli / PptKit.Tests）
├─ templates/
│  └─ physics-16x9.potx                   从唯一真源派生的课堂规范源头母版
├─ .agents/skills/                        3 枚标准化 AI 协同 Skill（workflow / lint-and-fix / visual-review）
├─ tools/                                 PowerShell 工具链
│  ├─ Invoke-PhysicsPptWorkflow.ps1       工作流编排入口
│  ├─ Normalize-PhysicsPpt.ps1            核心规范化实现
│  ├─ PhysicsPpt.Common.ps1               COM 边界与公共助手
│  ├─ PhysicsPpt.Geometry.ps1             几何守卫纯 XML 模块（Normalize 点源加载）
│  ├─ PhysicsPpt.ReviewArtifacts.ps1      复核产物与证据度量模块（Workflow 点源加载）
│  ├─ Apply-PptxBrandVisualRefresh.ps1    品牌视觉刷新（链式步骤）
│  ├─ Apply-PptxHighlightBoxStyle.ps1     强调框统一（链式步骤）
│  ├─ Export-Pptx* / Compare-Pptx*        视觉审查、不变量快照与 AI 复核包
│  ├─ *Formula*.ps1                       公式盘点/候选/白名单/OMML 写回管线
│  ├─ FormulaOfficeMathValidator/         .NET Open XML 结构校验器
│  └─ Test-ToolkitFiles.ps1               最低门禁
├─ vba/                                   离线 VBA 备用实现（不读取 JSON）
├─ examples/                              示例命令与测试 fixture
├─ manual/                                宿主 AI 只读视觉复核 skill
├─ assets/                                品牌图资产（brand/ 背景、图标、水印）
├─ PPTX/                                  真实样本资产
└─ 一键*.cmd                              五个一键入口（含零 COM 五态合规体检）
```

---

## 推荐工作流

```text
0. 新建课件：直接基于源头规范母版 `templates/physics-16x9.potx` 创建。
1. 快速零 COM 体检：把单个 `.pptx`/`.potx` 拖到 `一键五态合规体检.cmd` 上查看五态合规结果。
2. 批量规范化旧课件：把 PPTX 文件放进一个文件夹，双击 `一键规范化并导出PDF.cmd` 或拖入该文件。
3. 需要品牌刷新和强调框完整样式链时，双击 `一键全链规范化并导出PDF.cmd`（终态自动跑 PptKit 五态门禁）。
4. 脚本自动检查、处理 PPTX、导出 PDF，并生成简短报告；默认不导出页面图片。
5. 处理完成后直接打开生成的 PPTX 复核。
6. 如报告提示异常页或 Indeterminate 人工复核项，在生成的完整 PPTX 中定位查看并人工修正。
```

---

## 快速开始

默认使用 PowerShell 7（`pwsh`）运行；Windows PowerShell 5.1 仅作为旧环境兼容回退。命令行中运行：

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass

pwsh -NoLogo -NoProfile

cd .\physics-ppt-toolkit

.\tools\Invoke-PhysicsPptWorkflow.ps1 `
  -InputPath "D:\课件\原始PPT" `
  -Recurse `
  -Mode NormalizeAndPdf `
  -SkipPreflightReport `
  -OpenGeneratedPptx
```

默认输出到版次化交付目录 `reports/<课件身份>_v<N>/`：每次运行自动原子认领下一个版次号，目录号最大的即最新交付，旧版目录保留作回滚对照。`reports/` 为版次化交付专用根（只允许 `<课件身份>_v<N>` 目录与 `_archive`，门禁强制检查）；需要自定义输出位置时用 `-OutputRoot` 显式指向 `reports/` 之外的目录。默认规范化时 `01_交付物/` 含规范化副本和 PDF；全链只在其中保留与源件同名的最终 PPTX/PDF，规范化、品牌、规范化缓存及阶段 PDF 进入 `02_阶段副本/`，阶段目录不对外交付。单个交付目录结构如下（节选）：

```text
reports/13.2内能（王耀强）_v12/
├─ 00_检查报告/
├─ 01_交付物/   （与源件同名的最终 PPTX/PDF；默认规范化为规范化副本）
├─ 02_阶段副本/ （仅全链：规范化/品牌阶段副本，不对外交付）
├─ 03_原始备份/
├─ 16_不可变快照/
├─ summary.md
└─ review-manifest.json
```

常用模式：

```powershell
# 只检查，不修改
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode CheckOnly

# 规范化 PPTX 并导出 PDF（默认，不导出页面图片）
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -SkipPreflightReport

# 只输出规范化 PPTX，不导出 PDF/图片
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode SafeNormalize

# 需要详细视觉复核产物时，再额外生成页面图片、总览图和复核索引
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -IncludeReviewArtifacts

# 准备宿主 AI 的只读逐页视觉审查包；不写回 PPTX
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -PrepareAiVisualReview

# 宿主 AI 审查后，验证结果 JSON 并写入 manifest；Blocked 会明确标记为不可交付
.\tools\Import-PptxAiReviewResult.ps1 -ManifestPath "D:\课件\输出\review-manifest.json" -ResultPath "D:\课件\输出\ai-visual-review-result.json"

# 全链一键：规范化 → 品牌刷新 → 强调框统一，并从最后副本导出 PDF
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -SkipPreflightReport -FullChain

# 全链后另行执行已明确授权的白名单公式写回
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -SkipPreflightReport -FullChain -ApplyFormulaOmmlWhitelist

# 单独全链启动器：始终执行全部三个样式阶段，并验证最终 PDF 页数
.\一键全链规范化并导出PDF.cmd "D:\课件\原始PPT"

# -FullChain 只接受 NormalizeAndPdf / ForceRebuild；公式写回需另行请求。
# -IncludeReviewArtifacts / -IncludeVisualAudit 的“规范化”图像和基线判断只代表规范化副本；全链最终 PPTX 的逐页证据另见 17_全链最终审查。
# 全链审计对最终副本新增的裁切、越界、溢出或可读性警告阻断交付；仅视觉差异超阈值时列为待复核。
# 最终人工确认仍打开全链 PPTX/PDF。
# FullChain 与 -PrepareAiVisualReview/-AiVisualReviewResult 组合会被拒绝。

# 受控放映验收：逐页进入 PowerPoint 放映视图，保留首末页 PNG 与播放收据；
# 放映总会全屏接管可见桌面，-FullScreen 仅把该模式记录进播放收据。
pwsh -NoProfile -File tools\Test-PhysicsPptPlayback.ps1 `
  -InputPath .\reports\<课件身份>_v<N>\01_交付物\<课件身份>.pptx `
  -EvidenceDir .\reports\<课件身份>_v<N>\18_受控播放验收

# 深度视觉审查：需要逐页 PNG、自动确认和低风险修复副本时再开启
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf -FullChain -IncludeReviewArtifacts -IncludeVisualAudit -ApplyVisualAuditFixes -ApplyFormulaOmmlWhitelist -FormulaOmmlVisualAudit

# 可选防误触模式：仅在明确需要时关闭鼠标单击换片
# 默认防误触模式：全链及规范化已默认关闭所有页面鼠标单击换片；若需保留原单击换片可传 -KeepAdvanceOnClick
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode NormalizeAndPdf

# 忽略已有输出，重新处理
.\tools\Invoke-PhysicsPptWorkflow.ps1 -InputPath "D:\课件\原始PPT" -Recurse -Mode ForceRebuild
```

依赖按功能启用：默认规范化/检查只需要 PowerPoint；启用 `-ApplyFormulaOmmlWhitelist` 时才强制要求 .NET 验证器。可用 `tools\Assert-Toolchain.ps1 -Deep` 检查推荐组件，使用 `-RequireFormulaValidator` 将其提升为必需门禁。

批量递归输入会自动排除临时 `~$` 文件和工作流输出目录 `reports/`，避免重复处理生成文件。所有 CSV 报告统一写入 UTF-8 BOM，主路径使用 PowerShell 7，仍兼容 Windows PowerShell 5.1 和 Excel。

---

## 配置说明

样式参数集中在 `config/physics-ppt-style.config.json`，PowerShell 脚本启动时自动加载。
修改 JSON 配置即可调整字体、字号、颜色等参数，无需改动脚本代码。

VBA 宏是独立的离线方案，不读取 JSON 配置。如需调整，请手动修改 VBA 模块顶部的常量，并参考注释中的配置字段映射。

---

## 安全说明

- 脚本会默认复制输出新文件，不直接覆盖原文件。
- 脚本默认导出 PDF 作为固定版式复核产物，但不导出页面图片；需要图片复核产物时额外使用 `-IncludeReviewArtifacts`。
- 规范化主线不会修改文本内容（`-BrandRefresh` 等显式非默认美化链按定版设计有例外，如封面弯引号归一、强调框字号）。
- 规范化主线不会移动对象（品牌刷新/视觉修复等显式非默认链按定版设计例外：封面标题、分隔页双居中、越界形状归位等）。
- 脚本不会裁剪图片。
- 脚本不会修改动画顺序。
- PowerPoint COM 默认以隐藏窗口和无提示模式运行，避免批处理期间反复弹出空白 PowerPoint 窗口；需要人工检查时再打开生成的副本。
- 根目录 `.cmd` 入口先探测 `pwsh.exe`，只有找不到 PowerShell 7 时才回退到 `powershell.exe`；并行 worker 也沿用同一解析策略。
- 默认关闭全部页面的“单击鼠标时移至下一页幻灯片”换片方式（防误触规范）；仅使用 `-KeepAdvanceOnClick` 时才保留原课件单击翻页，且不改变其他切换和计时属性。
- 每次规范化都会比较前后页面、文本、对象几何、动画、切换、关系和媒体摘要；除显式启用的 `AdvanceOnClick: true -> false` 外的差异均为阻断项。
- `-PrepareAiVisualReview` 只导出配对页面图与请求包。AI 结果仅能更新报告门禁，不能访问或写回 PPTX。
- 公式转换默认不启用；低风险独立文本公式只做样式归一和候选报告。
- 启用 `-ApplyFormulaOmmlWhitelist` 时，只转换白名单精确匹配公式，并默认要求 Open XML 校验通过；逐页视觉审查和视觉自动确认需额外使用 `-FormulaOmmlVisualAudit`。

---

## 适用场景

- 批量统一标题、正文、重点框样式（表格样式默认保留，仅报告；VBA 备用宏可选统一表格）。
- 批量设置普通页白底、视频页黑底（默认关闭、仅进报告行；按 `docs\自动化边界与风险控制.md` 显式启用后需视觉复核）。
- 批量检查小字号、疑似公式、非规范字体、配置字体回退风险和非 16:9 画布。
- 对既有 PPT 进行低风险视觉规范化。

## 放映与投影边界

工作流会生成可直接用于课堂的规范化 PPTX，并可用 `-OpenGeneratedPptx` 打开生成副本供人工复核。投影仪、扩展屏和 PowerPoint 放映模式属于宿主设备行为，工具不会在后台擅自切换显示器或自动开始放映；连接投影后，在已打开的生成副本中按 `F5`（从头放映）或 `Shift+F5`（从当前页放映）即可。这样既保留静默批处理，也避免把错误副本直接送上投影。

---

## 不适用场景

- 自动重排版面。
- 自动拆页。
- 自动改写教学内容。
- 自动裁剪图片。
- 自动识别图片中的公式。
- 自动修改复杂公式含义。
