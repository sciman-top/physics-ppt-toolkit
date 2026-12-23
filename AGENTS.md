# AGENTS.md - physics-ppt-toolkit
**项目契约**: 2.0
**全局规则复核**: 9.95
**最后更新**: 2026-12-23

## 1. 产品边界与入口
- `docs/产品需求与工程路线图.md` 是产品边界与默认主线的 source of truth；`config/physics-ppt-style.config.json`、`config/formula-lesson-whitelist.json`、`config/physics-symbols.json` 与 `config/physics-ppt-rules.json` 是统一机读规范真源（`docs/规范规则覆盖索引.md` 由 `pptkit export-rules-doc` 自动派生）；配置与规则注册表的一致性由最低门禁自动校验。
- 主 entrypoint 是 `tools/Invoke-PhysicsPptWorkflow.ps1`（唯一写回引擎为 `PptKit.OpenXml` 纯 OpenXML 三阶段写回，PowerPoint 严格仅作只读导出 PDF/PNG 与宿主布局度量）；新统一类型化 OpenXML 核心入口为 `src/PptKit.Cli`（`pptkit lint / plan / apply / brand-refresh / remediate-overflow / export-roles / dump-styles / export-rules-doc / export-template`）；快速入口包括根目录全链一键 `.cmd`。
- 本仓只对既有初中物理 PPT 做低风险样式规范化、公式审查和导出，不自动改写教学内容或重排课件。

## A. 仓库真值与领域不变量
- 默认不覆盖输入 PPTX；所有写回必须产生新文件/目录，并保留原始备份和可复核报告。
- “全链一键”唯一契约为 `-FullChain`：规范化 → 品牌刷新 → 强调框统一 → 从最终强调框副本导出 PDF；每个输入都必须有两个阶段副本、最终 PPTX/PDF 哈希和匹配页数，否则全链失败。全链与规范化必须关闭全部页面的“单击鼠标时”换片方式（AdvanceOnClick=0），防误触切换为教学课件核心不变量；全链终态经 `PptKit` 五态审计（Error 级规则违规或审计失败直接阻断交付，Warning/Indeterminate 转人工复核）。公式 OMML 写回仍需另行显式启用；现有页面图、规则审计和 AI 包只覆盖规范化副本，不能替代最终副本视觉验收。
- 规范化主线禁止修改文本内容、对象位置/尺寸、动画顺序和图片裁剪（品牌刷新、视觉修复等显式注册工具按各自定版设计例外）；分组对象默认跳过，公式转换仅允许白名单精确匹配。
- COM 调用必须重试并在边界释放对象；异常不得冒泡为无说明 UI/脚本崩溃。
- 视觉审查可作为交付门禁，但 AI/OCR 结果不能直接写回 PPTX；必须先形成受验证的结构化结果，再走同一副本与视觉复核链。
- `tools/*.ps1`、`examples/*.ps1` 保持 UTF-8 with BOM 以兼容 Windows PowerShell 5.1；Excel CSV 必须写 UTF-8 BOM。

## B. 执行边界
- `config/` 管样式、符号与规则注册表（纸面 JSON Schema 已裁撤，契约由工具运行时校验与 `examples/fixtures` 定义）；`src/PptKit.*` 管统一的 `.NET 10 + DocumentFormat.OpenXml` 规则检查与计划改写核心；`tools/` 管 PowerShell/Python/.NET 自动化；历史 `vba/` 与旧 COM 写回脚本（`Normalize-PhysicsPpt.ps1`、`Apply-PptxBrandVisualRefresh.ps1`、`Apply-PptxHighlightBoxStyle.ps1`、`Set-PptxTextBold.ps1`）已于 2026-12-08 彻底物理清场退役（git 历史可取回）。
- 新工具必须纳入 `tools/Test-ToolkitFiles.ps1`；`reports/` 是可再生成产物，默认不新增跟踪文件。
- 收口时只把下次会用到的已验证经验写回 `docs/工程经验教训与反模式库.md`，或并入受影响的 `.agents/skills/physics-ppt-*` 与 `tools/Test-ToolkitFiles.ps1` 回归；只出现一次的结论不记。
- 显式 `-OutputRoot` 由 `Test-WorkflowOutputRootForbidden` 预检守卫：不得落在代码根（默认项目根上级，可用 `PHYSICS_PPT_CODE_ROOT` 覆盖）或项目根内，唯一例外是 `reports\_archive\<批次>`；批量验收统一写这里。门禁按真实代码根路径做行为探针，覆盖此约束。
- 交付布局（2026-10-29 定版）：`01_交付物/` 顶层只放与源件同名的最终 PPTX/PDF（唯一对外交付）；规范化/品牌/强调框阶段副本及阶段 PDF 存 `02_阶段副本/`；全链与公式批次交付共用此布局，`summary.md` 在版本目录根级。
- OCR、AI 清晰化、媒体重编码及其 vendor/npm 依赖已于 2026-10-10 归档（git 历史可整链取回）；联网视觉 API 仍默认关闭，只有当前任务明确需要并有样本收益证据时才按归档批次恢复。
- `PPTX/` 是真实样本资产；新增、替换或删除大样本必须说明用途，普通代码回滚不得触碰无关样本变更。

## C. 最低门禁
- minimum gate：`pwsh -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File tools/Test-ToolkitFiles.ps1`；无 `pwsh` 时才使用 Windows PowerShell 5.1 兼容回退。
- 依赖/工具链变更追加 `tools/Assert-Toolchain.ps1 -Deep`；只有需要证明 PowerPoint 可启动时才加 `-LaunchPowerPoint`。
- OfficeMath/OMML 变更必须构建并运行 `tools/FormulaOfficeMathValidator`；输出 PPTX 变更至少用一个真实样本生成 `summary.md` 与 `review-manifest.json`。
- High DPI、PowerPoint 实际导出和视觉质量属于人工/真实宿主验收，静态测试不能替代。

## D. 回滚与收口
- Git baseline=`main`，upstream=`origin/main`；只回滚本次切片，保留用户现有 PPTX、reports 和并发改动。
- 公式、媒体或视觉修复必须逐批输出副本；失败时删除本批输出并从原始 PPTX 重跑，不原地修补源文件。
- 证明受影响门禁后立即停止，不为单一样本做全局重排、删页、移动对象或内容重写。
