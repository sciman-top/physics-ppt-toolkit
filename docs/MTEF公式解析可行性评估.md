# MathType OLE（MTEF 二进制）解析可行性评估

评估日期：2026-12-07。本文为面向后续公式引擎升级的小样本技术立项记录，不改变当前生产主链行为。

## 1. 真实课件样本二进制实测

以 `PPTX/17.1电流与电压、电阻的关系（王耀强）.pptx` 第 22 页激活态 OLE 公式为例，直接解析 PPTX 包内 `ppt/embeddings/oleObject1.bin`（5,632 字节 OLE Compound File Binary）：

- **CFB 流提取**：成功定位 `Equation Native` 迷你流（起始扇区 17，总长 299 字节，位于 4,096 字节 mini-stream 阈值内）。
- **头部结构实证**：`EQNOLEFILEHDR` 头长 `cbHdr = 28` 字节，紧随其后的 MTEF 头为 **`MTEF v5`、`platform = 1`（Windows）、`product = 0`（MathType `7.8` / `DSMT7`）**。
- **结论**：仓内真实课件的 MathType OLE 公式并非不可解析的黑盒图片，而是结构完整的 `MTEF v5` 二进制语法树流，具备脱离人工裁剪与穷举正则表达式、实现确定性结构抽取的客观条件。

## 2. 开源解析器核验

| 项目 | 许可证 | 支持版本 | 输出格式 | 适用评估 |
|---|---|---|---|---|
| `DevExzh/mathema`（Rust） | Apache-2.0 | 读取 MTEF v2–v5（含 28B OLE 头）；写出 MTEF v3/v5 | LaTeX / Presentation MathML / OMML / UnicodeMath | 协议兼容商业/教学使用且直接覆盖本项目实测的 `MTEF v5`，可作为独立 CLI/FFI Adapter 候选 |

> 注：当前本机未安装 Rust 工具链（`cargo` 缺失），且 `mathema` 尚未在本仓真实多样本集（分式、矩阵、中文下标、变色 run）上完成端到端渲染等价性评测。

## 3. 工程化接入边界与剩余验证项

1. **二进制解析 ≠ 语义与视觉等价**：解析 MTEF 仅解决“读出结构”，转换后仍须接入 `config/physics-symbols.json`（区分物理量斜体与单位正体、如 `m` 质量 vs 米），并满足字号、基线、颜色（双色高亮/下标变色）、全 run 加粗及 `FormulaOfficeMathValidator` 结构校验。
2. **供应链与回滚原则**：按项目契约，引入任何外部解析器二进制或依赖前，须单独完成许可证复核、跨样本裁剪图与渲染图比对（覆盖尺寸、基线、颜色、下标与矩阵），且必须保留 `mc:AlternateContent/mc:Fallback` 回退路径与可一键回滚开关。
