---
name: physics-ppt-rule-dev
description: Engineering workflow for adding, modifying, or debugging junior-high physics PPTX rules and spec assets in this repository. Use when updating config/*.json, implementing a new PptKit rule, fixing a real-deck regression, or updating templates/skills without breaking invariants.
---

# Physics PPT Rule & Spec Asset Development (`physics-ppt-rule-dev`)

Follow this strict closed-loop protocol whenever adding or changing a courseware specification rule, symbol entry, or `PptKit` behavior. Never patch a single deck by hardcoding lesson literals (such as chapter names or author strings) inside engine code.

## 1. Single Source of Truth First

1. **Classify the rule by Tier & Channel** in `config/physics-ppt-rules.json`:
   - `Tier0`: Prevent at source in `templates/physics-16x9.potx` (`TemplateBuilder.cs`).
   - `Tier1`: Pure deterministic syntax/property check or safe OpenXML auto-fix (no reflow risk).
   - `Tier2`: Layout-sensitive style edit (must pair with read-only host layout measurement `tools/Measure-PptxHostLayout.ps1 -Mode LayoutMeasure`, shrink floor >= `24 pt`).
   - `Tier3`: Pedagogical or ambiguous semantic check → route to `channel: "TeacherChecklist"` (never pollute the mechanical gate with permanent `Indeterminate` noise).
2. **Keep parameters in JSON truth**:
   - Style tokens → `config/physics-ppt-style.config.json`
   - Per-lesson formula whitelist → `config/formula-lesson-whitelist.json` (also hashed in `tools/Invoke-FormulaOleBatch.ps1`'s `$script:SignatureConfigHash`; any new config split must update batch signature hashing)
   - Physics quantities, units, case variants (array of `{bad, expected}` for PowerShell JSON compatibility), and encoding rules → `config/physics-symbols.json`
   - Never hand-edit `docs/规范规则覆盖索引.md`; regenerate it with `pptkit export-rules-doc`.

## 2. Implementation & Default-Deny Guard Discipline

- Implement `IPptRule` in `src/PptKit.Core/Rules/` and register it in `RuleRegistry.cs`.
- Always use `EffectiveStyleResolver` (full 8-level ECMA-376 inheritance + `script="Hans"` + `ColorResolver`) and `SlideRoleClassifier` (respecting explicit `--roles` overrides and layout-declared roles; never blanket-exempt `Video` slides).
- Always parse/save slide XML with `LoadOptions.PreserveWhitespace` and `SaveOptions.DisableFormatting`, and preserve ECMA-376 child element order (including `mc:AlternateContent` wrapped transitions).
- Never bypass `PackageWriteGuard` (masters/layouts/themes/media bytes, grouped shapes, tables, picture crop/rotation, and unauthorized run colors remain immutable by default).

## 3. Mandatory Verification Loop Before Closing

Every rule addition or bug fix must complete all four checks:

1. **Unit & Fault-Injection Tests**: Add positive, negative, exemption, and idempotency tests in `src/PptKit.Tests/` (`dotnet test src/PptKit.Tests -c Release`).
2. **Derived Docs & Template Sync**: Run `pptkit export-rules-doc` (and `pptkit export-template` if Tier 0 changed).
3. **Repository Minimum Gate**: Run `pwsh -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File tools/Test-ToolkitFiles.ps1` (must exit 0).
4. **Full Real-Corpus Safety Net**: When modifying engine/resolver/rule logic, run `pwsh -NoProfile -File tools/Invoke-CorpusRegression.ps1 -Mode ApplyRegression` across all local `PPTX/*.pptx` decks (all must pass `PackageWriteGuard` and 0-change 2nd-pass idempotency), and record any newly discovered OpenXML/COM trap in `docs/工程经验教训与反模式库.md`.
