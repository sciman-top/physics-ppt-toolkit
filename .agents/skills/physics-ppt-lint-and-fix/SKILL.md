---
name: physics-ppt-lint-and-fix
description: Deterministic OpenXML compliance linter and planned fixer (pptkit) for junior-high physics PPTX decks. Use when checking a PPTX against personal courseware rules, generating a reviewable fix plan, applying safe OpenXML slices, or regenerating the rules index from config truth.
---

# Physics PPT Deterministic Lint & Planned Fix (`pptkit`)

Use `pptkit` (`src/PptKit.Cli`) as the single deterministic entry point for OpenXML compliance checking and planned fixes. Never manually hand-edit raw slide XML or rely on memory to enforce style rules.

## Commands

Build once (or run via `dotnet run --project src/PptKit.Cli -c Release --`):

1. **Read-only compliance audit (five-state + MechanicalGate vs TeacherChecklist)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- lint --input "<deck.pptx>" --strict --json "<report.json>"
   # Style-only dev/regression profile + baseline + standalone teacher checklist:
   dotnet run --project src/PptKit.Cli -c Release -- lint --input "<deck.pptx>" --profile style-only --baseline "<bl.json>" --teacher-checklist "<checklist.md>"
   ```
2. **Export / lock explicit per-slide role overrides (eliminates heuristic mis-classification)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- export-roles --input "<deck.pptx>" --json "<deck.roles.json>"
   ```
3. **Generate explicit modification plan (read-only)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- plan --input "<deck.pptx>" [--roles "<deck.roles.json>"] --json "<plan.json>"
   ```
4. **Apply planned slice to a new copy + Default-Deny PackageWriteGuard + independent reopen verification**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- apply --input "<src.pptx>" --output "<dst.pptx>" [--roles "<deck.roles.json>"] --json "<apply-report.json>"
   ```
   - Never overwrites `<src.pptx>`.
   - Enforces Default-Deny `PackageWriteGuard` (protects masters/layouts/themes/media bytes, grouped-shape geometry, picture crop/rotation, table XML, and unauthorized run colors).
   - Pair with `tools/Measure-PptxHostLayout.ps1 -Mode LayoutMeasure` (read-only PowerPoint host measurer, >= 24 pt shrink floor) and visual review for Tier 2 layout-sensitive edits.
4. **Pure OpenXML brand visual refresh (Cover/End/Resource/LinkHub + Divider 80pt 华文行楷 + Content badge cleanup)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- brand-refresh --input "<src.pptx>" --output "<brand.pptx>" --json "<brand-report.json>"
   ```
5. **Regenerate human-readable rule coverage index or source template from JSON truth**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- export-rules-doc
   dotnet run --project src/PptKit.Cli -c Release -- export-template
   ```

## Interpreting Five-State Results

- `Compliant`: All inspected objects satisfied the rule.
- `Violated`: Concrete rule violation found (`--strict` exits with code `1`).
- `NotApplicable`: No matching objects found on this deck.
- `Indeterminate`: Grouped shapes, unresolved inheritance, or manual-judgment rules (such as `SYMBOL.GB3102.QUANTITY_ITALIC` and `CONTENT.TEACHING_JUDGMENT.MANUAL`). **Never claim full compliance when `Indeterminate` items remain unreviewed.**
- `ApprovedException`: Explicitly exempted by configuration or policy.
