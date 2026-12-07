---
name: physics-ppt-lint-and-fix
description: Deterministic OpenXML compliance linter and planned fixer (pptkit) for junior-high physics PPTX decks. Use when checking a PPTX against personal courseware rules, generating a reviewable fix plan, applying safe OpenXML slices, or regenerating the rules index from config truth.
---

# Physics PPT Deterministic Lint & Planned Fix (`pptkit`)

Use `pptkit` (`src/PptKit.Cli`) as the single deterministic entry point for OpenXML compliance checking and planned fixes. Never manually hand-edit raw slide XML or rely on memory to enforce style rules.

## Commands

Build once (or run via `dotnet run --project src/PptKit.Cli -c Release --`):

1. **Read-only compliance audit (five-state report)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- lint --input "<deck.pptx>" --strict --json "<report.json>"
   ```
2. **Generate explicit modification plan (read-only)**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- plan --input "<deck.pptx>" --json "<plan.json>"
   ```
3. **Apply planned slice to a new copy + independent reopen verification**:
   ```powershell
   dotnet run --project src/PptKit.Cli -c Release -- apply --input "<src.pptx>" --output "<dst.pptx>" --json "<apply-report.json>"
   ```
   - Never overwrites `<src.pptx>`.
   - Reopens `<dst.pptx>` from disk to run invariant checks (slide count, geometry `a:xfrm`, text, animation `spid`, relationships) and post-apply `lint`.
   - Always follow with PowerPoint PDF/PNG rendering and visual review for any text/font/bold changes because rendering reflow cannot be proven by XML alone.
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
