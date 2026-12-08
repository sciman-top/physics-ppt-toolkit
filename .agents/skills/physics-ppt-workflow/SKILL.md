---
name: physics-ppt-workflow
description: End-to-end orchestration workflow for junior-high physics PowerPoint courseware (new decks from template, legacy deck normalization, deterministic pptkit lint/plan/apply, PowerPoint rendering, visual QA, and rollback). Use when asked to standardize, audit, edit, or deliver a physics PPTX lesson safely.
---

# Physics PPT Courseware End-to-End Workflow

Follow this strict operating contract whenever working on junior-high physics PPTX courseware in this repository.

## 1. Choose the Right Path by Task

- **Creating a new lesson**: Start from the spec-derived template `templates/physics-16x9.potx` (regenerated via `pptkit export-template`).
- **Auditing an existing PPTX (read-only, zero COM)**:
  - Run `一键五态合规体检.cmd "<deck.pptx>"` or:
    `dotnet run --project src/PptKit.Cli -c Release -- lint --input "<deck.pptx>" --strict --json "<report.json>"`
  - For style-only regression or teacher handoff, add `--profile style-only`, `--baseline "<bl.json>"`, `--roles "<deck.roles.json>"`, and `--teacher-checklist "<checklist.md>"`.
- **Applying deterministic OpenXML fixes + Default-Deny PackageWriteGuard**:
  1. Export/review slide roles if needed: `pptkit export-roles --input "<src.pptx>" --json "<deck.roles.json>"`
  2. Generate explicit plan first: `pptkit plan --input "<src.pptx>" --json "<plan.json>"`
  3. Apply to a **new copy** with independent reopen verification & Default-Deny `PackageWriteGuard`:
     `pptkit apply --input "<src.pptx>" --output "<dst.pptx>" --json "<apply-report.json>"`
  4. Brand visual refresh (pure OpenXML, zero COM):
     `pptkit brand-refresh --input "<src.pptx>" --output "<brand.pptx>" --json "<brand-report.json>"`
  5. Run the closed-loop Tier 2 layout-guarded apply (automatic read-only PowerPoint host measurement → ≤2 bounded shrink rounds >= 24 pt → exact single-shape rollback for persistent overflows):
     `pwsh -NoProfile -File tools/Invoke-PptKitLayoutGuardedApply.ps1 -InputPath "<src.pptx>" -OutputPath "<dst.pptx>" -ReceiptJson "<layout-guard-receipt.json>"`
  6. Never modify `<src.pptx>` in place.
- **Full delivery chain (`-FullChain`, always `PptKit.OpenXml` write-back — review switches never downgrade to legacy COM)**:
  - Run `tools/Invoke-PhysicsPptWorkflow.ps1 -InputPath "<src.pptx>" -Mode NormalizeAndPdf -FullChain -DisableAdvanceOnClick` (stages 1–3 all run zero-COM via `PptKit.OpenXml`; PowerPoint is used read-only for PDF/PNG export and layout measurement; Error-level `pptKitFinalLint` violations block delivery; pass `-LegacyComEngine` only for emergency rollback).

## 2. Mandatory Verification & Visual QA Closure

- **Never equate `Violated=0` with full acceptance**:
  - Always inspect `Indeterminate` counts (grouped shapes, `SYMBOL.GB3102.QUANTITY_ITALIC`, `CONTENT.TEACHING_JUDGMENT.MANUAL`).
- **XML invariants do not prove layout rendering**:
  - Any font, font-size, bold, or highlight-box change can alter text wrapping or overflow in PowerPoint even when `a:xfrm` is untouched.
  - Before final classroom delivery, export PDF/PNG via PowerPoint (only when no user presentation is open), run `odiff` pixel comparison, and invoke the read-only `physics-ppt-visual-review` skill on changed slides.

## 3. Hard Red Lines (Anti-Patterns)

1. **Never overwrite original PPTX files**; always write to a new copy/versioned delivery directory.
2. **Never use deprecated `tools/Set-PptxTextBold.ps1`** for production deliveries (it bypasses footer/special-slide/table/group exemptions); use `pptkit apply --rules TEXT.BOLD.VISIBILITY`.
3. **Never bypass `FORMULA.CARRIER.NO_ACTIVE_OLE` failures** silently; active MathType/OLE equations must go through explicit reviewed migration.
4. **Never auto-rewrite teaching content, move/resize shapes, or drop animations** without explicit authorization.
5. **Never edit `docs/规范规则覆盖索引.md` manually**; update `config/*.json` and run `pptkit export-rules-doc`.
6. **Never add new features to frozen `vba/` or Windows PowerShell 5.1 paths**; put new deterministic rules in `src/PptKit.Core` with xUnit negative tests.
