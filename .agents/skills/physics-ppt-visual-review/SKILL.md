---
name: physics-ppt-visual-review
description: Read-only visual regression review for original and processed junior-high physics PPT page images. Use when before/after PNG pages (and optional odiff maps) are generated and need a Passed, Review, or Blocked visual gate without modifying the PPTX.
---

# Physics PPT Visual Review (Read-Only Gate)

Review rendered evidence only. Never edit a PPTX, invoke a normalization/fix script, or reinterpret teaching content.

> Canonical schema reference: `manual/physics-ppt-visual-review/references/review-result.schema.json`. Keep this skill synchronized with `manual/physics-ppt-visual-review/SKILL.md`.

## Inputs

- Prefer `ai-visual-review-request.json` when present (mapping each source PNG to its final processed counterpart). Otherwise pair source and final page-image directories explicitly via `review-manifest.json`.
- Always confirm the target images correspond to the **final deliverable PPTX** (not only an intermediate stage copy). Stop with `ReviewUnavailable` if pages cannot be paired exactly.

## Review Protocol

- Inspect every changed page pair at full size.
- When `-EnableOdiff` was used:
  - Pages with `diffStatus: "Identical"` (`needsAiReview: false`) may be recorded as `Passed` (`"odiff verified identical (0.0% pixel diff)"`).
  - For pages with `needsAiReview: true`, inspect `sourceImage`, `normalizedImage`/final image, and `diffImage` together to focus on highlighted regions.
- Judge **only introduced regressions**:
  - new line wrapping or changed line breaks;
  - clipping, overlap, disappearance, or newly blank content;
  - font fallback, tofu boxes, garbled symbols, or formula baseline damage;
  - readability degradation in font size, weight, or color;
  - unintended movement, resizing, cropping, or reordering.
- Existing source flaws are `KnownSourceIssue`, not regressions.

## Gate Verdict

- `Passed`: no introduced visual problem.
- `Review`: evidence is ambiguous or source defects prevent reliable comparison.
- `Blocked`: a new visual problem or unapproved structural change is visible.

Output per-page verdicts and file-level aggregate conforming to `manual/physics-ppt-visual-review/references/review-result.schema.json`, preserving `sourceSha256`, `normalizedSha256`, `packetPath`, and `packetSha256` when importing into `tools/Import-PptxAiReviewResult.ps1`.
