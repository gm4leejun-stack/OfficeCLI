# AGENTS.md — OfficeCLI Development Guardrails

This file summarizes the architecture boundaries and engineering rules for
contributors and coding agents working in `OfficeCLI`. See
[CONTRIBUTING.md](./CONTRIBUTING.md) ([中文版](./CONTRIBUTING.zh.md)) for full PR
submission rules.

## 1. Architecture Boundary: Tool Layer vs. Calling Framework

**Framework owns generic verification loops; OfficeCLI owns Office-domain
inspection and manipulation.**

- **In scope for OfficeCLI:**
  - Deterministic OOXML manipulation, HTML/screenshot rendering, and
    document-level diagnostics (`view issues`, `validate`, `view screenshot`).
  - Reporting actionable, location-specific findings (slide index, sheet/cell
    ref, paragraph/shape path) via structured `DocumentIssue` records.
- **Out of scope for OfficeCLI:**
  - Building submission-gating or retry/repair orchestration loops (those
    belong in the calling agent framework).
  - Hardcoding single-prompt, single-benchmark, or company-specific business
    assertions.

## 2. `view issues` Inclusion Rubric

Only checks for **objective defects that affect all Office users** belong in
OfficeCLI's default `view issues` scan.

1. **Objective rendering / functional / structural defects — Include:**
   - Must be universal, objective, and near-zero false positive.
   - Examples: `<oneCellAnchor>` preview positioning bugs, chart overlapping
     data or another chart, PPTX `transition=morph` declared with no effective
     morph match, explicit dark-on-dark `low_contrast`, distorted picture
     aspect ratio, PowerPoint-refused preset adjust lists.
2. **Layout / aesthetic heuristics — Be restrained:**
   - Never hard-fail single slides for subjective style (e.g. minimalist covers,
     section dividers, or quote slides with text only).
   - If added at all, use conservative deck-wide thresholds with gentle
     `IssueSeverity.Info` / `Warning` messaging, or register the subtype in
     `IssueSubtypes.OptInSubtypes` (`src/officecli/Core/IssueSubtypes.cs`).
   - Remember that `IssuesSummary.SafeCollect` (`src/officecli/Core/IssuesSummary.cs`)
     aggregates all default-scanned issues regardless of severity — verify
     that new checks will not create noisy false positives in `validate` or
     `view screenshot` summaries.
3. **Task-specific business rules — Never include:**
   - Do not add domain-specific accounting rules, benchmark-specific content
     checks, or bespoke corporate template rules to OfficeCLI.

## 3. Implementation Checklist for New `view issues` Subtypes

- Register every new machine-readable `subtype` in
  `src/officecli/Core/IssueSubtypes.cs` (`ValidSubtypes`, and `OptInSubtypes`
  if opt-in) and keep `TypeHelpDescription()` in sync.
- Gate every scan with `ShouldScan(...)` so `--type <bucket|subtype>` filtering
  works identically in CLI and resident-server modes.
- Keep PRs atomic (one root cause or one coherent check per PR) with
  reproducible verification steps and clean/negative unit tests proving zero
  false positives.
