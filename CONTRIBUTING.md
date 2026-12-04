# Contributing to OfficeCLI

> 中文版 / Chinese version: [CONTRIBUTING.zh.md](./CONTRIBUTING.zh.md)

> You must follow the three rules below. Code style, dependencies, tests, and
> docs are handled by the maintainer in post-merge cleanup — do not worry
> about them.

## Rule 1: One PR = one atomic change

A PR must contain exactly one feature or one bug fix that cannot be further
decomposed. If your change can be split into multiple pieces that each have
standalone value, submit each piece as a separate PR.

### Self-check

Before opening the PR, ask your AI tool:

> "Analyze this diff. Can it be decomposed into multiple PRs where each
> could be merged or reverted independently? If yes, list them."

If the answer is "yes, N PRs", split into N PRs before submitting.

### Examples

**✅ Single-PR bugs** — one root cause, one fix
- `Picture added with only 'width' specified gets wrong default height`
- `Body-level find: anchor throws ArgumentException`
- `AddParagraph --index N is off-by-one when the body contains a table`

**✅ Single-PR features** — one coherent capability
- `query ole: list embedded OLE objects with ProgID and dimensions`
- `set wrap/hposition/vposition on floating pictures`

**❌ Must split** — multiple independent changes bundled together
- `Fix picture index bug + add OLE detection + add HTML heading numbering`
  → 3 PRs, zero shared code
- `Add OLE object detection + add EMF→PNG conversion`
  → 2 PRs, two independent layers
- `Add auto aspect ratio + fix index off-by-one + fix line spacing clipping`
  → 3 PRs, three unrelated root causes

**🤔 Judgment calls** — default to splitting
- `Add helper function + its first consumer`
  → 1 or 2 PRs; split if the helper has standalone reuse potential
- `Add read support + add write support for the same property`
  → 1 or 2 PRs; split if you want read to land before write is vetted

## Rule 2: Every PR must include a verifiable validation method

State in the PR description (or a linked issue) how a reviewer can confirm
your change actually works.

### For bug-fix PRs — pick one (in order of preference)

1. **officecli command sequence** showing broken output before and fixed
   output after
2. **Shell or Python script** that reproduces the bug and runs clean after
   the fix
3. **Authoritative reference** showing what the correct behavior should be
   (OOXML spec, Microsoft / ECMA docs, etc.)
4. **Screenshot** — only when the bug is purely visual

### For feature PRs — include at minimum

- **A screenshot** of the feature in action (Word / Excel / PowerPoint
  window, HTML preview, or terminal output)
- Optionally a command sequence showing how to trigger it

### Examples

**Bug fix — command sequence (ideal):**

```bash
# Before my fix:
officecli create test.docx
officecli add test.docx /body --type picture --prop "path=photo-2x1.png" --prop "width=10cm"
officecli query test.docx picture
# → height: "10.2cm"  ❌ WRONG (hardcoded 4-inch default)

# After my fix:
officecli create test.docx
officecli add test.docx /body --type picture --prop "path=photo-2x1.png" --prop "width=10cm"
officecli query test.docx picture
# → height: "5.0cm"   ✓ CORRECT (auto-computed from 2:1 pixel ratio)
```

**Feature — screenshot (ideal):**

> **Heading auto-numbering from style chain**
>
> Before: ![heading-before.png] (plain "Chapter One" with no number)
> After:  ![heading-after.png]  ("1. Chapter One" with auto-numbering span)
>
> How to trigger:
> ```bash
> officecli create demo.docx
> officecli add demo.docx /body --type paragraph --prop "style=Heading1" --prop "text=Chapter One"
> officecli watch demo.docx
> ```

## Rule 3: Respect the architecture boundary (especially for `view issues`)

OfficeCLI is the **document-domain tool and inspection layer**, not an
agent-orchestration framework and not a business-rule engine:

- **What OfficeCLI owns:** deterministic Office-domain manipulation,
  rendering, and inspection (`view issues`, `validate`, `view screenshot`)
  that pinpoint concrete document locations (slide, sheet, cell, paragraph).
- **What OfficeCLI does NOT own:** generic agent verification/retry loops
  or submission gating (those belong in the calling framework), or
  prompt-/company-specific business assertions.

### What belongs in `view issues`?

One-sentence rule: **only checks for objective defects that affect all
Office users belong in `OfficeCLI` by default — never hardcode
single-scenario business rules or personal aesthetic preferences.**

| Category | Examples | Policy |
| --- | --- | --- |
| **Objective rendering / functional / structural defects** | Excel `<oneCellAnchor>` preview mispositioning; chart overlapping data or another chart; PPTX `transition=morph` declared with no effective morph match; unreadable dark-on-dark explicit contrast; distorted picture aspect ratio; PowerPoint-refused preset adjust lists | **✅ Include** — universal, objective, near-zero false positives; benefits every user |
| **Layout / aesthetic heuristics** | Text-only / sparse slides (minimalist title or quote slides are often intentional) | **⚠️ Be restrained** — emit only as gentle `Info` / `Warning` hints with conservative thresholds (e.g. deck-wide ratio rather than single-slide hard errors), or register as an opt-in subtype in `IssueSubtypes.OptInSubtypes`. Note that `IssuesSummary` aggregates all default-scanned issues regardless of severity, so avoid turning subjective preferences into default blockers |
| **Task-specific business rules** | Domain-specific financial adjustments, required product/metric mentions, or company-specific template rules | **❌ Never include** — keep in benchmark scripts, caller-side validators, or model reasoning |

### PR self-check for new inspection rules

1. **Universal & objective:** Does this catch a real defect with near-zero
   false positives across ordinary user documents?
2. **No scenario lock-in:** Is it free of single-benchmark or single-company
   business logic?
3. **Gentle on aesthetics:** If it touches layout/style rather than broken
   functionality, is it non-blocking (conservative threshold, `Info`/`Warning`
   or opt-in) and safe on minimalist covers/quote slides?

## If you don't follow these rules

The maintainer reserves two options.

### Option A — Reject and ask for resubmission (preferred)

The maintainer closes the PR with a link to this guide and asks you to
resubmit as properly decomposed PRs with validation methods.

**Your credit:** the PR is entirely yours, including the **"Merged"** badge
after resubmission.

### Option B — Cherry-pick the valuable parts (last resort)

If part of your PR is clearly valuable and worth saving, the maintainer runs
`git cherry-pick` on those commits into `main` directly and closes the
original PR.

**Your credit:**
- `git cherry-pick` preserves the original author, so `git log` and
  `git blame` still show you as author of those lines.
- The maintainer's reconcile commit message carries a
  `Co-authored-by: <you> <your-email>` trailer, which counts toward your
  GitHub contribution graph.
- **However, the original PR shows as "Closed" instead of "Merged"**.
