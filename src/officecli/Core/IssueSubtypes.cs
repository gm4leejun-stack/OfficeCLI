// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli.Core;

/// <summary>
/// Declarative metadata for a single <c>view issues</c> subtype.
/// Serves as the single source of truth for validation, opt-in gating,
/// CLI help text generation, and <see cref="IssueCollector"/> filtering.
/// </summary>
public readonly record struct IssueSubtypeSpec(
    string Name,
    string Format,
    IssueType Bucket,
    IssueSeverity DefaultSeverity,
    bool IsOptIn = false);

/// <summary>
/// Central catalogue of <c>view issues --type</c> accepted values. Single
/// source of truth so the CLI front-end (CommandBuilder.View) and the
/// resident server (ResidentServer.ExecuteView) reject typos identically
/// and the cross-handler protocol documentation cannot drift from what the
/// validator actually accepts.
///
/// Inclusion bar (see AGENTS.md / CONTRIBUTING.md):
/// 1. Default subtypes must target universal, objective defects with near-zero
///    false positives.
/// 2. Aesthetic/layout heuristics must be restrained (conservative thresholds,
///    gentle Info/Warning severity, or registered with <c>IsOptIn: true</c>).
/// 3. Never add task-specific or single-scenario business rules here.
/// </summary>
public static class IssueSubtypes
{
    public const string FormulaNotEvaluated = "formula_not_evaluated";
    public const string FormulaCacheStale = "formula_cache_stale";
    public const string FormulaRefMissingSheet = "formula_ref_missing_sheet";
    public const string FormulaEvalError = "formula_eval_error";
    public const string FieldNotEvaluated = "field_not_evaluated";
    public const string FieldCacheStale = "field_cache_stale";
    public const string SlideFieldNotEvaluated = "slide_field_not_evaluated";
    public const string ChartSeriesRefMissingSheet = "chart_series_ref_missing_sheet";
    public const string ChartCacheStale = "chart_cache_stale";
    public const string ChartOverlapsData = "chart_overlaps_data";
    public const string ChartOverlapsChart = "chart_overlaps_chart";
    public const string ChartSeriesMissingTitle = "chart_series_missing_title";
    /// <summary>xlsx-only: a chart series value range (<c>&lt;c:val&gt;</c> or
    /// <c>&lt;c:yVal&gt;</c>) resolves exclusively to non-numeric text cells
    /// (at least 1 non-empty text cell, 0 numeric values) — Excel plots a flat
    /// zero line/bars. Content bucket, Warning.</summary>
    public const string ChartSeriesNonNumericValues = "chart_series_non_numeric_values";
    public const string DefinedNameBroken = "definedname_broken";
    public const string DefinedNameTargetMissing = "definedname_target_missing";
    public const string BrokenPartRef = "broken_part_ref";
    /// <summary>xlsx-only: a visible numeric/date cell with an explicit,
    /// width-stable number format cannot fit its formatted value in the visible
    /// column budget. General and unresolved formats are intentionally skipped
    /// because Excel can adapt their display to the available width. Format
    /// bucket, Warning.</summary>
    public const string NumericOverflow = "numeric_overflow";
    /// <summary>xlsx-only: a visible General-formatted numeric cell whose value
    /// needs more than 11 significant digits. Excel's General display caps
    /// there and switches to scientific notation REGARDLESS of column width,
    /// so the delivered document shows a rounded number with no visual cue and
    /// widening the column does not fix it — the remedy is an explicit number
    /// format. Disjoint from <see cref="NumericOverflow"/>, which covers the
    /// opposite case (an explicit format that cannot fit the column).
    /// Format bucket, Warning.</summary>
    public const string GeneralPrecisionLoss = "general_precision_loss";
    /// <summary>pptx-only: notesSlide raw-set passthrough references an
    /// rId (<c>r:embed</c> / <c>r:link</c>) the dump pass cannot reproduce
    /// on the replay target (e.g. a non-image rel attached to a NotesSlidePart
    /// — embedded media, OLE, etc.). The raw-set still emits, but PowerPoint
    /// shows the referenced object as a broken placeholder on open. Emitted
    /// as an UnsupportedWarning during dump; the surfaced site is the slide
    /// owning the notes (<c>/slide[N]/notes</c>).</summary>
    public const string NotesUnresolvedRid = "notes_unresolved_rid";
    /// <summary>pptx-only: a shape with its own opaque dark solid fill carries
    /// opaque dark text (fill brightness &lt; 30%, run brightness &lt; 80%) — the
    /// text is unreadable when projected. Declared-model only: the shape's
    /// explicit fill is compared against its explicit run colors, so the
    /// backdrop is unambiguous (no z-order guesswork). Scheme/inherited colors,
    /// translucent runs, and colors carrying lumMod/shade transforms are
    /// skipped to keep false positives near zero. Format bucket, Warning.</summary>
    public const string LowContrast = "low_contrast";

    /// <summary>pptx-only: a picture whose box aspect ratio differs from its
    /// source pixels' (crop and stretch inset folded in) by more than 5% —
    /// the image is being stretched. Pictures covering the whole slide are
    /// skipped (a texture pulled over a background is intentional).</summary>
    public const string PictureAspectDistorted = "picture_aspect_distorted";

    /// <summary>pptx-only: a preset geometry's <c>&lt;a:avLst&gt;</c> is one
    /// PowerPoint refuses to open the file over — an adjust value the preset
    /// does not declare, a partial set, or the set out of order. The schema
    /// accepts all three, so <c>validate</c> passes. Structure bucket, Error.</summary>
    public const string PresetAdjustRefused = "preset_adjust_refused";

    /// <summary>pptx-only: a text box's estimated rendered text height exceeds
    /// its usable interior box height (after top/bottom insets and shape
    /// geometry inscription), risking clipped or overflowing text.
    /// Format bucket, Warning.</summary>
    public const string TextOverflow = "text_overflow";

    /// <summary>pptx-only: a text box is substantially occluded (&gt;=20% area) by
    /// a higher z-order opaque shape/picture/chart/table, or two unfilled text
    /// boxes with text directly collide (&gt;=25% of the smaller box).
    /// Format bucket, Warning.</summary>
    public const string ShapeOverlap = "shape_overlap";

    /// <summary>pptx-only: excessive off-slide elements accumulated outside the
    /// slide canvas (&gt;10 on a single slide or &gt;30 across the deck), commonly
    /// caused by cloning Morph slides without removing previous-section off-slide
    /// staging shapes. Format bucket, Warning.</summary>
    public const string OffSlideGhostAccumulation = "off_slide_ghost_accumulation";

    /// <summary>pptx-only: Slide N (N &gt;= 2) declares a PowerPoint by-object
    /// Morph transition (<c>morph</c> inside <c>&lt;p:transition&gt;</c>), yet
    /// Slide N-1 and Slide N share no matched shape pair with meaningful
    /// geometric motion (position delta &gt;= 2cm, size change &gt;= 20%, or
    /// rotation delta &gt;= 10°), so playback degrades to a plain fade.
    /// Text-level <c>byWord</c>/<c>byChar</c> morphs are skipped.
    /// Format bucket, Warning.</summary>
    public const string StaticMorphTransition = "static_morph_transition";

    /// <summary>pptx-only: an excessive share of body slides in the deck
    /// contain only plain unfilled, unbordered text boxes with no visual
    /// elements (backgrounds, charts, tables, pictures, connectors, dividers,
    /// or visible cards/shapes &gt;= 2cm²). Gentle Info hint; never flags
    /// minimalist covers or closing slides. Format bucket, Info.</summary>
    public const string TextOnlySlide = "text_only_slide";

    /// <summary>docx: an inline picture sits in a paragraph whose effective
    /// line spacing is <c>lineRule="exact"</c> and shorter than the picture.
    /// Word clips the picture to the line height, so only a strip renders.</summary>
    public const string PictureClippedByLineSpacing = "picture_clipped_by_line_spacing";

    /// <summary>Authoritative metadata catalogue for every supported subtype.
    /// <see cref="ValidSubtypes"/>, <see cref="OptInSubtypes"/>, and
    /// <see cref="TypeHelpDescription"/> are all derived from this table.</summary>
    public static readonly IssueSubtypeSpec[] AllSpecs = new[]
    {
        // xlsx
        new IssueSubtypeSpec(FormulaNotEvaluated, "xlsx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(FormulaCacheStale, "xlsx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(FormulaRefMissingSheet, "xlsx", IssueType.Content, IssueSeverity.Error),
        new IssueSubtypeSpec(FormulaEvalError, "xlsx", IssueType.Content, IssueSeverity.Error),
        new IssueSubtypeSpec(ChartSeriesRefMissingSheet, "xlsx", IssueType.Content, IssueSeverity.Error),
        new IssueSubtypeSpec(ChartCacheStale, "xlsx", IssueType.Content, IssueSeverity.Warning, IsOptIn: true),
        new IssueSubtypeSpec(ChartOverlapsData, "xlsx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(ChartOverlapsChart, "xlsx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(ChartSeriesMissingTitle, "xlsx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(ChartSeriesNonNumericValues, "xlsx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(DefinedNameBroken, "xlsx", IssueType.Content, IssueSeverity.Error),
        new IssueSubtypeSpec(DefinedNameTargetMissing, "xlsx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(NumericOverflow, "xlsx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(GeneralPrecisionLoss, "xlsx", IssueType.Format, IssueSeverity.Warning),

        // docx
        new IssueSubtypeSpec(FieldNotEvaluated, "docx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(FieldCacheStale, "docx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(PictureClippedByLineSpacing, "docx", IssueType.Format, IssueSeverity.Warning),

        // pptx
        new IssueSubtypeSpec(SlideFieldNotEvaluated, "pptx", IssueType.Content, IssueSeverity.Warning),
        new IssueSubtypeSpec(NotesUnresolvedRid, "pptx", IssueType.Structure, IssueSeverity.Warning),
        new IssueSubtypeSpec(BrokenPartRef, "pptx", IssueType.Structure, IssueSeverity.Error),
        new IssueSubtypeSpec(LowContrast, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(PictureAspectDistorted, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(PresetAdjustRefused, "pptx", IssueType.Structure, IssueSeverity.Error),
        new IssueSubtypeSpec(TextOverflow, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(ShapeOverlap, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(OffSlideGhostAccumulation, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(StaticMorphTransition, "pptx", IssueType.Format, IssueSeverity.Warning),
        new IssueSubtypeSpec(TextOnlySlide, "pptx", IssueType.Format, IssueSeverity.Info),
    };

    private static readonly Dictionary<string, IssueSubtypeSpec> SpecsByName =
        AllSpecs.ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);

    /// <summary>Broad IssueType bucket names — the canonical surface shown
    /// in error messages and help. Single-letter aliases (<see cref="BucketAliases"/>)
    /// are accepted by Validate but kept out of the user-facing list so the
    /// canonical-vs-alias distinction is visible.</summary>
    public static readonly string[] BucketNames =
        new[] { "format", "content", "structure" };

    /// <summary>Single-letter aliases accepted in addition to the canonical
    /// bucket names. Kept separate from <see cref="BucketNames"/> so error
    /// listings don't expose them as first-class values.</summary>
    public static readonly string[] BucketAliases =
        new[] { "f", "c", "s" };

    /// <summary>Combined accepted bucket inputs (canonical + aliases).</summary>
    public static readonly string[] ValidBuckets =
        BucketNames.Concat(BucketAliases).ToArray();

    /// <summary>Every subtype the <c>view issues</c> filter accepts by name.</summary>
    public static readonly string[] ValidSubtypes =
        AllSpecs.Select(s => s.Name).ToArray();

    /// <summary>Subtypes that require an exact-name request rather than being
    /// scanned by default or via their broad issue bucket.</summary>
    public static readonly string[] OptInSubtypes =
        AllSpecs.Where(s => s.IsOptIn).Select(s => s.Name).ToArray();

    public static bool TryGetSpec(string? subtype, out IssueSubtypeSpec spec)
    {
        if (string.IsNullOrWhiteSpace(subtype))
        {
            spec = default;
            return false;
        }
        return SpecsByName.TryGetValue(subtype.Trim(), out spec);
    }

    public static bool IsOptIn(string? subtype)
        => TryGetSpec(subtype, out var spec) && spec.IsOptIn;

    /// <summary>One-line summary suitable for the CLI <c>--type</c> help
    /// text. Generated from <see cref="AllSpecs"/> so the help cannot
    /// drift from the validator.</summary>
    public static string TypeHelpDescription()
    {
        var defaults = AllSpecs.Where(s => !s.IsOptIn).Select(s => s.Name);
        var optIns = AllSpecs.Where(s => s.IsOptIn).Select(s => s.Name);
        var byFormat = new[] { "xlsx", "docx", "pptx" }
            .Select(fmt => $"{string.Join(" / ", AllSpecs.Where(s => s.Format == fmt).Select(s => s.Name))} apply to {fmt}");

        return "Issue type filter. Broad buckets: "
            + string.Join(", ", BucketNames)
            + " (alias " + string.Join(", ", BucketAliases) + "). "
            + "Subtypes (returned by default and via their matching broad bucket): "
            + string.Join(", ", defaults) + ". "
            + "Opt-in only (request by exact name; not included in broad buckets): "
            + string.Join(", ", optIns) + ". "
            + "Subtypes are format-specific — " + string.Join("; ", byFormat)
            + "; requesting a subtype that does not apply to the queried file returns count=0 (not an error). "
            + "All values are case-insensitive and surrounding whitespace is trimmed.";
    }

    /// <summary>
    /// Validate a user-supplied <c>--type</c> argument and return the
    /// canonicalised form. Null, empty, and whitespace-only inputs are
    /// normalised to null (treated as "no filter"). Surrounding whitespace
    /// is trimmed so values copied from shells with extra spaces still
    /// match. Recognised buckets and subtypes (case-insensitive) pass
    /// through unchanged. Anything else raises <see cref="CliException"/>
    /// with the full valid list — turning silent typos into a clear
    /// failure on both the CLI front-end and the resident-server fan-out.
    /// </summary>
    public static string? Validate(string? issueType)
    {
        if (string.IsNullOrWhiteSpace(issueType)) return null;
        var trimmed = issueType.Trim();
        var canonical = trimmed.ToLowerInvariant();
        foreach (var v in ValidBuckets) if (v == canonical) return trimmed;
        foreach (var v in ValidSubtypes) if (v == canonical) return trimmed;
        var all = ValidBuckets.Concat(ValidSubtypes).ToArray();
        throw new CliException(
            $"Invalid --type value: '{issueType}'. Valid buckets: {string.Join(", ", BucketNames)} (alias {string.Join(", ", BucketAliases)}). Valid subtypes: {string.Join(", ", ValidSubtypes)}.")
        { Code = "invalid_issue_type", ValidValues = all };
    }
}
