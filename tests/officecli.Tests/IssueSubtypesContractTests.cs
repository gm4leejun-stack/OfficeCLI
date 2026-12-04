// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using NUnit.Framework;
using OfficeCli.Core;

namespace OfficeCli.Tests;

[TestFixture]
public class IssueSubtypesContractTests
{
    [Test]
    public void AllSpecs_AreUnique_Valid_AndPresentInHelpDescription()
    {
        var help = IssueSubtypes.TypeHelpDescription();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var spec in IssueSubtypes.AllSpecs)
        {
            Assert.That(seen.Add(spec.Name), Is.True, $"Duplicate subtype spec: {spec.Name}");
            Assert.That(spec.Format, Is.AnyOf("xlsx", "docx", "pptx"));
            Assert.That(IssueSubtypes.ValidSubtypes, Does.Contain(spec.Name));
            Assert.That(IssueSubtypes.Validate(spec.Name), Is.EqualTo(spec.Name));
            Assert.That(help, Does.Contain(spec.Name), $"TypeHelpDescription() missing subtype '{spec.Name}'");
            Assert.That(IssueSubtypes.TryGetSpec(spec.Name, out var lookedUp), Is.True);
            Assert.That(lookedUp, Is.EqualTo(spec));
            Assert.That(IssueSubtypes.IsOptIn(spec.Name), Is.EqualTo(spec.IsOptIn));
        }

        // Regression: general_precision_loss was previously omitted from format list in help text
        Assert.That(help, Does.Contain(IssueSubtypes.GeneralPrecisionLoss));
    }

    [Test]
    public void IssueCollector_RespectsOptIn_Bucket_Subtype_AndLimitWithoutStarvation()
    {
        // Default scan excludes opt-in subtypes
        var defaultCollector = new IssueCollector(null, limit: null);
        Assert.That(defaultCollector.ShouldScan(IssueSubtypes.ChartCacheStale), Is.False);
        Assert.That(defaultCollector.ShouldScan(IssueSubtypes.LowContrast), Is.True);
        Assert.That(defaultCollector.TryAdd(new DocumentIssue
        {
            Id = "C1",
            Type = IssueType.Content,
            Subtype = IssueSubtypes.ChartCacheStale,
            Severity = IssueSeverity.Warning
        }), Is.False);
        Assert.That(defaultCollector.Count, Is.EqualTo(0));

        // Broad bucket also excludes opt-in subtypes
        var contentCollector = new IssueCollector("content", limit: null);
        Assert.That(contentCollector.ShouldScan(IssueSubtypes.ChartCacheStale), Is.False);
        Assert.That(contentCollector.ShouldScan(IssueSubtypes.FormulaNotEvaluated), Is.True);

        // Exact request enables opt-in subtype
        var optInCollector = new IssueCollector(IssueSubtypes.ChartCacheStale, limit: 1);
        Assert.That(optInCollector.ShouldScan(IssueSubtypes.ChartCacheStale), Is.True);
        Assert.That(optInCollector.TryAdd(new DocumentIssue
        {
            Id = "C1",
            Type = IssueType.Content,
            Subtype = IssueSubtypes.ChartCacheStale,
            Severity = IssueSeverity.Warning
        }), Is.True);
        Assert.That(optInCollector.IsFull, Is.True);

        // --type + --limit never starves the target subtype when earlier unrelated issues are offered
        var targeted = new IssueCollector(IssueSubtypes.FieldNotEvaluated, limit: 1);
        Assert.That(targeted.TryAdd(new DocumentIssue { Id = "F1", Type = IssueType.Format, Severity = IssueSeverity.Warning }), Is.False);
        Assert.That(targeted.TryAdd(new DocumentIssue { Id = "S1", Type = IssueType.Structure, Severity = IssueSeverity.Warning }), Is.False);
        Assert.That(targeted.IsFull, Is.False);
        Assert.That(targeted.TryAdd(new DocumentIssue
        {
            Id = "U1",
            Type = IssueType.Content,
            Subtype = IssueSubtypes.FieldNotEvaluated,
            Severity = IssueSeverity.Warning
        }), Is.True);
        Assert.That(targeted.Count, Is.EqualTo(1));
        Assert.That(targeted.IsFull, Is.True);
    }

    [Test]
    public void IssuesSummary_ToJsonObject_IncludesBySeverityBreakdown()
    {
        var issues = new List<DocumentIssue>
        {
            new() { Id = "E1", Type = IssueType.Structure, Severity = IssueSeverity.Error, Message = "Broken ref" },
            new() { Id = "W1", Type = IssueType.Format, Severity = IssueSeverity.Warning, Message = "Low contrast" },
            new() { Id = "I1", Type = IssueType.Format, Severity = IssueSeverity.Info, Subtype = IssueSubtypes.TextOnlySlide, Message = "Text-only slides" },
        };

        var obj = IssuesSummary.ToJsonObject(issues);
        Assert.That(obj, Is.Not.Null);
        Assert.That(obj!["count"]!.GetValue<int>(), Is.EqualTo(3));
        Assert.That(obj["bySeverity"]!["Error"]!.GetValue<int>(), Is.EqualTo(1));
        Assert.That(obj["bySeverity"]!["Warning"]!.GetValue<int>(), Is.EqualTo(1));
        Assert.That(obj["bySeverity"]!["Info"]!.GetValue<int>(), Is.EqualTo(1));
    }

    [Test]
    public void FormatIssues_Json_SerializesSeverityAsLowercaseStrings()
    {
        var issues = new List<DocumentIssue>
        {
            new() { Id = "E1", Type = IssueType.Structure, Severity = IssueSeverity.Error, Subtype = IssueSubtypes.BrokenPartRef, Path = "/slide[1]", Message = "Broken ref" },
            new() { Id = "W1", Type = IssueType.Format, Severity = IssueSeverity.Warning, Subtype = IssueSubtypes.StaticMorphTransition, Path = "/slide[2]", Message = "Static morph" },
            new() { Id = "I1", Type = IssueType.Format, Severity = IssueSeverity.Info, Subtype = IssueSubtypes.TextOnlySlide, Path = "/slides", Message = "Text-only slides" },
        };

        var json = OutputFormatter.FormatIssues(issues, OutputFormat.Json);
        var parsed = System.Text.Json.Nodes.JsonNode.Parse(json)!.AsObject();
        var arr = parsed["issues"]!.AsArray();
        Assert.That(arr[0]!["severity"]!.GetValue<string>(), Is.EqualTo("error"));
        Assert.That(arr[1]!["severity"]!.GetValue<string>(), Is.EqualTo("warning"));
        Assert.That(arr[2]!["severity"]!.GetValue<string>(), Is.EqualTo("info"));
    }
}
