// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text;
using System.Text.Json.Nodes;

namespace OfficeCli.Core;

internal static class IssuesSummary
{
    public const string WarningCode = "document_issues";
    public const string LinePrefix = "[issues] ";

    public static List<DocumentIssue> SafeCollect(IDocumentHandler handler)
    {
        try
        {
            return handler.ViewAsIssues(null, null);
        }
        catch
        {
            return new List<DocumentIssue>();
        }
    }

    public static string FormatLine(List<DocumentIssue> issues, string? fileName = null)
    {
        if (issues.Count == 0) return "";
        var target = !string.IsNullOrEmpty(fileName) ? Path.GetFileName(fileName) : "<file>";
        return $"{LinePrefix}{FormatMessage(issues)} Run `officecli view {target} issues` for details.";
    }

    public static string FormatMessage(List<DocumentIssue> issues)
    {
        if (issues.Count == 0) return "";
        var breakdown = FormatTypeBreakdown(issues);
        var groups = GroupIssues(issues);
        var topParts = new List<string>();
        foreach (var g in groups.Take(3))
        {
            var label = Truncate(g.Label, 60);
            topParts.Add(g.Count > 1 ? $"{label} (x{g.Count})" : label);
        }
        if (groups.Count > 3)
            topParts.Add($"+{groups.Count - 3} more type(s)");

        var sb = new StringBuilder();
        sb.Append($"{issues.Count} issue(s) found");
        if (breakdown.Length > 0)
            sb.Append($" ({breakdown})");
        sb.Append('.');
        if (topParts.Count > 0)
            sb.Append($" Top: {string.Join("; ", topParts)}.");
        return sb.ToString();
    }

    public static CliWarning? ToWarning(List<DocumentIssue> issues, string? fileName = null)
    {
        if (issues.Count == 0) return null;
        var target = !string.IsNullOrEmpty(fileName) ? Path.GetFileName(fileName) : "<file>";
        return new CliWarning
        {
            Code = WarningCode,
            Message = FormatMessage(issues),
            Suggestion = $"Run `officecli view {target} issues` for details."
        };
    }

    public static JsonObject? ToJsonObject(List<DocumentIssue> issues)
    {
        if (issues.Count == 0) return null;

        var byType = new JsonObject();
        foreach (var (type, name) in OrderedTypes)
        {
            var count = issues.Count(i => i.Type == type);
            if (count > 0) byType[name] = count;
        }

        var bySeverity = new JsonObject();
        foreach (var (severity, name) in OrderedSeverities)
        {
            var count = issues.Count(i => i.Severity == severity);
            if (count > 0) bySeverity[name] = count;
        }

        var topArr = new JsonArray();
        foreach (var g in GroupIssues(issues).Take(3))
        {
            var item = new JsonObject
            {
                ["message"] = g.Label,
                ["count"] = g.Count
            };
            if (g.Subtype != null) item["subtype"] = g.Subtype;
            topArr.Add((JsonNode)item);
        }

        return new JsonObject
        {
            ["count"] = issues.Count,
            ["byType"] = byType,
            ["bySeverity"] = bySeverity,
            ["top"] = topArr
        };
    }

    private static readonly (IssueType Type, string Name)[] OrderedTypes =
    [
        (IssueType.Format, "Format"),
        (IssueType.Structure, "Structure"),
        (IssueType.Content, "Content")
    ];

    private static readonly (IssueSeverity Severity, string Name)[] OrderedSeverities =
    [
        (IssueSeverity.Error, "Error"),
        (IssueSeverity.Warning, "Warning"),
        (IssueSeverity.Info, "Info")
    ];

    private static string FormatTypeBreakdown(List<DocumentIssue> issues)
    {
        var parts = new List<string>();
        foreach (var (type, name) in OrderedTypes)
        {
            var count = issues.Count(i => i.Type == type);
            if (count > 0) parts.Add($"{name}: {count}");
        }
        return string.Join(", ", parts);
    }

    private sealed record IssueGroup(string Label, string? Subtype, int Count, int MinSeverityRank, int FirstIndex);

    private static List<IssueGroup> GroupIssues(List<DocumentIssue> issues)
    {
        var map = new Dictionary<string, (string Label, string? Subtype, int Count, int MinSeverityRank, int FirstIndex)>(StringComparer.Ordinal);
        for (int i = 0; i < issues.Count; i++)
        {
            var issue = issues[i];
            var key = !string.IsNullOrEmpty(issue.Subtype) ? $"subtype:{issue.Subtype}" : $"msg:{issue.Message}";
            var rank = issue.Severity switch
            {
                IssueSeverity.Error => 0,
                IssueSeverity.Warning => 1,
                _ => 2
            };
            if (map.TryGetValue(key, out var existing))
            {
                map[key] = (
                    existing.Label,
                    existing.Subtype,
                    existing.Count + 1,
                    Math.Min(existing.MinSeverityRank, rank),
                    existing.FirstIndex);
            }
            else
            {
                map[key] = (issue.Message, issue.Subtype, 1, rank, i);
            }
        }

        return map.Values
            .Select(v => new IssueGroup(v.Label, v.Subtype, v.Count, v.MinSeverityRank, v.FirstIndex))
            .OrderByDescending(g => g.Count)
            .ThenBy(g => g.MinSeverityRank)
            .ThenBy(g => g.FirstIndex)
            .ToList();
    }

    private static string Truncate(string s, int maxLen)
        => s.Length <= maxLen ? s : s[..(maxLen - 3)] + "...";
}
