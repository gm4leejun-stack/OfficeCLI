// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

namespace OfficeCli.Core;

/// <summary>
/// Shared scan/filter/limit collector for <c>ViewAsIssues</c> across Word,
/// Excel, and PowerPoint handlers. Centralises <c>--type</c> bucket/subtype
/// matching, <see cref="IssueSubtypes.OptInSubtypes"/> gating, and
/// <c>--limit</c> enforcement so handlers never starve a requested subtype by
/// breaking early on unrelated issues.
/// </summary>
internal sealed class IssueCollector
{
    private readonly string? _requestedType;
    private readonly IssueType? _requestedBucket;
    private readonly int? _limit;
    private readonly List<DocumentIssue> _issues = new();

    public IssueCollector(string? issueType, int? limit)
    {
        _requestedType = string.IsNullOrWhiteSpace(issueType) ? null : issueType.Trim();
        _requestedBucket = _requestedType?.ToLowerInvariant() switch
        {
            "format" or "f" => IssueType.Format,
            "content" or "c" => IssueType.Content,
            "structure" or "s" => IssueType.Structure,
            _ => null
        };
        _limit = limit;
    }

    public List<DocumentIssue> Issues => _issues;
    public int Count => _issues.Count;
    public bool IsFull => _limit.HasValue && _issues.Count >= _limit.Value;
    public bool HasFilter => _requestedType != null;

    /// <summary>
    /// True when the caller wants issues in <paramref name="bucket"/> (used for
    /// legacy issues without a machine-readable subtype).
    /// </summary>
    public bool ShouldScanBucket(IssueType bucket)
    {
        if (IsFull) return false;
        if (_requestedType == null) return true;
        return _requestedBucket == bucket;
    }

    /// <summary>
    /// True when a check emitting <paramref name="subtype"/> should run.
    /// Opt-in subtypes only run when explicitly requested by exact name.
    /// </summary>
    public bool ShouldScan(string subtype, IssueType? bucketOverride = null)
    {
        if (IsFull) return false;

        bool isOptIn = false;
        IssueType bucket = bucketOverride ?? IssueType.Content;
        if (IssueSubtypes.TryGetSpec(subtype, out var spec))
        {
            isOptIn = spec.IsOptIn;
            bucket = bucketOverride ?? spec.Bucket;
        }

        if (isOptIn)
            return _requestedType != null && string.Equals(_requestedType, subtype, StringComparison.OrdinalIgnoreCase);

        if (_requestedType == null) return true;
        if (_requestedBucket.HasValue) return _requestedBucket.Value == bucket;
        return string.Equals(_requestedType, subtype, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Add <paramref name="issue"/> only if it matches the active filter and
    /// <see cref="IsFull"/> is false. Returns true if the issue was added.
    /// </summary>
    public bool TryAdd(DocumentIssue issue)
    {
        if (IsFull) return false;
        if (!Matches(issue)) return false;
        _issues.Add(issue);
        return true;
    }

    public bool Matches(DocumentIssue issue)
    {
        if (!string.IsNullOrEmpty(issue.Subtype) && IssueSubtypes.IsOptIn(issue.Subtype))
        {
            return _requestedType != null
                && string.Equals(_requestedType, issue.Subtype, StringComparison.OrdinalIgnoreCase);
        }

        if (_requestedType == null) return true;
        if (_requestedBucket.HasValue) return issue.Type == _requestedBucket.Value;
        return string.Equals(issue.Subtype, _requestedType, StringComparison.OrdinalIgnoreCase);
    }
}
