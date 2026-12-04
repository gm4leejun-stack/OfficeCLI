// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.Json;
using System.Text.Json.Serialization;

namespace OfficeCli.Core;

public enum IssueType
{
    Format,
    Content,
    Structure
}

[JsonConverter(typeof(IssueSeverityJsonConverter))]
public enum IssueSeverity
{
    Error,
    Warning,
    Info
}

/// <summary>
/// AOT-safe converter that serializes <see cref="IssueSeverity"/> as lowercase
/// strings (<c>"error"</c>, <c>"warning"</c>, <c>"info"</c>) for machine
/// consumers (e.g. delivery gates) while accepting both strings and legacy
/// integer values on read.
/// </summary>
public sealed class IssueSeverityJsonConverter : JsonConverter<IssueSeverity>
{
    public override IssueSeverity Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
    {
        if (reader.TokenType == JsonTokenType.Number && reader.TryGetInt32(out int num))
            return num switch
            {
                0 => IssueSeverity.Error,
                1 => IssueSeverity.Warning,
                2 => IssueSeverity.Info,
                _ => throw new JsonException($"Invalid IssueSeverity value: {num}")
            };
        if (reader.TokenType == JsonTokenType.String)
        {
            var s = reader.GetString()?.Trim().ToLowerInvariant();
            return s switch
            {
                "error" => IssueSeverity.Error,
                "warning" or "warn" => IssueSeverity.Warning,
                "info" => IssueSeverity.Info,
                _ => throw new JsonException($"Invalid IssueSeverity value: '{s}'")
            };
        }
        throw new JsonException($"Unexpected token {reader.TokenType} for IssueSeverity");
    }

    public override void Write(Utf8JsonWriter writer, IssueSeverity value, JsonSerializerOptions options)
    {
        writer.WriteStringValue(value switch
        {
            IssueSeverity.Error => "error",
            IssueSeverity.Warning => "warning",
            IssueSeverity.Info => "info",
            _ => value.ToString().ToLowerInvariant()
        });
    }
}

public class DocumentIssue
{
    [JsonPropertyName("id")]
    public string Id { get; set; } = "";
    [JsonPropertyName("type")]
    public IssueType Type { get; set; }
    /// <summary>
    /// Machine-readable issue subtype. Stable identifier agents can match on
    /// (snake_case). Doubles as the value accepted by `view issues --type`
    /// for narrow filtering. Examples: formula_not_evaluated,
    /// field_not_evaluated, slide_field_not_evaluated,
    /// chart_series_ref_missing_sheet, chart_cache_stale,
    /// definedname_broken. Distinct from the broad <see cref="Type"/> enum
    /// (Format / Content / Structure) which buckets the issue category.
    /// </summary>
    [JsonPropertyName("subtype")]
    public string? Subtype { get; set; }
    [JsonPropertyName("severity")]
    public IssueSeverity Severity { get; set; }
    [JsonPropertyName("path")]
    public string Path { get; set; } = "";
    [JsonPropertyName("message")]
    public string Message { get; set; } = "";
    [JsonPropertyName("context")]
    public string? Context { get; set; }
    [JsonPropertyName("suggestion")]
    public string? Suggestion { get; set; }
}
