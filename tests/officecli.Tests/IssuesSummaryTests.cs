// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Diagnostics;
using System.Text.Json.Nodes;
using NUnit.Framework;
using OfficeCli;
using OfficeCli.Core;

namespace OfficeCli.Tests;

[TestFixture]
public class IssuesSummaryTests
{
    private static List<DocumentIssue> SampleIssues() =>
    [
        new() { Id = "F1", Type = IssueType.Format, Severity = IssueSeverity.Warning, Path = "/body/p[1]", Message = "Body paragraph missing first-line indent" },
        new() { Id = "F2", Type = IssueType.Format, Severity = IssueSeverity.Warning, Path = "/body/p[2]", Message = "Body paragraph missing first-line indent" },
        new() { Id = "F3", Type = IssueType.Format, Severity = IssueSeverity.Warning, Path = "/body/p[3]", Message = "Body paragraph missing first-line indent" },
        new() { Id = "S1", Type = IssueType.Structure, Severity = IssueSeverity.Warning, Path = "/body/p[4]", Message = "Empty paragraph" },
        new() { Id = "S2", Type = IssueType.Structure, Severity = IssueSeverity.Warning, Path = "/body/p[5]", Message = "Empty paragraph" },
        new() { Id = "C1", Type = IssueType.Content, Severity = IssueSeverity.Warning, Path = "/body/p[6]", Message = "Mixed Chinese/English punctuation" },
        new() { Id = "S3", Type = IssueType.Structure, Severity = IssueSeverity.Error, Path = "/styles/Normal", Subtype = "duplicate_style", Message = "Duplicate styleId (2 occurrences)" }
    ];

    [Test]
    public void FormatLine_Empty_ReturnsEmptyString()
    {
        Assert.That(IssuesSummary.FormatLine(new List<DocumentIssue>(), "paper.docx"), Is.EqualTo(""));
        Assert.That(IssuesSummary.ToWarning(new List<DocumentIssue>(), "paper.docx"), Is.Null);
        Assert.That(IssuesSummary.ToJsonObject(new List<DocumentIssue>()), Is.Null);
    }

    [Test]
    public void FormatLine_GroupsCountsAndIncludesActionHint()
    {
        var line = IssuesSummary.FormatLine(SampleIssues(), "/tmp/dir/paper.docx");
        Assert.That(line, Does.StartWith("[issues] 7 issue(s) found (Format: 3, Structure: 3, Content: 1)."));
        Assert.That(line, Does.Contain("Body paragraph missing first-line indent (x3)"));
        Assert.That(line, Does.Contain("Empty paragraph (x2)"));
        Assert.That(line, Does.Contain("+1 more type(s)"));
        Assert.That(line, Does.Contain("Run `officecli view paper.docx issues` for details."));
    }

    [Test]
    public void ToWarning_SetsDocumentIssuesCodeAndSuggestion()
    {
        var warning = IssuesSummary.ToWarning(SampleIssues(), "/tmp/paper.docx");
        Assert.That(warning, Is.Not.Null);
        Assert.That(warning!.Code, Is.EqualTo("document_issues"));
        Assert.That(warning.Message, Does.Contain("7 issue(s) found"));
        Assert.That(warning.Suggestion, Is.EqualTo("Run `officecli view paper.docx issues` for details."));
    }

    [Test]
    public void ToJsonObject_BuildsStructuredSummary()
    {
        var obj = IssuesSummary.ToJsonObject(SampleIssues());
        Assert.That(obj, Is.Not.Null);
        Assert.That(obj!["count"]!.GetValue<int>(), Is.EqualTo(7));
        Assert.That(obj["byType"]!["Format"]!.GetValue<int>(), Is.EqualTo(3));
        Assert.That(obj["byType"]!["Structure"]!.GetValue<int>(), Is.EqualTo(3));
        Assert.That(obj["byType"]!["Content"]!.GetValue<int>(), Is.EqualTo(1));
        var top = obj["top"]!.AsArray();
        Assert.That(top.Count, Is.EqualTo(3));
        Assert.That(top[0]!["message"]!.GetValue<string>(), Is.EqualTo("Body paragraph missing first-line indent"));
        Assert.That(top[0]!["count"]!.GetValue<int>(), Is.EqualTo(3));
    }

    [Test]
    public void FormatValidationErrors_PreservesLegacyWhenNoIssues_AddsIssuesWhenPresent()
    {
        var noErrors = new List<ValidationError>();
        var legacy = CommandBuilder.FormatValidationErrors(noErrors);
        Assert.That(legacy, Is.EqualTo("{\"count\":0,\"errors\":[]}"));

        var withEmptyIssues = CommandBuilder.FormatValidationErrors(noErrors, new List<DocumentIssue>());
        Assert.That(withEmptyIssues, Is.EqualTo("{\"count\":0,\"errors\":[]}"));

        var withIssues = CommandBuilder.FormatValidationErrors(noErrors, SampleIssues());
        var parsed = JsonNode.Parse(withIssues)!.AsObject();
        Assert.That(parsed["count"]!.GetValue<int>(), Is.EqualTo(0));
        Assert.That(parsed["errors"]!.AsArray().Count, Is.EqualTo(0));
        Assert.That(parsed["issues"]!["count"]!.GetValue<int>(), Is.EqualTo(7));
    }

    [Test]
    public void ResidentBuildWarnings_MapsIssuesLineToDocumentIssuesCode()
    {
        var line = IssuesSummary.FormatLine(SampleIssues(), "paper.docx");
        var warnings = ResidentServer.BuildWarnings(line + "\n");
        Assert.That(warnings, Is.Not.Null);
        Assert.That(warnings!.Count, Is.EqualTo(1));
        Assert.That(warnings[0].Code, Is.EqualTo("document_issues"));
        Assert.That(warnings[0].Message, Does.StartWith("7 issue(s) found"));
    }

    [Test]
    public void CliValidate_CleanAndDirtyDocx_PreservesExitCodeAndOutputsSummary()
    {
        var exe = FindOfficeCliBinary();
        if (exe == null) Assert.Ignore("officecli binary not found in build output.");

        var tmpDir = Path.Combine(Path.GetTempPath(), "officecli_test_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpDir);
        try
        {
            var cleanDoc = Path.Combine(tmpDir, "clean.docx");
            var dirtyDoc = Path.Combine(tmpDir, "dirty.docx");

            var createRes = RunCli(exe, $"create \"{cleanDoc}\"");
            Assert.That(createRes.ExitCode, Is.EqualTo(0), $"create failed: {createRes.Stderr} {createRes.Stdout}");
            var cleanText = RunCli(exe, $"validate \"{cleanDoc}\"");
            Assert.That(cleanText.ExitCode, Is.EqualTo(0));
            Assert.That(cleanText.Stdout.Trim(), Is.EqualTo("Validation passed: no errors found."));

            var cleanJson = RunCli(exe, $"validate \"{cleanDoc}\" --json");
            Assert.That(cleanJson.ExitCode, Is.EqualTo(0));
            var cleanEnv = JsonNode.Parse(cleanJson.Stdout)!.AsObject();
            Assert.That(cleanEnv["success"]!.GetValue<bool>(), Is.True);
            Assert.That(cleanEnv["warnings"], Is.Null);
            Assert.That(cleanEnv["data"]!["issues"], Is.Null);

            Assert.That(RunCli(exe, $"create \"{dirtyDoc}\"").ExitCode, Is.EqualTo(0));
            Assert.That(RunCli(exe, $"add \"{dirtyDoc}\" /body --type paragraph --prop text=\"Body without indent\"").ExitCode, Is.EqualTo(0));
            Assert.That(RunCli(exe, $"add \"{dirtyDoc}\" /body --type paragraph").ExitCode, Is.EqualTo(0));

            var dirtyText = RunCli(exe, $"validate \"{dirtyDoc}\"");
            Assert.That(dirtyText.ExitCode, Is.EqualTo(0), "Exit code must remain 0 when schema is valid.");
            Assert.That(dirtyText.Stdout, Does.Contain("Validation passed: no errors found."));
            Assert.That(dirtyText.Stdout, Does.Contain("[issues] "));

            var dirtyJson = RunCli(exe, $"validate \"{dirtyDoc}\" --json");
            Assert.That(dirtyJson.ExitCode, Is.EqualTo(0));
            var dirtyEnv = JsonNode.Parse(dirtyJson.Stdout)!.AsObject();
            Assert.That(dirtyEnv["success"]!.GetValue<bool>(), Is.True);
            Assert.That(dirtyEnv["data"]!["count"]!.GetValue<int>(), Is.EqualTo(0));
            Assert.That(dirtyEnv["data"]!["issues"]!["count"]!.GetValue<int>(), Is.GreaterThanOrEqualTo(2));
            Assert.That(dirtyEnv["warnings"]!.AsArray()[0]!["code"]!.GetValue<string>(), Is.EqualTo("document_issues"));

            // Resident mode parity
            Assert.That(RunCli(exe, $"open \"{dirtyDoc}\"").ExitCode, Is.EqualTo(0));
            try
            {
                var resText = RunCli(exe, $"validate \"{dirtyDoc}\"");
                Assert.That(resText.ExitCode, Is.EqualTo(0));
                Assert.That(resText.Stdout, Does.Contain("Validation passed: no errors found."));
                Assert.That(resText.Stdout, Does.Contain("[issues] "));

                var resJson = RunCli(exe, $"validate \"{dirtyDoc}\" --json");
                Assert.That(resJson.ExitCode, Is.EqualTo(0));
                var resEnv = JsonNode.Parse(resJson.Stdout)!.AsObject();
                Assert.That(resEnv["success"]!.GetValue<bool>(), Is.True);
                Assert.That(resEnv["warnings"]!.AsArray()[0]!["code"]!.GetValue<string>(), Is.EqualTo("document_issues"));
            }
            finally
            {
                RunCli(exe, $"close \"{dirtyDoc}\"");
            }

            // Screenshot mode: stdout stays strictly PNG path; stderr / JSON warnings carry issues summary
            var shotOut = Path.Combine(tmpDir, "shot.png");
            var shotText = RunCli(exe, $"view \"{dirtyDoc}\" screenshot --out \"{shotOut}\"");
            if (shotText.ExitCode == 0)
            {
                Assert.That(shotText.Stdout.Trim(), Is.EqualTo(Path.GetFullPath(shotOut)));
                Assert.That(shotText.Stderr, Does.Contain("[issues] "));

                var shotJson = RunCli(exe, $"view \"{dirtyDoc}\" screenshot --out \"{shotOut}\" --json");
                Assert.That(shotJson.ExitCode, Is.EqualTo(0));
                var shotEnv = JsonNode.Parse(shotJson.Stdout)!.AsObject();
                Assert.That(shotEnv["success"]!.GetValue<bool>(), Is.True);
                Assert.That(shotEnv["data"]!.GetValue<string>(), Is.EqualTo(Path.GetFullPath(shotOut)));
                Assert.That(shotEnv["warnings"]!.AsArray()[0]!["code"]!.GetValue<string>(), Is.EqualTo("document_issues"));
            }
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    private static string? FindOfficeCliBinary()
    {
        var exeName = OperatingSystem.IsWindows() ? "officecli.exe" : "officecli";
        var baseDir = AppContext.BaseDirectory;
        var repoRoot = Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", "..", ".."));
        var rid = System.Runtime.InteropServices.RuntimeInformation.RuntimeIdentifier;
        var candidates = new[]
        {
            Path.Combine(repoRoot, "src", "officecli", "bin", "Debug", "net10.0", rid, exeName),
            Path.Combine(repoRoot, "src", "officecli", "bin", "Release", "net10.0", rid, exeName),
            Path.Combine(baseDir, exeName),
        };
        return candidates.FirstOrDefault(File.Exists);
    }

    private static (int ExitCode, string Stdout, string Stderr) RunCli(string target, string args)
    {
        var isDll = target.EndsWith(".dll", StringComparison.OrdinalIgnoreCase);
        var dotnetExe = Environment.GetEnvironmentVariable("DOTNET_HOST_PATH");
        if (string.IsNullOrEmpty(dotnetExe))
        {
            var homeDotnet = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".dotnet", "dotnet");
            dotnetExe = File.Exists(homeDotnet) ? homeDotnet : "dotnet";
        }
        var psi = new ProcessStartInfo
        {
            FileName = isDll ? dotnetExe : target,
            Arguments = isDll ? $"\"{target}\" {args}" : args,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true
        };
        if (!string.IsNullOrEmpty(dotnetExe) && Path.IsPathRooted(dotnetExe))
        {
            var dotnetDir = Path.GetDirectoryName(dotnetExe);
            if (!string.IsNullOrEmpty(dotnetDir))
            {
                psi.Environment["DOTNET_ROOT"] = dotnetDir;
                var curPath = Environment.GetEnvironmentVariable("PATH") ?? "";
                psi.Environment["PATH"] = dotnetDir + Path.PathSeparator + curPath;
            }
        }
        using var proc = Process.Start(psi)!;
        var stdout = proc.StandardOutput.ReadToEnd();
        var stderr = proc.StandardError.ReadToEnd();
        proc.WaitForExit();
        return (proc.ExitCode, stdout, stderr);
    }
}
