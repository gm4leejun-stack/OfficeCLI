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
        Assert.That(line, Does.Contain("Top: Duplicate styleId (2 occurrences); Body paragraph missing first-line indent (x3); Empty paragraph (x2); +1 more type(s)."));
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
        // Severity-first ordering: Error precedes higher-count Warnings
        Assert.That(top[0]!["message"]!.GetValue<string>(), Is.EqualTo("Duplicate styleId (2 occurrences)"));
        Assert.That(top[0]!["count"]!.GetValue<int>(), Is.EqualTo(1));
        Assert.That(top[1]!["message"]!.GetValue<string>(), Is.EqualTo("Body paragraph missing first-line indent"));
        Assert.That(top[1]!["count"]!.GetValue<int>(), Is.EqualTo(3));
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

    [Test]
    public void ExcelViewAsIssues_DetectsChartDataOverlap_ChartOverlap_AndMissingSeriesTitle()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-chart-issues-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = Path.Combine(tmpDir, "charts.xlsx");
            using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Create(
                xlsxPath, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook();
                var wsPart = wbPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
                var sheetData = new DocumentFormat.OpenXml.Spreadsheet.SheetData();
                var row1 = new DocumentFormat.OpenXml.Spreadsheet.Row { RowIndex = 1 };
                row1.Append(
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A1", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Cat")) },
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "B1", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Val")) }
                );
                var row2 = new DocumentFormat.OpenXml.Spreadsheet.Row { RowIndex = 2 };
                row2.Append(
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A2", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("X")) },
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "B2", CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("42") }
                );
                sheetData.Append(row1, row2);
                wsPart.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(sheetData);

                var drawingsPart = wsPart.AddNewPart<DocumentFormat.OpenXml.Packaging.DrawingsPart>();
                var drawing = new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing();

                for (int i = 0; i < 2; i++)
                {
                    var chartPart = drawingsPart.AddNewPart<DocumentFormat.OpenXml.Packaging.ChartPart>();
                    var ser = new DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries(
                        new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
                        new DocumentFormat.OpenXml.Drawing.Charts.Order { Val = 0U }
                    );
                    chartPart.ChartSpace = new DocumentFormat.OpenXml.Drawing.Charts.ChartSpace(
                        new DocumentFormat.OpenXml.Drawing.Charts.Chart(
                            new DocumentFormat.OpenXml.Drawing.Charts.PlotArea(
                                new DocumentFormat.OpenXml.Drawing.Charts.BarChart(ser)
                            )
                        )
                    );
                    var rId = drawingsPart.GetIdOfPart(chartPart);
                    var anchor = new DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor(
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.FromMarker(
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.ToMarker(
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId("4"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId("8"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.GraphicFrame(
                            new DocumentFormat.OpenXml.Drawing.Graphic(
                                new DocumentFormat.OpenXml.Drawing.GraphicData(
                                    new DocumentFormat.OpenXml.Drawing.Charts.ChartReference { Id = rId }
                                ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                            )
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.ClientData()
                    );
                    drawing.Append(anchor);
                }

                drawingsPart.WorksheetDrawing = drawing;
                wsPart.Worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = wsPart.GetIdOfPart(drawingsPart) });
                var sheets = wbPart.Workbook.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Sheets());
                sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new OfficeCli.Handlers.ExcelHandler(xlsxPath, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsData), Is.True);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsChart), Is.True);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartSeriesMissingTitle), Is.True);

            // Verify subtype filter + limit=1 doesn't get starved by earlier subtypes
            var onlyMissingTitle = handler.ViewAsIssues(IssueSubtypes.ChartSeriesMissingTitle, limit: 1);
            Assert.That(onlyMissingTitle.Count, Is.EqualTo(1));
            Assert.That(onlyMissingTitle[0].Subtype, Is.EqualTo(IssueSubtypes.ChartSeriesMissingTitle));

            // Verify IssuesSummary surfaces these issues for validate / screenshot
            var summaryLine = IssuesSummary.FormatLine(issues, xlsxPath);
            Assert.That(summaryLine, Does.StartWith("[issues] "));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void ExcelViewAsIssues_CleanNonOverlappingTitledCharts_ReportsNoChartIssues()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-chart-clean-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = Path.Combine(tmpDir, "clean_charts.xlsx");
            using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Create(
                xlsxPath, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook();
                var wsPart = wbPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
                var sheetData = new DocumentFormat.OpenXml.Spreadsheet.SheetData();
                var row1 = new DocumentFormat.OpenXml.Spreadsheet.Row { RowIndex = 1 };
                row1.Append(
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A1", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Cat")) },
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "B1", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Val")) }
                );
                var row2 = new DocumentFormat.OpenXml.Spreadsheet.Row { RowIndex = 2 };
                row2.Append(
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A2", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString, InlineString = new DocumentFormat.OpenXml.Spreadsheet.InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("X")) },
                    new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "B2", CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("42") }
                );
                sheetData.Append(row1, row2);
                wsPart.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(sheetData);

                var drawingsPart = wsPart.AddNewPart<DocumentFormat.OpenXml.Packaging.DrawingsPart>();
                var drawing = new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing();

                // Chart 1: D1:G8 (cols 3..6, rows 0..7), Chart 2: H1:K8 (cols 7..10, rows 0..7) — adjacent, not overlapping data (A1:B2) or each other
                (int c1, int c2)[] placements = { (3, 7), (7, 11) };
                foreach (var (c1, c2) in placements)
                {
                    var chartPart = drawingsPart.AddNewPart<DocumentFormat.OpenXml.Packaging.ChartPart>();
                    var ser = new DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries(
                        new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
                        new DocumentFormat.OpenXml.Drawing.Charts.Order { Val = 0U },
                        new DocumentFormat.OpenXml.Drawing.Charts.SeriesText(
                            new DocumentFormat.OpenXml.Drawing.Charts.NumericValue("Val")
                        )
                    );
                    chartPart.ChartSpace = new DocumentFormat.OpenXml.Drawing.Charts.ChartSpace(
                        new DocumentFormat.OpenXml.Drawing.Charts.Chart(
                            new DocumentFormat.OpenXml.Drawing.Charts.PlotArea(
                                new DocumentFormat.OpenXml.Drawing.Charts.BarChart(ser)
                            )
                        )
                    );
                    var rId = drawingsPart.GetIdOfPart(chartPart);
                    var anchor = new DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor(
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.FromMarker(
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId(c1.ToString()),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.ToMarker(
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId(c2.ToString()),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId("8"),
                            new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.GraphicFrame(
                            new DocumentFormat.OpenXml.Drawing.Graphic(
                                new DocumentFormat.OpenXml.Drawing.GraphicData(
                                    new DocumentFormat.OpenXml.Drawing.Charts.ChartReference { Id = rId }
                                ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                            )
                        ),
                        new DocumentFormat.OpenXml.Drawing.Spreadsheet.ClientData()
                    );
                    drawing.Append(anchor);
                }

                drawingsPart.WorksheetDrawing = drawing;
                wsPart.Worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = wsPart.GetIdOfPart(drawingsPart) });
                var sheets = wbPart.Workbook.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Sheets());
                sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new OfficeCli.Handlers.ExcelHandler(xlsxPath, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsData), Is.False);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsChart), Is.False);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartSeriesMissingTitle), Is.False);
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
