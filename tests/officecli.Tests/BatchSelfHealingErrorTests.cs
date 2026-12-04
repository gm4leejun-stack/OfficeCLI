// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text.Json;
using System.Text.Json.Nodes;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeCli.Handlers;

namespace OfficeCli.Tests;

[TestFixture]
public class BatchSelfHealingErrorTests
{
    private static string CreateEmptyXlsx()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-batch-hint-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        var path = Path.Combine(tmpDir, "book.xlsx");
        using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();
            var wsPart = wbPart.AddNewPart<WorksheetPart>();
            wsPart.Worksheet = new Worksheet(new SheetData());
            var sheets = wbPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
            wbPart.Workbook.Save();
        }
        return path;
    }

    [Test]
    public void BatchErrors_PopulateSelfHealingSuggestionAndValidValuesInJson()
    {
        var path = CreateEmptyXlsx();
        try
        {
            using var handler = new ExcelHandler(path, editable: true);
            var items = new List<BatchItem>
            {
                // 1. Unknown command verb -> validValues + suggestion
                new() { Command = "update_cell", Path = "/Sheet1/A1" },
                // 2. Missing required 'parent' on 'add' -> required fields schema hint
                new() { Command = "add", Type = "sheet" },
                // 3. Duplicate sheet name -> recovery suggestion
                new() { Command = "add", Parent = "/", Type = "sheet", Props = new Dictionary<string, string> { ["name"] = "Sheet1" } }
            };

            var results = CommandBuilder.ApplyBatchItems(handler, items, stopOnError: false, json: true);
            Assert.That(results.Count, Is.EqualTo(3));

            var json = JsonSerializer.Serialize(results, BatchJsonContext.Default.ListBatchResult);
            var arr = JsonNode.Parse(json)!.AsArray();

            // Unknown command
            Assert.That(arr[0]!["success"]!.GetValue<bool>(), Is.False);
            Assert.That(arr[0]!["suggestion"]!.GetValue<string>(), Does.Contain("\"command\""));
            var validCmds = arr[0]!["validValues"]!.AsArray().Select(n => n!.GetValue<string>()).ToList();
            Assert.That(validCmds, Does.Contain("set"));
            Assert.That(validCmds, Does.Contain("add"));

            // Missing required field on add
            Assert.That(arr[1]!["success"]!.GetValue<bool>(), Is.False);
            Assert.That(arr[1]!["suggestion"]!.GetValue<string>(), Does.Contain("\"parent\""));

            // Duplicate sheet name
            Assert.That(arr[2]!["success"]!.GetValue<bool>(), Is.False);
            Assert.That(arr[2]!["suggestion"]!.GetValue<string>(), Does.Contain("already exists"));
        }
        finally
        {
            try { Directory.Delete(Path.GetDirectoryName(path)!, true); } catch { }
        }
    }
}
