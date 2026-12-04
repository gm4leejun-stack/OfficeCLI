// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeCli.Core;
using OfficeCli.Handlers;

namespace OfficeCli.Tests;

[TestFixture]
public class ExcelPrecisionAndRefreshTests
{
    [Test]
    public void GeneralPrecisionLoss_AggregatesMultiCellColumnRange_PreservesSingleCellPath()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-prec-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "prec.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();

                // Column A: 1 cell with 13 digits -> single-cell path /Sheet1/A2
                // Column B: 5 cells with 13 digits -> aggregated range /Sheet1/B2:B6
                for (uint r = 2; r <= 6; r++)
                {
                    var row = new Row { RowIndex = r };
                    if (r == 2)
                        row.Append(new Cell { CellReference = "A2", CellValue = new CellValue("1234567890123") });
                    row.Append(new Cell { CellReference = $"B{r}", CellValue = new CellValue((1234567890120L + r).ToString()) });
                    sheetData.Append(row);
                }

                wsPart.Worksheet = new Worksheet(sheetData);
                var sheets = wbPart.Workbook.AppendChild(new Sheets());
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new ExcelHandler(path, editable: false);
            var issues = handler.ViewAsIssues(IssueSubtypes.GeneralPrecisionLoss);

            Assert.That(issues.Count, Is.EqualTo(2));
            Assert.That(issues[0].Path, Is.EqualTo("/Sheet1/A2"));
            Assert.That(issues[1].Path, Is.EqualTo("/Sheet1/B2:B6"));
            Assert.That(issues[1].Message, Does.Contain("5 cells in Sheet1!B2:B6"));
            Assert.That(issues[1].Context, Does.Contain("count=5"));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void RefreshAllFormulaCaches_ResolvesChainedCrossSheetFormulas_AndPreservesUnsupported()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-refresh-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "refresh.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var sheets = wbPart.Workbook.AppendChild(new Sheets());

                // Sheet1: Data + SUM with missing <v>
                var ws1Part = wbPart.AddNewPart<WorksheetPart>();
                var sd1 = new SheetData(
                    new Row(
                        new Cell { CellReference = "A1", CellValue = new CellValue("10") },
                        new Cell { CellReference = "A2", CellValue = new CellValue("20") }
                    ) { RowIndex = 1 },
                    new Row(
                        new Cell { CellReference = "A3", CellFormula = new CellFormula("SUM(A1:A2)") } // missing <v>
                    ) { RowIndex = 3 }
                );
                // Put A2 on row 2 properly
                sd1.RemoveAllChildren();
                sd1.Append(
                    new Row(new Cell { CellReference = "A1", CellValue = new CellValue("10") }) { RowIndex = 1 },
                    new Row(new Cell { CellReference = "A2", CellValue = new CellValue("20") }) { RowIndex = 2 },
                    new Row(new Cell { CellReference = "A3", CellFormula = new CellFormula("SUM(A1:A2)") }) { RowIndex = 3 }
                );
                ws1Part.Worksheet = new Worksheet(sd1);
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(ws1Part), SheetId = 1U, Name = "Data" });

                // Sheet2: Summary referencing Data!A3 with stale <v>999</v>, plus unsupported custom fn with <v>42</v>
                var ws2Part = wbPart.AddNewPart<WorksheetPart>();
                var sd2 = new SheetData(
                    new Row(
                        new Cell { CellReference = "B1", CellFormula = new CellFormula("Data!A3*2"), CellValue = new CellValue("999") },
                        new Cell { CellReference = "B2", CellFormula = new CellFormula("UNSUPPORTED_CUSTOM_FN(1)"), CellValue = new CellValue("42") }
                    ) { RowIndex = 1 }
                );
                ws2Part.Worksheet = new Worksheet(sd2);
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(ws2Part), SheetId = 2U, Name = "Summary" });
                wbPart.Workbook.Save();
            }

            using (var xl = new ExcelHandler(path, editable: true))
            {
                var summary = xl.RefreshAllFormulaCaches();
                Assert.That(summary.TotalFormulas, Is.EqualTo(3));
                Assert.That(summary.Updated, Is.EqualTo(2));
                Assert.That(summary.Skipped, Is.EqualTo(1));
            }

            // Re-open raw OpenXML to prove fresh <v> values were persisted to disk
            using (var verify = SpreadsheetDocument.Open(path, false))
            {
                var wbPart = verify.WorkbookPart!;
                var dataSheet = wbPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Data");
                var sumSheet = wbPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                var dataWs = ((WorksheetPart)wbPart.GetPartById(dataSheet.Id!)).Worksheet;
                var sumWs = ((WorksheetPart)wbPart.GetPartById(sumSheet.Id!)).Worksheet;

                var a3 = dataWs.Descendants<Cell>().First(c => c.CellReference == "A3");
                var b1 = sumWs.Descendants<Cell>().First(c => c.CellReference == "B1");
                var b2 = sumWs.Descendants<Cell>().First(c => c.CellReference == "B2");

                Assert.That(a3.CellValue?.Text, Is.EqualTo("30"));
                Assert.That(b1.CellValue?.Text, Is.EqualTo("60"));
                Assert.That(b2.CellValue?.Text, Is.EqualTo("42"), "Unsupported formula cache must be preserved untouched");
            }

            // Verify view issues reports zero unevaluated / stale formula issues
            using (var check = new ExcelHandler(path, editable: false))
            {
                Assert.That(check.ViewAsIssues(IssueSubtypes.FormulaNotEvaluated), Is.Empty);
                Assert.That(check.ViewAsIssues(IssueSubtypes.FormulaCacheStale), Is.Empty);
            }
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }
}
