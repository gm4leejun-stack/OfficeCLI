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
}
