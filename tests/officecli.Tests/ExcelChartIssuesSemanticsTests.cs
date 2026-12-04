// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using OfficeCli.Core;
using OfficeCli.Handlers;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeCli.Tests;

[TestFixture]
public class ExcelChartIssuesSemanticsTests
{
    [Test]
    public void PieAndDoughnutChartsWithoutSeriesTitle_ReportNoMissingTitleIssue()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-pie-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "pie.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                wsPart.Worksheet = new Worksheet(new SheetData());

                var dp = wsPart.AddNewPart<DrawingsPart>();
                var drawing = new Xdr.WorksheetDrawing();

                // Pie chart without <c:tx> — legend shows category names, not series title
                var piePart = dp.AddNewPart<ChartPart>();
                piePart.ChartSpace = new C.ChartSpace(
                    new C.Chart(
                        new C.PlotArea(
                            new C.PieChart(
                                new C.PieChartSeries(
                                    new C.Index { Val = 0U },
                                    new C.Order { Val = 0U }
                                )
                            )
                        )
                    )
                );
                drawing.Append(MakeTwoCellChartAnchor(dp.GetIdOfPart(piePart), 0, 0, 4, 8));

                // Doughnut chart without <c:tx>
                var donutPart = dp.AddNewPart<ChartPart>();
                donutPart.ChartSpace = new C.ChartSpace(
                    new C.Chart(
                        new C.PlotArea(
                            new C.DoughnutChart(
                                new C.PieChartSeries(
                                    new C.Index { Val = 0U },
                                    new C.Order { Val = 0U }
                                )
                            )
                        )
                    )
                );
                drawing.Append(MakeTwoCellChartAnchor(dp.GetIdOfPart(donutPart), 6, 0, 10, 8));

                dp.WorksheetDrawing = drawing;
                wsPart.Worksheet.Append(new Drawing { Id = wsPart.GetIdOfPart(dp) });
                var sheets = wbPart.Workbook.AppendChild(new Sheets());
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new ExcelHandler(path, editable: false);
            var issues = handler.ViewAsIssues(IssueSubtypes.ChartSeriesMissingTitle);
            Assert.That(issues, Is.Empty);
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void AbsoluteAnchorChart_OverlappingDataAndChart_IsDetected()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-abs-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "abs.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();
                var row1 = new Row { RowIndex = 1 };
                row1.Append(new Cell
                {
                    CellReference = "A1",
                    DataType = CellValues.InlineString,
                    InlineString = new InlineString(new Text("Revenue"))
                });
                sheetData.Append(row1);
                wsPart.Worksheet = new Worksheet(sheetData);

                var dp = wsPart.AddNewPart<DrawingsPart>();
                var drawing = new Xdr.WorksheetDrawing();

                for (int i = 0; i < 2; i++)
                {
                    var cp = dp.AddNewPart<ChartPart>();
                    cp.ChartSpace = new C.ChartSpace(
                        new C.Chart(
                            new C.PlotArea(
                                new C.BarChart(
                                    new C.BarChartSeries(
                                        new C.Index { Val = 0U },
                                        new C.Order { Val = 0U },
                                        new C.SeriesText(new C.NumericValue("Rev"))
                                    )
                                )
                            )
                        )
                    );
                    var rId = dp.GetIdOfPart(cp);
                    drawing.Append(new Xdr.AbsoluteAnchor(
                        new Xdr.Position { X = 0L, Y = 0L },
                        new Xdr.Extent { Cx = 2400000L, Cy = 1500000L },
                        new Xdr.GraphicFrame(
                            new DocumentFormat.OpenXml.Drawing.Graphic(
                                new DocumentFormat.OpenXml.Drawing.GraphicData(
                                    new C.ChartReference { Id = rId }
                                ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                            )
                        ),
                        new Xdr.ClientData()
                    ));
                }

                dp.WorksheetDrawing = drawing;
                wsPart.Worksheet.Append(new Drawing { Id = wsPart.GetIdOfPart(dp) });
                var sheets = wbPart.Workbook.AppendChild(new Sheets());
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new ExcelHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsData), Is.True);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.ChartOverlapsChart), Is.True);
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void OneCellAnchor_WithWideCustomColumn_DoesNotFalsePositiveOverlapNextColumn()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-wide-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "wide.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                var cols = new Columns(new Column { Min = 1U, Max = 1U, Width = 50.0, CustomWidth = true });
                var sheetData = new SheetData();
                var row1 = new Row { RowIndex = 1 };
                // Data is in B1; Column A is 50 chars wide (~262pt), chart is 200pt wide anchored at A1 -> stays inside col A!
                row1.Append(new Cell
                {
                    CellReference = "B1",
                    DataType = CellValues.InlineString,
                    InlineString = new InlineString(new Text("NextCol"))
                });
                sheetData.Append(row1);
                wsPart.Worksheet = new Worksheet(cols, sheetData);

                var dp = wsPart.AddNewPart<DrawingsPart>();
                var cp = dp.AddNewPart<ChartPart>();
                cp.ChartSpace = new C.ChartSpace(
                    new C.Chart(
                        new C.PlotArea(
                            new C.BarChart(
                                new C.BarChartSeries(
                                    new C.Index { Val = 0U },
                                    new C.Order { Val = 0U },
                                    new C.SeriesText(new C.NumericValue("S1"))
                                )
                            )
                        )
                    )
                );
                var rId = dp.GetIdOfPart(cp);
                dp.WorksheetDrawing = new Xdr.WorksheetDrawing(
                    new Xdr.OneCellAnchor(
                        new Xdr.FromMarker(
                            new Xdr.ColumnId("0"),
                            new Xdr.ColumnOffset("0"),
                            new Xdr.RowId("0"),
                            new Xdr.RowOffset("0")
                        ),
                        new Xdr.Extent { Cx = 200L * 12700L, Cy = 100L * 12700L }, // 200pt x 100pt
                        new Xdr.GraphicFrame(
                            new DocumentFormat.OpenXml.Drawing.Graphic(
                                new DocumentFormat.OpenXml.Drawing.GraphicData(
                                    new C.ChartReference { Id = rId }
                                ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                            )
                        ),
                        new Xdr.ClientData()
                    )
                );

                wsPart.Worksheet.Append(new Drawing { Id = wsPart.GetIdOfPart(dp) });
                var sheets = wbPart.Workbook.AppendChild(new Sheets());
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new ExcelHandler(path, editable: false);
            var issues = handler.ViewAsIssues(IssueSubtypes.ChartOverlapsData);
            Assert.That(issues, Is.Empty);
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void ChartSeriesValueRange_TextOnlyColumn_ReportsNonNumericValues_NumericColumnIsClean()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-xlsx-nonnum-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "nonnum.xlsx");
            using (var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                var wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Workbook();
                var wsPart = wbPart.AddNewPart<WorksheetPart>();
                var sheetData = new SheetData();

                // Column A = text labels (Jan, Feb, Mar), Column B = numeric values (100, 200, 300)
                string[] months = ["Month", "Jan", "Feb", "Mar"];
                string[] vals = ["Sales", "100", "200", "300"];
                for (uint r = 1; r <= 4; r++)
                {
                    var row = new Row { RowIndex = r };
                    row.Append(new Cell
                    {
                        CellReference = $"A{r}",
                        DataType = CellValues.InlineString,
                        InlineString = new InlineString(new Text(months[r - 1]))
                    });
                    if (r == 1)
                    {
                        row.Append(new Cell
                        {
                            CellReference = $"B{r}",
                            DataType = CellValues.InlineString,
                            InlineString = new InlineString(new Text(vals[r - 1]))
                        });
                    }
                    else
                    {
                        row.Append(new Cell
                        {
                            CellReference = $"B{r}",
                            CellValue = new CellValue(vals[r - 1])
                        });
                    }
                    sheetData.Append(row);
                }
                wsPart.Worksheet = new Worksheet(sheetData);

                var dp = wsPart.AddNewPart<DrawingsPart>();
                var drawing = new Xdr.WorksheetDrawing();

                // Chart 1: Series 1 mistakenly binds <c:val> to text column A2:A4; Series 2 binds to numeric B2:B4
                var cp = dp.AddNewPart<ChartPart>();
                cp.ChartSpace = new C.ChartSpace(
                    new C.Chart(
                        new C.PlotArea(
                            new C.LineChart(
                                new C.LineChartSeries(
                                    new C.Index { Val = 0U },
                                    new C.Order { Val = 0U },
                                    new C.SeriesText(new C.NumericValue("Bad Series")),
                                    new C.Values(new C.NumberReference(new C.Formula("Sheet1!$A$2:$A$4")))
                                ),
                                new C.LineChartSeries(
                                    new C.Index { Val = 1U },
                                    new C.Order { Val = 1U },
                                    new C.SeriesText(new C.NumericValue("Good Series")),
                                    new C.Values(new C.NumberReference(new C.Formula("Sheet1!$B$2:$B$4")))
                                )
                            )
                        )
                    )
                );
                drawing.Append(MakeTwoCellChartAnchor(dp.GetIdOfPart(cp), 4, 0, 10, 10));

                dp.WorksheetDrawing = drawing;
                wsPart.Worksheet.Append(new Drawing { Id = wsPart.GetIdOfPart(dp) });
                var sheets = wbPart.Workbook.AppendChild(new Sheets());
                sheets.Append(new Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Sheet1" });
                wbPart.Workbook.Save();
            }

            using var handler = new ExcelHandler(path, editable: false);
            var issues = handler.ViewAsIssues(IssueSubtypes.ChartSeriesNonNumericValues);
            Assert.That(issues.Count, Is.EqualTo(1));
            Assert.That(issues[0].Path, Is.EqualTo("/Sheet1/chart[1]/series[1]"));
            Assert.That(issues[0].Message, Does.Contain("Sheet1!$A$2:$A$4"));
            Assert.That(issues[0].Context, Does.Contain("Jan"));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    private static Xdr.TwoCellAnchor MakeTwoCellChartAnchor(string rId, int c1, int r1, int c2, int r2) =>
        new(
            new Xdr.FromMarker(
                new Xdr.ColumnId(c1.ToString()),
                new Xdr.ColumnOffset("0"),
                new Xdr.RowId(r1.ToString()),
                new Xdr.RowOffset("0")
            ),
            new Xdr.ToMarker(
                new Xdr.ColumnId(c2.ToString()),
                new Xdr.ColumnOffset("0"),
                new Xdr.RowId(r2.ToString()),
                new Xdr.RowOffset("0")
            ),
            new Xdr.GraphicFrame(
                new DocumentFormat.OpenXml.Drawing.Graphic(
                    new DocumentFormat.OpenXml.Drawing.GraphicData(
                        new C.ChartReference { Id = rId }
                    ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                )
            ),
            new Xdr.ClientData()
        );
}
