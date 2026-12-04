// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using OfficeCli.Handlers;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using A = DocumentFormat.OpenXml.Drawing;
using S = DocumentFormat.OpenXml.Spreadsheet;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeCli.Tests;

[TestFixture]
public class ExcelHtmlAnchorPositionTests
{
    private record OverlayRect(
        string Kind,
        int FromCol,
        int FromRow,
        double LeftPt,
        double TopPt,
        double WidthPt,
        double HeightPt,
        string RawTag);

    private static List<OverlayRect> ExtractOverlayRects(string html)
    {
        var list = new List<OverlayRect>();
        var rx = new Regex(
            @"<div style=""position:absolute;left:(?<left>[0-9.]+)pt;top:(?<top>[0-9.]+)pt;width:(?<width>[0-9.]+)pt;height:(?<height>[0-9.]+)pt;[^""]*""\s+data-anchor-kind=""(?<kind>[^""]+)""\s+data-from-col=""(?<fc>\d+)""\s+data-from-row=""(?<fr>\d+)""[^>]*>",
            RegexOptions.Compiled);
        foreach (Match m in rx.Matches(html))
        {
            list.Add(new OverlayRect(
                Kind: m.Groups["kind"].Value,
                FromCol: int.Parse(m.Groups["fc"].Value, CultureInfo.InvariantCulture),
                FromRow: int.Parse(m.Groups["fr"].Value, CultureInfo.InvariantCulture),
                LeftPt: double.Parse(m.Groups["left"].Value, CultureInfo.InvariantCulture),
                TopPt: double.Parse(m.Groups["top"].Value, CultureInfo.InvariantCulture),
                WidthPt: double.Parse(m.Groups["width"].Value, CultureInfo.InvariantCulture),
                HeightPt: double.Parse(m.Groups["height"].Value, CultureInfo.InvariantCulture),
                RawTag: m.Value));
        }
        return list;
    }

    private static string AddBarChartPart(DrawingsPart drawingsPart, string title, string seriesName, double[] values)
    {
        var chartPart = drawingsPart.AddNewPart<ChartPart>();
        var catPoints = values.Select((_, idx) =>
            new C.StringPoint(new C.NumericValue($"Item {idx + 1}")) { Index = (uint)idx });
        var valPoints = values.Select((v, idx) =>
            new C.NumericPoint(new C.NumericValue(v.ToString(CultureInfo.InvariantCulture))) { Index = (uint)idx });

        var strLit = new C.StringLiteral(new C.PointCount { Val = (uint)values.Length });
        foreach (var pt in catPoints) strLit.Append(pt);

        var numLit = new C.NumberLiteral(
            new C.FormatCode("General"),
            new C.PointCount { Val = (uint)values.Length });
        foreach (var pt in valPoints) numLit.Append(pt);

        var ser = new C.BarChartSeries(
            new C.Index { Val = 0U },
            new C.Order { Val = 0U },
            new C.SeriesText(new C.NumericValue(seriesName)),
            new C.CategoryAxisData(strLit),
            new C.Values(numLit));

        var chartTitle = new C.Title(
            new C.ChartText(
                new C.RichText(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(new A.Run(new A.Text(title))))));

        chartPart.ChartSpace = new C.ChartSpace(
            new C.Chart(
                chartTitle,
                new C.PlotArea(
                    new C.BarChart(
                        new C.BarDirection { Val = C.BarDirectionValues.Column },
                        new C.BarGrouping { Val = C.BarGroupingValues.Clustered },
                        ser,
                        new C.AxisId { Val = 100U },
                        new C.AxisId { Val = 200U }),
                    new C.CategoryAxis(
                        new C.AxisId { Val = 100U },
                        new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
                        new C.AxisPosition { Val = C.AxisPositionValues.Bottom },
                        new C.CrossingAxis { Val = 200U }),
                    new C.ValueAxis(
                        new C.AxisId { Val = 200U },
                        new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }),
                        new C.AxisPosition { Val = C.AxisPositionValues.Left },
                        new C.CrossingAxis { Val = 100U }))));

        return drawingsPart.GetIdOfPart(chartPart);
    }

    private static XDR.GraphicFrame BuildChartGraphicFrame(string rId, uint id, string name) =>
        new(
            new XDR.NonVisualGraphicFrameProperties(
                new XDR.NonVisualDrawingProperties { Id = id, Name = name },
                new XDR.NonVisualGraphicFrameDrawingProperties()),
            new XDR.Transform(
                new A.Offset { X = 0L, Y = 0L },
                new A.Extents { Cx = 0L, Cy = 0L }),
            new A.Graphic(
                new A.GraphicData(
                    new C.ChartReference { Id = rId })
                { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }));

    private static string CreateWorkbook(string dir, string fileName, Action<WorksheetPart, DrawingsPart> populate)
    {
        var xlsxPath = Path.Combine(dir, fileName);
        using var doc = SpreadsheetDocument.Create(xlsxPath, SpreadsheetDocumentType.Workbook);
        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new S.Workbook();
        var wsPart = wbPart.AddNewPart<WorksheetPart>();
        wsPart.Worksheet = new S.Worksheet(new S.SheetData());
        var drawingsPart = wsPart.AddNewPart<DrawingsPart>();
        drawingsPart.WorksheetDrawing = new XDR.WorksheetDrawing();

        populate(wsPart, drawingsPart);

        wsPart.Worksheet.Append(new S.Drawing { Id = wsPart.GetIdOfPart(drawingsPart) });
        var sheets = wbPart.Workbook.AppendChild(new S.Sheets());
        sheets.Append(new S.Sheet { Id = wbPart.GetIdOfPart(wsPart), SheetId = 1U, Name = "Experiments" });
        wbPart.Workbook.Save();
        return xlsxPath;
    }

    private static void PopulateDataRows(S.SheetData sheetData, int rowCount)
    {
        for (uint r = 1; r <= rowCount; r++)
        {
            var row = new S.Row { RowIndex = r };
            row.Append(
                new S.Cell { CellReference = $"A{r}", DataType = S.CellValues.InlineString, InlineString = new S.InlineString(new S.Text(r == 1 ? "Dataset" : $"Set-{r}")) },
                new S.Cell { CellReference = $"B{r}", CellValue = new S.CellValue((r * 10).ToString(CultureInfo.InvariantCulture)) },
                new S.Cell { CellReference = $"C{r}", CellValue = new S.CellValue((r * 20).ToString(CultureInfo.InvariantCulture)) });
            sheetData.Append(row);
        }
    }

    [Test]
    public void OneCellAnchor_MultipleChartsBelowData_PositionAtAnchoredCellsWithoutOverlap()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-onecell-multi-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = CreateWorkbook(tmpDir, "multi_onecell.xlsx", (wsPart, dp) =>
            {
                PopulateDataRows(wsPart.Worksheet!.GetFirstChild<S.SheetData>()!, rowCount: 6);

                // Chart 1 at A9 (col=0, row=8), 5400000 x 2700000 EMU (425.2pt x 212.6pt)
                var rId1 = AddBarChartPart(dp, "Accuracy", "Acc", [78.4, 83.2, 89.6]);
                dp.WorksheetDrawing!.Append(new XDR.OneCellAnchor(
                    new XDR.FromMarker(
                        new XDR.ColumnId("0"), new XDR.ColumnOffset("0"),
                        new XDR.RowId("8"), new XDR.RowOffset("0")),
                    new XDR.Extent { Cx = 5400000L, Cy = 2700000L },
                    BuildChartGraphicFrame(rId1, 1U, "Chart 1"),
                    new XDR.ClientData()));

                // Chart 2 at A27 (col=0, row=26), 5400000 x 2700000 EMU (425.2pt x 212.6pt)
                var rId2 = AddBarChartPart(dp, "Latency", "Lat", [165, 138, 102]);
                dp.WorksheetDrawing.Append(new XDR.OneCellAnchor(
                    new XDR.FromMarker(
                        new XDR.ColumnId("0"), new XDR.ColumnOffset("0"),
                        new XDR.RowId("26"), new XDR.RowOffset("0")),
                    new XDR.Extent { Cx = 5400000L, Cy = 2700000L },
                    BuildChartGraphicFrame(rId2, 2U, "Chart 2"),
                    new XDR.ClientData()));
            });

            using var handler = new ExcelHandler(xlsxPath, editable: false);
            var html = handler.ViewAsHtml();
            var overlays = ExtractOverlayRects(html);

            Assert.That(overlays.Count, Is.EqualTo(2));

            // Header row = 18pt, default row height = 15pt, row header col = 30pt.
            // Data rows 1..6 occupy top 18..108pt.
            var c1 = overlays[0];
            var c2 = overlays[1];

            Assert.That(c1.Kind, Is.EqualTo("oneCell"));
            Assert.That(c1.FromCol, Is.EqualTo(0));
            Assert.That(c1.FromRow, Is.EqualTo(8));
            Assert.That(c1.LeftPt, Is.EqualTo(30.0).Within(0.1));
            Assert.That(c1.TopPt, Is.EqualTo(18.0 + 8 * 15.0).Within(0.1)); // 138pt
            Assert.That(c1.WidthPt, Is.EqualTo(5400000.0 / 12700.0).Within(0.1)); // 425.2pt
            Assert.That(c1.HeightPt, Is.EqualTo(2700000.0 / 12700.0).Within(0.1)); // 212.6pt

            Assert.That(c2.Kind, Is.EqualTo("oneCell"));
            Assert.That(c2.FromCol, Is.EqualTo(0));
            Assert.That(c2.FromRow, Is.EqualTo(26));
            Assert.That(c2.LeftPt, Is.EqualTo(30.0).Within(0.1));
            Assert.That(c2.TopPt, Is.EqualTo(18.0 + 26 * 15.0).Within(0.1)); // 408pt
            Assert.That(c2.WidthPt, Is.EqualTo(5400000.0 / 12700.0).Within(0.1));
            Assert.That(c2.HeightPt, Is.EqualTo(2700000.0 / 12700.0).Within(0.1));

            // Non-overlap invariants: data bottom (108pt) < chart1 top (138pt),
            // chart1 bottom (~350.6pt) < chart2 top (408pt).
            double dataBottomPt = 18.0 + 6 * 15.0;
            Assert.That(c1.TopPt, Is.GreaterThan(dataBottomPt));
            Assert.That(c1.TopPt + c1.HeightPt, Is.LessThan(c2.TopPt));

            // Grid must expand to cover Chart 2's bottom row (~row 41) so full-page
            // screenshots and row headers extend beneath both charts.
            Assert.That(html, Does.Contain("data-row=\"0-41\""));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void OneCellAnchor_WithOffsetsAndCustomRowColSizes_ComputesExactCoordinates()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-onecell-off-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = CreateWorkbook(tmpDir, "onecell_offsets.xlsx", (wsPart, dp) =>
            {
                // Explicit column widths: col 1 = 20 chars, col 2 = 10 chars
                var cols = new S.Columns(
                    new S.Column { Min = 1U, Max = 1U, Width = 20, CustomWidth = true },
                    new S.Column { Min = 2U, Max = 2U, Width = 10, CustomWidth = true });
                wsPart.Worksheet!.InsertBefore(cols, wsPart.Worksheet.GetFirstChild<S.SheetData>()!);

                // Custom height on row 1 (30pt) and row 2 (20pt); rows 3-4 default (15pt)
                var sheetData = wsPart.Worksheet.GetFirstChild<S.SheetData>()!;
                sheetData.Append(
                    new S.Row(new S.Cell { CellReference = "A1", CellValue = new S.CellValue("1") }) { RowIndex = 1, Height = 30, CustomHeight = true },
                    new S.Row(new S.Cell { CellReference = "A2", CellValue = new S.CellValue("2") }) { RowIndex = 2, Height = 20, CustomHeight = true });

                // Anchor at C5 (col=2, row=4) with colOff=127000 EMU (10pt), rowOff=63500 EMU (5pt)
                var rId = AddBarChartPart(dp, "Offset Chart", "S1", [10, 20]);
                dp.WorksheetDrawing!.Append(new XDR.OneCellAnchor(
                    new XDR.FromMarker(
                        new XDR.ColumnId("2"), new XDR.ColumnOffset("127000"),
                        new XDR.RowId("4"), new XDR.RowOffset("63500")),
                    new XDR.Extent { Cx = 3810000L, Cy = 1905000L }, // 300pt x 150pt
                    BuildChartGraphicFrame(rId, 1U, "Chart 1"),
                    new XDR.ClientData()));
            });

            using var handler = new ExcelHandler(xlsxPath, editable: false);
            var html = handler.ViewAsHtml();
            var overlays = ExtractOverlayRects(html);

            Assert.That(overlays.Count, Is.EqualTo(1));
            var c = overlays[0];

            double colWidthCharToPt = 7.0017 * 0.75;
            double expectedLeft = 30.0 + (20.0 + 10.0) * colWidthCharToPt + 10.0;
            double expectedTop = 18.0 + 30.0 + 20.0 + 15.0 + 15.0 + 5.0; // 103pt

            Assert.That(c.Kind, Is.EqualTo("oneCell"));
            Assert.That(c.FromCol, Is.EqualTo(2));
            Assert.That(c.FromRow, Is.EqualTo(4));
            Assert.That(c.LeftPt, Is.EqualTo(expectedLeft).Within(0.1));
            Assert.That(c.TopPt, Is.EqualTo(expectedTop).Within(0.1));
            Assert.That(c.WidthPt, Is.EqualTo(300.0).Within(0.1));
            Assert.That(c.HeightPt, Is.EqualTo(150.0).Within(0.1));
            Assert.That(c.RawTag, Does.Contain("data-from-col-off=\"10\""));
            Assert.That(c.RawTag, Does.Contain("data-from-row-off=\"5\""));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void TwoCellAnchor_And_AbsoluteAnchor_ComputeExactCoordinatesAndSizes()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-anchors-mixed-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = CreateWorkbook(tmpDir, "mixed_anchors.xlsx", (wsPart, dp) =>
            {
                PopulateDataRows(wsPart.Worksheet!.GetFirstChild<S.SheetData>()!, rowCount: 3);

                // TwoCellAnchor: from (col=1, colOff=127000=10pt, row=5, rowOff=63500=5pt)
                //                to   (col=6, colOff=254000=20pt, row=15, rowOff=190500=15pt)
                var rId1 = AddBarChartPart(dp, "TwoCell Chart", "S1", [1, 2, 3]);
                dp.WorksheetDrawing!.Append(new XDR.TwoCellAnchor(
                    new XDR.FromMarker(
                        new XDR.ColumnId("1"), new XDR.ColumnOffset("127000"),
                        new XDR.RowId("5"), new XDR.RowOffset("63500")),
                    new XDR.ToMarker(
                        new XDR.ColumnId("6"), new XDR.ColumnOffset("254000"),
                        new XDR.RowId("15"), new XDR.RowOffset("190500")),
                    BuildChartGraphicFrame(rId1, 1U, "Chart 1"),
                    new XDR.ClientData()));

                // AbsoluteAnchor: pos=(1270000 EMU = 100pt, 3810000 EMU = 300pt), ext=(3810000 = 300pt, 2540000 = 200pt)
                var rId2 = AddBarChartPart(dp, "Absolute Chart", "S2", [4, 5, 6]);
                dp.WorksheetDrawing.Append(new XDR.AbsoluteAnchor(
                    new XDR.Position { X = 1270000L, Y = 3810000L },
                    new XDR.Extent { Cx = 3810000L, Cy = 2540000L },
                    BuildChartGraphicFrame(rId2, 2U, "Chart 2"),
                    new XDR.ClientData()));
            });

            using var handler = new ExcelHandler(xlsxPath, editable: false);
            var html = handler.ViewAsHtml();
            var overlays = ExtractOverlayRects(html);

            Assert.That(overlays.Count, Is.EqualTo(2));

            var abs = overlays.Single(o => o.Kind == "absolute");
            Assert.That(abs.LeftPt, Is.EqualTo(30.0 + 100.0).Within(0.1));
            Assert.That(abs.TopPt, Is.EqualTo(18.0 + 300.0).Within(0.1));
            Assert.That(abs.WidthPt, Is.EqualTo(300.0).Within(0.1));
            Assert.That(abs.HeightPt, Is.EqualTo(200.0).Within(0.1));

            var two = overlays.Single(o => o.Kind == "twoCell");
            double defaultColPt = 8.43 * 7.0017 * 0.75;
            Assert.That(two.FromCol, Is.EqualTo(1));
            Assert.That(two.FromRow, Is.EqualTo(5));
            Assert.That(two.LeftPt, Is.EqualTo(30.0 + defaultColPt + 10.0).Within(0.1));
            Assert.That(two.TopPt, Is.EqualTo(18.0 + 5 * 15.0 + 5.0).Within(0.1));
            Assert.That(two.WidthPt, Is.EqualTo(5 * defaultColPt + (20.0 - 10.0)).Within(0.1));
            Assert.That(two.HeightPt, Is.EqualTo(10 * 15.0 + (15.0 - 5.0)).Within(0.1));
            Assert.That(two.RawTag, Does.Contain("data-to-col=\"6\""));
            Assert.That(two.RawTag, Does.Contain("data-to-row=\"15\""));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void OneCellAnchor_OnSheetWithNoCells_StillRendersGridAndChart()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-onecell-empty-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var xlsxPath = CreateWorkbook(tmpDir, "empty_sheet_onecell.xlsx", (_, dp) =>
            {
                var rId = AddBarChartPart(dp, "Solo Chart", "Series", [5, 10, 15]);
                dp.WorksheetDrawing!.Append(new XDR.OneCellAnchor(
                    new XDR.FromMarker(
                        new XDR.ColumnId("1"), new XDR.ColumnOffset("0"),
                        new XDR.RowId("2"), new XDR.RowOffset("0")),
                    new XDR.Extent { Cx = 3810000L, Cy = 2286000L }, // 300pt x 180pt
                    BuildChartGraphicFrame(rId, 1U, "Chart 1"),
                    new XDR.ClientData()));
            });

            using var handler = new ExcelHandler(xlsxPath, editable: false);
            var html = handler.ViewAsHtml();
            var overlays = ExtractOverlayRects(html);

            Assert.That(overlays.Count, Is.EqualTo(1));
            Assert.That(overlays[0].Kind, Is.EqualTo("oneCell"));
            Assert.That(overlays[0].FromCol, Is.EqualTo(1));
            Assert.That(overlays[0].FromRow, Is.EqualTo(2));
            Assert.That(overlays[0].WidthPt, Is.EqualTo(300.0).Within(0.1));
            Assert.That(overlays[0].HeightPt, Is.EqualTo(180.0).Within(0.1));
            Assert.That(html, Does.Not.Contain("Empty sheet"));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }
}
