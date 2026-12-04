// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text;
using System.Text.Json.Nodes;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
#pragma warning disable OOXML0001
using DocumentFormat.OpenXml.Experimental;
#pragma warning restore OOXML0001
using OfficeCli.Core;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace OfficeCli.Handlers;

public partial class PowerPointHandler
{
    public string ViewAsText(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null, string? range = null)
    {
        Core.ViewRangeGuard.RejectTextRange(range, "pptx");
        var sb = new StringBuilder();
        int slideNum = 0;
        int totalSlides = GetSlideParts().Count();

        foreach (var slidePart in GetSlideParts())
        {
            slideNum++;
            if (startLine.HasValue && slideNum < startLine.Value) continue;
            if (endLine.HasValue && slideNum > endLine.Value) break;

            if (maxLines.HasValue && slideNum - (startLine ?? 1) >= maxLines.Value)
            {
                sb.AppendLine($"... (showed {maxLines.Value} of {totalSlides} slides, use --start/--end to see more)");
                break;
            }

            sb.AppendLine($"=== /slide[{slideNum}] ===");
            // CONSISTENCY(pptx-group-flatten): Descendants<Shape>() walks into
            // GroupShape children; Elements<Shape>() would drop them.
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            var shapes = shapeTree?.Descendants<Shape>() ?? Enumerable.Empty<Shape>();

            foreach (var shape in shapes)
            {
                var text = GetShapeText(shape);
                if (!string.IsNullOrWhiteSpace(text))
                    sb.AppendLine(text);
            }

            // Table cell text — Descendants<Shape>() does not reach text inside
            // a:tbl cells (tables are GraphicFrame, not Shape). Emit each cell's
            // text on its own line so view text mirrors the slide's visible copy.
            if (shapeTree != null)
            {
                foreach (var table in shapeTree.Descendants<Drawing.Table>())
                {
                    foreach (var cell in table.Descendants<Drawing.TableCell>())
                    {
                        var cellText = GetCellTextWithParagraphBreaks(cell);
                        if (!string.IsNullOrWhiteSpace(cellText))
                            sb.AppendLine(cellText);
                    }
                }
            }
            sb.AppendLine();
        }

        return sb.ToString().TrimEnd();
    }

    public string ViewAsAnnotated(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null)
    {
        var sb = new StringBuilder();
        int slideNum = 0;
        int totalSlides = GetSlideParts().Count();

        foreach (var slidePart in GetSlideParts())
        {
            slideNum++;
            if (startLine.HasValue && slideNum < startLine.Value) continue;
            if (endLine.HasValue && slideNum > endLine.Value) break;

            if (maxLines.HasValue && slideNum - (startLine ?? 1) >= maxLines.Value)
            {
                sb.AppendLine($"... (showed {maxLines.Value} of {totalSlides} slides, use --start/--end to see more)");
                break;
            }

            sb.AppendLine($"[/slide[{slideNum}]]");
            var shapes = GetSlide(slidePart).CommonSlideData?.ShapeTree?.ChildElements ?? Enumerable.Empty<OpenXmlElement>();

            RenderAnnotatedChildren(sb, shapes, indent: 1);
            sb.AppendLine();
        }

        return sb.ToString().TrimEnd();
    }

    private void RenderAnnotatedChildren(StringBuilder sb, IEnumerable<OpenXmlElement> children, int indent)
    {
        var pad = new string(' ', indent * 2);
        foreach (var child in children)
        {
            if (child is Shape shape)
            {
                var mathElements = FindShapeMathElements(shape);
                if (mathElements.Count > 0)
                {
                    var latex = string.Concat(mathElements.Select(FormulaParser.ToLatex));
                    var text = GetShapeText(shape);
                    var hasOtherText = shape.TextBody?.Elements<Drawing.Paragraph>()
                        .SelectMany(p => p.Elements<Drawing.Run>())
                        .Any(r => !string.IsNullOrWhiteSpace(r.Text?.Text)) == true;
                    if (hasOtherText)
                        sb.AppendLine($"{pad}[Text Box] \"{text}\" \u2190 contains equation: \"{latex}\"");
                    else
                        sb.AppendLine($"{pad}[Equation] \"{latex}\"");
                }
                else
                {
                    var text = GetShapeText(shape);
                    var type = IsTitle(shape) ? "Title" : "Text Box";

                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        var firstRun = shape.TextBody?.Descendants<Drawing.Run>().FirstOrDefault();
                        var font = firstRun?.RunProperties?.GetFirstChild<Drawing.LatinFont>()?.Typeface
                            ?? firstRun?.RunProperties?.GetFirstChild<Drawing.EastAsianFont>()?.Typeface
                            ?? "(default)";
                        var fontSize = firstRun?.RunProperties?.FontSize?.Value;
                        var sizeStr = fontSize.HasValue ? $"{fontSize.Value / 100.0:0.##}pt" : ""; // hundredths-pt; keep .5 (e.g. 1850 -> 18.5pt)

                        sb.AppendLine($"{pad}[{type}] \"{text}\" \u2190 {font} {sizeStr}");
                    }
                }
            }
            else if (child is GraphicFrame gf && gf.Descendants<Drawing.Table>().Any())
            {
                var table = gf.Descendants<Drawing.Table>().First();
                var tblRows = table.Elements<Drawing.TableRow>().Count();
                var tblCols = table.Elements<Drawing.TableRow>().FirstOrDefault()?.Elements<Drawing.TableCell>().Count() ?? 0;
                var tblName = gf.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Table";
                sb.AppendLine($"{pad}[Table] \"{tblName}\" \u2190 {tblRows}x{tblCols}");
            }
            else if (child is Picture pic)
            {
                var name = pic.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Picture";
                var altText = pic.NonVisualPictureProperties?.NonVisualDrawingProperties?.Description?.Value;
                var altInfo = string.IsNullOrEmpty(altText) ? "\u26a0 no alt text" : $"alt=\"{altText}\"";
                sb.AppendLine($"{pad}[Picture] \"{name}\" \u2190 {altInfo}");
            }
            else if (child is GroupShape group)
            {
                var groupName = group.NonVisualGroupShapeProperties?.NonVisualDrawingProperties?.Name?.Value ?? "Group";
                var nested = group.ChildElements
                    .Where(e => e is Shape || e is GroupShape || e is Picture || e is GraphicFrame || e is ConnectionShape)
                    .ToList();
                sb.AppendLine($"{pad}[Group] \"{groupName}\" \u2190 {nested.Count} item(s)");
                RenderAnnotatedChildren(sb, nested, indent + 1);
            }
        }
    }

    public string ViewAsOutline()
    {
        var sb = new StringBuilder();
        var slideParts = GetSlideParts().ToList();

        sb.AppendLine($"File: {Path.GetFileName(_filePath)} | {slideParts.Count} slides");

        int slideNum = 0;
        foreach (var slidePart in slideParts)
        {
            slideNum++;
            // CONSISTENCY(pptx-group-flatten)
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            var shapes = shapeTree?.Descendants<Shape>() ?? Enumerable.Empty<Shape>();

            var title = shapes.Where(IsTitle).Select(GetShapeText).FirstOrDefault(t => !string.IsNullOrWhiteSpace(t)) ?? "(untitled)";

            int textBoxes = shapes.Count(s => !IsTitle(s) && !string.IsNullOrWhiteSpace(GetShapeText(s)));
            int pictures = shapeTree?.Descendants<Picture>().Count() ?? 0;
            int oleObjects = CountSlideOleObjects(slidePart);

            var details = new List<string>();
            if (textBoxes > 0) details.Add($"{textBoxes} text box(es)");
            if (pictures > 0) details.Add($"{pictures} picture(s)");
            if (oleObjects > 0) details.Add($"{oleObjects} ole object(s)");

            var detailStr = details.Count > 0 ? $" - {string.Join(", ", details)}" : "";
            sb.AppendLine($"\u251c\u2500\u2500 Slide {slideNum}: \"{title}\"{detailStr}");
        }

        return sb.ToString().TrimEnd();
    }

    // CONSISTENCY(ole-stats): per-slide OLE counter shared by outline and
    // outlineJson. Same dedup rule as ViewAsStats — shapeTree oleObject
    // elements count once, orphan embedded/package parts add extras.
    private int CountSlideOleObjects(SlidePart slidePart)
    {
        int count = 0;
        var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
        var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (shapeTree != null)
        {
            foreach (var oleEl in shapeTree.Descendants<DocumentFormat.OpenXml.Presentation.OleObject>())
            {
                count++;
                if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                    referenced.Add(rid);
            }
        }
        count += slidePart.EmbeddedObjectParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
        count += slidePart.EmbeddedPackageParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
        return count;
    }

    public string ViewAsStats()
    {
        var sb = new StringBuilder();
        var slideParts = GetSlideParts().ToList();

        int totalShapes = 0;
        int totalPictures = 0;
        int totalTextBoxes = 0;
        int totalWords = 0;
        int totalCharts = 0;
        int slidesWithoutTitle = 0;
        int picturesWithoutAlt = 0;
        var fontCounts = new Dictionary<string, int>();

        foreach (var slidePart in slideParts)
        {
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            if (shapeTree == null) continue;

            // CONSISTENCY(pptx-group-flatten): include shapes/pictures/charts
            // nested inside GroupShape.
            var shapes = shapeTree.Descendants<Shape>().ToList();
            var pictures = shapeTree.Descendants<Picture>().ToList();
            // CONSISTENCY(stats-chart-count): charts live in GraphicFrame elements
            // alongside tables; surface them as a separate Charts row so the totals
            // visibly account for chart shapes.
            totalCharts += shapeTree.Descendants<GraphicFrame>()
                .Count(gf => gf.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any()
                          || IsExtendedChartFrame(gf));
            // CONSISTENCY(stats-table-count): tables are GraphicFrame too — pre-R5
            // they vanished from totalShapes entirely and cell text was never
            // word-counted, so a deck whose only content was a 5x5 grid reported
            // "0 shapes / 0 words".
            var tables = shapeTree.Descendants<Drawing.Table>().ToList();
            totalShapes += shapes.Count + tables.Count;
            totalPictures += pictures.Count;
            totalTextBoxes += shapes.Count(s => !IsTitle(s));

            if (!shapes.Any(IsTitle))
                slidesWithoutTitle++;

            picturesWithoutAlt += pictures.Count(p =>
                string.IsNullOrEmpty(p.NonVisualPictureProperties?.NonVisualDrawingProperties?.Description?.Value));

            // Count words from shape text
            foreach (var shape in shapes)
            {
                var text = GetShapeText(shape);
                if (!string.IsNullOrWhiteSpace(text))
                    totalWords += text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
            }

            // Count words from table cells (mirror the ViewAsText walk).
            foreach (var table in tables)
            {
                foreach (var cell in table.Descendants<Drawing.TableCell>())
                {
                    var cellText = GetCellTextWithParagraphBreaks(cell);
                    if (!string.IsNullOrWhiteSpace(cellText))
                        totalWords += cellText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                }
            }

            // Collect font usage
            foreach (var shape in shapes)
            {
                foreach (var run in shape.Descendants<Drawing.Run>())
                {
                    var font = run.RunProperties?.GetFirstChild<Drawing.LatinFont>()?.Typeface
                        ?? run.RunProperties?.GetFirstChild<Drawing.EastAsianFont>()?.Typeface;
                    if (font != null)
                        fontCounts[font!] = fontCounts.GetValueOrDefault(font!) + 1;
                }
            }
        }

        // OLE count = oleObj elements + any orphan embedded parts not
        // referenced by one. Mirrors how CollectOleNodesForSlide builds
        // its result so summary == visible query rows.
        int totalOleObjects = 0;
        foreach (var slidePart in slideParts)
        {
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (shapeTree != null)
            {
                foreach (var oleEl in shapeTree.Descendants<DocumentFormat.OpenXml.Presentation.OleObject>())
                {
                    totalOleObjects++;
                    if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                        referenced.Add(rid);
                }
            }
            totalOleObjects += slidePart.EmbeddedObjectParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
            totalOleObjects += slidePart.EmbeddedPackageParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
        }

        sb.AppendLine($"Slides: {slideParts.Count}");
        sb.AppendLine($"Total shapes: {totalShapes}");
        sb.AppendLine($"Text boxes: {totalTextBoxes}");
        sb.AppendLine($"Pictures: {totalPictures}");
        if (totalCharts > 0) sb.AppendLine($"Charts: {totalCharts}");
        if (totalOleObjects > 0) sb.AppendLine($"OLE Objects: {totalOleObjects}");
        sb.AppendLine($"Words: {totalWords}");
        sb.AppendLine($"Slides without title: {slidesWithoutTitle}");
        sb.AppendLine($"Pictures without alt text: {picturesWithoutAlt}");

        if (fontCounts.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine("Font usage:");
            foreach (var (font, count) in fontCounts.OrderByDescending(kv => kv.Value))
                sb.AppendLine($"  {font}: {count} occurrence(s)");
        }

        return sb.ToString().TrimEnd();
    }

    public JsonNode ViewAsStatsJson()
    {
        var slideParts = GetSlideParts().ToList();

        int totalShapes = 0, totalPictures = 0, totalTextBoxes = 0, totalWords = 0, totalCharts = 0;
        int slidesWithoutTitle = 0, picturesWithoutAlt = 0;
        var fontCounts = new Dictionary<string, int>();

        foreach (var slidePart in slideParts)
        {
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            if (shapeTree == null) continue;

            // CONSISTENCY(pptx-group-flatten)
            var shapes = shapeTree.Descendants<Shape>().ToList();
            var pictures = shapeTree.Descendants<Picture>().ToList();
            // CONSISTENCY(stats-chart-count): see ViewAsStats.
            totalCharts += shapeTree.Descendants<GraphicFrame>()
                .Count(gf => gf.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any()
                          || IsExtendedChartFrame(gf));
            // CONSISTENCY(stats-table-count): see ViewAsStats.
            var tables = shapeTree.Descendants<Drawing.Table>().ToList();
            totalShapes += shapes.Count + tables.Count;
            totalPictures += pictures.Count;
            totalTextBoxes += shapes.Count(s => !IsTitle(s));

            if (!shapes.Any(IsTitle)) slidesWithoutTitle++;
            picturesWithoutAlt += pictures.Count(p =>
                string.IsNullOrEmpty(p.NonVisualPictureProperties?.NonVisualDrawingProperties?.Description?.Value));

            foreach (var shape in shapes)
            {
                var text = GetShapeText(shape);
                if (!string.IsNullOrWhiteSpace(text))
                    totalWords += text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;

                foreach (var run in shape.Descendants<Drawing.Run>())
                {
                    var font = run.RunProperties?.GetFirstChild<Drawing.LatinFont>()?.Typeface
                        ?? run.RunProperties?.GetFirstChild<Drawing.EastAsianFont>()?.Typeface;
                    if (font != null)
                        fontCounts[font!] = fontCounts.GetValueOrDefault(font!) + 1;
                }
            }

            foreach (var table in tables)
            {
                foreach (var cell in table.Descendants<Drawing.TableCell>())
                {
                    var cellText = GetCellTextWithParagraphBreaks(cell);
                    if (!string.IsNullOrWhiteSpace(cellText))
                        totalWords += cellText.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
                }
            }
        }

        // Mirror the same OLE counting logic as ViewAsStats.
        int jsonOleObjects = 0;
        foreach (var slidePart in slideParts)
        {
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (shapeTree != null)
            {
                foreach (var oleEl in shapeTree.Descendants<DocumentFormat.OpenXml.Presentation.OleObject>())
                {
                    jsonOleObjects++;
                    if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                        referenced.Add(rid);
                }
            }
            jsonOleObjects += slidePart.EmbeddedObjectParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
            jsonOleObjects += slidePart.EmbeddedPackageParts.Count(p => !referenced.Contains(slidePart.GetIdOfPart(p)));
        }

        var result = new JsonObject
        {
            ["slides"] = slideParts.Count,
            ["totalShapes"] = totalShapes,
            ["textBoxes"] = totalTextBoxes,
            ["pictures"] = totalPictures,
            ["charts"] = totalCharts,
            ["oleObjects"] = jsonOleObjects,
            ["words"] = totalWords,
            ["slidesWithoutTitle"] = slidesWithoutTitle,
            ["picturesWithoutAlt"] = picturesWithoutAlt
        };

        if (fontCounts.Count > 0)
        {
            var fonts = new JsonObject();
            foreach (var (font, count) in fontCounts.OrderByDescending(kv => kv.Value))
                fonts[font] = count;
            result["fontUsage"] = fonts;
        }

        return result;
    }

    public JsonNode ViewAsOutlineJson()
    {
        var slideParts = GetSlideParts().ToList();
        var slidesArray = new JsonArray();

        int slideNum = 0;
        foreach (var slidePart in slideParts)
        {
            slideNum++;
            // CONSISTENCY(pptx-group-flatten)
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            var shapes = shapeTree?.Descendants<Shape>() ?? Enumerable.Empty<Shape>();
            var title = shapes.Where(IsTitle).Select(GetShapeText).FirstOrDefault(t => !string.IsNullOrWhiteSpace(t));
            int textBoxes = shapes.Count(s => !IsTitle(s) && !string.IsNullOrWhiteSpace(GetShapeText(s)));
            int pictures = shapeTree?.Descendants<Picture>().Count() ?? 0;

            int oleObjects = CountSlideOleObjects(slidePart);
            var slide = new JsonObject
            {
                ["index"] = slideNum,
                ["title"] = title,
                ["textBoxes"] = textBoxes,
                ["pictures"] = pictures,
                ["oleObjects"] = oleObjects
            };
            slidesArray.Add((JsonNode)slide);
        }

        return new JsonObject
        {
            ["fileName"] = Path.GetFileName(_filePath),
            ["totalSlides"] = slideParts.Count,
            ["slides"] = slidesArray
        };
    }

    public JsonNode ViewAsTextJson(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null, string? range = null)
    {
        Core.ViewRangeGuard.RejectTextRange(range, "pptx");
        var slidesArray = new JsonArray();
        int slideNum = 0;
        int totalSlides = GetSlideParts().Count();

        foreach (var slidePart in GetSlideParts())
        {
            slideNum++;
            if (startLine.HasValue && slideNum < startLine.Value) continue;
            if (endLine.HasValue && slideNum > endLine.Value) break;

            if (maxLines.HasValue && slidesArray.Count >= maxLines.Value)
                break;

            var textsArray = new JsonArray();
            // CONSISTENCY(pptx-group-flatten)
            var shapes = GetSlide(slidePart).CommonSlideData?.ShapeTree?.Descendants<Shape>() ?? Enumerable.Empty<Shape>();
            foreach (var shape in shapes)
            {
                var text = GetShapeText(shape);
                if (!string.IsNullOrWhiteSpace(text))
                    textsArray.Add((JsonNode)text);
            }

            var slide = new JsonObject
            {
                ["index"] = slideNum,
                ["path"] = $"/slide[{slideNum}]",
                ["texts"] = textsArray
            };
            slidesArray.Add((JsonNode)slide);
        }

        return new JsonObject
        {
            ["totalSlides"] = totalSlides,
            ["slides"] = slidesArray
        };
    }

    private static bool TryBox(Drawing.Transform2D? xfrm, out long x, out long y, out long w, out long h)
    {
        x = y = w = h = 0;
        if (xfrm?.Offset?.X == null || xfrm.Offset.Y == null || xfrm.Extents?.Cx == null || xfrm.Extents.Cy == null) return false;
        x = xfrm.Offset.X.Value; y = xfrm.Offset.Y.Value; w = xfrm.Extents.Cx.Value; h = xfrm.Extents.Cy.Value;
        return true;
    }

    public List<DocumentIssue> ViewAsIssues(string? issueType = null, int? limit = null)
    {
        var issues = new List<DocumentIssue>();
        int issueNum = 0;
        int slideNum = 0;

        // Slide dimensions for the off-slide geometry check (16:9 default if unset).
        var slideSize = _doc.PresentationPart?.Presentation?.SlideSize;
        long slideW = (long)(slideSize?.Cx?.Value ?? 12192000);
        long slideH = (long)(slideSize?.Cy?.Value ?? 6858000);

        var collector = new Core.IssueCollector(issueType, limit);
        var slideParts = GetSlideParts().ToList();

        bool needPerSlideLoop = !collector.HasFilter
            || collector.ShouldScanBucket(IssueType.Format)
            || collector.ShouldScanBucket(IssueType.Content)
            || collector.ShouldScanBucket(IssueType.Structure)
            || collector.ShouldScan(Core.IssueSubtypes.BrokenPartRef)
            || collector.ShouldScan(Core.IssueSubtypes.LowContrast)
            || collector.ShouldScan(Core.IssueSubtypes.PresetAdjustRefused)
            || collector.ShouldScan(Core.IssueSubtypes.PictureAspectDistorted)
            || collector.ShouldScan(Core.IssueSubtypes.TextOverflow)
            || collector.ShouldScan(Core.IssueSubtypes.ShapeOverlap)
            || collector.ShouldScan(Core.IssueSubtypes.SlideFieldNotEvaluated);

        if (needPerSlideLoop)
        foreach (var slidePart in slideParts)
        {
            slideNum++;
            var shapeTree = GetSlide(slidePart).CommonSlideData?.ShapeTree;
            if (shapeTree == null) continue;

            // Broken part-relationship detection. A slide's .rels file can
            // point r:id="rN" at /ppt/media/NONEXISTENT.png (or similar) when
            // a deck was hand-edited, partial-extracted, or assembled by a
            // buggy authoring tool. The Open XML SDK loads the relationship
            // but throws when any reader (NodeBuilder picture, ResolveChart,
            // HTML preview) calls GetPartById and the package can't resolve
            // the target. Surface this as a stable, filterable issue so the
            // gap is observable BEFORE callers hit a failure path —
            // mirrors xlsx's definedname_broken / chart_series_ref_missing_sheet
            // observability for "rot in the package" rather than deferred
            // evaluation.
            // A slide's .rels file can point r:id="rN" Target="/ppt/media/NONEXISTENT.png"
            // (or similar) when a deck was hand-edited, partial-extracted, or
            // assembled by a buggy authoring tool. The Open XML SDK silently
            // skips such relationships during enumeration of slidePart.Parts
            // (the target part isn't constructed), but downstream readers
            // (NodeBuilder/ResolveChart/HtmlPreview) that walk the slide XML
            // and call slidePart.GetPartById(rId) raise
            // ArgumentOutOfRangeException "Part: <uri> doesn't exist in the
            // package." with no rId / slide context — opaque to agents and
            // unfilterable in `view issues`.
            //
            // Diff slide-XML referenced rIds against the SDK-loaded ones to
            // surface the gap as a stable broken_part_ref subtype BEFORE
            // any reader hits the failure path. Mirrors xlsx's
            // definedname_broken observability for "rot in the package".
            // Build the set of package Uris and the slide's relationship
            // table by reading the rels XML directly. The SDK's
            // slidePart.Parts iteration silently skips a relationship
            // whose Target points to a missing part — and may also drop
            // valid siblings under the same rels file once the broken one
            // is encountered. Reading rels XML + comparing Target to
            // package.GetParts() Uri gives a reader-faithful gap report
            // without relying on the SDK's tolerant enumeration.
            var brokenRelIds = new Dictionary<string, string>(StringComparer.Ordinal);
            // R8-2: also flag rIds the slide XML references that the rels
            // file doesn't declare at all. The original scan covered
            // declared-but-dangling rels (Target points to a missing part),
            // but a slide carrying r:embed="rId99" with no matching
            // <Relationship Id="rId99"> in the rels XML produced a silent
            // ArgumentException at render time instead of a stable issue.
            var declaredRelIds = new HashSet<string>(StringComparer.Ordinal);
            try
            {
#pragma warning disable OOXML0001
                var pkg = slidePart.OpenXmlPackage.GetPackage();
#pragma warning restore OOXML0001
                var packageUris = new HashSet<string>(
                    pkg.GetParts().Select(p => p.Uri.OriginalString.TrimStart('/')),
                    StringComparer.OrdinalIgnoreCase);
                // Read the slide's .rels file directly — IPackage's
                // Relationships collection silently drops relationships
                // whose Target points to a missing part, so a Parts-vs-rels
                // diff via the SDK's API misses the very rot we want to
                // surface. Reading the rels XML preserves every declared
                // relationship, including dangling ones.
                var slideUriPath = slidePart.Uri.OriginalString.TrimStart('/');
                var lastSlash = slideUriPath.LastIndexOf('/');
                var relPartUri = lastSlash >= 0
                    ? "/" + slideUriPath.Substring(0, lastSlash) + "/_rels/" + slideUriPath.Substring(lastSlash + 1) + ".rels"
                    : "/_rels/" + slideUriPath + ".rels";
                var relsUri = new Uri(relPartUri, UriKind.Relative);
                if (pkg.PartExists(relsUri))
                {
                    var relsPart = pkg.GetPart(relsUri);
                    using var rs = relsPart.GetStream(System.IO.FileMode.Open, System.IO.FileAccess.Read);
                    var relsDoc = System.Xml.Linq.XDocument.Load(rs);
                    System.Xml.Linq.XNamespace relsNs2006 = "http://schemas.openxmlformats.org/package/2006/relationships";
                    foreach (var relEl in relsDoc.Descendants(relsNs2006 + "Relationship"))
                    {
                        var targetMode = (string?)relEl.Attribute("TargetMode") ?? "Internal";
                        if (!string.Equals(targetMode, "Internal", StringComparison.OrdinalIgnoreCase)) continue;
                        var id = (string?)relEl.Attribute("Id");
                        var target = (string?)relEl.Attribute("Target");
                        if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
                        declaredRelIds.Add(id);
                        Uri resolved;
                        try
                        {
                            resolved = System.IO.Packaging.PackUriHelper.ResolvePartUri(
                                slidePart.Uri, new Uri(target, UriKind.RelativeOrAbsolute));
                        }
                        catch { continue; }
                        var key = resolved.OriginalString.TrimStart('/');
                        if (!packageUris.Contains(key))
                            brokenRelIds[id] = key;
                    }
                }
            }
            catch { /* probe is best-effort; never break view issues */ }

            // Resident-mode parity: when a chart/picture/etc. is added via the
            // long-lived resident, the new IdPartPair lives in the SDK's
            // in-memory part tree before the rels XML stream gets flushed to
            // the package. The disk-rels XML probe above then doesn't see the
            // newly-declared rId, and view issues falsely reports
            // broken_part_ref. Mirror the in-memory state by also accepting
            // any rId the SDK currently exposes via Parts /
            // HyperlinkRelationships / ExternalRelationships /
            // DataPartReferenceRelationships. Disk-only state still flags
            // genuinely-broken rels because brokenRelIds is populated from
            // the disk probe above.
            try
            {
                foreach (var pair in slidePart.Parts)
                    if (!string.IsNullOrEmpty(pair.RelationshipId))
                    {
                        declaredRelIds.Add(pair.RelationshipId);
                        // The part exists in-memory under this rId — clear
                        // any stale "broken" verdict the disk probe inferred
                        // before the SDK flushed the new IdPartPair.
                        brokenRelIds.Remove(pair.RelationshipId);
                    }
                foreach (var hr in slidePart.HyperlinkRelationships)
                    if (!string.IsNullOrEmpty(hr.Id)) declaredRelIds.Add(hr.Id);
                foreach (var er in slidePart.ExternalRelationships)
                    if (!string.IsNullOrEmpty(er.Id)) declaredRelIds.Add(er.Id);
                foreach (var dr in slidePart.DataPartReferenceRelationships)
                    if (!string.IsNullOrEmpty(dr.Id)) declaredRelIds.Add(dr.Id);
            }
            catch { /* probe is best-effort */ }

            const string relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            // R8-2: walk the raw slide XML, not the SDK's parsed Slide. The
            // SDK silently drops elements whose rels don't resolve (e.g. a
            // <p:pic> with r:embed pointing at an undeclared rId), so the
            // SDK-loaded view shows nothing to flag. Reading the part stream
            // exposes every r:embed/r:link/r:id the file actually carries.
            var rawRefs = new List<(string ElemName, string AttrLocal, string RId)>();
            try
            {
                using var slideStream = slidePart.GetStream(System.IO.FileMode.Open, System.IO.FileAccess.Read);
                var slideDoc = System.Xml.Linq.XDocument.Load(slideStream);
                System.Xml.Linq.XNamespace rNs = relNs;
                foreach (var el in slideDoc.Descendants())
                {
                    foreach (var name in new[] { "id", "embed", "link" })
                    {
                        var a = el.Attribute(rNs + name);
                        if (a == null || string.IsNullOrEmpty(a.Value)) continue;
                        rawRefs.Add((el.Name.LocalName, name, a.Value));
                    }
                }
            }
            catch { /* probe is best-effort */ }

            var reportedRids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var (elemName, attrLocal, rId) in rawRefs)
            {
                if (string.IsNullOrEmpty(rId)) continue;
                string message;
                string suggestion;
                if (brokenRelIds.TryGetValue(rId, out var missingTarget))
                {
                    message = $"Slide rel '{rId}' on <{elemName}> targets missing part '/{missingTarget}'";
                    suggestion = "Restore the missing target part, or remove the dangling relationship and the referencing element.";
                }
                else if (!declaredRelIds.Contains(rId))
                {
                    // R8-2: rId referenced by slide XML but not declared in
                    // the rels file at all. Distinct diagnostic so users can
                    // tell "I need to add the rel" apart from "I need to
                    // restore the part".
                    message = $"Slide rel '{rId}' on <{elemName}> is referenced but not declared in the slide rels";
                    suggestion = $"Add a matching <Relationship Id=\"{rId}\"> to the slide's rels file, or drop the referencing element.";
                }
                else continue;
                if (!reportedRids.Add(rId)) continue;
                issues.Add(new DocumentIssue
                {
                    Id = $"R{++issueNum}",
                    Type = IssueType.Structure,
                    Subtype = Core.IssueSubtypes.BrokenPartRef,
                    Severity = IssueSeverity.Error,
                    Path = $"/slide[{slideNum}]",
                    Message = message,
                    Context = $"<{elemName} r:{attrLocal}=\"{rId}\">",
                    Suggestion = suggestion
                });
            }

            var shapes = shapeTree.Elements<Shape>().ToList();
            // No "slide has no title" warning: PowerPoint does not require a
            // Title placeholder, free-form / chart-only / image-only slides
            // are legitimate, and the check has no actionable subtype or
            // suggestion. A dedicated a11y audit mode is the right home for
            // this kind of structural lint if it returns later.

            const long offTol = 180000; // 0.5cm in EMU — off-slide grazing tolerance
            // Pre-pass: collect off-slide TEXT boxes so a co-located graphic
            // container (a card background carrying no text of its own) can be
            // flagged too. Without this, a fix that only moves the flagged text
            // leaves the card behind — `view issues` passes but the card is
            // detached and still clipped (observed: a fix that satisfied the
            // checker yet broke the layout). Each entry: bounds + text snippet.
            var offSlideTextBoxes = new List<(long x, long y, long w, long h, string text)>();
            // allBoxes[i] aligns with shapes[i] (paint order = document order). Used
            // by the occlusion check: a text box covered by a LATER opaque box reads
            // as hidden. w==0 marks a shape with no usable geometry (never overlaps).
            var allBoxes = new List<(long x, long y, long w, long h, bool opaque)>();
            foreach (var s in shapes)
            {
                var sx = s.ShapeProperties?.Transform2D;
                bool hasGeom = sx?.Offset?.X != null && sx.Offset.Y != null && sx.Extents?.Cx != null && sx.Extents.Cy != null;
                long x = 0, y = 0, w = 0, h = 0;
                if (hasGeom) { x = sx!.Offset!.X!.Value; y = sx.Offset.Y!.Value; w = sx.Extents!.Cx!.Value; h = sx.Extents.Cy!.Value; }
                allBoxes.Add((x, y, w, h, hasGeom && IsOpaqueOccluder(s)));

                var st = GetShapeText(s);
                if (hasGeom && !string.IsNullOrWhiteSpace(st))
                {
                    long worst = Math.Max(Math.Max(-x, (x + w) - slideW), Math.Max(-y, (y + h) - slideH));
                    if (worst > offTol) offSlideTextBoxes.Add((x, y, w, h, st));
                }
            }

            int shapeIdx = 0;
            foreach (var shape in shapes)
            {
                shapeIdx++;
                var shapePath = $"/slide[{slideNum}]/{BuildElementPathSegment("shape", shape, shapeIdx)}";

                // CONSISTENCY(text-overflow-check): merged in from former `check` command.
                var overflow = CheckTextOverflow(shape);
                if (overflow != null)
                {
                    issues.Add(new DocumentIssue
                    {
                        Id = $"O{++issueNum}",
                        Type = IssueType.Format,
                        Subtype = Core.IssueSubtypes.TextOverflow,
                        Severity = IssueSeverity.Warning,
                        Path = shapePath,
                        Message = overflow
                    });
                }

                // Off-slide: a shape whose declared box extends substantially
                // past a slide edge. Box geometry only (x/y/w/h) — a shape placed
                // off the canvas is a layout defect regardless of how text wraps.
                // Two emit cases:
                //   1. the shape carries text → its own content is clipped;
                //   2. the shape carries NO text but hosts an off-slide text box
                //      (a card background) → flag it so a fix moves the whole card.
                // Full-bleed pictures aren't in this Shape loop, and a spanning
                // decorative fill (extent ≈ slide) is skipped as legit bleed.
                var offText = GetShapeText(shape);
                var offXfrm = shape.ShapeProperties?.Transform2D;
                if (offXfrm?.Offset?.X != null && offXfrm.Offset.Y != null
                    && offXfrm.Extents?.Cx != null && offXfrm.Extents.Cy != null)
                {
                    long ox = offXfrm.Offset.X!.Value, oy = offXfrm.Offset.Y!.Value;
                    long ow = offXfrm.Extents.Cx!.Value, oh = offXfrm.Extents.Cy!.Value;
                    long offL = -ox, offT = -oy, offR = (ox + ow) - slideW, offB = (oy + oh) - slideH;
                    long offWorst = Math.Max(Math.Max(offL, offR), Math.Max(offT, offB));
                    if (offWorst > offTol)
                    {
                        string offEdge = offWorst == offR ? "right" : offWorst == offB ? "bottom"
                                       : offWorst == offL ? "left" : "top";
                        if (!string.IsNullOrWhiteSpace(offText))
                        {
                            // Name the clipped text so `view issues` is self-contained —
                            // the reader sees WHICH content runs off-canvas without a
                            // follow-up `get`. Whitespace-collapse and cap the snippet.
                            var offSnippet = System.Text.RegularExpressions.Regex.Replace(offText.Trim(), @"\s+", " ");
                            if (offSnippet.Length > 40) offSnippet = offSnippet[..40] + "…";
                            issues.Add(new DocumentIssue
                            {
                                Id = $"O{++issueNum}",
                                Type = IssueType.Format,
                                Severity = IssueSeverity.Warning,
                                Path = shapePath,
                                Message = $"Text shape \"{offSnippet}\" extends {offWorst / 360000.0:F1}cm past slide {offEdge} edge"
                            });
                        }
                        else
                        {
                            // Container case: a textless shape that runs off-slide
                            // AND hosts an off-slide text box. Skip spanning fills
                            // (full-width/height backdrops = legit bleed); require a
                            // hosted off-slide text box (rectangle intersection) so a
                            // bare decorative bleed never trips it.
                            bool spans = ow >= slideW - offTol || oh >= slideH - offTol;
                            var hosted = spans
                                ? default
                                : offSlideTextBoxes.FirstOrDefault(b =>
                                    b.x < ox + ow && b.x + b.w > ox && b.y < oy + oh && b.y + b.h > oy);
                            if (hosted.text != null)
                            {
                                var hostSnip = System.Text.RegularExpressions.Regex.Replace(hosted.text.Trim(), @"\s+", " ");
                                if (hostSnip.Length > 40) hostSnip = hostSnip[..40] + "…";
                                issues.Add(new DocumentIssue
                                {
                                    Id = $"O{++issueNum}",
                                    Type = IssueType.Format,
                                    Severity = IssueSeverity.Warning,
                                    Path = shapePath,
                                    Message = $"Container shape extends {offWorst / 360000.0:F1}cm past slide {offEdge} edge (clips \"{hostSnip}\")"
                                });
                            }
                        }
                    }
                }

                // Occlusion & text-on-text collision (`shape_overlap`):
                // 1) A text shape covered >=20% by a LATER opaque shape / picture / chart / table.
                // 2) Two unfilled text boxes with text directly colliding (>=25% of smaller box).
                if (!string.IsNullOrWhiteSpace(offText) && shapeIdx - 1 < allBoxes.Count)
                {
                    var ab = allBoxes[PathIndex.ToArrayIndex(shapeIdx)];
                    long aArea = ab.w * ab.h;
                    if (aArea > 0)
                    {
                        bool reportedOverlap = false;
                        for (int j = shapeIdx; j < allBoxes.Count; j++)
                        {
                            var bb = allBoxes[j];
                            if (bb.w <= 0 || bb.h <= 0) continue;
                            long ixw = Math.Min(ab.x + ab.w, bb.x + bb.w) - Math.Max(ab.x, bb.x);
                            long ixh = Math.Min(ab.y + ab.h, bb.y + bb.h) - Math.Max(ab.y, bb.y);
                            if (ixw <= 0 || ixh <= 0) continue;
                            long interArea = ixw * ixh;

                            if (bb.opaque && interArea * 5 >= aArea)
                            {
                                var occPath = $"/slide[{slideNum}]/{BuildElementPathSegment("shape", shapes[j], j + 1)}";
                                var occSnip = System.Text.RegularExpressions.Regex.Replace(offText.Trim(), @"\s+", " ");
                                if (occSnip.Length > 40) occSnip = occSnip[..40] + "…";
                                issues.Add(new DocumentIssue
                                {
                                    Id = $"O{++issueNum}",
                                    Type = IssueType.Format,
                                    Subtype = Core.IssueSubtypes.ShapeOverlap,
                                    Severity = IssueSeverity.Warning,
                                    Path = shapePath,
                                    Message = $"Text \"{occSnip}\" is hidden behind overlapping shape {occPath}"
                                });
                                reportedOverlap = true;
                                break;
                            }
                            else if (!ab.opaque && !bb.opaque)
                            {
                                var otherText = GetShapeText(shapes[j]);
                                long minArea = Math.Min(aArea, bb.w * bb.h);
                                if (!string.IsNullOrWhiteSpace(otherText) && minArea > 0 && interArea * 4 >= minArea)
                                {
                                    var occPath = $"/slide[{slideNum}]/{BuildElementPathSegment("shape", shapes[j], j + 1)}";
                                    var occSnip = System.Text.RegularExpressions.Regex.Replace(offText.Trim(), @"\s+", " ");
                                    if (occSnip.Length > 40) occSnip = occSnip[..40] + "…";
                                    issues.Add(new DocumentIssue
                                    {
                                        Id = $"O{++issueNum}",
                                        Type = IssueType.Format,
                                        Subtype = Core.IssueSubtypes.ShapeOverlap,
                                        Severity = IssueSeverity.Warning,
                                        Path = shapePath,
                                        Message = $"Text \"{occSnip}\" overlaps text box {occPath}"
                                    });
                                    reportedOverlap = true;
                                    break;
                                }
                            }
                        }

                        if (!reportedOverlap)
                        {
                            bool seenSelf = false;
                            int picIdx = 0, gfIdx = 0;
                            foreach (var el in shapeTree.ChildElements)
                            {
                                if (el is Picture) picIdx++;
                                else if (el is GraphicFrame) gfIdx++;

                                if (!seenSelf)
                                {
                                    if (ReferenceEquals(el, shape)) seenSelf = true;
                                    continue;
                                }

                                string? occKind = null;
                                int occN = 0;
                                long ox2 = 0, oy2 = 0, ow2 = 0, oh2 = 0;
                                if (el is Picture pic && TryBox(pic.ShapeProperties?.Transform2D, out ox2, out oy2, out ow2, out oh2))
                                {
                                    occKind = "picture";
                                    occN = picIdx;
                                }
                                else if (el is GraphicFrame gf
                                    && gf.Transform?.Offset?.X != null && gf.Transform.Offset.Y != null
                                    && gf.Transform.Extents?.Cx != null && gf.Transform.Extents.Cy != null)
                                {
                                    ox2 = gf.Transform.Offset.X.Value;
                                    oy2 = gf.Transform.Offset.Y.Value;
                                    ow2 = gf.Transform.Extents.Cx.Value;
                                    oh2 = gf.Transform.Extents.Cy.Value;
                                    occKind = gf.Descendants<Drawing.Table>().Any() ? "table"
                                        : gf.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any() ? "chart" : "graphicFrame";
                                    occN = gfIdx;
                                }

                                if (occKind == null || ow2 <= 0 || oh2 <= 0) continue;
                                long ixw = Math.Min(ab.x + ab.w, ox2 + ow2) - Math.Max(ab.x, ox2);
                                long ixh = Math.Min(ab.y + ab.h, oy2 + oh2) - Math.Max(ab.y, oy2);
                                if (ixw > 0 && ixh > 0 && (ixw * ixh) * 5 >= aArea)
                                {
                                    var occPath = $"/slide[{slideNum}]/{BuildElementPathSegment(occKind, el, occN)}";
                                    var occSnip = System.Text.RegularExpressions.Regex.Replace(offText.Trim(), @"\s+", " ");
                                    if (occSnip.Length > 40) occSnip = occSnip[..40] + "…";
                                    issues.Add(new DocumentIssue
                                    {
                                        Id = $"O{++issueNum}",
                                        Type = IssueType.Format,
                                        Subtype = Core.IssueSubtypes.ShapeOverlap,
                                        Severity = IssueSeverity.Warning,
                                        Path = shapePath,
                                        Message = $"Text \"{occSnip}\" is hidden behind overlapping {occKind} {occPath}"
                                    });
                                    break;
                                }
                            }
                        }
                    }
                }

                // Low contrast: a shape with its OWN opaque dark solid fill that
                // carries opaque dark text reads fine on a laptop and vanishes on
                // projection. Declared-model only — the shape's explicit fill IS
                // the backdrop for its own runs, so there is no z-order guesswork
                // (unlike text over a fill=none box sitting on another shape). Scoped
                // tight to keep false positives near zero: explicit srgbClr on BOTH
                // fill and run (scheme / inherited colors skipped), translucent runs
                // skipped (intentional ghost / watermark text), and any color carrying
                // a +lumMod/+shade transform skipped (those shift brightness). Floor
                // matches the SKILL contrast rule: fill < 30%, text < 80% brightness.
                var fillSolid = shape.ShapeProperties?.GetFirstChild<Drawing.SolidFill>();
                if (fillSolid != null
                    && TryOpaqueRgbLuminance(ReadColorFromFill(fillSolid), out double fillLum, out _)
                    && fillLum < 0.30 * 255)
                {
                    foreach (var run in shape.Descendants<Drawing.Run>())
                    {
                        if (run.Text?.Text is not { Length: > 0 }) continue;
                        var runSolid = run.RunProperties?.GetFirstChild<Drawing.SolidFill>();
                        if (runSolid == null) continue;
                        if (TryOpaqueRgbLuminance(ReadColorFromFill(runSolid), out double runLum, out string runHex)
                            && runLum < 0.80 * 255)
                        {
                            issues.Add(new DocumentIssue
                            {
                                Id = $"C{++issueNum}",
                                Type = IssueType.Format,
                                Subtype = Core.IssueSubtypes.LowContrast,
                                Severity = IssueSeverity.Warning,
                                Path = shapePath,
                                Message = $"Low-contrast text #{runHex} on dark fill — unreadable on projection. "
                                        + "Use FFFFFF or a color brighter than 80%."
                            });
                            break; // one report per shape is enough
                        }
                    }
                }
            }

            // Table row/grid width mismatch. OOXML requires each <a:tr> to have
            // <a:tc> count equal to its parent <a:tblGrid>'s <a:gridCol> count
            // (gridSpan creates wide cells via hMerge placeholders, not by
            // dropping cells). A short row produces undefined render — real
            // PowerPoint stretches it with empty stubs, other viewers may
            // skip it; either way it's malformed. Common cause: an earlier
            // `add row --prop cols=N` with N < grid count, now rejected at
            // write time but old files may still carry the bug.
            // Elements with no pixel on the canvas (issue #301). The off-slide
            // check above covers TEXT shapes; a picture, graphic frame,
            // connector or group placed entirely outside the slide passed
            // `view issues` and `validate` alike. Partial overhang is NOT
            // reported here — bleed (a background or decorative image pulled
            // past the edge) is a design idiom — only a box that intersects
            // the slide nowhere, which PowerPoint does not show at all.
            {
                int picN = 0, gfN = 0, cxN = 0, grpN = 0;
                foreach (var el in shapeTree.ChildElements)
                {
                    string kind; int n; long x, y, w, h;
                    switch (el)
                    {
                        case Picture pic:
                            kind = "picture"; n = ++picN;
                            if (!TryBox(pic.ShapeProperties?.Transform2D, out x, out y, out w, out h)) continue;
                            break;
                        case GraphicFrame gf:
                            kind = gf.Descendants<Drawing.Table>().Any() ? "table"
                                 : gf.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any() ? "chart" : "graphicFrame";
                            n = ++gfN;
                            if (gf.Transform?.Offset?.X == null || gf.Transform.Extents?.Cx == null) continue;
                            x = gf.Transform.Offset.X!.Value; y = gf.Transform.Offset.Y!.Value;
                            w = gf.Transform.Extents.Cx!.Value; h = gf.Transform.Extents.Cy!.Value;
                            break;
                        case ConnectionShape cx:
                            kind = "connector"; n = ++cxN;
                            if (!TryBox(cx.ShapeProperties?.Transform2D, out x, out y, out w, out h)) continue;
                            break;
                        case GroupShape grp:
                            kind = "group"; n = ++grpN;
                            var tg = grp.GroupShapeProperties?.TransformGroup;
                            if (tg?.Offset?.X == null || tg.Extents?.Cx == null) continue;
                            x = tg.Offset.X!.Value; y = tg.Offset.Y!.Value; w = tg.Extents.Cx!.Value; h = tg.Extents.Cy!.Value;
                            break;
                        default: continue;
                    }
                    if (w <= 0 || h <= 0) continue;
                    bool fullyOutside = x >= slideW || y >= slideH || x + w <= 0 || y + h <= 0;
                    if (!fullyOutside) continue;
                    string edge = x >= slideW ? "right" : x + w <= 0 ? "left" : y >= slideH ? "bottom" : "top";
                    var elName = el.Descendants<NonVisualDrawingProperties>().FirstOrDefault()?.Name?.Value;
                    issues.Add(new DocumentIssue
                    {
                        Id = $"O{++issueNum}",
                        Type = IssueType.Format,
                        Severity = IssueSeverity.Warning,
                        Path = $"/slide[{slideNum}]/{BuildElementPathSegment(kind, el, n)}",
                        Message = $"{char.ToUpperInvariant(kind[0])}{kind[1..]}{(elName != null ? $" \"{elName}\"" : "")} lies entirely outside the slide ({edge} edge) and is not visible",
                        Suggestion = $"Move it onto the slide (0–{slideW / 360000.0:F1}cm × 0–{slideH / 360000.0:F1}cm) or remove it."
                    });
                }
            }

            // A preset geometry whose avLst PowerPoint refuses (issue #235).
            // `add`/`set` no longer write one, but a file from an older build
            // or another tool can carry it, and the schema is satisfied, so
            // nothing else reports a deck PowerPoint cannot open. Members of a
            // group are reported on the group, the addressable element.
            {
                int spN = 0, picN = 0, cxN = 0, grpN = 0;
                foreach (var el in shapeTree.ChildElements)
                {
                    string kind; int n;
                    switch (el)
                    {
                        case Shape: kind = "shape"; n = ++spN; break;
                        case Picture: kind = "picture"; n = ++picN; break;
                        case ConnectionShape: kind = "connector"; n = ++cxN; break;
                        case GroupShape: kind = "group"; n = ++grpN; break;
                        default: continue;
                    }
                    foreach (var geom in el.Descendants<Drawing.PresetGeometry>())
                    {
                        var why = DescribeRefusedAdjustGuides(geom);
                        if (why == null) continue;
                        var names = geom.GetFirstChild<Drawing.AdjustValueList>()!
                            .Elements<Drawing.ShapeGuide>().Select(g => g.Name?.Value);
                        issues.Add(new DocumentIssue
                        {
                            Id = $"R{++issueNum}",
                            Type = IssueType.Structure,
                            Subtype = Core.IssueSubtypes.PresetAdjustRefused,
                            Severity = IssueSeverity.Error,
                            Path = $"/slide[{slideNum}]/{BuildElementPathSegment(kind, el, n)}",
                            Message = why + " — PowerPoint refuses to open the file",
                            Context = $"<a:prstGeom prst=\"{geom.Preset?.InnerText}\"> avLst: {string.Join(", ", names)}",
                            Suggestion = "Remove the adjust values, or set the preset's full set in its declared order (set --prop geometry=<preset> rewrites them)."
                        });
                    }
                }
            }

            // A picture whose box does not keep its source's aspect ratio is
            // being stretched (issue #301). The crop (<a:srcRect>) and the
            // stretch inset (<a:fillRect>) are folded in first, so a crop that
            // restores the box ratio stays silent; pictures covering the whole
            // slide are skipped (a texture pulled over a background is meant
            // to stretch); 5% is about where the eye starts to notice.
            {
                int picN = 0;
                foreach (var pic in shapeTree.Elements<Picture>())
                {
                    picN++;
                    if (!TryBox(pic.ShapeProperties?.Transform2D, out var bx, out var by, out var bw, out var bh) || bw <= 0 || bh <= 0) continue;
                    if ((double)bw * bh >= 0.9 * (double)slideW * slideH) continue;
                    var embed = pic.BlipFill?.Blip?.Embed?.Value;
                    if (embed == null) continue;
                    (int Width, int Height)? dims = null;
                    try
                    {
                        if (slidePart.GetPartById(embed) is ImagePart imgPart)
                        {
                            // The package stream may not seek; the header
                            // reader needs a seekable stream and only the
                            // first bytes (PNG/BMP/GIF headers, JPEG SOF scan).
                            using var st = imgPart.GetStream(FileMode.Open, FileAccess.Read);
                            using var head = new MemoryStream();
                            var buf = new byte[64 * 1024];
                            int n = st.Read(buf, 0, buf.Length);
                            head.Write(buf, 0, n); head.Position = 0;
                            dims = ImageSource.TryGetDimensions(head);
                        }
                    }
                    catch { }
                    if (dims is not { Width: > 0, Height: > 0 } d) continue;
                    double srcW = d.Width, srcH = d.Height;
                    var src = pic.BlipFill?.SourceRectangle;
                    if (src != null)
                    {
                        srcW *= 1 - ((src.Left?.Value ?? 0) + (src.Right?.Value ?? 0)) / 100000.0;
                        srcH *= 1 - ((src.Top?.Value ?? 0) + (src.Bottom?.Value ?? 0)) / 100000.0;
                    }
                    double boxW = bw, boxH = bh;
                    var fill = pic.BlipFill?.GetFirstChild<Drawing.Stretch>()?.FillRectangle;
                    if (fill != null)
                    {
                        boxW *= 1 - ((fill.Left?.Value ?? 0) + (fill.Right?.Value ?? 0)) / 100000.0;
                        boxH *= 1 - ((fill.Top?.Value ?? 0) + (fill.Bottom?.Value ?? 0)) / 100000.0;
                    }
                    if (srcW <= 0 || srcH <= 0 || boxW <= 0 || boxH <= 0) continue;
                    double srcRatio = srcW / srcH, boxRatio = boxW / boxH;
                    double off = Math.Abs(boxRatio / srcRatio - 1);
                    if (off <= 0.05) continue;
                    double fixH = bw / srcRatio, fixW = bh * srcRatio;
                    var picName = pic.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value;
                    issues.Add(new DocumentIssue
                    {
                        Id = $"P{++issueNum}",
                        Type = IssueType.Format,
                        Subtype = Core.IssueSubtypes.PictureAspectDistorted,
                        Severity = IssueSeverity.Warning,
                        Path = $"/slide[{slideNum}]/{BuildElementPathSegment("picture", pic, picN)}",
                        Message = $"Picture{(picName != null ? $" \"{picName}\"" : "")} is stretched: source {d.Width}x{d.Height}px ({srcRatio:0.00}:1) in a {bw / 360000.0:0.0}x{bh / 360000.0:0.0}cm box ({boxRatio:0.00}:1), {off * 100:0}% off. suggest.height={fixH / 360000.0:0.0}cm",
                        Suggestion = $"Keep the width and set height={fixH / 360000.0:0.0}cm, or keep the height and set width={fixW / 360000.0:0.0}cm, or crop the source to the box ratio."
                    });
                }
            }

            int tableIdx = 0;
            foreach (var graphicFrame in shapeTree.Descendants<GraphicFrame>())
            {
                var table = graphicFrame.Descendants<Drawing.Table>().FirstOrDefault();
                if (table == null) continue;
                tableIdx++;
                var gridColCount = table.TableGrid?.Elements<Drawing.GridColumn>().Count() ?? 0;
                if (gridColCount == 0) continue;
                int rowIdx = 0;
                foreach (var tr in table.Elements<Drawing.TableRow>())
                {
                    rowIdx++;
                    var tcCount = tr.Elements<Drawing.TableCell>().Count();
                    if (tcCount != gridColCount)
                    {
                        issues.Add(new DocumentIssue
                        {
                            Id = $"S{++issueNum}",
                            Type = IssueType.Structure,
                            Severity = IssueSeverity.Warning,
                            Path = $"/slide[{slideNum}]/table[{tableIdx}]/tr[{rowIdx}]",
                            Message = $"Row has {tcCount} cell(s) but table grid has {gridColCount} column(s). " +
                                      "Real PowerPoint silently pads/clips; other viewers may render incorrectly. " +
                                      "Add empty cells or use gridSpan to merge."
                        });
                    }
                }
            }

            // Slide-level a:fld fields (slidenum, datetime1/2/3/..., footer, header)
            // without a cached rendered text — same observability pattern as Word
            // complex fields and xlsx unevaluated formulas. PowerPoint populates
            // <a:t> inside <a:fld> when it renders the slide; a fresh authoring
            // pass with no PPT open-and-save leaves the slot blank, and the
            // slide silently shows nothing where the slide number / date should
            // have been. Issue lets agents detect the gap before the file ships.
            // Walk slide AND its layout AND master — slide-number / date-time
            // placeholders almost always live in layout/master (cSld inherits),
            // so scanning only the slide's ShapeTree misses the most common
            // shape of the bug.
            var allTrees = new List<(string Scope, DocumentFormat.OpenXml.OpenXmlElement Tree)>
            {
                ("slide", shapeTree),
            };
            if (slidePart.SlideLayoutPart?.SlideLayout?.CommonSlideData?.ShapeTree is { } layoutTree)
                allTrees.Add(("layout", layoutTree));
            if (slidePart.SlideLayoutPart?.SlideMasterPart?.SlideMaster?.CommonSlideData?.ShapeTree is { } masterTree)
                allTrees.Add(("master", masterTree));
            foreach (var (scope, tree) in allTrees)
            {
                foreach (var fld in tree.Descendants<Drawing.Field>())
                {
                    if (issueType == null && limit.HasValue && issues.Count >= limit.Value) break;
                    var fldType = fld.Type?.Value ?? "";
                    if (!IsDynamicSlideFieldType(fldType)) continue;
                    var cachedText = string.Concat(fld.Elements<Drawing.Text>().Select(t => t.Text));
                    if (!string.IsNullOrEmpty(cachedText)) continue;
                    issues.Add(new DocumentIssue
                    {
                        Id = $"U{++issueNum}",
                        Type = IssueType.Content,
                        Subtype = Core.IssueSubtypes.SlideFieldNotEvaluated,
                        Severity = IssueSeverity.Warning,
                        Path = scope == "slide"
                            ? $"/slide[{slideNum}]"
                            : $"/slide[{slideNum}] ({scope})",
                        Message = "Slide field written but not evaluated (no cached text, PowerPoint has not rendered it)",
                        Context = $"<a:fld type=\"{fldType}\"> in {scope}",
                        Suggestion = "Open in PowerPoint once so <a:t> inside <a:fld> is populated."
                    });
                }
                if (issueType == null && limit.HasValue && issues.Count >= limit.Value) break;
            }

            if (issueType == null && limit.HasValue && issues.Count >= limit.Value) break;
        }

        foreach (var issue in issues)
        {
            collector.TryAdd(issue);
            if (collector.IsFull) break;
        }

        // Cross-slide static morph check: flag slides declaring by-object transition=morph
        // that lack any matched shape pair with meaningful motion/scale/rotation.
        if (collector.ShouldScan(Core.IssueSubtypes.StaticMorphTransition))
        {
            CheckStaticMorphTransitions(slideParts, ref issueNum, collector);
        }

        // Deck-level text-only ("whiteboard") slide check: gentle Info hint when
        // >=50% of body slides (excluding cover/closing) and >=2 slides lack visual elements.
        if (collector.ShouldScan(Core.IssueSubtypes.TextOnlySlide))
        {
            CheckTextOnlySlides(slideParts, slideW, slideH, ref issueNum, collector);
        }

        // Deck-level off-slide ghost accumulation check: flags excessive off-canvas
        // staging shapes (>10 on a single slide or >30 across the deck).
        if (collector.ShouldScan(Core.IssueSubtypes.OffSlideGhostAccumulation))
        {
            CheckOffSlideGhostAccumulation(slideParts, slideW, slideH, ref issueNum, collector);
        }

        return collector.Issues;
    }

    private readonly record struct MorphShapeGeom(double X, double Y, double W, double H, double RotDeg);

    /// <summary>
    /// 2D affine coordinate map for nested PowerPoint <c>&lt;p:grpSp&gt;</c>
    /// transforms, including group-level rotation around the group center.
    /// </summary>
    private readonly record struct GroupCoordMap(
        double M11, double M12,
        double M21, double M22,
        double Tx, double Ty,
        double ScaleX, double ScaleY,
        double RotDeg)
    {
        public static GroupCoordMap Identity => new(1.0, 0.0, 0.0, 1.0, 0.0, 0.0, 1.0, 1.0, 0.0);

        public (double X, double Y, double W, double H, double RotDeg) Apply(long x, long y, long w, long h, double rotDeg)
        {
            double cx = x + w * 0.5;
            double cy = y + h * 0.5;
            double nx = M11 * cx + M12 * cy + Tx;
            double ny = M21 * cx + M22 * cy + Ty;
            double nw = w * ScaleX;
            double nh = h * ScaleY;
            return (nx - nw * 0.5, ny - nh * 0.5, nw, nh, RotDeg + rotDeg);
        }
    }

    private static GroupCoordMap ComposeGroupMap(GroupCoordMap parent, Drawing.TransformGroup? tg)
    {
        if (tg?.Offset?.X == null || tg.Offset.Y == null
            || tg.Extents?.Cx == null || tg.Extents.Cy == null
            || tg.ChildOffset?.X == null || tg.ChildOffset.Y == null
            || tg.ChildExtents?.Cx == null || tg.ChildExtents.Cy == null)
            return parent;

        long cw = tg.ChildExtents.Cx.Value;
        long ch = tg.ChildExtents.Cy.Value;
        if (cw <= 0 || ch <= 0) return parent;

        double sx = (double)tg.Extents.Cx.Value / cw;
        double sy = (double)tg.Extents.Cy.Value / ch;
        double gx = tg.Offset.X.Value;
        double gy = tg.Offset.Y.Value;
        double gw = tg.Extents.Cx.Value;
        double gh = tg.Extents.Cy.Value;
        double cx = tg.ChildOffset.X.Value;
        double cy = tg.ChildOffset.Y.Value;
        double gRot = (tg.Rotation?.Value ?? 0) / 60000.0;

        // Child local -> group unrotated: x' = gx + (x - cx)*sx, y' = gy + (y - cy)*sy
        // Then rotate around group center (gcx, gcy) by gRot.
        double rad = gRot * Math.PI / 180.0;
        double cos = Math.Cos(rad);
        double sin = Math.Sin(rad);
        double gcx = gx + gw * 0.5;
        double gcy = gy + gh * 0.5;

        double dx = gx - cx * sx - gcx;
        double dy = gy - cy * sy - gcy;

        double l11 = cos * sx;
        double l12 = -sin * sy;
        double l21 = sin * sx;
        double l22 = cos * sy;
        double ltx = cos * dx - sin * dy + gcx;
        double lty = sin * dx + cos * dy + gcy;

        return new GroupCoordMap(
            M11: parent.M11 * l11 + parent.M12 * l21,
            M12: parent.M11 * l12 + parent.M12 * l22,
            M21: parent.M21 * l11 + parent.M22 * l21,
            M22: parent.M21 * l12 + parent.M22 * l22,
            Tx: parent.M11 * ltx + parent.M12 * lty + parent.Tx,
            Ty: parent.M21 * ltx + parent.M22 * lty + parent.Ty,
            ScaleX: parent.ScaleX * sx,
            ScaleY: parent.ScaleY * sy,
            RotDeg: parent.RotDeg + gRot);
    }

    private static bool TryGetMorphTransitionOption(Slide slide, out string option)
    {
        option = "byObject";
        foreach (var child in slide.ChildElements)
        {
            OpenXmlElement? morph = null;
            if (child.LocalName == "transition")
            {
                morph = child.Descendants().FirstOrDefault(d => d.LocalName == "morph");
            }
            else if (child.LocalName == "AlternateContent")
            {
                morph = child.Descendants()
                    .Where(d => d.LocalName == "transition")
                    .SelectMany(t => t.Descendants())
                    .FirstOrDefault(m => m.LocalName == "morph");
            }

            if (morph != null)
            {
                var optAttr = morph.GetAttributes()
                    .FirstOrDefault(a => string.Equals(a.LocalName, "option", StringComparison.OrdinalIgnoreCase));
                if (!string.IsNullOrWhiteSpace(optAttr.Value))
                    option = optAttr.Value.Trim();
                return true;
            }
        }
        return false;
    }

    private sealed class MorphSlideShapes
    {
        public Dictionary<string, List<MorphShapeGeom>> ExplicitBangPairs { get; } = new(StringComparer.Ordinal);
        public Dictionary<string, List<MorphShapeGeom>> NativeKeyPairs { get; } = new(StringComparer.Ordinal);
    }

    private static MorphSlideShapes CollectMorphShapes(Slide slide)
    {
        var result = new MorphSlideShapes();
        var shapeTree = slide.CommonSlideData?.ShapeTree;
        if (shapeTree == null) return result;
        CollectMorphShapesRecursive(shapeTree, GroupCoordMap.Identity, result);
        return result;
    }

    private static void CollectMorphShapesRecursive(
        OpenXmlElement container,
        GroupCoordMap map,
        MorphSlideShapes result)
    {
        static void AddGeom(Dictionary<string, List<MorphShapeGeom>> dict, string? key, MorphShapeGeom geom)
        {
            if (string.IsNullOrWhiteSpace(key)) return;
            if (!dict.TryGetValue(key, out var list))
            {
                list = new List<MorphShapeGeom>();
                dict[key] = list;
            }
            list.Add(geom);
        }

        static void RecordShape(MorphSlideShapes target, string? name, string? text, MorphShapeGeom geom)
        {
            if (!string.IsNullOrEmpty(name) && name.StartsWith("!!", StringComparison.Ordinal))
            {
                AddGeom(target.ExplicitBangPairs, name, geom);
                return;
            }
            if (!string.IsNullOrWhiteSpace(name))
                AddGeom(target.NativeKeyPairs, "name:" + name.Trim(), geom);
            if (!string.IsNullOrWhiteSpace(text))
                AddGeom(target.NativeKeyPairs, "text:" + text.Trim(), geom);
        }

        foreach (var child in container.ChildElements)
        {
            switch (child)
            {
                case AlternateContent ac:
                {
                    OpenXmlElement? branch = ac.GetFirstChild<AlternateContentChoice>()
                        ?? (OpenXmlElement?)ac.GetFirstChild<AlternateContentFallback>();
                    if (branch != null)
                        CollectMorphShapesRecursive(branch, map, result);
                    break;
                }
                case Shape sp:
                {
                    var name = sp.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                    if (TryBox(sp.ShapeProperties?.Transform2D, out var x, out var y, out var w, out var h))
                    {
                        double rot = (sp.ShapeProperties?.Transform2D?.Rotation?.Value ?? 0) / 60000.0;
                        var t = map.Apply(x, y, w, h, rot);
                        RecordShape(result, name, GetShapeText(sp), new MorphShapeGeom(t.X, t.Y, t.W, t.H, t.RotDeg));
                    }
                    break;
                }
                case Picture pic:
                {
                    var name = pic.NonVisualPictureProperties?.NonVisualDrawingProperties?.Name?.Value;
                    if (TryBox(pic.ShapeProperties?.Transform2D, out var x, out var y, out var w, out var h))
                    {
                        double rot = (pic.ShapeProperties?.Transform2D?.Rotation?.Value ?? 0) / 60000.0;
                        var t = map.Apply(x, y, w, h, rot);
                        RecordShape(result, name, null, new MorphShapeGeom(t.X, t.Y, t.W, t.H, t.RotDeg));
                    }
                    break;
                }
                case ConnectionShape cx:
                {
                    var name = cx.NonVisualConnectionShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                    if (TryBox(cx.ShapeProperties?.Transform2D, out var x, out var y, out var w, out var h))
                    {
                        double rot = (cx.ShapeProperties?.Transform2D?.Rotation?.Value ?? 0) / 60000.0;
                        var t = map.Apply(x, y, w, h, rot);
                        RecordShape(result, name, null, new MorphShapeGeom(t.X, t.Y, t.W, t.H, t.RotDeg));
                    }
                    break;
                }
                case GraphicFrame gf:
                {
                    var name = gf.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Name?.Value;
                    var xf = gf.Transform;
                    if (xf?.Offset?.X != null && xf.Offset.Y != null
                        && xf.Extents?.Cx != null && xf.Extents.Cy != null)
                    {
                        double rot = (xf.Rotation?.Value ?? 0) / 60000.0;
                        var t = map.Apply(xf.Offset.X.Value, xf.Offset.Y.Value, xf.Extents.Cx.Value, xf.Extents.Cy.Value, rot);
                        RecordShape(result, name, null, new MorphShapeGeom(t.X, t.Y, t.W, t.H, t.RotDeg));
                    }
                    break;
                }
                case GroupShape grp:
                {
                    var name = grp.NonVisualGroupShapeProperties?.NonVisualDrawingProperties?.Name?.Value;
                    var tg = grp.GroupShapeProperties?.TransformGroup;
                    if (tg?.Offset?.X != null && tg.Offset.Y != null
                        && tg.Extents?.Cx != null && tg.Extents.Cy != null)
                    {
                        double rot = (tg.Rotation?.Value ?? 0) / 60000.0;
                        var t = map.Apply(tg.Offset.X.Value, tg.Offset.Y.Value, tg.Extents.Cx.Value, tg.Extents.Cy.Value, rot);
                        RecordShape(result, name, null, new MorphShapeGeom(t.X, t.Y, t.W, t.H, t.RotDeg));
                    }
                    var nextMap = ComposeGroupMap(map, tg);
                    CollectMorphShapesRecursive(grp, nextMap, result);
                    break;
                }
            }
        }
    }

    private static bool HasSignificantMorphDelta(MorphShapeGeom prev, MorphShapeGeom curr)
    {
        const double MinTranslateEmu = 2.0 * 360000.0; // 2cm
        const double MinScaleRatio = 0.20;             // 20%
        const double MinRotateDeg = 10.0;              // 10°

        if (Math.Abs(curr.X - prev.X) >= MinTranslateEmu - 1e-3) return true;
        if (Math.Abs(curr.Y - prev.Y) >= MinTranslateEmu - 1e-3) return true;
        if (prev.W > 0 && Math.Abs(curr.W - prev.W) / prev.W >= MinScaleRatio - 1e-9) return true;
        if (prev.H > 0 && Math.Abs(curr.H - prev.H) / prev.H >= MinScaleRatio - 1e-9) return true;

        double dRot = Math.Abs(curr.RotDeg - prev.RotDeg) % 360.0;
        if (dRot > 180.0) dRot = 360.0 - dRot;
        if (dRot >= MinRotateDeg - 1e-9) return true;

        return false;
    }

    private static bool HasAnyMovingPair(
        Dictionary<string, List<MorphShapeGeom>> prevMap,
        Dictionary<string, List<MorphShapeGeom>> currMap,
        List<string>? matchedKeys = null)
    {
        foreach (var (key, currList) in currMap)
        {
            if (!prevMap.TryGetValue(key, out var prevList)) continue;
            matchedKeys?.Add(key);
            foreach (var p in prevList)
            {
                foreach (var c in currList)
                {
                    if (HasSignificantMorphDelta(p, c))
                        return true;
                }
            }
        }
        return false;
    }

    private void CheckStaticMorphTransitions(
        List<SlidePart> slideParts,
        ref int issueNum,
        Core.IssueCollector collector)
    {
        if (slideParts.Count < 2) return;

        MorphSlideShapes? prevMorphCache = null;
        int prevCachedIndex = -1;

        for (int i = 1; i < slideParts.Count; i++)
        {
            if (collector.IsFull) break;

            var currSlide = GetSlide(slideParts[i]);
            if (!TryGetMorphTransitionOption(currSlide, out var morphOption)) continue;

            // Text-level morph modes (byWord / byChar) animate text without requiring shape motion.
            if (string.Equals(morphOption, "byWord", StringComparison.OrdinalIgnoreCase)
                || string.Equals(morphOption, "byChar", StringComparison.OrdinalIgnoreCase))
                continue;

            var prevMorphs = prevCachedIndex == i - 1 && prevMorphCache != null
                ? prevMorphCache
                : CollectMorphShapes(GetSlide(slideParts[i - 1]));
            var currMorphs = CollectMorphShapes(currSlide);
            prevMorphCache = currMorphs;
            prevCachedIndex = i;

            var matchedBangNames = new List<string>();
            bool hasEffectiveMotion = HasAnyMovingPair(
                prevMorphs.ExplicitBangPairs,
                currMorphs.ExplicitBangPairs,
                matchedBangNames);

            // When neither slide uses !! naming conventions, PowerPoint still morphs
            // natively matched shapes (e.g. duplicated slides with moved/resized objects).
            if (!hasEffectiveMotion
                && prevMorphs.ExplicitBangPairs.Count == 0
                && currMorphs.ExplicitBangPairs.Count == 0)
            {
                hasEffectiveMotion = HasAnyMovingPair(
                    prevMorphs.NativeKeyPairs,
                    currMorphs.NativeKeyPairs);
            }

            if (!hasEffectiveMotion)
            {
                int prevNum = i;
                int currNum = i + 1;
                string message;
                string context;
                if (matchedBangNames.Count == 0)
                {
                    message = $"Slide {prevNum}->{currNum} has transition=morph with no matching moving shape pairs";
                    context = $"Slide {prevNum}->{currNum} transition=morph (0 moving matched shapes)";
                }
                else
                {
                    var namesStr = string.Join(", ", matchedBangNames.Take(3));
                    if (matchedBangNames.Count > 3) namesStr += $" (+{matchedBangNames.Count - 3} more)";
                    message = $"Slide {prevNum}->{currNum} has transition=morph with static !!-named shapes ({namesStr}) — no move/resize/rotate";
                    context = $"Slide {prevNum}->{currNum} transition=morph (static: {namesStr})";
                }

                collector.TryAdd(new DocumentIssue
                {
                    Id = $"M{++issueNum}",
                    Type = IssueType.Format,
                    Subtype = Core.IssueSubtypes.StaticMorphTransition,
                    Severity = IssueSeverity.Warning,
                    Path = $"/slide[{currNum}]",
                    Message = message,
                    Context = context,
                    Suggestion = "Pair matching !!-named shapes across both slides with meaningful position (>=2cm), size (>=20%), or rotation (>=10°) changes, or remove transition=morph."
                });
            }
        }
    }

    private static bool HasVisibleShapeFill(Shape shape)
    {
        var spPr = shape.ShapeProperties;
        if (spPr != null)
        {
            if (spPr.GetFirstChild<Drawing.NoFill>() != null) return false;
            var solid = spPr.GetFirstChild<Drawing.SolidFill>();
            if (solid != null)
            {
                var alpha = solid.Descendants<Drawing.Alpha>().FirstOrDefault()?.Val?.Value;
                return !alpha.HasValue || alpha.Value > 0;
            }
            if (spPr.GetFirstChild<Drawing.GradientFill>() != null) return true;
            if (spPr.GetFirstChild<Drawing.BlipFill>() != null) return true;
            if (spPr.GetFirstChild<Drawing.PatternFill>() != null) return true;
        }
        var fillRefIdx = shape.ShapeStyle?.FillReference?.Index?.Value;
        if (fillRefIdx.HasValue && fillRefIdx.Value > 0) return true;
        return false;
    }

    private static bool HasVisibleShapeBorder(Shape shape)
    {
        var ln = shape.ShapeProperties?.GetFirstChild<Drawing.Outline>();
        if (ln != null)
        {
            if (ln.GetFirstChild<Drawing.NoFill>() != null) return false;
            var solid = ln.GetFirstChild<Drawing.SolidFill>();
            if (solid != null)
            {
                var alpha = solid.Descendants<Drawing.Alpha>().FirstOrDefault()?.Val?.Value;
                return !alpha.HasValue || alpha.Value > 0;
            }
            if (ln.GetFirstChild<Drawing.GradientFill>() != null) return true;
            if (ln.GetFirstChild<Drawing.PatternFill>() != null) return true;
        }
        var lnRefIdx = shape.ShapeStyle?.LineReference?.Index?.Value;
        if (lnRefIdx.HasValue && lnRefIdx.Value > 0) return true;
        return false;
    }

    private static bool IsLineOrDividerPreset(Shape shape)
    {
        var preset = shape.ShapeProperties?.GetFirstChild<Drawing.PresetGeometry>()?.Preset?.Value;
        if (!preset.HasValue) return false;
        return preset.Value == Drawing.ShapeTypeValues.Line
            || preset.Value == Drawing.ShapeTypeValues.StraightConnector1
            || preset.Value == Drawing.ShapeTypeValues.RightArrow
            || preset.Value == Drawing.ShapeTypeValues.LeftArrow
            || preset.Value == Drawing.ShapeTypeValues.DownArrow
            || preset.Value == Drawing.ShapeTypeValues.UpArrow;
    }

    private static bool BackgroundHasVisual(Background? bg)
    {
        var bgPr = bg?.BackgroundProperties;
        if (bgPr == null) return false;
        if (bgPr.GetFirstChild<Drawing.BlipFill>() != null) return true;
        if (bgPr.GetFirstChild<Drawing.GradientFill>() != null) return true;
        if (bgPr.GetFirstChild<Drawing.PatternFill>() != null) return true;
        return false;
    }

    private bool SlideHasVisualBackground(SlidePart slidePart)
    {
        if (BackgroundHasVisual(GetSlide(slidePart).CommonSlideData?.Background))
            return true;
        if (BackgroundHasVisual(slidePart.SlideLayoutPart?.SlideLayout?.CommonSlideData?.Background))
            return true;
        return false;
    }

    private static bool SlideHasVisualElement(
        OpenXmlElement container,
        GroupCoordMap map,
        long slideW,
        long slideH,
        out bool hasAnyText)
    {
        const double MinVisualShapeAreaCm2 = 2.0;
        const double MinDividerLenCm = 2.0;
        hasAnyText = false;
        bool hasVisual = false;

        foreach (var child in container.ChildElements)
        {
            switch (child)
            {
                case AlternateContent ac:
                {
                    OpenXmlElement? branch = ac.GetFirstChild<AlternateContentChoice>()
                        ?? (OpenXmlElement?)ac.GetFirstChild<AlternateContentFallback>();
                    if (branch != null)
                    {
                        if (SlideHasVisualElement(branch, map, slideW, slideH, out bool acText))
                            hasVisual = true;
                        if (acText) hasAnyText = true;
                    }
                    break;
                }
                case GroupShape grp:
                {
                    var nextMap = ComposeGroupMap(map, grp.GroupShapeProperties?.TransformGroup);
                    if (SlideHasVisualElement(grp, nextMap, slideW, slideH, out bool grpText))
                        hasVisual = true;
                    if (grpText) hasAnyText = true;
                    break;
                }
                case GraphicFrame gf:
                {
                    bool isVisualFrame = gf.Descendants<Drawing.Table>().Any()
                        || gf.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>().Any()
                        || IsExtendedChartFrame(gf)
                        || gf.Descendants().Any(d => d.LocalName is "chart" or "tbl" or "oleObj" or "relIds");
                    if (isVisualFrame)
                    {
                        var xf = gf.Transform;
                        if (xf?.Offset?.X != null && xf.Offset.Y != null
                            && xf.Extents?.Cx != null && xf.Extents.Cy != null)
                        {
                            var t = map.Apply(xf.Offset.X.Value, xf.Offset.Y.Value, xf.Extents.Cx.Value, xf.Extents.Cy.Value, 0);
                            if (t.W > 0 && t.H > 0 && t.X < slideW && t.X + t.W > 0 && t.Y < slideH && t.Y + t.H > 0)
                                hasVisual = true;
                        }
                        else
                        {
                            hasVisual = true;
                        }
                    }
                    break;
                }
                case Picture pic:
                {
                    if (TryBox(pic.ShapeProperties?.Transform2D, out var px, out var py, out var pw, out var ph))
                    {
                        var t = map.Apply(px, py, pw, ph, 0);
                        if (t.W > 0 && t.H > 0 && t.X < slideW && t.X + t.W > 0 && t.Y < slideH && t.Y + t.H > 0)
                            hasVisual = true;
                    }
                    else
                    {
                        hasVisual = true;
                    }
                    break;
                }
                case ConnectionShape cx:
                {
                    if (TryBox(cx.ShapeProperties?.Transform2D, out var cxX, out var cxY, out var cxW, out var cxH))
                    {
                        var t = map.Apply(cxX, cxY, cxW, cxH, 0);
                        if ((t.W > 0 || t.H > 0) && t.X <= slideW && t.X + t.W >= 0 && t.Y <= slideH && t.Y + t.H >= 0)
                            hasVisual = true;
                    }
                    else
                    {
                        hasVisual = true;
                    }
                    break;
                }
                case Shape sp:
                {
                    if (!hasAnyText && !string.IsNullOrWhiteSpace(GetShapeText(sp)))
                        hasAnyText = true;

                    if (!hasVisual && TryBox(sp.ShapeProperties?.Transform2D, out var sx, out var sy, out var sw, out var sh))
                    {
                        bool hasFill = HasVisibleShapeFill(sp);
                        bool hasBorder = HasVisibleShapeBorder(sp);
                        if (hasFill || hasBorder)
                        {
                            var t = map.Apply(sx, sy, sw, sh, 0);
                            double ix1 = Math.Max(0.0, t.X);
                            double iy1 = Math.Max(0.0, t.Y);
                            double ix2 = Math.Min((double)slideW, t.X + t.W);
                            double iy2 = Math.Min((double)slideH, t.Y + t.H);
                            double wCm = Math.Max(0.0, ix2 - ix1) / 360000.0;
                            double hCm = Math.Max(0.0, iy2 - iy1) / 360000.0;
                            if (wCm * hCm >= MinVisualShapeAreaCm2 - 1e-9)
                            {
                                hasVisual = true;
                            }
                            else if (hasBorder && IsLineOrDividerPreset(sp)
                                && Math.Sqrt(wCm * wCm + hCm * hCm) >= MinDividerLenCm - 1e-9)
                            {
                                hasVisual = true;
                            }
                        }
                    }
                    break;
                }
            }
        }

        return hasVisual;
    }

    private void CheckTextOnlySlides(
        List<SlidePart> slideParts,
        long slideW,
        long slideH,
        ref int issueNum,
        Core.IssueCollector collector)
    {
        int totalSlides = slideParts.Count;
        if (totalSlides < 3) return;

        // Exclude Slide 1 (cover) and the last slide (closing/Q&A) so minimalist
        // title/closing slides never trigger false positives.
        int bodyStart = 1;
        int bodyEnd = totalSlides - 1;
        int bodyCount = bodyEnd - bodyStart;
        if (bodyCount < 2) return;

        var textOnlyBodySlides = new List<int>();
        for (int i = bodyStart; i < bodyEnd; i++)
        {
            if (SlideHasVisualBackground(slideParts[i])) continue;
            var shapeTree = GetSlide(slideParts[i]).CommonSlideData?.ShapeTree;
            if (shapeTree == null) continue;
            bool hasVisual = SlideHasVisualElement(shapeTree, GroupCoordMap.Identity, slideW, slideH, out bool hasAnyText);
            if (!hasVisual && hasAnyText)
                textOnlyBodySlides.Add(i + 1);
        }

        // Conservative threshold: >=50% of body slides AND at least 2 body slides.
        if (textOnlyBodySlides.Count >= 2 && textOnlyBodySlides.Count * 2 >= bodyCount)
        {
            var slideList = string.Join(", ", textOnlyBodySlides);
            int pct = (int)Math.Round(100.0 * textOnlyBodySlides.Count / bodyCount);
            collector.TryAdd(new DocumentIssue
            {
                Id = $"L{++issueNum}",
                Type = IssueType.Format,
                Subtype = Core.IssueSubtypes.TextOnlySlide,
                Severity = IssueSeverity.Info,
                Path = "/slides",
                Message = $"Text-only body slides ({textOnlyBodySlides.Count}/{bodyCount}, {pct}%): Slides {slideList} lack visual elements",
                Context = $"Slides {slideList}",
                Suggestion = "Consider adding visual blocks (filled/bordered cards >=2cm², charts, tables, images, or dividers) to break up plain text layouts."
            });
        }
    }

    private void CheckOffSlideGhostAccumulation(
        List<SlidePart> slideParts,
        long slideW,
        long slideH,
        ref int issueNum,
        Core.IssueCollector collector)
    {
        const int MaxPerSlideOffCanvas = 10;
        const int MaxDeckOffCanvas = 30;

        int totalOffSlide = 0;
        var hotSlides = new List<(int SlideNum, int Count)>();

        for (int i = 0; i < slideParts.Count; i++)
        {
            var shapeTree = GetSlide(slideParts[i]).CommonSlideData?.ShapeTree;
            if (shapeTree == null) continue;

            int slideOff = 0;
            foreach (var el in shapeTree.ChildElements)
            {
                long x, y, w, h;
                switch (el)
                {
                    case Shape sp when TryBox(sp.ShapeProperties?.Transform2D, out x, out y, out w, out h):
                        break;
                    case Picture pic when TryBox(pic.ShapeProperties?.Transform2D, out x, out y, out w, out h):
                        break;
                    case ConnectionShape cx when TryBox(cx.ShapeProperties?.Transform2D, out x, out y, out w, out h):
                        break;
                    case GraphicFrame gf when gf.Transform?.Offset?.X != null && gf.Transform.Offset.Y != null
                        && gf.Transform.Extents?.Cx != null && gf.Transform.Extents.Cy != null:
                        x = gf.Transform.Offset.X.Value;
                        y = gf.Transform.Offset.Y.Value;
                        w = gf.Transform.Extents.Cx.Value;
                        h = gf.Transform.Extents.Cy.Value;
                        break;
                    case GroupShape grp when grp.GroupShapeProperties?.TransformGroup is { } tg
                        && tg.Offset?.X != null && tg.Offset.Y != null
                        && tg.Extents?.Cx != null && tg.Extents.Cy != null:
                        x = tg.Offset.X.Value;
                        y = tg.Offset.Y.Value;
                        w = tg.Extents.Cx.Value;
                        h = tg.Extents.Cy.Value;
                        break;
                    default:
                        continue;
                }

                if (w <= 0 || h <= 0) continue;
                bool fullyOutside = x >= slideW || y >= slideH || x + w <= 0 || y + h <= 0;
                if (fullyOutside) slideOff++;
            }

            totalOffSlide += slideOff;
            if (slideOff > MaxPerSlideOffCanvas)
                hotSlides.Add((i + 1, slideOff));
        }

        if (hotSlides.Count > 0 || totalOffSlide > MaxDeckOffCanvas)
        {
            var detail = hotSlides.Count > 0
                ? string.Join(", ", hotSlides.Select(s => $"Slide {s.SlideNum} ({s.Count})"))
                : $"total {totalOffSlide} across {slideParts.Count} slides";
            collector.TryAdd(new DocumentIssue
            {
                Id = $"G{++issueNum}",
                Type = IssueType.Format,
                Subtype = Core.IssueSubtypes.OffSlideGhostAccumulation,
                Severity = IssueSeverity.Warning,
                Path = hotSlides.Count == 1 ? $"/slide[{hotSlides[0].SlideNum}]" : "/slides",
                Message = $"Off-slide ghost accumulation: {totalOffSlide} off-canvas element(s) ({detail})",
                Context = detail,
                Suggestion = "Remove unused off-canvas staging/ghost shapes left behind by cloned slides."
            });
        }
    }

    // IsDynamicSlideFieldType has been collapsed into Helpers.cs's
    // IsDynamicSlideFieldTypeStatic — single source of truth.
    private static bool IsDynamicSlideFieldType(string fldType) => IsDynamicSlideFieldTypeStatic(fldType);

    /// <summary>
    /// Would this shape's fill hide whatever sits beneath it? True only for an
    /// EXPLICIT opaque fill — opaque solid (via <see cref="TryOpaqueRgbLuminance"/>),
    /// or a picture / pattern / gradient fill. Explicit no-fill, a translucent
    /// solid, and an absent (inherited) fill all return false so the occlusion
    /// check keeps its false-positive rate near zero.
    /// </summary>
    private static bool IsOpaqueOccluder(Shape s)
    {
        var sp = s.ShapeProperties;
        if (sp == null) return false;
        if (sp.GetFirstChild<Drawing.NoFill>() != null) return false;
        var solid = sp.GetFirstChild<Drawing.SolidFill>();
        if (solid != null) return TryOpaqueRgbLuminance(ReadColorFromFill(solid), out _, out _);
        if (sp.GetFirstChild<Drawing.BlipFill>() != null) return true;
        if (sp.GetFirstChild<Drawing.PatternFill>() != null) return true;
        if (sp.GetFirstChild<Drawing.GradientFill>() != null) return true;
        return false; // inherited / no explicit fill → conservatively not an occluder
    }

    /// <summary>
    /// Parse a <see cref="ReadColorFromFill"/> result into a perceived luminance
    /// (0–255, <c>r*0.299 + g*0.587 + b*0.114</c>) for the low-contrast check.
    /// Returns false — caller skips — for anything that is not a clean opaque
    /// explicit RGB: scheme/preset/system color names (non-hex), colors carrying
    /// a <c>+lumMod/+shade/…</c> transform suffix, and translucent colors
    /// (8-digit <c>RRGGBBAA</c> with alpha &lt; 80%). This keeps the check on
    /// firmly declared ground where the false-positive rate is near zero.
    /// </summary>
    private static bool TryOpaqueRgbLuminance(string? color, out double luminance, out string hex6)
    {
        luminance = 0;
        hex6 = "";
        if (string.IsNullOrEmpty(color)) return false;
        if (color.Contains('+')) return false;          // +lumMod/+shade transform — brightness shifts, skip
        var hex = color.TrimStart('#');
        if (hex.Length != 6 && hex.Length != 8) return false;   // scheme names / partial → skip
        foreach (var c in hex) if (!Uri.IsHexDigit(c)) return false;
        if (hex.Length == 8)
        {
            int a = Convert.ToInt32(hex.Substring(6, 2), 16); // CSS RRGGBBAA — alpha last
            if (a < 0.80 * 255) return false;            // translucent (ghost / watermark) — intentional, skip
            hex = hex.Substring(0, 6);
        }
        int r = Convert.ToInt32(hex.Substring(0, 2), 16);
        int g = Convert.ToInt32(hex.Substring(2, 2), 16);
        int b = Convert.ToInt32(hex.Substring(4, 2), 16);
        luminance = r * 0.299 + g * 0.587 + b * 0.114;
        hex6 = hex.ToUpperInvariant();
        return true;
    }
}
