// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeCli.Core;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeCli.Handlers;

public partial class ExcelHandler
{
    public string ViewAsText(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null, string? range = null)
    {
        var clip = ParseViewRange(range);
        var sb = new StringBuilder();
        var sheets = GetWorksheets();
        int sheetIdx = 0;
        int emitted = 0;
        bool truncated = false;

        foreach (var (sheetName, worksheetPart) in sheets)
        {
            if (truncated) break;
            if (clip != null && !string.Equals(sheetName, clip.Value.Sheet, StringComparison.OrdinalIgnoreCase)) continue;
            sb.AppendLine($"=== Sheet: {sheetName} ===");
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            int totalRows = sheetData.Elements<Row>().Count();
            var evaluator = new Core.FormulaEvaluator(sheetData, _doc.WorkbookPart);
            int lineNum = 0;
            foreach (var row in sheetData.Elements<Row>())
            {
                lineNum++;
                if (startLine.HasValue && lineNum < startLine.Value) continue;
                if (endLine.HasValue && lineNum > endLine.Value) break;
                if (clip != null)
                {
                    var rowRefClip = (int)(row.RowIndex?.Value ?? (uint)lineNum);
                    if (rowRefClip < clip.Value.R1) continue;
                    if (rowRefClip > clip.Value.R2) break;
                }

                if (maxLines.HasValue && emitted >= maxLines.Value)
                {
                    sb.AppendLine($"... (showed {emitted} rows, {totalRows} total in sheet, use --start/--end to view more)");
                    truncated = true;
                    break;
                }

                var cellElements = row.Elements<Cell>();
                if (cols != null)
                    cellElements = cellElements.Where(c => cols.Contains(ParseCellReference(c.CellReference?.Value ?? "A1").Column));
                if (clip != null)
                    cellElements = cellElements.Where(c =>
                    {
                        var ci = ColumnNameToIndex(ParseCellReference(c.CellReference?.Value ?? "A1").Column);
                        return ci >= clip.Value.C1 && ci <= clip.Value.C2;
                    });
                // Prefix each cell with its A1 address so a sparse row stays unambiguous
                // (tab-position != column when gaps collapse).
                // Agents parse per tab-token with ^([A-Z]+\d+)=(.*)$.
                var cells = cellElements
                    .Select(c => $"{c.CellReference?.Value ?? "?"}={GetCellDisplayValue(c, evaluator)}")
                    .ToArray();
                var rowRef = row.RowIndex?.Value ?? (uint)lineNum;
                sb.AppendLine($"[/{sheetName}/row[{rowRef}]] {string.Join("\t", cells)}");
                emitted++;
            }

            sheetIdx++;
            if (sheetIdx < sheets.Count) sb.AppendLine();
        }

        return sb.ToString().TrimEnd();
    }

    /// <summary>
    /// Parse an xlsx cell-range target ('Sheet1!A1:C10', '/Sheet1/A1:C10',
    /// or a single cell 'Sheet1!B5') into an inclusive 1-based rectangle.
    /// Corner order is normalized (C10:A1 works). The sheet must exist —
    /// unknown names throw not_found listing the available sheets.
    /// Set <paramref name="ignoreInvalid"/> for callers that also accept non-cell paths.
    /// </summary>
    private (string Sheet, int R1, int C1, int R2, int C2)? ParseViewRange(string? range, bool ignoreInvalid = false)
    {
        if (string.IsNullOrWhiteSpace(range)) return null;
        var c = range.Trim();
        // Sheet1!A1:C3 → /Sheet1/A1:C3 (same normalization as screenshot --range)
        var bang = c.IndexOf('!');
        if (bang > 0 && !c.StartsWith('/'))
            c = "/" + c[..bang] + "/" + c[(bang + 1)..];
        var m = Regex.Match(c, @"^/([^/]+)/([A-Za-z]{1,3}\d+)(?::([A-Za-z]{1,3}\d+))?$");
        if (!m.Success)
        {
            if (ignoreInvalid) return null;
            throw new Core.CliException(
                $"Invalid --range '{range}'. Expected 'Sheet1!A1:C10', '/Sheet1/A1:C10', or a single cell 'Sheet1!B5'.")
            { Code = "invalid_value" };
        }

        var sheet = m.Groups[1].Value;
        var names = GetWorksheets().Select(s => s.Item1).ToList();
        var resolved = names.FirstOrDefault(n => string.Equals(n, sheet, StringComparison.OrdinalIgnoreCase));
        if (resolved == null)
            throw new Core.CliException(
                $"--range sheet '{sheet}' not found. Available sheets: {string.Join(", ", names)}")
            { Code = "not_found", ValidValues = names.ToArray() };

        var (col1, row1) = ParseCellReference(m.Groups[2].Value);
        var (col2, row2) = m.Groups[3].Success ? ParseCellReference(m.Groups[3].Value) : (col1, row1);
        int c1 = ColumnNameToIndex(col1), c2 = ColumnNameToIndex(col2);
        return (resolved,
            Math.Min(row1, row2), Math.Min(c1, c2),
            Math.Max(row1, row2), Math.Max(c1, c2));
    }

    public string ViewAsAnnotated(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null)
    {
        var sb = new StringBuilder();
        var sheets = GetWorksheets();
        int emitted = 0;
        bool truncated = false;

        foreach (var (sheetName, worksheetPart) in sheets)
        {
            if (truncated) break;
            sb.AppendLine($"=== Sheet: {sheetName} ===");
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            int totalRows = sheetData.Elements<Row>().Count();
            // CONSISTENCY(view-text-evaluator): annotated mode must construct
            // the same FormulaEvaluator that view text uses, so a formula
            // cell with evaluated=true (cached <v> OR evaluator prediction)
            // surfaces the real value instead of the #OCLI_NOTEVAL! sentinel.
            // Without this, GetCellDisplayValue falls through with no
            // evaluator and emits the sentinel for every empty-cache formula.
            var evaluator = new Core.FormulaEvaluator(sheetData, _doc.WorkbookPart);
            int lineNum = 0;
            foreach (var row in sheetData.Elements<Row>())
            {
                lineNum++;
                if (startLine.HasValue && lineNum < startLine.Value) continue;
                if (endLine.HasValue && lineNum > endLine.Value) break;

                if (maxLines.HasValue && emitted >= maxLines.Value)
                {
                    sb.AppendLine($"... (showed {emitted} rows, {totalRows} total in sheet, use --start/--end to view more)");
                    truncated = true;
                    break;
                }

                var cellElements = row.Elements<Cell>();
                if (cols != null)
                    cellElements = cellElements.Where(c => cols.Contains(ParseCellReference(c.CellReference?.Value ?? "A1").Column));

                foreach (var cell in cellElements)
                {
                    var cellRef = cell.CellReference?.Value ?? "?";
                    var value = GetCellDisplayValue(cell, evaluator);
                    var formula = Core.SharedFormulaResolver.ResolveText(cell);
                    var type = GetCellTypeName(cell);

                    var annotation = formula != null ? $"={formula}" : type;
                    var warn = "";

                    if (string.IsNullOrEmpty(value) && formula == null)
                        warn = " \u26a0 empty";
                    else if (formula != null && IsExcelErrorValue(cell, value))
                        warn = " \u26a0 formula error";

                    sb.AppendLine($"  {cellRef}: [{value}] \u2190 {annotation}{warn}");
                }
                emitted++;
            }
        }

        return sb.ToString().TrimEnd();
    }

    public string ViewAsOutline()
    {
        var sb = new StringBuilder();
        var workbook = _doc.WorkbookPart?.Workbook;
        if (workbook == null) return "(empty workbook)";

        var sheets = workbook.GetFirstChild<Sheets>();
        if (sheets == null) return "(no sheets)";

        sb.AppendLine($"File: {Path.GetFileName(_filePath)}");

        foreach (var sheet in sheets.Elements<Sheet>())
        {
            var name = sheet.Name?.Value ?? "?";
            var sheetId = sheet.Id?.Value;
            if (sheetId == null) continue;

            var worksheetPart = (WorksheetPart)_doc.WorkbookPart!.GetPartById(sheetId);
            var worksheet = GetSheet(worksheetPart);
            var sheetData = worksheet.GetFirstChild<SheetData>();

            int rowCount = sheetData?.Elements<Row>().Count() ?? 0;
            int colCount = GetSheetColumnCount(worksheet, sheetData);

            int formulaCount = 0;
            int errorCount = 0;
            if (sheetData != null)
            {
                formulaCount = sheetData.Descendants<CellFormula>().Count();
                foreach (var cell in sheetData.Descendants<Cell>())
                    if (IsExcelErrorValue(cell, GetCellDisplayValue(cell))) errorCount++;
            }

            var formulaInfo = formulaCount > 0 ? $", {formulaCount} formula(s)" : "";
            var errorInfo = errorCount > 0 ? $", {errorCount} error cell(s)" : "";

            // Pivot tables are stored as pivotTableDefinition XML; their rendered cells
            // are NOT materialized into sheetData (Excel/Calc re-render from pivotCacheRecords
            // at display time). Without this hint, a pivot-only sheet looks like "0 rows × 0 cols"
            // and users think it's empty. Surface the pivot count explicitly.
            // See also: query pivottable.
            int pivotCount = worksheetPart.PivotTableParts.Count();
            var pivotInfo = pivotCount > 0 ? $", {pivotCount} pivot table(s)" : "";

            int oleCount = CountSheetOleObjects(worksheetPart);
            var oleInfo = oleCount > 0 ? $", {oleCount} ole object(s)" : "";

            int tableCount = worksheetPart.TableDefinitionParts.Count();
            var tableInfo = tableCount > 0 ? $", {tableCount} table(s)" : "";

            int chartCount = worksheetPart.DrawingsPart is { } dp ? GetExcelCharts(dp).Count : 0;
            var chartInfo = chartCount > 0 ? $", {chartCount} chart(s)" : "";

            sb.AppendLine($"\u251c\u2500\u2500 \"{name}\" ({rowCount} rows \u00d7 {colCount} cols{formulaInfo}{errorInfo}{tableInfo}{chartInfo}{pivotInfo}{oleInfo})");
        }

        return sb.ToString().TrimEnd();
    }

    // CONSISTENCY(ole-stats): per-sheet OLE counter shared by outline and
    // outlineJson. Same dedup rule as ViewAsStats — referenced oleObject
    // elements count once, orphan embedded/package parts add extras.
    private int CountSheetOleObjects(WorksheetPart worksheetPart)
    {
        int count = 0;
        var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var oleEl in GetSheet(worksheetPart).Descendants<OleObject>())
        {
            count++;
            if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                referenced.Add(rid);
        }
        count += worksheetPart.EmbeddedObjectParts.Count(p => !referenced.Contains(worksheetPart.GetIdOfPart(p)));
        count += worksheetPart.EmbeddedPackageParts.Count(p => !referenced.Contains(worksheetPart.GetIdOfPart(p)));
        return count;
    }

    public string ViewAsStats()
    {
        var sb = new StringBuilder();
        var sheets = GetWorksheets();
        int totalCells = 0;
        int emptyCells = 0;
        int formulaCells = 0;
        int errorCells = 0;
        var typeCounts = new Dictionary<string, int>();

        foreach (var (sheetName, worksheetPart) in sheets)
        {
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            foreach (var row in sheetData.Elements<Row>())
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    totalCells++;
                    var value = GetCellDisplayValue(cell);
                    if (string.IsNullOrEmpty(value)) emptyCells++;
                    if (cell.CellFormula != null) formulaCells++;
                    if (IsExcelErrorValue(cell, value)) errorCells++;

                    var type = GetCellTypeName(cell);
                    typeCounts[type] = typeCounts.GetValueOrDefault(type) + 1;
                }
            }
        }

        // OLE object count across all sheets. Same dedup rule as
        // CollectOleNodesForSheet: referenced parts count as one entry
        // (via their oleObject element), orphan parts add extras.
        int oleCount = 0;
        foreach (var (_, worksheetPart) in sheets)
        {
            var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var oleEl in GetSheet(worksheetPart).Descendants<OleObject>())
            {
                oleCount++;
                if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                    referenced.Add(rid);
            }
            oleCount += worksheetPart.EmbeddedObjectParts.Count(p => !referenced.Contains(worksheetPart.GetIdOfPart(p)));
            oleCount += worksheetPart.EmbeddedPackageParts.Count(p => !referenced.Contains(worksheetPart.GetIdOfPart(p)));
        }

        sb.AppendLine($"Sheets: {sheets.Count}");
        sb.AppendLine($"Total Cells: {totalCells}");
        sb.AppendLine($"Empty Cells: {emptyCells}");
        sb.AppendLine($"Formula Cells: {formulaCells}");
        sb.AppendLine($"Error Cells: {errorCells}");
        if (oleCount > 0) sb.AppendLine($"OLE Objects: {oleCount}");
        sb.AppendLine();
        sb.AppendLine("Data Type Distribution:");
        foreach (var (type, count) in typeCounts.OrderByDescending(kv => kv.Value))
            sb.AppendLine($"  {type}: {count}");

        return sb.ToString().TrimEnd();
    }

    public JsonNode ViewAsStatsJson()
    {
        var sheets = GetWorksheets();
        int totalCells = 0, emptyCells = 0, formulaCells = 0, errorCells = 0;
        var typeCounts = new Dictionary<string, int>();

        foreach (var (sheetName, worksheetPart) in sheets)
        {
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            foreach (var row in sheetData.Elements<Row>())
                foreach (var cell in row.Elements<Cell>())
                {
                    totalCells++;
                    var value = GetCellDisplayValue(cell);
                    if (string.IsNullOrEmpty(value)) emptyCells++;
                    if (cell.CellFormula != null) formulaCells++;
                    if (IsExcelErrorValue(cell, value)) errorCells++;
                    var type = GetCellTypeName(cell);
                    typeCounts[type] = typeCounts.GetValueOrDefault(type) + 1;
                }
        }

        int oleCountJson = 0;
        foreach (var (_, worksheetPart) in sheets)
        {
            var refSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var oleEl in GetSheet(worksheetPart).Descendants<OleObject>())
            {
                oleCountJson++;
                if (oleEl.Id?.Value is string rid && !string.IsNullOrEmpty(rid))
                    refSet.Add(rid);
            }
            oleCountJson += worksheetPart.EmbeddedObjectParts.Count(p => !refSet.Contains(worksheetPart.GetIdOfPart(p)));
            oleCountJson += worksheetPart.EmbeddedPackageParts.Count(p => !refSet.Contains(worksheetPart.GetIdOfPart(p)));
        }

        var result = new JsonObject
        {
            ["sheets"] = sheets.Count,
            ["totalCells"] = totalCells,
            ["emptyCells"] = emptyCells,
            ["formulaCells"] = formulaCells,
            ["errorCells"] = errorCells,
            ["oleObjects"] = oleCountJson,
        };

        var types = new JsonObject();
        foreach (var (type, count) in typeCounts.OrderByDescending(kv => kv.Value))
            types[type] = count;
        result["dataTypeDistribution"] = types;

        return result;
    }

    public JsonNode ViewAsOutlineJson()
    {
        var workbook = _doc.WorkbookPart?.Workbook;
        if (workbook == null) return new JsonObject();

        var sheetsEl = workbook.GetFirstChild<Sheets>();
        if (sheetsEl == null) return new JsonObject { ["fileName"] = Path.GetFileName(_filePath), ["sheets"] = new JsonArray() };

        var sheetsArray = new JsonArray();
        foreach (var sheet in sheetsEl.Elements<Sheet>())
        {
            var name = sheet.Name?.Value ?? "?";
            var sheetId = sheet.Id?.Value;
            if (sheetId == null) continue;

            var worksheetPart = (WorksheetPart)_doc.WorkbookPart!.GetPartById(sheetId);
            var worksheet = GetSheet(worksheetPart);
            var sheetData = worksheet.GetFirstChild<SheetData>();
            int rowCount = sheetData?.Elements<Row>().Count() ?? 0;
            int colCount = GetSheetColumnCount(worksheet, sheetData);
            int formulaCount = sheetData?.Descendants<CellFormula>().Count() ?? 0;
            int errorCount = 0;
            if (sheetData != null)
                foreach (var cell in sheetData.Descendants<Cell>())
                    if (IsExcelErrorValue(cell, GetCellDisplayValue(cell))) errorCount++;

            int oleCount = CountSheetOleObjects(worksheetPart);
            int tableCount = worksheetPart.TableDefinitionParts.Count();
            int chartCount = worksheetPart.DrawingsPart is { } dp ? GetExcelCharts(dp).Count : 0;
            var sheetObj = new JsonObject
            {
                ["name"] = name,
                ["rows"] = rowCount,
                ["cols"] = colCount,
                ["formulas"] = formulaCount,
                ["errorCells"] = errorCount,
                ["tables"] = tableCount,
                ["charts"] = chartCount,
                ["oleObjects"] = oleCount
            };
            sheetsArray.Add((JsonNode)sheetObj);
        }

        return new JsonObject
        {
            ["fileName"] = Path.GetFileName(_filePath),
            ["sheets"] = sheetsArray
        };
    }

    public JsonNode ViewAsTextJson(int? startLine = null, int? endLine = null, int? maxLines = null, HashSet<string>? cols = null, string? range = null)
    {
        var clip = ParseViewRange(range);
        var sheetsArray = new JsonArray();
        var worksheets = GetWorksheets();
        int emitted = 0;
        bool truncated = false;

        foreach (var (sheetName, worksheetPart) in worksheets)
        {
            if (truncated) break;
            if (clip != null && !string.Equals(sheetName, clip.Value.Sheet, StringComparison.OrdinalIgnoreCase)) continue;
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            var rowsArray = new JsonArray();
            int lineNum = 0;
            int totalRows = sheetData.Elements<Row>().Count();
            bool sheetTruncated = false;
            foreach (var row in sheetData.Elements<Row>())
            {
                lineNum++;
                if (startLine.HasValue && lineNum < startLine.Value) continue;
                if (endLine.HasValue && lineNum > endLine.Value) break;
                if (clip != null)
                {
                    var rowRefClip = (int)(row.RowIndex?.Value ?? (uint)lineNum);
                    if (rowRefClip < clip.Value.R1) continue;
                    if (rowRefClip > clip.Value.R2) break;
                }
                if (maxLines.HasValue && emitted >= maxLines.Value) { truncated = true; sheetTruncated = true; break; }

                var cellElements = row.Elements<Cell>();
                if (cols != null)
                    cellElements = cellElements.Where(c => cols.Contains(ParseCellReference(c.CellReference?.Value ?? "A1").Column));
                if (clip != null)
                    cellElements = cellElements.Where(c =>
                    {
                        var ci = ColumnNameToIndex(ParseCellReference(c.CellReference?.Value ?? "A1").Column);
                        return ci >= clip.Value.C1 && ci <= clip.Value.C2;
                    });

                var cellsObj = new JsonObject();
                foreach (var cell in cellElements)
                {
                    var cellRef = cell.CellReference?.Value ?? "?";
                    cellsObj[cellRef] = GetCellDisplayValue(cell);
                }

                var rowRef = row.RowIndex?.Value ?? (uint)lineNum;
                rowsArray.Add((JsonNode)new JsonObject
                {
                    ["row"] = (int)rowRef,
                    ["cells"] = cellsObj
                });
                emitted++;
            }

            // Text mode prints "... (showed N rows, M total in sheet)"; the
            // JSON form carried no equivalent, so a --max-lines cut was
            // indistinguishable from a sheet that simply ended there.
            var sheetObj = new JsonObject
            {
                ["name"] = sheetName,
                ["totalRows"] = totalRows,
                ["rows"] = rowsArray
            };
            if (sheetTruncated) sheetObj["truncated"] = true;
            sheetsArray.Add((JsonNode)sheetObj);
        }

        var result = new JsonObject { ["sheets"] = sheetsArray, ["totalSheets"] = worksheets.Count };
        if (truncated) result["truncated"] = true;
        return result;
    }

    private static int GetSheetColumnCount(Worksheet worksheet, SheetData? sheetData)
    {
        // Try SheetDimension first (e.g., <dimension ref="A1:F20"/>)
        var dimRef = worksheet.GetFirstChild<SheetDimension>()?.Reference?.Value;
        if (!string.IsNullOrEmpty(dimRef))
        {
            var parts = dimRef.Split(':');
            if (parts.Length == 2)
            {
                var endRef = parts[1];
                var col = new string(endRef.TakeWhile(char.IsLetter).ToArray());
                if (!string.IsNullOrEmpty(col))
                    return ColumnNameToIndex(col);
            }
            // Single-cell dimension like "A1" means 1 column
            if (parts.Length == 1)
            {
                var col = new string(parts[0].TakeWhile(char.IsLetter).ToArray());
                if (!string.IsNullOrEmpty(col))
                    return ColumnNameToIndex(col);
            }
        }

        // Fallback: scan all rows for max cell count
        if (sheetData == null) return 0;
        int maxCols = 0;
        foreach (var row in sheetData.Elements<Row>())
        {
            var count = row.Elements<Cell>().Count();
            if (count > maxCols) maxCols = count;
        }
        return maxCols;
    }

    public List<DocumentIssue> ViewAsIssues(string? issueType = null, int? limit = null)
    {
        var issues = new List<DocumentIssue>();
        int issueNum = 0;
        // Reset the per-invocation worksheet cache so a long-lived handler
        // sees sheet add/rename/delete between successive calls.
        _viewAsIssuesWorksheetCache = null;
        _viewAsIssuesSheetNameCache = null;

        // Should the scan that produces issues of `subtypeName` run?
        // True when no filter is active, when the filter is the broad bucket
        // the subtype belongs to, or when the filter names the subtype exactly.
        // Centralising this keeps every inline gate consistent with the final
        // filter while avoiding expensive scans for unrelated buckets.
        bool ShouldScan(string subtypeName, IssueType bucket = IssueType.Content)
        {
            if (issueType == null) return true;
            var bucketMatch = bucket switch
            {
                IssueType.Format => string.Equals(issueType, "format", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(issueType, "f", StringComparison.OrdinalIgnoreCase),
                IssueType.Content => string.Equals(issueType, "content", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(issueType, "c", StringComparison.OrdinalIgnoreCase),
                IssueType.Structure => string.Equals(issueType, "structure", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(issueType, "s", StringComparison.OrdinalIgnoreCase),
                _ => false
            };
            return string.Equals(issueType, subtypeName, StringComparison.OrdinalIgnoreCase)
                || bucketMatch;
        }

        // cachedValue vs computedValue agreement (1e-9 relative tolerance for
        // numerics) is shared with the save-time cache sweep — see
        // CachedComputedAgree in ExcelHandler.FormulaCache.cs.
        var sheets = GetWorksheets();
        foreach (var (sheetName, worksheetPart) in sheets)
        {
            var sheetData = GetSheet(worksheetPart).GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            var evaluator = new Core.FormulaEvaluator(sheetData, _doc.WorkbookPart);

            foreach (var row in sheetData.Elements<Row>())
            {
                foreach (var cell in row.Elements<Cell>())
                {
                    var cellRef = cell.CellReference?.Value ?? "?";
                    var value = GetCellDisplayValue(cell);

                    // Centralised detection in IsExcelErrorValue(cell, value)
                    // — value-shape match plus the cell.DataType==Error
                    // signal. view issues, view stats, and view outline all
                    // go through the same overload so the three readers
                    // never disagree on which cells count as errors.
                    bool isErrorCell = IsExcelErrorValue(cell, value);
                    if (cell.CellFormula != null && isErrorCell)
                    {
                        // Two-step routing keeps the semantic decision (what
                        // kind of failure is this?) separate from the filter
                        // decision (does the user want to see it right now?).
                        //
                        // Step 1 — semantic: a cached #REF! whose formula
                        // refs a deleted sheet is formula_ref_missing_sheet;
                        // every other #VALUE!/#NAME?/#DIV/0!/etc. is the
                        // generic formula_eval_error — a real Excel-load
                        // error but without a more specific named cause.
                        var fTextForErr = Core.SharedFormulaResolver.ResolveText(cell);
                        var isMissingSheetCause = value == "#REF!"
                            && fTextForErr != null
                            && FormulaReferencesMissingSheet(fTextForErr);
                        string semanticSubtype = isMissingSheetCause
                            ? Core.IssueSubtypes.FormulaRefMissingSheet
                            : Core.IssueSubtypes.FormulaEvalError;

                        if (!ShouldScan(semanticSubtype)) continue;

                        issues.Add(new DocumentIssue
                        {
                            Id = $"F{++issueNum}",
                            Type = IssueType.Content,
                            Subtype = semanticSubtype,
                            Severity = IssueSeverity.Error,
                            Path = $"{sheetName}!{cellRef}",
                            Message = semanticSubtype == Core.IssueSubtypes.FormulaRefMissingSheet
                                ? $"Formula references missing sheet (cached as {value}; Excel would show #REF!)"
                                : $"Formula error: {value}",
                            Context = $"={fTextForErr}"
                        });
                    }
                    else if (Core.SharedFormulaResolver.ResolveText(cell) is { } fText
                        && (ShouldScan(Core.IssueSubtypes.FormulaNotEvaluated)
                            || ShouldScan(Core.IssueSubtypes.FormulaCacheStale)
                            || ShouldScan(Core.IssueSubtypes.FormulaRefMissingSheet)))
                    {
                        // Three subtypes can fire on the same formula cell:
                        //   formula_ref_missing_sheet — formula text names a
                        //     sheet that no longer exists. Distinct from
                        //     "evaluator gave up" so agents filtering on
                        //     formula_not_evaluated don't have to disambiguate
                        //     "we can't evaluate" vs "the workbook references
                        //     a deleted sheet" from message text.
                        //   formula_not_evaluated — no cachedValue AND no
                        //     computedValue. Caller has nothing to read.
                        //   formula_cache_stale — cachedValue present AND
                        //     evaluator disagrees. XML cache is rot.
                        // The three share the same ShouldScan gate so
                        // --type content covers all of them.
                        var rawCached = cell.CellValue?.Text;
                        var hasCache = !string.IsNullOrEmpty(rawCached);
                        var missingSheet = FormulaReferencesMissingSheet(fText);
                        var report = evaluator.EvaluateForReport(fText);
                        string? computed = null;
                        if (!missingSheet)
                        {
                            if (report.Status == Core.EvalReportStatus.Evaluated)
                                computed = report.Result!.ToCellValueText();
                            else if (report.Status == Core.EvalReportStatus.Error)
                                computed = report.Result!.ErrorValue!;
                        }

                        if (missingSheet && ShouldScan(Core.IssueSubtypes.FormulaRefMissingSheet))
                        {
                            // Severity=Error matches chart_series_ref_missing_sheet
                            // (the same failure mode at chart-data level) —
                            // a missing-sheet ref is a real load-time error in
                            // Excel, not a soft "needs recompute" warning.
                            issues.Add(new DocumentIssue
                            {
                                Id = $"U{++issueNum}",
                                Type = IssueType.Content,
                                Subtype = Core.IssueSubtypes.FormulaRefMissingSheet,
                                Severity = IssueSeverity.Error,
                                Path = $"{sheetName}!{cellRef}",
                                Message = "Formula references missing sheet (officecli evaluator silently returns 0; Excel would show #REF!)",
                                Context = $"={fText}"
                            });
                        }
                        else if (!missingSheet && !hasCache && computed == null && ShouldScan(Core.IssueSubtypes.FormulaNotEvaluated))
                        {
                            issues.Add(new DocumentIssue
                            {
                                Id = $"U{++issueNum}",
                                Type = IssueType.Content,
                                Subtype = Core.IssueSubtypes.FormulaNotEvaluated,
                                Severity = IssueSeverity.Warning,
                                Path = $"{sheetName}!{cellRef}",
                                Message = "Formula written but not evaluated (no cachedValue, evaluator unsupported)",
                                Context = $"={fText}"
                            });
                        }
                        else if (!missingSheet && !hasCache && computed != null
                            && IsExcelErrorValue(computed)
                            && ShouldScan(Core.IssueSubtypes.FormulaEvalError))
                        {
                            // No XML cache, but the evaluator produced an
                            // Excel error sentinel (e.g. =1/0 → #DIV/0!).
                            // view text already prints the sentinel via
                            // computedValue; without this branch view issues
                            // would stay silent and an agent reading only
                            // the issues stream would miss the failure.
                            issues.Add(new DocumentIssue
                            {
                                Id = $"U{++issueNum}",
                                Type = IssueType.Content,
                                Subtype = Core.IssueSubtypes.FormulaEvalError,
                                Severity = IssueSeverity.Error,
                                Path = $"{sheetName}!{cellRef}",
                                Message = $"Formula error: {computed} (no cachedValue; officecli evaluator produced the error)",
                                Context = $"={fText}"
                            });
                        }
                        else if (hasCache && computed != null
                            && !CachedComputedAgree(rawCached!, computed)
                            && ShouldScan(Core.IssueSubtypes.FormulaCacheStale))
                        {
                            issues.Add(new DocumentIssue
                            {
                                Id = $"U{++issueNum}",
                                Type = IssueType.Content,
                                Subtype = Core.IssueSubtypes.FormulaCacheStale,
                                Severity = IssueSeverity.Warning,
                                Path = $"{sheetName}!{cellRef}",
                                Message = $"Cached value disagrees with re-evaluation (cachedValue=\"{rawCached}\", computedValue=\"{computed}\"). Open in Excel to refresh, or call set to overwrite the formula.",
                                Context = $"={fText}"
                            });
                        }
                    }

                    if (limit.HasValue && issues.Count >= limit.Value) break;
                }
                if (limit.HasValue && issues.Count >= limit.Value) break;
            }
        }

        // Width-stable numeric/date cells whose visible formatted value cannot
        // fit the column render as ### in Excel. Keep this before the other
        // issue families so default output follows the worksheet scan order;
        // each later family is gated too, so unrelated findings cannot consume
        // an exact/broad Format request's --limit capacity.
        if (ShouldScan(Core.IssueSubtypes.NumericOverflow, IssueType.Format))
        {
            int? remaining = limit.HasValue
                ? Math.Max(0, limit.Value - issues.Count)
                : null;
            foreach (var finding in CheckAllNumericOverflow(remaining))
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                issues.Add(new DocumentIssue
                {
                    Id = $"N{++issueNum}",
                    Type = IssueType.Format,
                    Subtype = Core.IssueSubtypes.NumericOverflow,
                    Severity = IssueSeverity.Warning,
                    Path = finding.Path,
                    Message = finding.Message,
                    Context = finding.Context,
                    Suggestion = finding.Suggestion
                });
            }
        }

        // General-formatted numbers past Excel's 11-significant-digit display
        // cap. Width-independent, so it is a separate family from the fit scan
        // above and carries a number-format suggestion instead of a width one.
        if (ShouldScan(Core.IssueSubtypes.GeneralPrecisionLoss, IssueType.Format))
        {
            int? remaining = limit.HasValue
                ? Math.Max(0, limit.Value - issues.Count)
                : null;
            foreach (var finding in CheckAllGeneralPrecisionLoss(remaining))
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                issues.Add(new DocumentIssue
                {
                    Id = $"N{++issueNum}",
                    Type = IssueType.Format,
                    Subtype = Core.IssueSubtypes.GeneralPrecisionLoss,
                    Severity = IssueSeverity.Warning,
                    Path = finding.Path,
                    Message = finding.Message,
                    Context = finding.Context,
                    Suggestion = finding.Suggestion
                });
            }
        }

        // Defined names whose body references a sheet that no longer exists.
        // Excel persists the stale ref (or writes #REF!) and silently returns
        // 0 in any formula using the name — see ResolveSheetCellResult. The
        // B3 fix in d535587a catches literal `<definedName>#REF!</definedName>`
        // bodies; this scanner catches the still-formula-shaped form like
        // `<definedName>Sheet99!A1:B3</definedName>` where Sheet99 was deleted
        // before the name was cleaned up.
        var workbook = _doc.WorkbookPart?.Workbook;
        var definedNames = workbook?.DefinedNames?.Elements<DefinedName>();
        bool scanDefinedNameBroken = ShouldScan(Core.IssueSubtypes.DefinedNameBroken);
        bool scanDefinedNameTargetMissing = ShouldScan(Core.IssueSubtypes.DefinedNameTargetMissing);
        if (definedNames != null && (scanDefinedNameBroken || scanDefinedNameTargetMissing))
        {
            foreach (var dn in definedNames)
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                var body = dn.Text?.Trim();
                var name = dn.Name?.Value;
                if (string.IsNullOrEmpty(body) || string.IsNullOrEmpty(name)) continue;
                // Scope index out of range: localSheetId is a 0-based
                // position into <sheets>; a value >= the sheet count means
                // real Excel refuses to open the file (0x800A03EC). Typical
                // cause: a sheet remove/reorder that didn't renumber scopes.
                var sheetCount = workbook?.Sheets?.Elements<Sheet>().Count() ?? 0;
                var lid = dn.LocalSheetId?.Value;
                if (lid.HasValue && lid.Value >= sheetCount)
                {
                    if (scanDefinedNameBroken)
                    {
                        issues.Add(new DocumentIssue
                        {
                            Id = $"D{++issueNum}",
                            Type = IssueType.Content,
                            Subtype = Core.IssueSubtypes.DefinedNameBroken,
                            Severity = IssueSeverity.Error,
                            Path = $"/namedrange[{name}]",
                            Message = $"Defined name '{name}' has out-of-range scope localSheetId={lid.Value} (workbook has {sheetCount} sheet(s)); Excel will refuse to open this file",
                            Context = body,
                            Suggestion = "Rescope the name to an existing sheet index or remove it."
                        });
                    }
                    continue;
                }
                // Body that is an error literal (#REF!) is already handled
                // by the evaluator's TT.Error path (B3 fix) — that branch
                // propagates the error to formulas. Surface it as an issue
                // too so it's discoverable.
                if (body.StartsWith('#') && body.EndsWith('!'))
                {
                    if (scanDefinedNameBroken)
                    {
                        issues.Add(new DocumentIssue
                        {
                            Id = $"D{++issueNum}",
                            Type = IssueType.Content,
                            Subtype = Core.IssueSubtypes.DefinedNameBroken,
                            Severity = IssueSeverity.Error,
                            Path = $"/namedrange[{name}]",
                            Message = $"Defined name '{name}' has error body {body}",
                            Context = body,
                            Suggestion = "Rebind to a valid range or remove it."
                        });
                    }
                    continue;
                }
                if (!scanDefinedNameTargetMissing) continue;
                if (!ChartRefSheetExists(body, out var missingSheet)) continue;
                issues.Add(new DocumentIssue
                {
                    Id = $"D{++issueNum}",
                    Type = IssueType.Content,
                    Subtype = Core.IssueSubtypes.DefinedNameTargetMissing,
                    Severity = IssueSeverity.Error,
                    Path = $"/namedrange[{name}]",
                    Message = $"Defined name '{name}' references missing sheet '{missingSheet}'",
                    Context = body,
                    Suggestion = "Restore the sheet or rebind the name to an existing range."
                });
            }
        }

        // Chart series references pointing at sheets / cells that no longer
        // exist — same observability family as formula_not_evaluated.
        // Excel won't refuse to load a chart whose series formula references
        // a deleted sheet; it just renders the last cached values and the
        // ref becomes a silent landmine for the next refresh. Detect by
        // scanning every chart's c:f formulas and matching the sheet prefix
        // against the live workbook.
        if (ShouldScan(Core.IssueSubtypes.ChartSeriesRefMissingSheet))
        {
            foreach (var (slug, formula) in EnumerateChartRefFormulas())
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                if (!ChartRefSheetExists(formula, out var missingSheet)) continue;
                issues.Add(new DocumentIssue
                {
                    Id = $"R{++issueNum}",
                    Type = IssueType.Content,
                    Subtype = Core.IssueSubtypes.ChartSeriesRefMissingSheet,
                    Severity = IssueSeverity.Error,
                    Path = slug,
                    Message = $"Chart series references missing sheet '{missingSheet}'",
                    Context = formula,
                    Suggestion = "Restore the sheet, or rebuild the chart against an existing range."
                });
            }
        }

        // Chart numCache vs live cell values — stale-cache detection.
        // Opt-in only via `--type chart_cache_stale`. Two reasons:
        //   (1) Cost — walks every chart × every series × every point and
        //       evaluates every referenced range.
        //   (2) Signal-to-noise — some numCache deltas are legitimate
        //       (rounding, formatting), and we don't want false positives
        //       on every default `view issues`.
        // Because this is opt-in only, it is intentionally NOT part of the
        // `--type content` broad-bucket scan. Document this in help so the
        // omission is discoverable rather than surprising.
        // Outer check via OptInSubtypes is the canonical opt-in gate
        // (see IssueSubtypes.OptInSubtypes). The inner equality keeps the
        // chart-cache-stale scan from running on some hypothetical future
        // opt-in subtype that lives elsewhere. A new opt-in scan should add
        // its own scoped block and register its name in OptInSubtypes so
        // both --type help and bucket exclusion stay in sync.
        if (issueType != null
            && Core.IssueSubtypes.OptInSubtypes.Any(s => string.Equals(issueType, s, StringComparison.OrdinalIgnoreCase))
            && string.Equals(issueType, Core.IssueSubtypes.ChartCacheStale, StringComparison.OrdinalIgnoreCase))
        {
            foreach (var (slug, numRef) in EnumerateChartNumberRefs())
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                var formula = numRef.Formula?.Text;
                if (string.IsNullOrWhiteSpace(formula)) continue;
                if (ChartRefSheetExists(formula, out _)) continue; // skip; #2 already reports
                var cached = numRef.NumberingCache?.Elements<C.NumericPoint>()
                    .Select(p => p.NumericValue?.Text ?? "").ToList();
                if (cached == null || cached.Count == 0) continue;
                // First try the cheap range-only resolver (preserves cell-format
                // text exactly). If the formula is wrapped in functions like
                // SUM/AVERAGE/INDEX/OFFSET it returns null — fall back to the
                // FormulaEvaluator, which produces a single scalar that we
                // compare against the cached scalar (collapses N points to 1
                // for aggregate functions; that's the right answer).
                var live = ResolveChartFormulaValues(formula);
                if (live == null) live = TryEvaluateChartFormulaScalar(formula);
                if (live == null) continue;
                // Compare cached vs live string-wise — both come from cell text;
                // numeric formatting normalisation would mask real edits.
                if (cached.Count != live.Count
                    || cached.Zip(live, (c, l) => c != l).Any(b => b))
                {
                    issues.Add(new DocumentIssue
                    {
                        Id = $"C{++issueNum}",
                        Type = IssueType.Content,
                        Subtype = Core.IssueSubtypes.ChartCacheStale,
                        Severity = IssueSeverity.Warning,
                        Path = slug,
                        Message = "Chart numCache out of sync with source cells",
                        Context = $"f=\"{formula}\" cached=[{string.Join(",", cached)}] live=[{string.Join(",", live)}]",
                        Suggestion = "Open in Excel to refresh, or call validate after data changes."
                    });
                }
            }
        }

        // CONSISTENCY(text-overflow-check): merged in from former `check` command.
        // Emits wrapText-cells whose visible row-height budget can't fit the wrapped text.
        bool scanBroadFormat = issueType == null
            || string.Equals(issueType, "format", StringComparison.OrdinalIgnoreCase)
            || string.Equals(issueType, "f", StringComparison.OrdinalIgnoreCase);
        if (scanBroadFormat && (!limit.HasValue || issues.Count < limit.Value))
        {
            foreach (var (path, msg) in CheckAllCellOverflow())
            {
                if (limit.HasValue && issues.Count >= limit.Value) break;
                issues.Add(new DocumentIssue
                {
                    Id = $"O{++issueNum}",
                    Type = IssueType.Format,
                    Severity = IssueSeverity.Warning,
                    Path = path,
                    Message = msg
                });
            }
        }

        // Chart layout overlap & missing series title checks (xlsx-only, universal OOXML invariants).
        if (!limit.HasValue || issues.Count < limit.Value)
        {
            CheckChartLayoutAndSeriesIssues(ref issueNum, issues, limit, ShouldScan);
        }

        // Subtype / type filter (mirrors WordHandler.ViewAsIssues). xlsx
        // previously did inline gating on issueType inside the formula loop
        // but didn't filter the final list, so
        // `--type chart_series_ref_missing_sheet` returned everything.
        if (issueType != null)
        {
            var bucket = issueType.ToLowerInvariant() switch
            {
                "format" or "f" => IssueType.Format,
                "content" or "c" => IssueType.Content,
                "structure" or "s" => IssueType.Structure,
                _ => (IssueType?)null
            };
            if (bucket.HasValue)
                issues = issues.Where(i => i.Type == bucket.Value).ToList();
            else
                issues = issues.Where(i => string.Equals(i.Subtype, issueType, StringComparison.OrdinalIgnoreCase)).ToList();
        }

        return issues;
    }

    // ==================== Chart reference observability ====================

    // Cached worksheet list — ViewAsIssues + EnumerateChartRefFormulas +
    // EnumerateChartNumberRefs + ChartRefSheetExists + ResolveChartFormulaValues
    // all call GetWorksheets() repeatedly during a single scan. The underlying
    // GetPartById walk isn't free on workbooks with many sheets; computing it
    // once per scan keeps complexity O(sheets + charts) instead of O(sheets ×
    // charts). The cache is scoped to one ViewAsIssues invocation; subsequent
    // calls rebuild it (sheet rename/add via Set invalidates).
    private List<(string Name, WorksheetPart Part)>? _viewAsIssuesWorksheetCache;
    private HashSet<string>? _viewAsIssuesSheetNameCache;
    private List<(string Name, WorksheetPart Part)> CachedWorksheets()
        => _viewAsIssuesWorksheetCache ??= GetWorksheets();
    private HashSet<string> CachedSheetNames()
        => _viewAsIssuesSheetNameCache ??= new HashSet<string>(
            CachedWorksheets().Select(w => w.Name), StringComparer.OrdinalIgnoreCase);

    /// <summary>Yield every &lt;c:numRef&gt; with its slug, for chart-cache-stale
    /// cross-checks against live cell values.</summary>
    private IEnumerable<(string Slug, C.NumberReference NumRef)> EnumerateChartNumberRefs()
    {
        foreach (var (sheetName, wsPart) in CachedWorksheets())
        {
            if (wsPart.DrawingsPart is not { } dp) continue;
            int idx = 0;
            foreach (var cp in dp.ChartParts)
            {
                idx++;
                if (cp.ChartSpace is null) continue;
                foreach (var nr in cp.ChartSpace.Descendants<C.NumberReference>())
                    yield return ($"/{sheetName}/chart[{idx}]", nr);
            }
        }
    }

    /// <summary>
    /// Universal OOXML checks for Excel charts:
    /// 1. Chart TwoCellAnchor overlaps non-empty data cells on the same sheet.
    /// 2. Two charts' TwoCellAnchor bounding rectangles overlap on the same sheet.
    /// 3. A chart series (&lt;c:ser&gt;) lacks a &lt;c:tx&gt; title (renders as '?' in legends).
    /// </summary>
    private void CheckChartLayoutAndSeriesIssues(
        ref int issueNum,
        List<DocumentIssue> issues,
        int? limit,
        Func<string, IssueType, bool> shouldScan)
    {
        bool scanDataOverlap = shouldScan(Core.IssueSubtypes.ChartOverlapsData, IssueType.Format);
        bool scanChartOverlap = shouldScan(Core.IssueSubtypes.ChartOverlapsChart, IssueType.Format);
        bool scanMissingTitle = shouldScan(Core.IssueSubtypes.ChartSeriesMissingTitle, IssueType.Content);
        bool scanNonNumericValues = shouldScan(Core.IssueSubtypes.ChartSeriesNonNumericValues, IssueType.Content);
        if (!scanDataOverlap && !scanChartOverlap && !scanMissingTitle && !scanNonNumericValues) return;

        foreach (var (sheetName, wsPart) in CachedWorksheets())
        {
            if (limit.HasValue && issues.Count >= limit.Value) return;
            if (wsPart.DrawingsPart is not { } dp) continue;

            // Extract real worksheet column widths and row heights so OneCellAnchor
            // and AbsoluteAnchor resolve to the exact same cell spans as HTML preview.
            var ws = GetSheet(wsPart);
            var sheetFmtPr = ws.GetFirstChild<SheetFormatProperties>();
            double defaultColWidthPt = sheetFmtPr?.DefaultColumnWidth?.Value != null
                ? sheetFmtPr.DefaultColumnWidth.Value * ColWidthCharToPt
                : ExcelDefaultColWidthPt;
            double defaultRowHeightPt = sheetFmtPr?.DefaultRowHeight?.Value ?? 15.0;
            var colWidths = new Dictionary<int, double>();
            var hiddenCols = new HashSet<int>();
            var rowHeights = new Dictionary<int, double>();
            var hiddenRows = new HashSet<int>();

            if (scanDataOverlap || scanChartOverlap)
            {
                foreach (var cols in ws.Elements<Columns>())
                {
                    foreach (var col in cols.Elements<Column>())
                    {
                        uint min = col.Min?.Value ?? 0;
                        uint max = Math.Min(col.Max?.Value ?? 0, 1024U);
                        if (min == 0 || max < min) continue;
                        bool isHidden = col.Hidden?.Value == true;
                        double? wPt = col.Width?.Value > 0 ? col.Width.Value * ColWidthCharToPt : null;
                        for (uint c = min; c <= max; c++)
                        {
                            if (isHidden) hiddenCols.Add((int)c);
                            else if (wPt.HasValue) colWidths[(int)c] = wPt.Value;
                        }
                    }
                }
            }

            // Collect 0-based (col, row) coordinates of non-empty cells on this sheet.
            var populatedCells = new List<(int Col, int Row, string Ref)>();
            var sheetData = ws.GetFirstChild<SheetData>();
            if (sheetData != null && (scanDataOverlap || scanChartOverlap))
            {
                foreach (var row in sheetData.Elements<Row>())
                {
                    if (row.RowIndex?.Value is uint rIdx && rIdx > 0)
                    {
                        if (row.Hidden?.Value == true) hiddenRows.Add((int)rIdx);
                        else if (row.Height?.Value > 0) rowHeights[(int)rIdx] = row.Height.Value;
                    }
                    if (!scanDataOverlap) continue;
                    foreach (var cell in row.Elements<Cell>())
                    {
                        var text = cell.CellValue?.Text ?? cell.InlineString?.InnerText;
                        if (string.IsNullOrWhiteSpace(text) && cell.CellFormula == null) continue;
                        var cellRef = cell.CellReference?.Value;
                        if (string.IsNullOrEmpty(cellRef)) continue;
                        var (colStr, rowNum) = ParseCellReference(cellRef.ToUpperInvariant());
                        int col0 = ColumnNameToIndex(colStr) - 1;
                        int row0 = rowNum - 1;
                        if (col0 >= 0 && row0 >= 0)
                            populatedCells.Add((col0, row0, cellRef));
                    }
                }
            }

            // Walk anchored charts in WorksheetDrawing order so chart[N] indices match
            // across overlap and series-title diagnostics.
            var chartBoxes = new List<(int Index, int C1, int R1, int C2, int R2)>();
            var orderedChartParts = new List<(int Index, ChartPart Part)>();
            if (dp.WorksheetDrawing != null)
            {
                int chartIdx = 0;
                foreach (var anchor in dp.WorksheetDrawing.ChildElements)
                {
                    var chartRef = anchor.Descendants<C.ChartReference>().FirstOrDefault();
                    if (chartRef == null) continue;
                    chartIdx++;

                    if ((scanMissingTitle || scanNonNumericValues) && !string.IsNullOrEmpty(chartRef.Id?.Value))
                    {
                        try
                        {
                            if (dp.GetPartById(chartRef.Id.Value) is ChartPart cp)
                                orderedChartParts.Add((chartIdx, cp));
                        }
                        catch { /* broken rel is reported separately */ }
                    }

                    if (!scanDataOverlap && !scanChartOverlap) continue;
                    if (!TryParseDrawingAnchor(anchor, out var parsed)) continue;

                    int c1, r1, c2, r2;
                    switch (parsed.Kind)
                    {
                        case SheetAnchorKind.TwoCell:
                            c1 = parsed.FromCol;
                            r1 = parsed.FromRow;
                            c2 = parsed.ToColOffPt > 0 ? parsed.ToCol : Math.Max(c1, parsed.ToCol - 1);
                            r2 = parsed.ToRowOffPt > 0 ? parsed.ToRow : Math.Max(r1, parsed.ToRow - 1);
                            break;
                        case SheetAnchorKind.OneCell:
                        {
                            double wPt = parsed.ExtentWidthPt > 0 ? parsed.ExtentWidthPt : defaultColWidthPt;
                            double hPt = parsed.ExtentHeightPt > 0 ? parsed.ExtentHeightPt : defaultRowHeightPt;
                            c1 = parsed.FromCol;
                            r1 = parsed.FromRow;
                            c2 = Math.Max(c1, ComputeSpanEndTrack(c1, parsed.FromColOffPt, wPt, colWidths, hiddenCols, defaultColWidthPt, 1024) - 1);
                            r2 = Math.Max(r1, ComputeSpanEndTrack(r1, parsed.FromRowOffPt, hPt, rowHeights, hiddenRows, defaultRowHeightPt, 10000) - 1);
                            break;
                        }
                        case SheetAnchorKind.Absolute:
                        {
                            double wPt = parsed.ExtentWidthPt > 0 ? parsed.ExtentWidthPt : defaultColWidthPt;
                            double hPt = parsed.ExtentHeightPt > 0 ? parsed.ExtentHeightPt : defaultRowHeightPt;
                            c1 = ComputeStartTrackFromOffsetPt(parsed.FromColOffPt, colWidths, hiddenCols, defaultColWidthPt, 1024);
                            r1 = ComputeStartTrackFromOffsetPt(parsed.FromRowOffPt, rowHeights, hiddenRows, defaultRowHeightPt, 10000);
                            c2 = Math.Max(c1, ComputeSpanEndTrack(0, parsed.FromColOffPt, wPt, colWidths, hiddenCols, defaultColWidthPt, 1024) - 1);
                            r2 = Math.Max(r1, ComputeSpanEndTrack(0, parsed.FromRowOffPt, hPt, rowHeights, hiddenRows, defaultRowHeightPt, 10000) - 1);
                            break;
                        }
                        default:
                            continue;
                    }

                    chartBoxes.Add((chartIdx, c1, r1, c2, r2));

                    if (scanDataOverlap && populatedCells.Count > 0 && (!limit.HasValue || issues.Count < limit.Value))
                    {
                        var overlapped = populatedCells
                            .Where(p => p.Col >= c1 && p.Col <= c2 && p.Row >= r1 && p.Row <= r2)
                            .ToList();
                        if (overlapped.Count > 0)
                        {
                            var firstRef = overlapped[0].Ref;
                            var lastRef = overlapped[^1].Ref;
                            var rangeDesc = firstRef == lastRef ? firstRef : $"{firstRef}:{lastRef}";
                            issues.Add(new DocumentIssue
                            {
                                Id = $"F{++issueNum}",
                                Type = IssueType.Format,
                                Subtype = Core.IssueSubtypes.ChartOverlapsData,
                                Severity = IssueSeverity.Warning,
                                Path = $"/{sheetName}/chart[{chartIdx}]",
                                Message = $"Chart overlaps {overlapped.Count} populated data cell(s) ({rangeDesc})",
                                Suggestion = "Move the chart anchor outside the data table range."
                            });
                        }
                    }
                }

                // Pairwise chart overlap check on the same worksheet.
                if (scanChartOverlap)
                {
                    for (int i = 0; i < chartBoxes.Count; i++)
                    {
                        for (int j = i + 1; j < chartBoxes.Count; j++)
                        {
                            if (limit.HasValue && issues.Count >= limit.Value) break;
                            var a = chartBoxes[i];
                            var b = chartBoxes[j];
                            bool intersects = a.C1 <= b.C2 && b.C1 <= a.C2 && a.R1 <= b.R2 && b.R1 <= a.R2;
                            if (intersects)
                            {
                                issues.Add(new DocumentIssue
                                {
                                    Id = $"F{++issueNum}",
                                    Type = IssueType.Format,
                                    Subtype = Core.IssueSubtypes.ChartOverlapsChart,
                                    Severity = IssueSeverity.Warning,
                                    Path = $"/{sheetName}/chart[{b.Index}]",
                                    Message = $"Chart overlaps /{sheetName}/chart[{a.Index}]",
                                    Suggestion = "Place each chart in a non-overlapping anchor range."
                                });
                            }
                        }
                    }
                }
            }

            // Series-level semantic checks:
            // 1. Missing series title (<c:ser> without non-empty <c:tx>), skipping
            //    category-legend chart types (pie/doughnut/ofPie).
            // 2. Non-numeric value range (<c:val>/<c:yVal> referencing a text-only column).
            if (scanMissingTitle || scanNonNumericValues)
            {
                if (orderedChartParts.Count == 0)
                {
                    int fallbackIdx = 0;
                    foreach (var cp in dp.ChartParts)
                        orderedChartParts.Add((++fallbackIdx, cp));
                }

                foreach (var (cpIdx, cp) in orderedChartParts)
                {
                    if (cp.ChartSpace == null) continue;
                    int serIdx = 0;
                    foreach (var ser in cp.ChartSpace.Descendants().Where(e => e.LocalName == "ser"))
                    {
                        if (limit.HasValue && issues.Count >= limit.Value) break;
                        serIdx++;
                        var parentChartType = ser.Parent?.LocalName ?? "";

                        if (scanMissingTitle
                            && parentChartType is not ("pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart"))
                        {
                            var tx = ser.Elements().FirstOrDefault(e => e.LocalName == "tx");
                            bool hasTitle = tx != null && (
                                tx.Descendants().Any(e => e.LocalName == "f" && !string.IsNullOrWhiteSpace(e.InnerText))
                                || tx.Descendants().Any(e => e.LocalName == "v" && !string.IsNullOrWhiteSpace(e.InnerText)));
                            if (!hasTitle)
                            {
                                issues.Add(new DocumentIssue
                                {
                                    Id = $"C{++issueNum}",
                                    Type = IssueType.Content,
                                    Subtype = Core.IssueSubtypes.ChartSeriesMissingTitle,
                                    Severity = IssueSeverity.Warning,
                                    Path = $"/{sheetName}/chart[{cpIdx}]/series[{serIdx}]",
                                    Message = "Chart series missing title (legend will render as '?')",
                                    Suggestion = "Bind the series title to a header cell or set an explicit series name."
                                });
                            }
                        }

                        if (scanNonNumericValues && (!limit.HasValue || issues.Count < limit.Value))
                        {
                            var valContainer = ser.Elements().FirstOrDefault(e => e.LocalName is "val" or "yVal");
                            var valFormula = valContainer?.Descendants()
                                .FirstOrDefault(e => e.LocalName == "f")?.InnerText?.Trim();
                            if (!string.IsNullOrEmpty(valFormula))
                            {
                                var resolvedCells = ResolveChartFormulaCellKinds(valFormula);
                                if (resolvedCells != null)
                                {
                                    var nonEmpty = resolvedCells.Where(c => !string.IsNullOrWhiteSpace(c.Text)).ToList();
                                    if (nonEmpty.Count > 0 && nonEmpty.All(c => c.IsText))
                                    {
                                        var sample = string.Join(", ", nonEmpty.Select(c => c.Text).Take(3));
                                        if (nonEmpty.Count > 3) sample += ", ...";
                                        issues.Add(new DocumentIssue
                                        {
                                            Id = $"C{++issueNum}",
                                            Type = IssueType.Content,
                                            Subtype = Core.IssueSubtypes.ChartSeriesNonNumericValues,
                                            Severity = IssueSeverity.Warning,
                                            Path = $"/{sheetName}/chart[{cpIdx}]/series[{serIdx}]",
                                            Message = $"Chart series value range '{valFormula}' contains only text ({nonEmpty.Count} text cell(s), 0 numeric values) — chart will plot as zeros",
                                            Context = $"formula={valFormula} sample=[{sample}]",
                                            Suggestion = "Point <c:val> / <c:yVal> to a numeric data column rather than a text label column."
                                        });
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    /// <summary>Fall back for chart formulas that wrap a range in functions
    /// (SUM/AVERAGE/INDEX/OFFSET/…). Pipe through FormulaEvaluator and return
    /// the scalar as a single-element list so the cached/live comparator can
    /// run uniformly. Returns null when evaluator can't handle the formula
    /// (then the scanner silently skips — accepted: agent can opt-in to
    /// formula_not_evaluated for the underlying issue).</summary>
    private List<string>? TryEvaluateChartFormulaScalar(string formula)
    {
        // Use the first worksheet's evaluator — chart c:f formulas can reference
        // any sheet by name. The evaluator follows Sheet!Ref prefixes itself.
        var first = CachedWorksheets().FirstOrDefault();
        if (first.Part == null) return null;
        var sheetData = GetSheet(first.Part).GetFirstChild<SheetData>();
        if (sheetData == null) return null;
        var ev = new Core.FormulaEvaluator(sheetData, _doc.WorkbookPart);
        var report = ev.EvaluateForReport(formula);
        if (report.Status != Core.EvalReportStatus.Evaluated) return null;
        return new List<string> { report.Result!.ToCellValueText() };
    }

    /// <summary>Resolve a chart c:f formula like "Sheet1!$A$1:$A$3" against
    /// current cell values; returns the cell text in row-major order, or null
    /// if the sheet is missing (caller already reports that via #2).</summary>
    private List<string>? ResolveChartFormulaValues(string formula)
    {
        var bang = formula.IndexOf('!');
        if (bang <= 0) return null;
        var sheetPart = formula[..bang].Trim();
        if (sheetPart.StartsWith('\'') && sheetPart.EndsWith('\''))
            sheetPart = sheetPart[1..^1].Replace("''", "'");
        var rangePart = formula[(bang + 1)..].Replace("$", "");
        var wsPart = CachedWorksheets()
            .FirstOrDefault(w => string.Equals(w.Name, sheetPart, StringComparison.OrdinalIgnoreCase))
            .Part;
        if (wsPart == null) return null;
        var sheetData = GetSheet(wsPart).GetFirstChild<SheetData>();
        if (sheetData == null) return null;

        // Cell or range A1 / A1:B3 — fall back to null on anything else
        // (named ranges, table refs); not in scope for this scanner.
        var parts = rangePart.Split(':');
        var first = parts[0];
        var last = parts.Length > 1 ? parts[1] : parts[0];
        if (!System.Text.RegularExpressions.Regex.IsMatch(first, "^[A-Z]+\\d+$", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;
        if (!System.Text.RegularExpressions.Regex.IsMatch(last, "^[A-Z]+\\d+$", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;

        var (col1Str, r1) = ParseCellReference(first.ToUpperInvariant());
        var (col2Str, r2) = ParseCellReference(last.ToUpperInvariant());
        int c1 = ColumnNameToIndex(col1Str), c2 = ColumnNameToIndex(col2Str);
        var cellIndex = new Dictionary<string, Cell>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in sheetData.Elements<Row>())
            foreach (var cell in row.Elements<Cell>())
                if (cell.CellReference?.Value is { } cr) cellIndex[cr] = cell;

        var values = new List<string>();
        for (int r = r1; r <= r2; r++)
            for (int c = c1; c <= c2; c++)
            {
                var addr = $"{IndexToColumnName(c)}{r}";
                if (!cellIndex.TryGetValue(addr, out var cell)) { values.Add(""); continue; }
                values.Add(cell.CellValue?.Text ?? "");
            }
        return values;
    }

    private readonly record struct ResolvedCellKind(string Text, bool IsText);

    /// <summary>Resolve a chart formula range into typed cell values, properly
    /// dereferencing SharedString and InlineString cells so SharedString indices
    /// (0, 1, 2) are never mistaken for numeric chart values.</summary>
    private List<ResolvedCellKind>? ResolveChartFormulaCellKinds(string formula)
    {
        var bang = formula.IndexOf('!');
        if (bang <= 0) return null;
        var sheetPart = formula[..bang].Trim();
        if (sheetPart.StartsWith('\'') && sheetPart.EndsWith('\''))
            sheetPart = sheetPart[1..^1].Replace("''", "'");
        var rangePart = formula[(bang + 1)..].Replace("$", "");
        var wsPart = CachedWorksheets()
            .FirstOrDefault(w => string.Equals(w.Name, sheetPart, StringComparison.OrdinalIgnoreCase))
            .Part;
        if (wsPart == null) return null;
        var sheetData = GetSheet(wsPart).GetFirstChild<SheetData>();
        if (sheetData == null) return null;

        var parts = rangePart.Split(':');
        var first = parts[0];
        var last = parts.Length > 1 ? parts[1] : parts[0];
        if (!System.Text.RegularExpressions.Regex.IsMatch(first, "^[A-Z]+\\d+$", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;
        if (!System.Text.RegularExpressions.Regex.IsMatch(last, "^[A-Z]+\\d+$", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) return null;

        var (col1Str, r1) = ParseCellReference(first.ToUpperInvariant());
        var (col2Str, r2) = ParseCellReference(last.ToUpperInvariant());
        int c1 = ColumnNameToIndex(col1Str), c2 = ColumnNameToIndex(col2Str);
        var cellIndex = new Dictionary<string, Cell>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in sheetData.Elements<Row>())
            foreach (var cell in row.Elements<Cell>())
                if (cell.CellReference?.Value is { } cr) cellIndex[cr] = cell;

        var sst = _doc.WorkbookPart?.SharedStringTablePart?.SharedStringTable;
        var sstItems = sst?.Elements<SharedStringItem>().ToList();

        var result = new List<ResolvedCellKind>();
        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                var addr = $"{IndexToColumnName(c)}{r}";
                if (!cellIndex.TryGetValue(addr, out var cell))
                {
                    result.Add(new ResolvedCellKind("", false));
                    continue;
                }

                var dt = cell.DataType?.Value;
                if (dt == CellValues.InlineString)
                {
                    var txt = cell.InlineString?.InnerText ?? "";
                    bool isNumericText = double.TryParse(txt.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _);
                    result.Add(new ResolvedCellKind(txt, !string.IsNullOrWhiteSpace(txt) && !isNumericText && !txt.TrimStart().StartsWith('#')));
                }
                else if (dt == CellValues.SharedString)
                {
                    string txt = "";
                    if (int.TryParse(cell.CellValue?.Text, out int idx) && sstItems != null && idx >= 0 && idx < sstItems.Count)
                        txt = sstItems[idx].InnerText ?? "";
                    bool isNumericText = double.TryParse(txt.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _);
                    result.Add(new ResolvedCellKind(txt, !string.IsNullOrWhiteSpace(txt) && !isNumericText && !txt.TrimStart().StartsWith('#')));
                }
                else if (dt == CellValues.String)
                {
                    var txt = cell.CellValue?.Text ?? "";
                    bool isNumericText = double.TryParse(txt.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _);
                    result.Add(new ResolvedCellKind(txt, !string.IsNullOrWhiteSpace(txt) && !isNumericText && !txt.TrimStart().StartsWith('#')));
                }
                else if (dt == CellValues.Error || dt == CellValues.Boolean)
                {
                    result.Add(new ResolvedCellKind(cell.CellValue?.Text ?? "", false));
                }
                else
                {
                    var raw = cell.CellValue?.Text ?? "";
                    bool isText = !string.IsNullOrWhiteSpace(raw)
                        && !double.TryParse(raw.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _)
                        && !raw.TrimStart().StartsWith('#');
                    result.Add(new ResolvedCellKind(raw, isText));
                }
            }
        }
        return result;
    }

    /// <summary>
    /// Yield every &lt;c:f&gt; formula text across all chart parts (standard and
    /// extended) attached to any worksheet. The slug identifies the chart for
    /// the issue Path — sheet name plus chart index, matching what ExcelHandler
    /// already emits for chart-level Set/Get paths.
    /// </summary>
    private IEnumerable<(string Slug, string Formula)> EnumerateChartRefFormulas()
    {
        foreach (var (sheetName, wsPart) in CachedWorksheets())
        {
            if (wsPart.DrawingsPart is not { } dp) continue;
            int idx = 0;
            foreach (var cp in dp.ChartParts)
            {
                idx++;
                if (cp.ChartSpace is null) continue;
                foreach (var f in cp.ChartSpace.Descendants<C.Formula>())
                {
                    var t = f.Text;
                    if (!string.IsNullOrWhiteSpace(t))
                        yield return ($"/{sheetName}/chart[{idx}]", t);
                }
            }
            foreach (var ep in dp.ExtendedChartParts)
            {
                idx++;
                if (ep.ChartSpace is null) continue;
                // Extended charts use the same c:f shape via cx:formula-equivalent
                // descendants — defensive descendant scan picks them up.
                foreach (var e in ep.ChartSpace.Descendants())
                {
                    if (e.LocalName == "f" && !string.IsNullOrWhiteSpace(e.InnerText))
                        yield return ($"/{sheetName}/chart[{idx}]", e.InnerText);
                }
            }
        }
    }

    /// <summary>
    /// Parse a chart c:f formula like "Sheet1!$A$1:$B$5" or "'Quoted Sheet'!A1"
    /// and return true if the sheet prefix names a sheet that no longer exists
    /// in the workbook. Out-parameter receives the missing sheet name. Returns
    /// false (no issue) when the formula has no sheet prefix or the sheet
    /// resolves cleanly. Range / cell validity itself is intentionally not
    /// checked here — that's the chart-cache-stale gap (#5).
    /// </summary>
    private bool ChartRefSheetExists(string formula, out string missingSheet)
    {
        missingSheet = "";
        var bang = formula.IndexOf('!');
        if (bang <= 0) return false;
        var sheetPart = formula[..bang].Trim();
        // Quoted sheet names: 'Sheet Name'; '' escapes a literal apostrophe.
        if (sheetPart.StartsWith('\'') && sheetPart.EndsWith('\''))
            sheetPart = sheetPart[1..^1].Replace("''", "'");
        // Multi-sheet 3D refs (Sheet1:Sheet3) — split at colon. If either end
        // missing, report the first one to keep messaging concrete.
        var colon = sheetPart.IndexOf(':');
        var first = colon >= 0 ? sheetPart[..colon] : sheetPart;
        var second = colon >= 0 ? sheetPart[(colon + 1)..] : null;
        var liveSheets = CachedSheetNames();
        if (!liveSheets.Contains(first)) { missingSheet = first; return true; }
        if (second != null && !liveSheets.Contains(second)) { missingSheet = second; return true; }
        return false;
    }
}
