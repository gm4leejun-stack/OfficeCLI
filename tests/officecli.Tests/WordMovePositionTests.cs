// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using NUnit.Framework;
using OfficeCli.Core;
using OfficeCli.Handlers;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeCli.Tests;

[TestFixture]
public class WordMovePositionTests
{
    private static Paragraph MakePara(string text) =>
        new(new Run(new Text(text)));

    private static Paragraph MakeDisplayEquationWrapper(string expr) =>
        new(new M.Paragraph(new M.OfficeMath(new M.Run(new M.Text(expr)))));

    private static Table MakeSimpleTable(string cellText) =>
        new(new TableRow(new TableCell(new Paragraph(new Run(new Text(cellText))))));

    private static SdtBlock MakeSimpleSdt(string text) =>
        new(
            new SdtProperties(new SdtId { Val = 1001 }),
            new SdtContentBlock(new Paragraph(new Run(new Text(text))))
        );

    private static string CreateMixedAcademicDocx(int paraCount)
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-word-move-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        var path = Path.Combine(tmpDir, "draft.docx");

        using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            var body = new Body();

            // Interleave 3 display equation wrappers (<w:p><m:oMathPara/></w:p>),
            // a table (<w:tbl>), and an SDT (<w:sdt>) before paragraph 16,
            // plus a trailing <w:sectPr> — matching a real academic paper layout.
            for (int i = 1; i <= paraCount; i++)
            {
                body.Append(MakePara($"P{i}"));
                if (i is 3 or 7 or 11)
                    body.Append(MakeDisplayEquationWrapper($"x_{i}=y_{i}"));
                if (i == 5)
                    body.Append(MakeSimpleTable("TblCell"));
                if (i == 9)
                    body.Append(MakeSimpleSdt("SdtPara"));
            }

            body.Append(new SectionProperties());
            mainPart.Document = new Document(body);
            mainPart.Document.Save();
        }
        return path;
    }

    private static string GetBodyParaText(WordHandler handler, int index1Based)
    {
        var node = handler.Get($"/body/p[{index1Based}]");
        return node.Text?.Trim() ?? "";
    }

    [Test]
    public void MoveBefore_BackwardAcrossEquationsTablesAndSdt_ReturnsExactAddressablePath()
    {
        var path = CreateMixedAcademicDocx(20);
        try
        {
            using var handler = new WordHandler(path, editable: true);
            Assert.That(GetBodyParaText(handler, 16), Is.EqualTo("P16"));
            Assert.That(GetBodyParaText(handler, 17), Is.EqualTo("P17"));

            // Repro: move /body/p[17] --before /body/p[16] with 3 display equations preceding it.
            // Previously returned "/body/p[19]" because raw <w:p> count included the 3 equation wrappers.
            var movedPath = handler.Move("/body/p[17]", null, InsertPosition.BeforeElement("/body/p[16]"));

            Assert.That(movedPath, Is.EqualTo("/body/p[16]"));
            Assert.That(GetBodyParaText(handler, 15), Is.EqualTo("P15"));
            Assert.That(GetBodyParaText(handler, 16), Is.EqualTo("P17"));
            Assert.That(GetBodyParaText(handler, 17), Is.EqualTo("P16"));
            Assert.That(GetBodyParaText(handler, 18), Is.EqualTo("P18"));
        }
        finally
        {
            try { Directory.Delete(Path.GetDirectoryName(path)!, true); } catch { }
        }
    }

    [Test]
    public void MoveBeforeAndAfter_ForwardAndBackward_WithMixedSiblings_PreserveOrderAndPaths()
    {
        var path = CreateMixedAcademicDocx(20);
        try
        {
            using var handler = new WordHandler(path, editable: true);

            // 1. Forward move (source < target) using --before: P2 -> before P16
            // After detaching P2, P16 shifts to index 15, so P2 lands at /body/p[15] and P16 is /body/p[16].
            var p1 = handler.Move("/body/p[2]", null, InsertPosition.BeforeElement("/body/p[16]"));
            Assert.That(p1, Is.EqualTo("/body/p[15]"));
            Assert.That(GetBodyParaText(handler, 15), Is.EqualTo("P2"));
            Assert.That(GetBodyParaText(handler, 16), Is.EqualTo("P16"));

            // 2. Forward move (source < target) using --after: P1 -> after P16 (/body/p[16])
            // After detaching P1, P16 shifts to /body/p[15], so P1 lands right after it at /body/p[16].
            var p2 = handler.Move("/body/p[1]", null, InsertPosition.AfterElement("/body/p[16]"));
            Assert.That(p2, Is.EqualTo("/body/p[16]"));
            Assert.That(GetBodyParaText(handler, 15), Is.EqualTo("P16"));
            Assert.That(GetBodyParaText(handler, 16), Is.EqualTo("P1"));

            // 3. Backward move (source > target) using --after: P18 (currently /body/p[18]) -> after /body/p[4]
            var p3 = handler.Move("/body/p[18]", null, InsertPosition.AfterElement("/body/p[4]"));
            Assert.That(p3, Is.EqualTo("/body/p[5]"));
            Assert.That(GetBodyParaText(handler, 5), Is.EqualTo("P18"));
        }
        finally
        {
            try { Directory.Delete(Path.GetDirectoryName(path)!, true); } catch { }
        }
    }

    [Test]
    public void MoveAtIndex_WithPrecedingDisplayEquations_InsertsAndReportsAddressableIndex()
    {
        var path = CreateMixedAcademicDocx(20);
        try
        {
            using var handler = new WordHandler(path, editable: true);

            // Move P17 to 0-based index 15 (before P16) despite 3 preceding equation wrappers.
            var movedPath = handler.Move("/body/p[17]", null, InsertPosition.AtIndex(15));

            Assert.That(movedPath, Is.EqualTo("/body/p[16]"));
            Assert.That(GetBodyParaText(handler, 16), Is.EqualTo("P17"));
            Assert.That(GetBodyParaText(handler, 17), Is.EqualTo("P16"));
        }
        finally
        {
            try { Directory.Delete(Path.GetDirectoryName(path)!, true); } catch { }
        }
    }
}
