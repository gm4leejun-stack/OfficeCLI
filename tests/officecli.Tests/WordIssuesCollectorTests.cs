// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using NUnit.Framework;
using OfficeCli.Core;
using OfficeCli.Handlers;

namespace OfficeCli.Tests;

[TestFixture]
public class WordIssuesCollectorTests
{
    [Test]
    public void ViewAsIssues_TypeAndLimit_DoesNotStarveLaterFieldSubtype()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-word-issues-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "starve.docx");
            using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
            {
                var mainPart = doc.AddMainDocumentPart();
                var body = new Body();
                // 5 empty paragraphs before the unevaluated PAGE field
                for (int i = 0; i < 5; i++)
                    body.Append(new Paragraph());

                // Unevaluated dynamic field
                body.Append(new Paragraph(new SimpleField { Instruction = "PAGE" }));
                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }

            using var handler = new WordHandler(path, editable: false);
            var filtered = handler.ViewAsIssues(IssueSubtypes.FieldNotEvaluated, limit: 1);
            Assert.That(filtered.Count, Is.EqualTo(1));
            Assert.That(filtered[0].Subtype, Is.EqualTo(IssueSubtypes.FieldNotEvaluated));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void FirstLineIndent_LatinParagraphIsInfo_CjkParagraphIsWarning()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-word-indent-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "indent.docx");
            using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
            {
                var mainPart = doc.AddMainDocumentPart();
                var body = new Body(
                    new Paragraph(
                        new ParagraphProperties(),
                        new Run(new Text("English block-style body paragraph."))),
                    new Paragraph(
                        new ParagraphProperties(),
                        new Run(new Text("这是一段没有首行缩进的中文正文段落。")))
                );
                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }

            using var handler = new WordHandler(path, editable: false);
            var indentIssues = handler.ViewAsIssues("format")
                .Where(i => i.Message.Contains("first-line indent", StringComparison.OrdinalIgnoreCase))
                .ToList();

            Assert.That(indentIssues.Count, Is.EqualTo(2));
            Assert.That(indentIssues[0].Severity, Is.EqualTo(IssueSeverity.Info));
            Assert.That(indentIssues[1].Severity, Is.EqualTo(IssueSeverity.Warning));
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }

    [Test]
    public void WordHtmlRefresh_RecalculatesSeqFieldsInBodyOrder()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-word-seq-refresh-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var path = Path.Combine(tmpDir, "seq.docx");
            using (var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
            {
                var mainPart = doc.AddMainDocumentPart();
                static Paragraph MakeSeqCaption(string label) =>
                    new(
                        new Run(new Text($"{label} ") { Space = SpaceProcessingModeValues.Preserve }),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Begin, Dirty = true }),
                        new Run(new FieldCode($" SEQ {label} \\* ARABIC ") { Space = SpaceProcessingModeValues.Preserve }),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                        new Run(new Text("")), // unevaluated
                        new Run(new FieldChar { FieldCharType = FieldCharValues.End })
                    );

                var body = new Body(
                    MakeSeqCaption("Figure"),
                    MakeSeqCaption("Figure"),
                    MakeSeqCaption("Table")
                );
                mainPart.Document = new Document(body);
                mainPart.Document.Save();
            }

            var ok = WordHtmlRefresh.RefreshViaHtml(path);
            Assert.That(ok, Is.True);

            using (var verify = new WordHandler(path, editable: false))
            {
                Assert.That(verify.Get("/body/p[1]").Text, Does.Contain("Figure 1"));
                Assert.That(verify.Get("/body/p[2]").Text, Does.Contain("Figure 2"));
                Assert.That(verify.Get("/body/p[3]").Text, Does.Contain("Table 1"));
                Assert.That(verify.ViewAsIssues(IssueSubtypes.FieldNotEvaluated), Is.Empty);
            }
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { }
        }
    }
}
