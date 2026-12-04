// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using NUnit.Framework;
using OfficeCli.Core;
using OfficeCli.Handlers;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace OfficeCli.Tests;

[TestFixture]
public class PowerPointQualityIssuesTests
{
    private const long Cm = 360000L;

    [Test]
    public void StaticMorph_UnmatchedOrStaticPairs_ReportsIssues_AndSupportsDirectP14Morph()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: base slide with !!hero at (2cm, 2cm, 6cm x 4cm)
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "!!hero", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "Hero");

            // Slide 2: morph transition (mc:AlternateContent + p159:morph), !!hero moved only 0.5cm & resized 5% & rotated 3° (all below threshold)
            var s2 = AddBlankSlide(presPart);
            AppendFilledCard(s2, "!!hero", (long)(2.5 * Cm), 2 * Cm, (long)(6.3 * Cm), 4 * Cm, "2563EB", "Hero", rotDeg: 3);
            AddP159MorphTransition(s2);

            // Slide 3: direct <p:transition><p14:morph/></p:transition> with NO matching !! shape
            var s3 = AddBlankSlide(presPart);
            AppendFilledCard(s3, "Card 3", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "No morph pair");
            AddP14MorphTransition(s3);
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var morphIssues = handler.ViewAsIssues(IssueSubtypes.StaticMorphTransition);

            Assert.That(morphIssues.Count, Is.EqualTo(2));
            Assert.That(morphIssues[0].Path, Is.EqualTo("/slide[2]"));
            Assert.That(morphIssues[0].Message, Does.Contain("Slide 1->2"));
            Assert.That(morphIssues[0].Message, Does.Contain("!!hero"));
            Assert.That(morphIssues[1].Path, Is.EqualTo("/slide[3]"));
            Assert.That(morphIssues[1].Message, Does.Contain("Slide 2->3"));

            // Subtype validation + limit=1 filter parity
            Assert.That(IssueSubtypes.Validate(IssueSubtypes.StaticMorphTransition), Is.EqualTo(IssueSubtypes.StaticMorphTransition));
            var limited = handler.ViewAsIssues(IssueSubtypes.StaticMorphTransition, limit: 1);
            Assert.That(limited.Count, Is.EqualTo(1));
            Assert.That(limited[0].Subtype, Is.EqualTo(IssueSubtypes.StaticMorphTransition));

            // Summary line surfaces issues for validate / screenshot
            var summaryLine = IssuesSummary.FormatLine(morphIssues, path);
            Assert.That(summaryLine, Does.StartWith("[issues] "));
            Assert.That(summaryLine, Does.Contain("(x2)"));
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void RealMorph_TranslateResizeRotate_ReportsNoStaticMorphIssue()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: !!actor at (2cm, 2cm, 5cm x 4cm, 0°)
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "!!actor", 2 * Cm, 2 * Cm, 5 * Cm, 4 * Cm, "1D4ED8", "Step 1", rotDeg: 0);

            // Slide 2: translated dx = +3cm (>= 2cm) -> valid morph
            var s2 = AddBlankSlide(presPart);
            AppendFilledCard(s2, "!!actor", 5 * Cm, 2 * Cm, 5 * Cm, 4 * Cm, "1D4ED8", "Step 2", rotDeg: 0);
            AddP159MorphTransition(s2);

            // Slide 3: resized width from 5cm to 6.5cm (+30% >= 20%) -> valid morph
            var s3 = AddBlankSlide(presPart);
            AppendFilledCard(s3, "!!actor", 5 * Cm, 2 * Cm, (long)(6.5 * Cm), 4 * Cm, "1D4ED8", "Step 3", rotDeg: 0);
            AddP159MorphTransition(s3);

            // Slide 4: rotated from 0° to 15° (>= 10°) -> valid morph
            var s4 = AddBlankSlide(presPart);
            AppendFilledCard(s4, "!!actor", 5 * Cm, 2 * Cm, (long)(6.5 * Cm), 4 * Cm, "1D4ED8", "Step 4", rotDeg: 15);
            AddP159MorphTransition(s4);
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.StaticMorphTransition), Is.False);
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.TextOnlySlide), Is.False);
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void NonMorphSlides_StaticShapes_ReportsNoStaticMorphIssue()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1 & Slide 2 have identical !!actor, plus Slide 3 has fade transition — NONE enable morph
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "!!actor", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "0F766E", "Static 1");

            var s2 = AddBlankSlide(presPart);
            AppendFilledCard(s2, "!!actor", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "0F766E", "Static 2");

            var s3 = AddBlankSlide(presPart);
            AppendFilledCard(s3, "Card 3", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "0F766E", "Fade slide");
            Assert.That(s3.Slide, Is.Not.Null);
            s3.Slide!.Transition = new Transition(new FadeTransition());
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.StaticMorphTransition), Is.False);
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void TextOnlySlides_ExceedingBodyThreshold_ListsExactBodySlidesAsInfo()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: cover (excluded from body check)
            var s1 = AddBlankSlide(presPart);
            AppendPlainTextBox(s1, "Title", 2 * Cm, 2 * Cm, 20 * Cm, 2 * Cm, "Title Slide");

            // Slide 2: body — plain text + tiny 1cm x 1cm (1cm² < 2cm²) filled dot -> text-only!
            var s2 = AddBlankSlide(presPart);
            AppendPlainTextBox(s2, "TextBox 1", 2 * Cm, 2 * Cm, 20 * Cm, 2 * Cm, "Bullet Point 1");
            AppendFilledCard(s2, "TinyDot", 1 * Cm, 1 * Cm, 1 * Cm, 1 * Cm, "2563EB", "");

            // Slide 3: body — has a native chart -> visual slide
            var s3 = AddBlankSlide(presPart);
            AppendPlainTextBox(s3, "TextBox 1", 2 * Cm, 1 * Cm, 20 * Cm, 1.5 * Cm, "Chart Slide");
            AppendChartFrame(s3, 2 * Cm, 4 * Cm, 18 * Cm, 10 * Cm);

            // Slide 4: body — plain text only -> text-only!
            var s4 = AddBlankSlide(presPart);
            AppendPlainTextBox(s4, "TextBox 1", 2 * Cm, 2 * Cm, 20 * Cm, 2 * Cm, "Summary Text");

            // Slide 5: closing slide (excluded from body check)
            var s5 = AddBlankSlide(presPart);
            AppendPlainTextBox(s5, "Closing", 2 * Cm, 4 * Cm, 20 * Cm, 2 * Cm, "Thank You");
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            var textOnly = issues.Where(i => i.Subtype == IssueSubtypes.TextOnlySlide).ToList();

            // 2 of 3 body slides (Slides 2, 4) are text-only (>50% and >=2) -> Info hint
            Assert.That(textOnly.Count, Is.EqualTo(1));
            Assert.That(textOnly[0].Type, Is.EqualTo(IssueType.Format));
            Assert.That(textOnly[0].Severity, Is.EqualTo(IssueSeverity.Info));
            Assert.That(textOnly[0].Message, Does.Contain("Slides 2, 4"));
            Assert.That(textOnly[0].Context, Is.EqualTo("Slides 2, 4"));

            // Subtype filter + limit=1
            Assert.That(IssueSubtypes.Validate(IssueSubtypes.TextOnlySlide), Is.EqualTo(IssueSubtypes.TextOnlySlide));
            var filtered = handler.ViewAsIssues(IssueSubtypes.TextOnlySlide, limit: 1);
            Assert.That(filtered.Count, Is.EqualTo(1));
            Assert.That(filtered[0].Subtype, Is.EqualTo(IssueSubtypes.TextOnlySlide));
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void MinimalistCoverClosing_Backgrounds_WireframeCards_ReportNoTextOnlyIssue()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: minimalist plain-text cover
            var s1 = AddBlankSlide(presPart);
            AppendPlainTextBox(s1, "Cover", 2 * Cm, 4 * Cm, 25 * Cm, 3 * Cm, "Minimalist Cover");

            // Slide 2: gradient background + plain text -> visual
            var s2 = AddBlankSlide(presPart);
            s2.Slide!.CommonSlideData!.InsertAt(new Background(
                new BackgroundProperties(
                    new Drawing.GradientFill(
                        new Drawing.GradientStopList(
                            new Drawing.GradientStop(new Drawing.RgbColorModelHex { Val = "0F172A" }) { Position = 0 },
                            new Drawing.GradientStop(new Drawing.RgbColorModelHex { Val = "1E293B" }) { Position = 100000 }
                        )))), 0);
            AppendPlainTextBox(s2, "Quote", 2 * Cm, 5 * Cm, 24 * Cm, 3 * Cm, "Gradient Canvas");

            // Slide 3: outlined wireframe card (no fill, visible border >= 2cm²) -> visual
            var s3 = AddBlankSlide(presPart);
            AppendOutlinedCard(s3, "Wireframe Card", 2 * Cm, 3 * Cm, 10 * Cm, 6 * Cm, "CBD5E1", "Wireframe Metric");

            // Slide 4: minimalist quote slide (1/3 body slides = 33% <= 50%) -> allowed
            var s4 = AddBlankSlide(presPart);
            AppendPlainTextBox(s4, "Divider", 2 * Cm, 6 * Cm, 24 * Cm, 2 * Cm, "Section Two");

            // Slide 5: minimalist plain-text closing slide
            var s5 = AddBlankSlide(presPart);
            AppendPlainTextBox(s5, "Closing", 2 * Cm, 6 * Cm, 24 * Cm, 2 * Cm, "Q & A");
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.TextOnlySlide), Is.False);
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void TextMorphByWordAndNativeNonBangMorph_ReportNoStaticMorphIssue()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: shape without !! prefix
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "HeroCard", 2 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "Revenue Growth");

            // Slide 2: native PowerPoint morph (byObject, no !! prefix) moving HeroCard by +6cm -> valid!
            var s2 = AddBlankSlide(presPart);
            AppendFilledCard(s2, "HeroCard", 8 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "Revenue Growth");
            AddP159MorphTransition(s2, "byObject");

            // Slide 3: text-level byWord morph (no shape motion needed) -> valid!
            var s3 = AddBlankSlide(presPart);
            AppendFilledCard(s3, "QuoteBox", 8 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "Growth Revenue");
            AddP159MorphTransition(s3, "byWord");

            // Slide 4: text-level byChar morph -> valid!
            var s4 = AddBlankSlide(presPart);
            AppendFilledCard(s4, "QuoteBox", 8 * Cm, 2 * Cm, 6 * Cm, 4 * Cm, "2563EB", "New Headline");
            AddP159MorphTransition(s4, "byChar");
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues(IssueSubtypes.StaticMorphTransition);
            Assert.That(issues, Is.Empty);
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void VisualSlides_CardsChartsTablesConnectors_ReportsNoTextOnlyIssue()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: minimalist cover (plain text only — 1/6 = 17% <= 25%, should NOT trigger)
            var s1 = AddBlankSlide(presPart);
            AppendPlainTextBox(s1, "Title", 2 * Cm, 4 * Cm, 25 * Cm, 3 * Cm, "Minimalist Cover");

            // Slide 2: filled solid card (>= 2cm²)
            var s2 = AddBlankSlide(presPart);
            AppendFilledCard(s2, "KPI Card", 2 * Cm, 3 * Cm, 8 * Cm, 5 * Cm, "F1F5F9", "ARR $12M");

            // Slide 3: gradient-filled shape (>= 2cm²)
            var s3 = AddBlankSlide(presPart);
            AppendGradientCard(s3, "Hero Banner", 2 * Cm, 3 * Cm, 12 * Cm, 4 * Cm, "Key Milestone");

            // Slide 4: native chart
            var s4 = AddBlankSlide(presPart);
            AppendChartFrame(s4, 2 * Cm, 3 * Cm, 18 * Cm, 10 * Cm);

            // Slide 5: native table
            var s5 = AddBlankSlide(presPart);
            AppendTableFrame(s5, 2 * Cm, 3 * Cm, 20 * Cm, 8 * Cm);

            // Slide 6: connector line
            var s6 = AddBlankSlide(presPart);
            AppendPlainTextBox(s6, "Heading", 2 * Cm, 2 * Cm, 20 * Cm, 2 * Cm, "Timeline");
            AppendConnector(s6, 2 * Cm, 6 * Cm, 22 * Cm, 0);
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();
            Assert.That(issues.Any(i => i.Subtype == IssueSubtypes.TextOnlySlide), Is.False);
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void MixedTenSlideDeck_DetectsSixStaticMorphPairsAndTextOnlyBodySlides()
    {
        // 10-slide deck where 4 of 8 body slides (2, 7, 8, 9 = 50%) plus cover/closing are plain text,
        // and slides 3, 4, 5, 6, 8, 9 declare p159:morph with static !!actor-kpi -> 6 fake morph pairs.
        var path = CreateTempPptx(presPart =>
        {
            for (int slideNum = 1; slideNum <= 10; slideNum++)
            {
                var s = AddBlankSlide(presPart);
                AppendPlainTextBox(s, "TextBox 1", (long)(1.5 * Cm), 1 * Cm, 30 * Cm, 2 * Cm, $"Slide {slideNum} Title");
                AppendPlainTextBox(s, "TextBox 2", 2 * Cm, 5 * Cm, 28 * Cm, 4 * Cm, $"Slide {slideNum} Body");

                if (slideNum is 3 or 4 or 5 or 6)
                {
                    AppendChartFrame(s, 2 * Cm, 9 * Cm, 24 * Cm, 8 * Cm);
                }

                if (slideNum is 3 or 4 or 5 or 6 or 8 or 9)
                {
                    AppendPlainTextBox(s, "!!actor-kpi", 28 * Cm, (long)(3.5 * Cm), 3 * Cm, 1 * Cm, "KPI");
                    AddP159MorphTransition(s);
                }
            }
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var issues = handler.ViewAsIssues();

            var morphIssues = issues.Where(i => i.Subtype == IssueSubtypes.StaticMorphTransition).ToList();
            Assert.That(morphIssues.Count, Is.EqualTo(6));
            var expectedPairs = new[] { "Slide 2->3", "Slide 3->4", "Slide 4->5", "Slide 5->6", "Slide 7->8", "Slide 8->9" };
            for (int idx = 0; idx < expectedPairs.Length; idx++)
                Assert.That(morphIssues[idx].Message, Does.Contain(expectedPairs[idx]));

            var textOnlyIssues = issues.Where(i => i.Subtype == IssueSubtypes.TextOnlySlide).ToList();
            Assert.That(textOnlyIssues.Count, Is.EqualTo(1));
            Assert.That(textOnlyIssues[0].Severity, Is.EqualTo(IssueSeverity.Info));
            Assert.That(textOnlyIssues[0].Context, Is.EqualTo("Slides 2, 7, 8, 9"));
            Assert.That(textOnlyIssues[0].Message, Does.Contain("Slides 2, 7, 8, 9"));

            // Verify summary formatting for validate / screenshot
            var summaryLine = IssuesSummary.FormatLine(issues, path);
            Assert.That(summaryLine, Does.StartWith("[issues] 7 issue(s) found (Format: 7)."));
            Assert.That(summaryLine, Does.Contain("(x6)"));
            Assert.That(summaryLine, Does.Contain("Slides 2, 7, 8, 9"));
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void TextOverflow_SingleLineLeadingMarginIsIgnored_GenuineClipIsFlaggedUnderSubtype()
    {
        var path = CreateTempPptx(presPart =>
        {
            var s1 = AddBlankSlide(presPart);
            // 1-line 11pt footer in a 19pt-tall box (default insets 7.2pt -> usable ~11.8pt >= 11pt, need 13.2pt):
            // 1.4pt leading margin does NOT clip glyphs -> must NOT fire!
            AppendSizedTextBox(s1, "Footer", 2 * Cm, 17 * Cm, 25 * Cm, (long)(19.0 * 12700), 1100, "Page 1 — Confidential");

            // 1-line 36pt title in a 48pt-tall box (usable ~40.8pt >= 36pt, need 43.2pt):
            // 2.4pt leading margin does NOT clip glyphs -> must NOT fire!
            AppendSizedTextBox(s1, "Title", 2 * Cm, 1 * Cm, 25 * Cm, (long)(48.0 * 12700), 3600, "Q3 Operating Review");

            // 1-line 20pt text in a 20pt-tall box (usable ~12.8pt < 20pt):
            // genuinely shorter than font glyph height -> MUST fire text_overflow!
            AppendSizedTextBox(s1, "Clipped", 2 * Cm, 8 * Cm, 25 * Cm, (long)(20.0 * 12700), 2000, "Genuinely Clipped Heading");
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var overflows = handler.ViewAsIssues(IssueSubtypes.TextOverflow);
            Assert.That(overflows.Count, Is.EqualTo(1));
            Assert.That(overflows[0].Subtype, Is.EqualTo(IssueSubtypes.TextOverflow));
            Assert.That(overflows[0].Message, Does.Contain("20.0pt"));
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void ShapeOverlap_DetectsChartAndTextCollision_SkipsCardUnderText()
    {
        var path = CreateTempPptx(presPart =>
        {
            // Slide 1: filled card (earlier) with text box stacked cleanly on top -> NO overlap issue
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "CardBg", 2 * Cm, 2 * Cm, 12 * Cm, 6 * Cm, "1E293B", "");
            AppendPlainTextBox(s1, "CardLabel", 3 * Cm, 3 * Cm, 10 * Cm, 2 * Cm, "Clean Card Label");

            // Slide 2: text box covered by a LATER chart -> MUST fire shape_overlap
            var s2 = AddBlankSlide(presPart);
            AppendPlainTextBox(s2, "HiddenCaption", 4 * Cm, 5 * Cm, 10 * Cm, 2 * Cm, "Hidden Under Chart");
            AppendChartFrame(s2, 2 * Cm, 3 * Cm, 18 * Cm, 10 * Cm);

            // Slide 3: two unfilled text boxes directly colliding -> MUST fire shape_overlap
            var s3 = AddBlankSlide(presPart);
            AppendPlainTextBox(s3, "TextA", 2 * Cm, 4 * Cm, 12 * Cm, 3 * Cm, "First Heading");
            AppendPlainTextBox(s3, "TextB", 3 * Cm, 4 * Cm, 12 * Cm, 3 * Cm, "Colliding Heading");
        });

        try
        {
            using var handler = new PowerPointHandler(path, editable: false);
            var overlaps = handler.ViewAsIssues(IssueSubtypes.ShapeOverlap);
            Assert.That(overlaps.Count, Is.EqualTo(2));
            Assert.That(overlaps[0].Path, Does.StartWith("/slide[2]/"));
            Assert.That(overlaps[0].Message, Does.Contain("chart"));
            Assert.That(overlaps[1].Path, Does.StartWith("/slide[3]/"));
            Assert.That(overlaps[1].Message, Does.Contain("overlaps text box"));
        }
        finally
        {
            TryDeleteParentDir(path);
        }
    }

    [Test]
    public void OffSlideGhostAccumulation_FlagsExcessiveOffCanvasShapes_AllowsNormalMorphStaging()
    {
        var cleanPath = CreateTempPptx(presPart =>
        {
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "Visible", 2 * Cm, 2 * Cm, 8 * Cm, 4 * Cm, "2563EB", "Main");
            // 2 off-slide staging shapes -> normal, must NOT fire
            AppendFilledCard(s1, "!!stage1", 36 * Cm, 2 * Cm, 4 * Cm, 2 * Cm, "2563EB", "Stage 1");
            AppendFilledCard(s1, "!!stage2", 36 * Cm, 5 * Cm, 4 * Cm, 2 * Cm, "2563EB", "Stage 2");
        });

        var ghostPath = CreateTempPptx(presPart =>
        {
            var s1 = AddBlankSlide(presPart);
            AppendFilledCard(s1, "Visible", 2 * Cm, 2 * Cm, 8 * Cm, 4 * Cm, "2563EB", "Main");
            // 12 off-slide ghost shapes on a single slide (>10 threshold) -> MUST fire
            for (int k = 1; k <= 12; k++)
                AppendFilledCard(s1, $"!!ghost{k}", 36 * Cm, k * Cm, 4 * Cm, 1 * Cm, "64748B", "");
        });

        try
        {
            using (var cleanHandler = new PowerPointHandler(cleanPath, editable: false))
                Assert.That(cleanHandler.ViewAsIssues(IssueSubtypes.OffSlideGhostAccumulation), Is.Empty);

            using (var ghostHandler = new PowerPointHandler(ghostPath, editable: false))
            {
                var ghosts = ghostHandler.ViewAsIssues(IssueSubtypes.OffSlideGhostAccumulation);
                Assert.That(ghosts.Count, Is.EqualTo(1));
                Assert.That(ghosts[0].Path, Is.EqualTo("/slide[1]"));
                Assert.That(ghosts[0].Message, Does.Contain("12 off-canvas element(s)"));
            }
        }
        finally
        {
            TryDeleteParentDir(cleanPath);
            TryDeleteParentDir(ghostPath);
        }
    }

    private static void AppendSizedTextBox(SlidePart slidePart, string name, long x, long y, long w, long h, int fontSizeHundredthsPt, string text)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = name },
                new NonVisualShapeDrawingProperties { TextBox = true },
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = y },
                    new Drawing.Extents { Cx = w, Cy = h }),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.Rectangle }),
            new TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(new Drawing.Run(
                    new Drawing.RunProperties { FontSize = fontSizeHundredthsPt },
                    new Drawing.Text(text))))
        ));
    }

    // ==================== Minimal PPTX Builders ====================

    private static string CreateTempPptx(Action<PresentationPart> populate)
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"officecli-pptx-quality-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        var path = Path.Combine(tmpDir, "deck.pptx");

        using (var doc = PresentationDocument.Create(path, PresentationDocumentType.Presentation))
        {
            var presPart = doc.AddPresentationPart();
            presPart.Presentation = new Presentation(
                new SlideIdList(),
                new SlideSize { Cx = (int)(33.867 * Cm), Cy = (int)(19.05 * Cm) },
                new NotesSize { Cx = 6858000, Cy = 9144000 }
            );
            populate(presPart);
            presPart.Presentation.Save();
        }
        return path;
    }

    private static SlidePart AddBlankSlide(PresentationPart presPart)
    {
        var slidePart = presPart.AddNewPart<SlidePart>();
        slidePart.Slide = new Slide(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties { Id = 1U, Name = "" },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(new Drawing.TransformGroup())
                )
            )
        );

        var slideIdList = presPart.Presentation!.SlideIdList!;
        uint maxId = slideIdList.Elements<SlideId>().Select(s => s.Id?.Value ?? 255U).DefaultIfEmpty(255U).Max();
        slideIdList.Append(new SlideId
        {
            Id = maxId + 1,
            RelationshipId = presPart.GetIdOfPart(slidePart)
        });
        return slidePart;
    }

    private static uint NextShapeId(SlidePart slidePart)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        return tree.Descendants<NonVisualDrawingProperties>().Select(p => p.Id?.Value ?? 1U).DefaultIfEmpty(1U).Max() + 1;
    }

    private static void AppendPlainTextBox(SlidePart slidePart, string name, long x, double y, long w, double h, string text)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = name },
                new NonVisualShapeDrawingProperties { TextBox = true },
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = (long)y },
                    new Drawing.Extents { Cx = w, Cy = (long)h }),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.Rectangle }),
            new TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(new Drawing.Run(new Drawing.Text(text))))
        ));
    }

    private static void AppendFilledCard(SlidePart slidePart, string name, long x, long y, long w, long h, string fillHex, string text, double rotDeg = 0)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        var xfrm = new Drawing.Transform2D(
            new Drawing.Offset { X = x, Y = y },
            new Drawing.Extents { Cx = w, Cy = h });
        if (rotDeg != 0)
            xfrm.Rotation = (int)Math.Round(rotDeg * 60000.0);

        tree.Append(new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = name },
                new NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                xfrm,
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.RoundRectangle },
                new Drawing.SolidFill(new Drawing.RgbColorModelHex { Val = fillHex })),
            new TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(new Drawing.Run(
                    new Drawing.RunProperties(new Drawing.SolidFill(new Drawing.RgbColorModelHex { Val = "FFFFFF" })),
                    new Drawing.Text(text))))
        ));
    }

    private static void AppendGradientCard(SlidePart slidePart, string name, long x, long y, long w, long h, string text)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = name },
                new NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = y },
                    new Drawing.Extents { Cx = w, Cy = h }),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.Rectangle },
                new Drawing.GradientFill(
                    new Drawing.GradientStopList(
                        new Drawing.GradientStop(new Drawing.RgbColorModelHex { Val = "1E3A8A" }) { Position = 0 },
                        new Drawing.GradientStop(new Drawing.RgbColorModelHex { Val = "2563EB" }) { Position = 100000 }
                    ))),
            new TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(new Drawing.Run(new Drawing.Text(text))))
        ));
    }

    private static void AppendChartFrame(SlidePart slidePart, long x, long y, long w, long h)
    {
        var chartPart = slidePart.AddNewPart<ChartPart>();
        chartPart.ChartSpace = new DocumentFormat.OpenXml.Drawing.Charts.ChartSpace(
            new DocumentFormat.OpenXml.Drawing.Charts.Chart(
                new DocumentFormat.OpenXml.Drawing.Charts.PlotArea(
                    new DocumentFormat.OpenXml.Drawing.Charts.BarChart(
                        new DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries(
                            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
                            new DocumentFormat.OpenXml.Drawing.Charts.Order { Val = 0U }
                        )
                    )
                )
            )
        );
        var rId = slidePart.GetIdOfPart(chartPart);

        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new GraphicFrame(
            new NonVisualGraphicFrameProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = "Chart 1" },
                new NonVisualGraphicFrameDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new Transform(
                new Drawing.Offset { X = x, Y = y },
                new Drawing.Extents { Cx = w, Cy = h }),
            new Drawing.Graphic(
                new Drawing.GraphicData(
                    new DocumentFormat.OpenXml.Drawing.Charts.ChartReference { Id = rId }
                ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" })
        ));
    }

    private static void AppendTableFrame(SlidePart slidePart, long x, long y, long w, long h)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        var table = new Drawing.Table(
            new Drawing.TableProperties(),
            new Drawing.TableGrid(
                new Drawing.GridColumn { Width = w / 2 },
                new Drawing.GridColumn { Width = w / 2 }),
            new Drawing.TableRow(
                new Drawing.TableCell(
                    new Drawing.TextBody(
                        new Drawing.BodyProperties(),
                        new Drawing.ListStyle(),
                        new Drawing.Paragraph(new Drawing.Run(new Drawing.Text("Metric")))),
                    new Drawing.TableCellProperties()),
                new Drawing.TableCell(
                    new Drawing.TextBody(
                        new Drawing.BodyProperties(),
                        new Drawing.ListStyle(),
                        new Drawing.Paragraph(new Drawing.Run(new Drawing.Text("Value")))),
                    new Drawing.TableCellProperties())
            ) { Height = 1 * Cm }
        );

        tree.Append(new GraphicFrame(
            new NonVisualGraphicFrameProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = "Table 1" },
                new NonVisualGraphicFrameDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new Transform(
                new Drawing.Offset { X = x, Y = y },
                new Drawing.Extents { Cx = w, Cy = h }),
            new Drawing.Graphic(
                new Drawing.GraphicData(table) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/table" })
        ));
    }

    private static void AppendConnector(SlidePart slidePart, long x, long y, long w, long h)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new ConnectionShape(
            new NonVisualConnectionShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = "Connector 1" },
                new NonVisualConnectorShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = y },
                    new Drawing.Extents { Cx = w, Cy = h }),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.Line },
                new Drawing.Outline(new Drawing.SolidFill(new Drawing.RgbColorModelHex { Val = "64748B" })))
        ));
    }

    private static void AppendOutlinedCard(SlidePart slidePart, string name, long x, long y, long w, long h, string borderHex, string text)
    {
        var tree = slidePart.Slide!.CommonSlideData!.ShapeTree!;
        tree.Append(new Shape(
            new NonVisualShapeProperties(
                new NonVisualDrawingProperties { Id = NextShapeId(slidePart), Name = name },
                new NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = y },
                    new Drawing.Extents { Cx = w, Cy = h }),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.RoundRectangle },
                new Drawing.NoFill(),
                new Drawing.Outline(new Drawing.SolidFill(new Drawing.RgbColorModelHex { Val = borderHex })) { Width = 19050 }),
            new TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(new Drawing.Run(new Drawing.Text(text))))
        ));
    }

    private static void AddP159MorphTransition(SlidePart slidePart, string option = "byObject")
    {
        const string mcNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const string pNs = "http://schemas.openxmlformats.org/presentationml/2006/main";
        const string p159Ns = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";

        var ac = new AlternateContent();
        var choice = new AlternateContentChoice { Requires = "p159" };
        choice.AddNamespaceDeclaration("p159", p159Ns);
        var morph = new OpenXmlUnknownElement("p159", "morph", p159Ns);
        morph.SetAttribute(new OpenXmlAttribute("", "option", "", option));
        var trans = new Transition(morph);
        choice.Append(trans);
        var fallback = new AlternateContentFallback(new Transition(new FadeTransition()));
        ac.Append(choice, fallback);

        slidePart.Slide!.AddNamespaceDeclaration("mc", mcNs);
        slidePart.Slide!.AddNamespaceDeclaration("p", pNs);
        slidePart.Slide!.Append(ac);
    }

    private static void AddP14MorphTransition(SlidePart slidePart)
    {
        const string p14Ns = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        var morph = new OpenXmlUnknownElement("p14", "morph", p14Ns);
        slidePart.Slide!.Transition = new Transition(morph);
    }

    private static void TryDeleteParentDir(string filePath)
    {
        try
        {
            var dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir)) Directory.Delete(dir, true);
        }
        catch { }
    }
}
