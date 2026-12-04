// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0
//
// Render embedded xlsx pictures (xdr:pic in the worksheet drawing) as
// absolutely-positioned <img> overlays on top of the sheet grid, mirroring
// how CollectSheetCharts / CollectSheetShapes handle their anchors.

using System.Text;
using DocumentFormat.OpenXml.Packaging;
using Drawing = DocumentFormat.OpenXml.Drawing;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using OfficeCli.Core;

namespace OfficeCli.Handlers;

public partial class ExcelHandler
{
    /// <summary>
    /// Pre-render all xdr:pic pictures and return them with their parsed anchor
    /// geometry (TwoCellAnchor, OneCellAnchor, or AbsoluteAnchor) so the shared
    /// overlay positioning pipeline in RenderSheetTable renders them accurately.
    /// The image part is inlined as a data: URI.
    /// </summary>
    private List<SheetDrawingOverlay> CollectSheetPictures(WorksheetPart worksheetPart)
    {
        var result = new List<SheetDrawingOverlay>();
        var drawingsPart = worksheetPart.DrawingsPart;
        if (drawingsPart?.WorksheetDrawing == null) return result;

        foreach (var anchor in drawingsPart.WorksheetDrawing.ChildElements)
        {
            var pic = anchor.Elements<XDR.Picture>().FirstOrDefault();
            if (pic == null) continue;

            if (!TryParseDrawingAnchor(anchor, out var parsed))
                continue;

            var dataUri = TryReadPictureDataUri(drawingsPart, pic);
            if (dataUri == null) continue;

            var sb = new StringBuilder();
            sb.Append($"<img class=\"xlsx-picture\" src=\"{dataUri}\" style=\"position:absolute;inset:0;width:100%;height:100%;object-fit:contain;pointer-events:none\"/>");
            result.Add(new SheetDrawingOverlay(parsed, sb.ToString()));
        }

        return result;
    }

    /// <summary>
    /// Resolve the picture's blip embed relationship to a data: URI, or null
    /// if the part can't be read.
    /// </summary>
    private static string? TryReadPictureDataUri(DrawingsPart drawingsPart, XDR.Picture pic)
    {
        var blip = pic.BlipFill?.GetFirstChild<Drawing.Blip>();
        if (blip?.Embed?.HasValue != true) return null;
        try
        {
            var imgPart = drawingsPart.GetPartById(blip.Embed!.Value!);
            using var stream = imgPart.GetStream();
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            var base64 = Convert.ToBase64String(ms.ToArray());
            var contentType = imgPart.ContentType ?? "image/png";
            return $"data:{contentType};base64,{base64}";
        }
        catch
        {
            return null;
        }
    }
}
