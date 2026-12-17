using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeDotNetMCP.Infrastructure.Io;
using OfficeDotNetMCP.Infrastructure.Office;
using DW = DocumentFormat.OpenXml.Drawing;
using DWG = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace OfficeDotNetMCP.Infrastructure.Word;

/// <summary>Image insertion and drawing paragraph construction.</summary>
public sealed partial class OpenXmlDocumentService
{
    public InsertImageResult InsertImage(string path, string imagePath, int? paragraphIndex = null,
        double? width = null, double? height = null)
    {
        WordValidation.ValidateImageDimensions(width, height);
        var full = ValidateExisting(path);
        EnsureNotWordLocked(full);
        var imageFull = ValidateImageFile(imagePath);
        var bytes = File.ReadAllBytes(imageFull);
        var image = WordImages.Detect(bytes);
        var (w, h) = WordImages.TargetPoints(image, width, height);

        return AtomicFile.Edit(full, tmp =>
        {
            using var doc = OpenWrite(tmp);
            var main = GetMainPart(doc);
            var body = main.Document!.Body!;
            var paras = body.Elements<Paragraph>().ToList();
            WordValidation.ValidateAnchorParagraph(paragraphIndex, paras.Count);

            var partType = image.Format switch
            {
                "png" => ImagePartType.Png,
                "jpeg" => ImagePartType.Jpeg,
                "gif" => ImagePartType.Gif,
                _ => ImagePartType.Bmp,
            };
            var imagePart = main.AddImagePart(partType);
            using (var stream = new MemoryStream(bytes))
            {
                imagePart.FeedData(stream);
            }
            var relId = main.GetIdOfPart(imagePart);

            var paragraph = BuildImageParagraph(relId, Path.GetFileName(imageFull), w, h, body);
            InsertBodyElement(body, paras, paragraphIndex, paragraph);

            main.Document.Save();
            var newIndex = body.Elements<Paragraph>().ToList().FindIndex(p => ReferenceEquals(p, paragraph)) + 1;
            return new InsertImageResult(newIndex, w, h);
        }, word: true);
    }

    private string ValidateImageFile(string imagePath)
    {
        var full = paths.ValidateFilePath(imagePath);
        if (!File.Exists(full))
        {
            throw new OfficeMcpException(OfficeErrorCode.FileNotFound, $"Файл изображения '{full}' не найден.");
        }
        return full;
    }

    private static Paragraph BuildImageParagraph(string relId, string name, double widthPoints, double heightPoints, Body body)
    {
        long cx = (long)(widthPoints * 12700), cy = (long)(heightPoints * 12700);
        var docPrId = body.Descendants<DWG.DocProperties>()
            .Select(d => d.Id?.Value ?? 0u).DefaultIfEmpty(0u).Max() + 1;

        var drawing = new Drawing(
            new DWG.Inline(
                new DWG.Extent { Cx = cx, Cy = cy },
                new DWG.DocProperties { Id = docPrId, Name = name },
                new DW.Graphic(
                    new DW.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = 0, Name = name },
                                new PIC.NonVisualPictureDrawingProperties(
                                    new DW.PictureLocks { NoChangeAspect = true })),
                            new PIC.BlipFill(
                                new DW.Blip { Embed = relId },
                                new DW.Stretch(new DW.FillRectangle())),
                            new PIC.ShapeProperties(
                                new DW.Transform2D(
                                    new DW.Offset { X = 0, Y = 0 },
                                    new DW.Extents { Cx = cx, Cy = cy }),
                                new DW.PresetGeometry(new DW.AdjustValueList())
                                    { Preset = DW.ShapeTypeValues.Rectangle }))
                    ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
            )
            { DistanceFromTop = 0, DistanceFromBottom = 0, DistanceFromLeft = 0, DistanceFromRight = 0 });

        return new Paragraph(new Run(drawing));
    }
}
