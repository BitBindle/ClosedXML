using System;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using A = DocumentFormat.OpenXml.Drawing;
using Spreadsheet = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Tests.Excel.ImageHandling;

/// <summary>
/// Tests of the anchors in the drawing part of a loaded workbook.
/// </summary>
[TestFixture]
internal class PictureAnchorTests
{
    private const string Hyperlink = "https://example.com/";

    [Test]
    [Issue("180")]
    public void Pictures_with_one_image_keep_their_anchors()
    {
        // Excel can give one image part to two pictures, for example after a copy of a picture.
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1")));

        using var saved = LoadAndSave(ms);
        using var savedAgain = LoadAndSave(saved, ws => ws.Picture("P2").MoveTo(ws.Cell("C3"), ws.Cell("D4")));

        CollectionAssert.AreEqual(new[] { ("P1", "A1"), ("P2", "F11") }, GetPictures(saved));
        CollectionAssert.AreEqual(new[] { ("P1", "A1"), ("P2", "C3") }, GetPictures(savedAgain));
    }

    [Test]
    [Issue("180")]
    public void Delete_of_picture_keeps_other_pictures_and_shapes_with_the_same_image()
    {
        var group = Group(Picture(5, "InGroup", "rId1"));
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(3, 3, group) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1", descr: "ALT")));

        using var saved = LoadAndSave(ms, ws => ws.Pictures.Delete("P1"));

        CollectionAssert.AreEqual(new[] { ("P2", "F11") }, GetPictures(saved));
        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            Assert.AreEqual(2, drawing.ChildElements.Count);
            Assert.AreEqual("InGroup", drawing.Descendants<Xdr.GroupShape>().Single().Descendants<Xdr.Picture>().Single().NonVisualPictureProperties!.NonVisualDrawingProperties!.Name!.Value);
            Assert.AreEqual("ALT", drawing.Descendants<Xdr.NonVisualDrawingProperties>().Single(p => p.Name == "P2").Description!.Value);
            Assert.True(drawingsPart.TryGetPartById("rId1", out _));
        });

        // The image part goes away with the last picture that uses it.
        using var withoutPictures = LoadAndSave(CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1"))), ws =>
        {
            ws.Pictures.Delete("P1");
            ws.Pictures.Delete("P2");
        });
        using var document = SpreadsheetDocument.Open(withoutPictures, false);
        Assert.False(document.WorkbookPart!.WorksheetParts.Single().DrawingsPart?.TryGetPartById("rId1", out _) ?? false);
    }

    [Test]
    [Issue("180")]
    public void Save_keeps_anchors_of_pictures_without_a_change()
    {
        var anchors = TwoCellAnchor(1, 1, Picture(1, "P1", "rId1", descr: "ALT", crop: true, rotation: 5400000), " editAs=\"oneCell\"") +
                      TwoCellAnchor(3, 3, Group(Picture(4, "P2", "rId1") + Picture(5, "P3", "rId2"))) +
                      "<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>7</xdr:rowOff></xdr:from><xdr:ext cx=\"10001\" cy=\"10003\"/>" + Picture(6, "P4", "rId2") + "<xdr:clientData fLocksWithSheet=\"0\"/></xdr:oneCellAnchor>" +
                      "<xdr:absoluteAnchor><xdr:pos x=\"1001\" y=\"1003\"/><xdr:ext cx=\"10001\" cy=\"10003\"/>" + Picture(7, "P5", "rId2") + "<xdr:clientData/></xdr:absoluteAnchor>";
        using var ms = CreateWorkbook(anchors);
        var expected = GetAnchorsXml(ms);

        using var saved = LoadAndSave(ms, ws => CollectionAssert.AreEqual(new[] { "P1", "P4", "P5" }, ws.Pictures.Select(p => p.Name)));

        CollectionAssert.AreEqual(expected, GetAnchorsXml(saved));

        // The next save of the same workbook also keeps the anchors.
        using var wb = new XLWorkbook(ms);
        for (var i = 0; i < 2; ++i)
        {
            using var output = new MemoryStream();
            wb.SaveAs(output);
            CollectionAssert.AreEqual(expected, GetAnchorsXml(output));
        }
    }

    [Test]
    [Issue("180")]
    public void Change_of_position_size_and_name_keeps_the_other_properties_of_the_picture()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(1, 1, Picture(2, "Moved", "rId1", descr: "ALT", crop: true, rotation: 5400000)) +
            TwoCellAnchor(5, 5, Picture(3, "Renamed", "rId2", descr: "ALT2")) +
            TwoCellAnchor(9, 9, Picture(4, "Resized", "rId2", crop: true)));

        using var saved = LoadAndSave(ms, ws =>
        {
            ws.Row(1).InsertRowsAbove(2);
            ws.Picture("Renamed").Name = "New name";
            ws.Picture("Resized").WithPlacement(XLPicturePlacement.Move).WithSize(48, 96);
        });

        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            Assert.AreEqual(3, drawing.ChildElements.Count);
            var moved = (Xdr.TwoCellAnchor)drawing.ChildElements[0];
            Assert.AreEqual(("1", "3"), (moved.FromMarker!.ColumnId!.Text, moved.FromMarker.RowId!.Text));
            Assert.AreEqual(("3", "8"), (moved.ToMarker!.ColumnId!.Text, moved.ToMarker.RowId!.Text));
            var movedPicture = moved.GetFirstChild<Xdr.Picture>()!;
            var properties = movedPicture.NonVisualPictureProperties!.NonVisualDrawingProperties!;
            Assert.AreEqual(("Moved", "ALT"), (properties.Name!.Value, properties.Description!.Value));
            var link = drawingsPart.HyperlinkRelationships.Single(r => r.Id == properties.HyperlinkOnClick!.Id!.Value);
            Assert.AreEqual(Hyperlink, link.Uri.ToString());
            Assert.AreEqual((10000, 20000), (movedPicture.BlipFill!.SourceRectangle!.Left!.Value, movedPicture.BlipFill.SourceRectangle.Right!.Value));
            Assert.AreEqual(5400000, movedPicture.ShapeProperties!.Transform2D!.Rotation!.Value);
            Assert.AreEqual(952503, movedPicture.ShapeProperties.Transform2D.Extents!.Cx!.Value);

            var renamed = drawing.ChildElements[1].Descendants<Xdr.NonVisualDrawingProperties>().Single();
            Assert.AreEqual(("New name", "ALT2"), (renamed.Name!.Value, renamed.Description!.Value));

            var resized = (Xdr.OneCellAnchor)drawing.ChildElements[2];
            Assert.AreEqual((457200, 914400), (resized.Extent!.Cx!.Value, resized.Extent.Cy!.Value));
            var resizedPicture = resized.GetFirstChild<Xdr.Picture>()!;
            Assert.AreEqual(10000, resizedPicture.BlipFill!.SourceRectangle!.Left!.Value);
            Assert.AreEqual((457200, 914400), (resizedPicture.ShapeProperties!.Transform2D!.Extents!.Cx!.Value, resizedPicture.ShapeProperties.Transform2D.Extents.Cy!.Value));
        });
    }

    [Test]
    [Issue("180")]
    public void Move_of_picture_keeps_the_exact_size()
    {
        // The size of the picture is not a whole number of pixels.
        const string from = "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>";
        using var ms = CreateWorkbook($"<xdr:oneCellAnchor>{from}<xdr:ext cx=\"952503\" cy=\"952504\"/>{Picture(2, "P1", "rId1")}<xdr:clientData fLocksWithSheet=\"0\"/></xdr:oneCellAnchor>");

        using var saved = LoadAndSave(ms, ws => ws.Picture("P1").MoveTo(ws.Cell("D5")));

        AssertDrawing(saved, (_, drawing) =>
        {
            var anchor = (Xdr.OneCellAnchor)drawing.ChildElements.Single();
            Assert.AreEqual("3", anchor.FromMarker!.ColumnId!.Text);
            Assert.AreEqual((952503, 952504), (anchor.Extent!.Cx!.Value, anchor.Extent.Cy!.Value));
            Assert.False(anchor.GetFirstChild<Xdr.ClientData>()!.LockWithSheet!.Value);
        });
    }

    [Test]
    [Issue("180")]
    public void Size_of_picture_without_a_transform_can_change()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, Picture(2, "P1", "rId1").Replace(Transform(0), string.Empty)));

        using var saved = LoadAndSave(ms, ws => ws.Picture("P1").WithPlacement(XLPicturePlacement.FreeFloating).WithSize(96, 48).MoveTo(96, 192));

        AssertDrawing(saved, (_, drawing) =>
        {
            var anchor = (Xdr.AbsoluteAnchor)drawing.ChildElements.Single();
            Assert.AreEqual((914400, 1828800), (anchor.Position!.X!.Value, anchor.Position.Y!.Value));
            var shapeProperties = anchor.GetFirstChild<Xdr.Picture>()!.ShapeProperties!;
            Assert.IsInstanceOf<A.Transform2D>(shapeProperties.FirstChild);
            Assert.AreEqual((914400, 457200), (shapeProperties.Transform2D!.Extents!.Cx!.Value, shapeProperties.Transform2D.Extents.Cy!.Value));
        });
    }

    [Test]
    [Issue("180")]
    public void Added_and_deleted_pictures_do_not_change_the_anchors_of_the_other_pictures()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(3, 3, Picture(3, "P2", "rId1", descr: "ALT")));
        using var wb = new XLWorkbook(ms);
        var ws = wb.Worksheets.Single();

        // The first save moves P2 from the second anchor to the first anchor of the part.
        ws.Picture("P1").Delete();
        using var image = GetImage();
        ws.AddPicture(image, "Added").MoveTo(ws.Cell("K1"));
        using var first = new MemoryStream();
        wb.SaveAs(first);

        ws.Picture("P2").MoveTo(ws.Cell("H8"), ws.Cell("J10"));
        using var second = new MemoryStream();
        wb.SaveAs(second);

        CollectionAssert.AreEqual(new[] { ("P2", "D4"), ("Added", "K1") }, GetPictures(first));
        CollectionAssert.AreEqual(new[] { ("P2", "H8"), ("Added", "K1") }, GetPictures(second));
        AssertDrawing(second, (_, drawing) => Assert.AreEqual("ALT", drawing.ChildElements[0].Descendants<Xdr.NonVisualDrawingProperties>().Single().Description!.Value));
    }

    [Test]
    [Issue("180")]
    public void Load_accepts_equal_and_large_ids_of_pictures()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(int.MaxValue, "P1", "rId1")) +
            TwoCellAnchor(1, 1, Picture(int.MaxValue, "P2", "rId1")) +
            TwoCellAnchor(2, 2, Picture(3000000000, "P3", "rId1")) +
            TwoCellAnchor(3, 3, Picture(1, "P4", "rId1")));

        using var wb = new XLWorkbook(ms);

        var pictures = wb.Worksheets.Single().Pictures;
        CollectionAssert.AreEqual(new[] { "P1", "P2", "P3", "P4" }, pictures.Select(p => p.Name));
        Assert.AreEqual(int.MaxValue, pictures.First().Id);
        CollectionAssert.AllItemsAreUnique(pictures.Select(p => p.Id));
        Assert.True(pictures.All(p => p.Id > 0));
    }

    [Test]
    [Issue("180")]
    public void Delete_removes_only_the_picture_and_not_a_picture_with_the_same_name()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P", "rId1")) + TwoCellAnchor(3, 3, Picture(3, "P", "rId2")) + TwoCellAnchor(6, 6, Picture(4, "P", "rId2")));

        using var saved = LoadAndSave(ms, ws =>
        {
            var pictures = ws.Pictures.ToList();
            pictures[0].Delete();
            ws.Pictures.Delete(pictures[1]);
            Assert.Throws<ArgumentOutOfRangeException>(() => pictures[0].Delete());
        });

        CollectionAssert.AreEqual(new[] { ("P", "G7") }, GetPictures(saved));
        using var wb = new XLWorkbook(ms);
        wb.Worksheets.Single().Pictures.Delete("p");
        Assert.IsEmpty(wb.Worksheets.Single().Pictures);
    }

    [Test]
    [Issue("180")]
    public void Add_with_a_name_that_is_not_available_does_not_add_the_picture()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        using var image = GetImage();
        ws.AddPicture(image, "P");

        Assert.Throws<ArgumentException>(() => ws.AddPicture(image, "p"));
        Assert.Throws<ArgumentException>(() => ws.AddPicture(image, XLPictureFormat.Png, "P"));
        Assert.Throws<ArgumentException>(() => ws.AddPicture(image, string.Empty));

        Assert.AreEqual("P", ws.Pictures.Single().Name);
    }

    [Test]
    [Issue("180")]
    public void Add_of_file_with_a_name_that_is_not_available_does_not_add_the_picture()
    {
        using var file = new TemporaryFile();
        using (var image = GetImage())
        using (var stream = File.Create(file.Path))
            image.CopyTo(stream);

        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.AddPicture(file.Path, "P");

        Assert.Throws<ArgumentException>(() => ws.AddPicture(file.Path, "P"));

        Assert.AreEqual("P", ws.Pictures.Single().Name);
    }

    [Test]
    [Issue("180")]
    public void Copy_of_sheet_copies_picture_without_a_position()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Original");
        using var image = GetImage();
        ws.AddPicture(image, "New");
        ws.AddPicture(image, "Move").WithPlacement(XLPicturePlacement.Move).WithSize(10, 20);
        ws.AddPicture(image, "Free").WithPlacement(XLPicturePlacement.FreeFloating);
        ws.AddPicture(image, "Cells").MoveTo(ws.Cell("B2"), 1, 2, ws.Cell("C3"), 3, 4);

        var pictures = ws.CopyTo("Copy").Pictures.ToDictionary(p => p.Name);

        Assert.IsNull(pictures["New"].TopLeftCell);
        Assert.AreEqual(XLPicturePlacement.MoveAndSize, pictures["New"].Placement);
        Assert.IsNull(pictures["Move"].TopLeftCell);
        Assert.AreEqual((XLPicturePlacement.Move, 10, 20), (pictures["Move"].Placement, pictures["Move"].Width, pictures["Move"].Height));
        Assert.AreEqual((0, 0), (pictures["Free"].Left, pictures["Free"].Top));
        Assert.AreEqual(("Copy", "B2", "C3"), (pictures["Cells"].TopLeftCell!.Worksheet.Name, pictures["Cells"].TopLeftCell!.Address.ToString(), pictures["Cells"].BottomRightCell!.Address.ToString()));
        Assert.AreEqual(new System.Drawing.Point(3, 4), pictures["Cells"].GetOffset(XLMarkerPosition.BottomRight));

        using var ms = new MemoryStream();
        Assert.DoesNotThrow(() => wb.SaveAs(ms, true));
    }

    private static string TwoCellAnchor(int column, int row, string content, string attributes = "")
    {
        return $"<xdr:twoCellAnchor{attributes}><xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
               $"<xdr:to><xdr:col>{column + 2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row + 5}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{content}<xdr:clientData/></xdr:twoCellAnchor>";
    }

    private static string Picture(long id, string name, string imageId, string descr = null, bool crop = false, int rotation = 0)
    {
        var description = descr is null ? "" : $" descr=\"{descr}\"";
        var link = descr is null ? "" : "<a:hlinkClick r:id=\"rIdLink\"/>";
        var sourceRectangle = crop ? "<a:srcRect l=\"10000\" r=\"20000\"/>" : "";
        return $"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"{description}>{link}</xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr>" +
               $"<xdr:blipFill><a:blip r:embed=\"{imageId}\"/>{sourceRectangle}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>" +
               $"<xdr:spPr>{Transform(rotation)}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>";
    }

    private static string Transform(int rotation)
    {
        var attribute = rotation == 0 ? "" : $" rot=\"{rotation}\"";
        return $"<a:xfrm{attribute}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"952503\" cy=\"952504\"/></a:xfrm>";
    }

    private static string Group(string shapes)
    {
        return "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"3\" name=\"Group\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>" + shapes + "</xdr:grpSp>";
    }

    private static Stream GetImage()
    {
        return TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\SampleImagePng.png"));
    }

    private static MemoryStream CreateWorkbook(string anchors)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").Value = 1;
            wb.SaveAs(ms);
        }

        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
            var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>("rIdDrawing");
            foreach (var imageId in new[] { "rId1", "rId2" })
            {
                using var image = GetImage();
                drawingsPart.AddImagePart(ImagePartType.Png, imageId).FeedData(image);
            }

            drawingsPart.AddHyperlinkRelationship(new Uri(Hyperlink), true, "rIdLink");
            var xml = "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                      $"xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">{anchors}</xdr:wsDr>";
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml)))
                drawingsPart.FeedData(stream);

            worksheetPart.Worksheet!.AddChild(new Spreadsheet.Drawing { Id = "rIdDrawing" });
        }

        return ms;
    }

    private static MemoryStream LoadAndSave(MemoryStream input, Action<IXLWorksheet> edit = null)
    {
        using var wb = new XLWorkbook(input);
        edit?.Invoke(wb.Worksheets.Single());
        var output = new MemoryStream();
        wb.SaveAs(output);
        return output;
    }

    private static (string Name, string TopLeftCell)[] GetPictures(MemoryStream workbook)
    {
        using var wb = new XLWorkbook(workbook);
        return wb.Worksheets.Single().Pictures.Select(p => (p.Name, p.TopLeftCell!.Address.ToString())).ToArray();
    }

    /// <summary>
    /// Get the XML of the anchors. The save can change the shape ids, so set the same ids in each file.
    /// </summary>
    private static string[] GetAnchorsXml(MemoryStream workbook)
    {
        string[] anchors = null;
        AssertDrawing(workbook, (_, drawing) =>
        {
            var id = 1U;
            foreach (var properties in drawing.Descendants<Xdr.NonVisualDrawingProperties>())
                properties.Id = id++;

            anchors = drawing.ChildElements.Select(anchor => anchor.OuterXml).ToArray();
        });
        return anchors;
    }

    private static void AssertDrawing(MemoryStream workbook, Action<DrawingsPart, Xdr.WorksheetDrawing> assert)
    {
        using var document = SpreadsheetDocument.Open(workbook, false);
        var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
        assert(drawingsPart, drawingsPart.WorksheetDrawing!);
    }
}
