using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using ClosedXML.Excel.Exceptions;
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

    [TestCase("")]
    [TestCase("01020304")]
    [TestCase("89504E470D0A1A0A0000000D49484452")]
    [TestCase("3C7376672F3E")]
    [TestCase("474946383961")]
    [Issue("400")]
    public void Unreadable_picture_stays_in_the_file(string image)
    {
        var data = Convert.FromHexString(image);
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "Unreadable", "rId9")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1")));
        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            drawingsPart.AddImagePart(ImagePartType.Png, "rId9").FeedData(new MemoryStream(data));
        }

        using var saved = LoadAndSave(ms, ws =>
        {
            Assert.AreEqual(1, ws.Cell("A1").Value);
            ws.Picture("P2").MoveTo(ws.Cell("C3"), ws.Cell("D4"));
        });

        CollectionAssert.AreEqual(new[] { ("P2", "C3") }, GetPictures(saved));
        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            CollectionAssert.AreEqual(new[] { "Unreadable", "P2" }, drawing.Descendants<Xdr.NonVisualDrawingProperties>().Select(p => p.Name!.Value));
            using var savedImage = new MemoryStream();
            using var partStream = drawingsPart.GetPartById("rId9").GetStream();
            partStream.CopyTo(savedImage);
            CollectionAssert.AreEqual(data, savedImage.ToArray());
        });
    }

    [Test]
    [Issue("400")]
    public void Picture_without_an_image_part_stays_in_the_file()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "Lost", "rId9")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1")));

        using var saved = LoadAndSave(ms, ws =>
        {
            using var image = GetImage();
            for (var i = 0; i < 12; i++)
                ws.AddPicture(image, $"New{i}").MoveTo(ws.Cell(i + 1, 5));
        });

        CollectionAssert.AreEqual(Enumerable.Range(0, 12).Select(i => $"New{i}").Prepend("P2"), GetPictures(saved).Select(x => x.Item1));
        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            // A new picture does not get the id of the lost image.
            Assert.AreEqual(1, drawing.Descendants<A.Blip>().Count(blip => blip.Embed!.Value == "rId9"));
            Assert.False(drawingsPart.TryGetPartById("rId9", out _));
        });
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

    private static readonly TestCaseData[] CellSizeCases =
    [
        CellSizeCase("width of a column of the picture", "oneCell", true, ws => ws.Column(3).Width = 60),
        CellSizeCase("height of a row of the picture", "oneCell", true, ws => ws.Row(3).Height = 60),
        CellSizeCase("hidden column", "oneCell", true, ws => ws.Column(2).Hide()),
        CellSizeCase("hidden row", "oneCell", true, ws => ws.Row(3).Hide()),
        CellSizeCase("default height of the rows", "oneCell", true, ws => ws.RowHeight = 40),
        CellSizeCase("insert of a column in the picture", "oneCell", true, ws => ws.Column(3).InsertColumnsBefore(1)),
        CellSizeCase("width of a column before the picture", "oneCell", false, ws => ws.Column(1).Width = 60),
        CellSizeCase("width of a column after the picture", "oneCell", false, ws => ws.Column(5).Width = 60),
        CellSizeCase("height of a row after the picture", "oneCell", false, ws => ws.Row(8).Height = 60),
        CellSizeCase("same width again", "oneCell", false, ws => ws.Column(3).Width = 20),
        CellSizeCase("width of a column before the picture", "absolute", true, ws => ws.Column(1).Width = 60),
        CellSizeCase("height of a row before the picture", "absolute", true, ws => ws.Row(1).Height = 60),
        CellSizeCase("width of a column after the picture", "absolute", false, ws => ws.Column(5).Width = 60),
        CellSizeCase("width of a column of the picture", "twoCell", false, ws => ws.Column(3).Width = 60)
    ];

    private static TestCaseData CellSizeCase(string name, string editAs, bool isNewAnchor, Action<IXLWorksheet> change)
    {
        return new TestCaseData(editAs, isNewAnchor, change).SetArgDisplayNames(editAs, name);
    }

    [TestCaseSource(nameof(CellSizeCases))]
    [Issue("180")]
    public void Picture_that_does_not_size_with_cells_keeps_its_size_after_a_change_of_cell_sizes(string editAs, bool isNewAnchor, Action<IXLWorksheet> change)
    {
        // The picture is in B2:D7.
        var picture = Picture(1, "P1", "rId1", descr: "ALT", crop: true).Replace("<a:off x=\"0\" y=\"0\"/>", "<a:off x=\"609600\" y=\"190500\"/>");
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, picture, $" editAs=\"{editAs}\""), ws => ws.Column(3).Width = 20);

        using var saved = LoadAndSave(ms, change);
        using var savedAgain = LoadAndSave(saved, ws => ws.Column(4).Width = 33);

        AssertDrawing(saved, (_, drawing) =>
        {
            var anchor = drawing.ChildElements.Single();
            Assert.AreEqual(isNewAnchor, anchor is not Xdr.TwoCellAnchor);
            var savedPicture = anchor.GetFirstChild<Xdr.Picture>()!;
            Assert.AreEqual("ALT", savedPicture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description!.Value);
            Assert.NotNull(savedPicture.BlipFill!.SourceRectangle);
            if (!isNewAnchor)
                return;

            var extent = anchor.GetFirstChild<Xdr.Extent>()!;
            Assert.AreEqual((952503, 952504), (extent.Cx!.Value, extent.Cy!.Value));
            if (editAs == "absolute")
            {
                var position = ((Xdr.AbsoluteAnchor)anchor).Position!;
                Assert.AreEqual((609600, 190500), (position.X!.Value, position.Y!.Value));
            }
            else
            {
                var from = ((Xdr.OneCellAnchor)anchor).FromMarker!;
                Assert.AreEqual(("1", "1"), (from.ColumnId!.Text, from.RowId!.Text));
            }
        });

        // The new anchor has a size, so it stays after a later change of the cells.
        if (isNewAnchor)
            CollectionAssert.AreEqual(GetAnchorsXml(saved), GetAnchorsXml(savedAgain));
    }

    [Test]
    [Issue("180")]
    public void Save_after_a_change_of_cell_sizes_is_the_same_in_a_second_save_of_the_workbook()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, Picture(1, "P1", "rId1"), " editAs=\"oneCell\""));
        using var wb = new XLWorkbook(ms);
        using var first = new MemoryStream();
        using var second = new MemoryStream();

        wb.SaveAs(first);
        wb.Worksheets.Single().Column(3).Width = 60;
        wb.SaveAs(second);

        AssertDrawing(first, (_, drawing) => Assert.IsInstanceOf<Xdr.TwoCellAnchor>(drawing.ChildElements.Single()));
        AssertDrawing(second, (_, drawing) => Assert.IsInstanceOf<Xdr.OneCellAnchor>(drawing.ChildElements.Single()));
    }

    [Test]
    [Issue("180")]
    public void Save_after_a_failed_save_writes_the_pictures_to_their_anchors()
    {
        // The validation throws because of the group shape. The save creates all parts before the validation.
        var group = Group(Picture(5, "InGroup", "rId2")).Replace("<xdr:grpSpPr/>", "<xdr:grpSpPr bwMode=\"invalid\"/>");
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1")) + TwoCellAnchor(7, 3, Picture(4, "P3", "rId2")) + TwoCellAnchor(9, 9, group));
        using var wb = new XLWorkbook(ms);
        var ws = wb.Worksheets.Single();
        ws.Pictures.Delete("P1");
        using var image = GetImage();
        ws.AddPicture(image, "New").MoveTo(ws.Cell("H8"));

        Assert.Throws<ApplicationException>(() => wb.SaveAs(new MemoryStream(), validate: true));

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        CollectionAssert.AreEqual(new[] { ("P2", "F11"), ("P3", "H4"), ("New", "H8") }, GetPictures(saved));
        AssertDrawing(saved, (drawingsPart, _) => Assert.AreEqual(3, drawingsPart.ImageParts.Count()));
    }

    /// <summary>
    /// A failed save in place does not change the source of the workbook. The next save must write all changes.
    /// </summary>
    [Test]
    [Issue("180")]
    public void Save_after_a_failed_save_in_place_writes_each_picture_one_time(
        [Values("file", "stream")] string source,
        [Values("validation", "later sheet", "loaded picture", "new picture")] string failure,
        [Values("add", "delete", "delete of shared image")] string change)
    {
        var p2 = Picture(4, "P2", change == "delete of shared image" ? "rId1" : "rId2", descr: "ALT", crop: true);
        var group = Group(Picture(5, "InGroup", "rId1")).Replace("<xdr:grpSpPr/>", "<xdr:grpSpPr bwMode=\"invalid\"/>");
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(5, 10, p2) + (failure == "validation" ? TwoCellAnchor(9, 9, group) : "") + TwoCellAnchor(7, 3, Picture(6, "Last", "rId2")));
        using var file = new TemporaryFile();
        if (source == "file")
            File.WriteAllBytes(file.Path, ms.ToArray());

        using var image = GetImage();
        using (var wb = source == "file" ? new XLWorkbook(file.Path) : new XLWorkbook(ms))
        {
            var ws = wb.Worksheets.Single();
            if (change == "add")
                ws.AddPicture(image, "New").MoveTo(ws.Cell("H8"));
            else
                ws.Pictures.Delete("P1");

            switch (failure)
            {
                case "validation":
                    Assert.Throws<ApplicationException>(() => wb.Save(validate: true));
                    break;

                case "later sheet":
                    var failingSheet = wb.AddWorksheet();
                    failingSheet.Cell("A1").InsertData(new[] { "a", "1" });
                    var table = failingSheet.Range("A1:A2").CreateTable();
                    failingSheet.Row(2).Delete();
                    Assert.IsNull(table.DataRange);
                    Assert.Throws<EmptyTableException>(() => wb.Save(validate: false));
                    failingSheet.Delete();
                    break;

                case "new picture":
                    ws.AddPicture(image, "Broken").ImageStream.Dispose();
                    Assert.Throws<ObjectDisposedException>(() => wb.Save(validate: false));
                    ws.Pictures.Delete("Broken");
                    break;

                case "loaded picture":
                    ws.Picture("Last").ImageStream.Dispose();
                    Assert.Throws<ObjectDisposedException>(() => wb.Save(validate: false));
                    ws.Pictures.Delete("Last");
                    break;
            }

            wb.Save(validate: false);
            wb.Save(validate: false);
        }

        using var saved = source == "file" ? new MemoryStream(File.ReadAllBytes(file.Path)) : ms;
        var expected = new List<(string, string)> { ("P2", "F11") };
        if (change == "add")
            expected.AddRange([("P1", "A1"), ("New", "H8")]);

        if (failure != "loaded picture")
            expected.Add(("Last", "H4"));

        CollectionAssert.AreEquivalent(expected, GetPictures(saved));
        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            // Each image part has a picture. A failed save does not leave a part.
            var usedImages = drawing.Descendants<Xdr.Picture>().Select(p => p.BlipFill!.Blip!.Embed!.Value).Distinct();
            CollectionAssert.AreEquivalent(usedImages, drawingsPart.ImageParts.Select(drawingsPart.GetIdOfPart));

            var picture = drawing.Descendants<Xdr.Picture>().Single(p => p.NonVisualPictureProperties!.NonVisualDrawingProperties!.Name == "P2");
            Assert.AreEqual("ALT", picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description!.Value);
            Assert.NotNull(picture.NonVisualPictureProperties.NonVisualDrawingProperties.HyperlinkOnClick);
            Assert.NotNull(picture.BlipFill!.SourceRectangle);
        });
    }

    [Test]
    [Issue("180")]
    public void Failed_save_to_a_different_file_does_not_change_the_next_save()
    {
        var group = Group(Picture(5, "InGroup", "rId2")).Replace("<xdr:grpSpPr/>", "<xdr:grpSpPr bwMode=\"invalid\"/>");
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")) + TwoCellAnchor(5, 10, Picture(3, "P2", "rId1")) + TwoCellAnchor(9, 9, group));
        using var file = new TemporaryFile();
        using var otherFile = new TemporaryFile();
        File.WriteAllBytes(file.Path, ms.ToArray());
        using (var wb = new XLWorkbook(file.Path))
        {
            var ws = wb.Worksheets.Single();
            ws.Pictures.Delete("P1");
            using var image = GetImage();
            ws.AddPicture(image, "New").MoveTo(ws.Cell("H8"));

            Assert.Throws<ApplicationException>(() => wb.SaveAs(otherFile.Path, validate: true));
            wb.Save(validate: false);
        }

        using var saved = new MemoryStream(File.ReadAllBytes(file.Path));
        CollectionAssert.AreEqual(new[] { ("P2", "F11"), ("New", "H8") }, GetPictures(saved));
    }

    [Test]
    [Issue("180")]
    public void New_picture_does_not_get_the_id_of_another_relationship_of_the_drawing()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")));
        var linkIds = Enumerable.Range(3, 10).Select(i => $"rId{i}").ToList();
        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            foreach (var linkId in linkIds.SkipLast(1))
                drawingsPart.AddHyperlinkRelationship(new Uri(Hyperlink), true, linkId);

            drawingsPart.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", new Uri(Hyperlink), linkIds.Last());
        }

        using var saved = LoadAndSave(ms, ws =>
        {
            using var image = GetImage();
            for (var i = 0; i < 12; i++)
                ws.AddPicture(image, $"New{i}").MoveTo(ws.Cell(i + 1, 5));
        });

        AssertDrawing(saved, (drawingsPart, drawing) =>
        {
            var newIds = drawing.Descendants<A.Blip>().Skip(1).Select(blip => blip.Embed!.Value!).ToList();
            Assert.AreEqual(12, newIds.Distinct().Count());
            CollectionAssert.IsEmpty(newIds.Intersect(linkIds));
            CollectionAssert.IsSubsetOf(linkIds.SkipLast(1), drawingsPart.HyperlinkRelationships.Select(r => r.Id));
            Assert.AreEqual(linkIds.Last(), drawingsPart.ExternalRelationships.Single().Id);
        });
    }

    [Test]
    [Issue("207")]
    public void Save_keeps_the_shapes_of_a_connector()
    {
        const string connector =
            "<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr><xdr:cNvPr id=\"9\" name=\"Connector\"/><xdr:cNvCxnSpPr><a:stCxn id=\"5\" idx=\"3\"/><a:endCxn id=\"7\" idx=\"1\"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>" +
            "<xdr:spPr><a:prstGeom prst=\"line\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>";
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(4, "P1", "rId1")) + TwoCellAnchor(3, 3, Shape(7, "End")) + TwoCellAnchor(6, 6, Shape(5, "Start")) + TwoCellAnchor(9, 9, connector));

        using var saved = LoadAndSave(ms, ws =>
        {
            using var image = GetImage();
            ws.AddPicture(image, "New");
            ws.Picture("P1").Duplicate();
        });

        AssertDrawing(saved, (_, drawing) =>
        {
            CollectionAssert.AreEqual(
                new[] { ("P1", 4U), ("End", 7U), ("Start", 5U), ("Connector", 9U), ("New", 10U), ("Picture 3", 11U) },
                GetShapeIds(drawing));
            Assert.AreEqual((5U, 7U), (drawing.Descendants<A.StartConnection>().Single().Id!.Value, drawing.Descendants<A.EndConnection>().Single().Id!.Value));
        });
    }

    [Test]
    [Issue("207")]
    public void Save_gives_a_new_id_only_to_a_shape_with_the_id_of_a_different_shape()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(4294967295, "P1", "rId1")) +
            TwoCellAnchor(3, 3, Picture(1, "P2", "rId1")) +
            TwoCellAnchor(6, 6, Shape(1, "Same")) +
            TwoCellAnchor(9, 9, AlternateContent(Shape(3, "Alternate"))));

        using var saved = LoadAndSave(ms);

        AssertDrawing(saved, (_, drawing) => CollectionAssert.AreEqual(
            new[] { ("P1", 4294967295U), ("P2", 1U), ("Same", 2U), ("Alternate", 3U), ("Alternate", 3U) },
            GetShapeIds(drawing)));
    }

    [Test]
    [Issue("207")]
    public void Save_gives_the_same_new_id_to_the_two_forms_of_a_shape()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(3, "P1", "rId1")) +
            TwoCellAnchor(3, 3, AlternateContent(Shape(3, "A"))) +
            TwoCellAnchor(6, 6, AlternateContent(Group(Shape(8, "B") + Shape(8, "C")))));

        using var saved = LoadAndSave(ms);

        AssertDrawing(saved, (_, drawing) => CollectionAssert.AreEqual(
            new[] { ("P1", 3U), ("A", 9U), ("A", 9U), ("Group", 10U), ("B", 8U), ("C", 11U), ("Group", 10U), ("B", 8U), ("C", 11U) },
            GetShapeIds(drawing)));
    }

    [Test]
    [Issue("207")]
    public void Save_gives_a_new_id_to_a_shape_with_an_id_that_is_not_valid()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(3, "P1", "rId1")) +
            TwoCellAnchor(3, 3, Shape(-1, "A")) +
            TwoCellAnchor(6, 6, AlternateContent(Group(Shape(-1, "B") + Shape(4294967296, "C")))));

        using var saved = LoadAndSave(ms);

        AssertDrawing(saved, (_, drawing) => CollectionAssert.AreEqual(
            new[] { ("P1", 3U), ("A", 4U), ("Group", 5U), ("B", 6U), ("C", 7U), ("Group", 5U), ("B", 6U), ("C", 7U) },
            GetShapeIds(drawing)));
    }

    [Test]
    [Issue("207")]
    public void Save_gives_one_id_to_all_forms_of_a_shape()
    {
        const string choice = "<mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">";
        var withoutId = Shape(0, "B").Replace("id=\"0\" ", "");
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(3, "P1", "rId1")) +
            TwoCellAnchor(3, 3, AlternateContent(Shape(5, "A")).Replace("<mc:Fallback>", choice + Shape(5, "A") + "</mc:Choice><mc:Fallback>")) +
            TwoCellAnchor(6, 6, AlternateContent(withoutId)) +
            TwoCellAnchor(9, 9, AlternateContent(Shape(8, "C")).Replace("<mc:Fallback>" + Shape(8, "C"), "<mc:Fallback>" + Shape(-1, "C"))));

        using var saved = LoadAndSave(ms);

        AssertDrawing(saved, (_, drawing) => CollectionAssert.AreEqual(
            new[] { ("P1", 3U), ("A", 5U), ("A", 5U), ("A", 5U), ("B", 9U), ("B", 9U), ("C", 8U), ("C", 10U) },
            GetShapeIds(drawing)));
    }

    [Test]
    [Issue("207")]
    public void Template_can_have_two_relationships_to_one_image()
    {
        using var ms = CreateWorkbookWithAllProperties();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var stream = zip.Entries.Single(entry => entry.FullName.Contains("drawings/_rels/")).Open();
            var xml = XDocument.Load(stream);
            var targets = xml.Root!.Elements().ToDictionary(e => e.Attribute("Id")!.Value, e => e.Attribute("Target")!);
            targets["rIdSvg"].Value = targets["rId1"].Value;
            stream.SetLength(0);
            xml.Save(stream);
        }

        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, ms.ToArray());
        using var wb = XLWorkbook.OpenFromTemplate(file.Path);

        Assert.AreEqual(1, wb.Worksheets.Single().Pictures.Count);
    }

    [Test]
    [Issue("207")]
    public void Delete_of_a_saved_copy_removes_its_relationships()
    {
        using var ms = CreateWorkbookWithAllProperties();
        using (var wb = new XLWorkbook(ms))
        {
            var ws = wb.Worksheets.Single();
            var relationships = CountRelationships();
            var copy = ws.Picture("P1").Duplicate();
            wb.Save();
            Assert.Greater(CountRelationships(), relationships);

            copy.Delete();
            wb.Save();
            Assert.AreEqual(relationships, CountRelationships());

            // The second image has no picture.
            ws.Picture("P1").Delete();
            wb.Save();
            Assert.AreEqual(1, CountRelationships());
        }

        int CountRelationships()
        {
            using var document = SpreadsheetDocument.Open(new MemoryStream(ms.ToArray()), false);
            var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
            return drawingsPart.Parts.Count() + drawingsPart.HyperlinkRelationships.Count() + drawingsPart.ExternalRelationships.Count();
        }
    }

    [TestCase(false, "[0]!Macro1")]
    [TestCase(true, null)]
    [Issue("207")]
    public void Copy_of_picture_has_the_macro_only_in_the_same_workbook(bool isOtherWorkbook, string expectedMacro)
    {
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, Picture(2, "P1", "rId1").Replace("<xdr:pic>", "<xdr:pic macro=\"[0]!Macro1\">")));
        using var wb = new XLWorkbook(ms);
        using var other = new XLWorkbook();
        var target = isOtherWorkbook ? other : wb;
        var copy = wb.Worksheets.Single().CopyTo(target, "Copy");
        wb.Worksheets.First().Delete();
        if (isOtherWorkbook)
            Assert.AreEqual(0, wb.Worksheets.Count);

        using var saved = new MemoryStream();
        ((XLWorksheet)copy).Workbook.SaveAs(saved);

        AssertDrawing(saved, (_, drawing) => Assert.AreEqual(expectedMacro, drawing.Descendants<Xdr.Picture>().Single().Macro?.Value));
    }

    [Test]
    [Issue("207")]
    public void Picture_of_a_template_has_no_macro()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, Picture(2, "P1", "rId1", descr: "ALT").Replace("<xdr:pic>", "<xdr:pic macro=\"[0]!Macro1\">")));
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, ms.ToArray());
        using var wb = XLWorkbook.OpenFromTemplate(file.Path);
        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        AssertDrawing(saved, (_, drawing) =>
        {
            var picture = drawing.Descendants<Xdr.Picture>().Single();
            Assert.IsNull(picture.Macro);
            Assert.AreEqual("ALT", picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Description!.Value);
        });
    }

    [Test]
    [Issue("207")]
    public void Load_reads_a_shared_image_one_time()
    {
        const int size = 1_000_000;
        const int pictures = 20;
        using var ms = CreateWorkbook(string.Concat(Enumerable.Range(0, pictures).Select(i => TwoCellAnchor(i, i, PictureWithPhoto(i + 2, $"P{i}")))));
        AddPhoto(ms, new byte[size]);

        var allocated = GC.GetAllocatedBytesForCurrentThread();
        using var wb = new XLWorkbook(ms);
        allocated = GC.GetAllocatedBytesForCurrentThread() - allocated;

        Assert.AreEqual(pictures, wb.Worksheets.Single().Pictures.Count);
        Assert.Less(allocated, size * pictures / 2);
    }

    [Test]
    [Issue("207")]
    public void Copies_of_a_picture_can_be_saved_at_the_same_time()
    {
        const int saves = 3000;
        var photo = new byte[] { 1, 2, 3 };
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, PictureWithPhoto(2, "P1")));
        AddPhoto(ms, photo);
        using var wb = new XLWorkbook(ms);

        // Each copy has this template, also in a different workbook.
        var template = ((XLPicture)wb.Worksheets.Single().Picture("P1")).Template!;
        var correctSaves = 0;
        var threads = Enumerable.Range(0, 4).Select(_ => new Thread(SaveCopies)).ToArray();
        Array.ForEach(threads, thread => thread.Start());
        Array.ForEach(threads, thread => thread.Join());

        Assert.AreEqual(saves * threads.Length, correctSaves);

        void SaveCopies()
        {
            using var document = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
            var drawingsPart = document.AddWorkbookPart().AddNewPart<WorksheetPart>().AddNewPart<DrawingsPart>();
            for (var i = 0; i < saves; ++i)
            {
                template.CreatePicture(drawingsPart, "rId1", () => "rId2");
                if (ReadPart(drawingsPart.GetPartById("rId2")).AsSpan().SequenceEqual(photo))
                    Interlocked.Increment(ref correctSaves);

                drawingsPart.DeletePart("rId2");
            }
        }
    }

    private static string PictureWithPhoto(long id, string name)
    {
        return Picture(id, name, "rId1").Replace("<a:blip r:embed=\"rId1\"/>",
            "<a:blip r:embed=\"rId1\"><a:extLst><a:ext uri=\"{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}\"><a14:imgProps xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><a14:imgLayer r:embed=\"rIdPhoto\"/></a14:imgProps></a:ext></a:extLst></a:blip>");
    }

    private static void AddPhoto(MemoryStream workbook, byte[] photo)
    {
        using var document = SpreadsheetDocument.Open(workbook, true);
        var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
        drawingsPart.AddExtendedPart(PhotoRelationship, "image/vnd.ms-photo", ".wdp", "rIdPhoto").FeedData(new MemoryStream(photo));
    }

    /// <summary>
    /// Create a shape that has two forms. The two forms have one id.
    /// </summary>
    private static string AlternateContent(string shape)
    {
        return "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
               $"<mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">{shape}</mc:Choice><mc:Fallback>{shape}</mc:Fallback></mc:AlternateContent>";
    }

    [Test]
    [Issue("207")]
    public void Copy_of_picture_has_the_properties_of_the_picture(
        [Values("Duplicate", "CopyTo", "Sheet copy", "Other workbook", "Template")] string copy)
    {
        using var ms = CreateWorkbookWithAllProperties();
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, ms.ToArray());
        using var wb = copy == "Template" ? XLWorkbook.OpenFromTemplate(file.Path) : new XLWorkbook(ms);
        using var other = new XLWorkbook();
        var ws = wb.Worksheets.Single();
        var picture = ws.Picture("P1");
        IXLWorksheet target;
        switch (copy)
        {
            case "Duplicate":
                target = ws;
                Assert.AreEqual("Picture 2", picture.Duplicate().Name);
                break;
            case "CopyTo":
                target = wb.AddWorksheet("Target");
                picture.CopyTo(target);
                break;
            case "Sheet copy":
                target = ws.CopyTo("Target");
                break;
            case "Other workbook":
                target = ws.CopyTo(other, "Target");
                break;
            default:
                target = ws;
                break;
        }

        // The second save starts from the file of the first save.
        for (var i = 0; i < 2; ++i)
        {
            using var saved = new MemoryStream();
            ((XLWorksheet)target).Workbook.SaveAs(saved, validate: true);
            using var document = SpreadsheetDocument.Open(saved, false);
            var sheet = document.WorkbookPart!.Workbook!.Descendants<Spreadsheet.Sheet>().Single(s => s.Name == target.Name);
            var drawingsPart = ((WorksheetPart)document.WorkbookPart.GetPartById(sheet.Id!)).DrawingsPart!;
            AssertAllProperties(drawingsPart, drawingsPart.WorksheetDrawing!.ChildElements.Last());
        }
    }

    [Test]
    [Issue("207")]
    public void Copy_of_picture_can_have_a_different_size()
    {
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, Picture(2, "P1", "rId1", descr: "ALT", crop: true, rotation: 5400000)));

        using var saved = LoadAndSave(ms, ws =>
        {
            ws.Picture("P1").Duplicate().MoveTo(ws.Cell("C3")).WithSize(48, 96);
            ws.Picture("P1").Duplicate().MoveTo(ws.Cell("D4"));
        });

        AssertDrawing(saved, (_, drawing) =>
        {
            var resized = (Xdr.OneCellAnchor)drawing.ChildElements[1];
            var resizedPicture = resized.GetFirstChild<Xdr.Picture>()!;
            Assert.AreEqual((457200, 914400), (resized.Extent!.Cx!.Value, resized.Extent.Cy!.Value));
            Assert.AreEqual((457200, 914400), (resizedPicture.ShapeProperties!.Transform2D!.Extents!.Cx!.Value, resizedPicture.ShapeProperties.Transform2D.Extents.Cy!.Value));
            Assert.AreEqual(5400000, resizedPicture.ShapeProperties.Transform2D.Rotation!.Value);
            Assert.NotNull(resizedPicture.BlipFill!.SourceRectangle);

            // A copy without a new size has the exact size, also if this size is not a whole number of pixels.
            var moved = (Xdr.OneCellAnchor)drawing.ChildElements[2];
            Assert.AreEqual((952503, 952504), (moved.Extent!.Cx!.Value, moved.Extent.Cy!.Value));
        });
    }

    [Test]
    [Issue("207")]
    public void Copy_of_sheet_copies_pictures_with_the_same_name()
    {
        using var ms = CreateWorkbook(
            TwoCellAnchor(0, 0, Picture(2, "P", "rId1")) + TwoCellAnchor(5, 10, Picture(3, "p", "rId2")) + TwoCellAnchor(7, 3, Picture(4, "Picture 1", "rId2")));
        using var wb = new XLWorkbook(ms);
        var ws = wb.Worksheets.Single();
        var copy = ws.CopyTo("Copy");
        ws.Delete();

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        CollectionAssert.AreEqual(new[] { ("P", "A1"), ("p", "F11"), ("Picture 1", "H4") }, copy.Pictures.Select(p => (p.Name, p.TopLeftCell!.Address.ToString())));
        CollectionAssert.AreEqual(new[] { ("P", "A1"), ("p", "F11"), ("Picture 1", "H4") }, GetPictures(saved));

        // The other copy methods do not permit a second picture with the name.
        Assert.Throws<ArgumentException>(() => wb.AddWorksheet("Other", 1).AddPicture(GetImage(), "P").CopyTo(copy));
    }

    [Test]
    [Issue("207")]
    public void Save_after_a_failed_save_writes_a_new_sheet(
        [Values("file", "stream", "different stream", "new workbook")] string source,
        [Values("keep", "delete", "delete comment", "add table")] string change)
    {
        using var ms = CreateWorkbook(TwoCellAnchor(0, 0, Picture(2, "P1", "rId1")));
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, ms.ToArray());
        using var image = GetImage();
        using var otherImage = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\ImageHandling.png"));
        var isInPlace = source is "file" or "stream";
        using var result = new MemoryStream();
        using (var wb = source switch { "file" => new XLWorkbook(file.Path), "new workbook" => new XLWorkbook(), _ => new XLWorkbook(ms) })
        {
            var ws = wb.AddWorksheet("New");
            ws.Cell("A1").InsertTable(new[] { new { Name = "a", Number = 1 }, new { Name = "b", Number = 2 } }, "Data");
            ws.Cell("F1").CreateComment().AddText("Comment");
            ws.PivotTables.Add("Pivot", ws.Cell("H1"), ws.Range("A1:B3")).RowLabels.Add("Name");
            ws.AddPicture(image, "First").MoveTo(ws.Cell("C5"));
            ws.AddPicture(otherImage, "Second").MoveTo(ws.Cell("D9"));
            ws.AddPicture(image, "Broken").ImageStream.Dispose();
            wb.AddWorksheet("Later").Cell("A1").Value = 5;

            Assert.Throws<ObjectDisposedException>(() =>
            {
                if (isInPlace)
                    wb.Save(validate: false);
                else
                    wb.SaveAs(new MemoryStream(), validate: false);
            });
            if (source == "file")
                Assert.DoesNotThrow(() => new XLWorkbook(file.Path).Dispose());

            ws.Pictures.Delete("Broken");
            if (change == "delete")
                ws.Delete();
            else if (change == "delete comment")
                ws.Cell("F1").GetComment().Delete();
            else if (change == "add table")
                ws.Cell("A20").InsertTable(new[] { new { Text = "a" } }, "Data2");

            // The second save starts from the file of the first save.
            for (var i = 0; i < 2; ++i)
            {
                if (isInPlace)
                    wb.Save(validate: true);
                else
                    wb.SaveAs(result, validate: true);
            }
        }

        using var savedStream = source switch { "file" => new MemoryStream(File.ReadAllBytes(file.Path)), "stream" => ms, _ => result };
        using var saved = new XLWorkbook(savedStream);
        Assert.AreEqual(5, saved.Worksheet("Later").Cell("A1").Value);
        Assert.AreEqual(change != "delete", saved.TryGetWorksheet("New", out IXLWorksheet sheet));
        if (change == "delete")
            return;

        Assert.AreEqual(change == "add table" ? 2 : 1, sheet.Tables.Count());
        Assert.AreEqual(change == "delete comment" ? "" : "Comment", sheet.Cell("F1").HasComment ? sheet.Cell("F1").GetComment().Text : "");
        Assert.AreEqual(1, sheet.PivotTables.Count());
        CollectionAssert.AreEqual(new[] { ("First", "C5"), ("Second", "D9") }, sheet.Pictures.Select(p => (p.Name, p.TopLeftCell!.Address.ToString())));
        CollectionAssert.AreEqual(ReadAll(image), sheet.Picture("First").ImageStream.ToArray());
        CollectionAssert.AreEqual(ReadAll(otherImage), sheet.Picture("Second").ImageStream.ToArray());

        // Excel cannot open a sheet with a reference to a VML part that does not exist.
        using var document = SpreadsheetDocument.Open(savedStream, false);
        var workbookPart = document.WorkbookPart!;
        var sheetId = workbookPart.Workbook!.Descendants<Spreadsheet.Sheet>().Single(s => s.Name == "New").Id!.Value!;
        var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheetId);
        CollectionAssert.AreEqual(
            worksheetPart.VmlDrawingParts.Select(part => worksheetPart.GetIdOfPart(part)),
            worksheetPart.Worksheet!.Elements<Spreadsheet.LegacyDrawing>().Select(drawing => drawing.Id!.Value));
        Assert.AreEqual(change == "delete comment" ? 0 : 1, worksheetPart.VmlDrawingParts.Count());
    }

    [Test]
    [Issue("207")]
    public void Save_after_a_failed_save_gives_a_new_pivot_table_its_own_part([Values] bool isLoaded, [Range(0, 4)] int tables)
    {
        using var ms = CreateWorkbook("");
        using var result = new MemoryStream();
        using (var wb = isLoaded ? new XLWorkbook(ms) : new XLWorkbook())
        {
            var ws = wb.AddWorksheet("New");
            ws.Cell("A1").InsertData(new object[] { ("Name", "Number"), ("a", 1), ("b", 2) });
            var range = ws.Range("A1:B3");
            ws.PivotTables.Add("P1", ws.Cell("D1"), range).RowLabels.Add("Name");
            ws.PivotTables.Add("P2", ws.Cell("H1"), range).RowLabels.Add("Name");
            var broken = wb.AddWorksheet("Broken");
            using var image = GetImage();
            broken.AddPicture(image, "Broken").ImageStream.Dispose();
            Assert.Throws<ObjectDisposedException>(() => wb.SaveAs(new MemoryStream()));

            broken.Delete();
            ws.PivotTables.Delete("P1");
            for (var i = 0; i < tables; ++i)
                ws.Cell(20 + 5 * i, 1).InsertTable(new[] { new { Text = "a" } }, $"Data{i}");

            ws.PivotTables.Add("P0", ws.Cell("L1"), range).RowLabels.Add("Name");
            wb.SaveAs(result, validate: true);
        }

        using var saved = new XLWorkbook(result);
        CollectionAssert.AreEquivalent(new[] { ("P0", "L1"), ("P2", "H1") }, saved.Worksheet("New").PivotTables.Select(pt => (pt.Name, pt.TargetCell.Address.ToString())));
    }

    [Test]
    [Issue("207")]
    public void Save_after_a_failed_save_removes_the_shapes_of_deleted_comments()
    {
        using var ms = CreateWorkbook("", ws => ws.Cell("F1").CreateComment().AddText("Comment"));
        using var result = new MemoryStream();
        using (var wb = new XLWorkbook(ms))
        {
            var ws = wb.Worksheets.Single();
            ws.Cell("F1").GetComment().Delete();
            using var image = GetImage();
            ws.AddPicture(image, "Broken").ImageStream.Dispose();
            Assert.Throws<ObjectDisposedException>(() => wb.SaveAs(new MemoryStream()));

            ws.Pictures.Delete("Broken");
            wb.SaveAs(result, validate: true);
        }

        using var document = SpreadsheetDocument.Open(result, false);
        var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
        CollectionAssert.IsEmpty(worksheetPart.VmlDrawingParts);
        CollectionAssert.IsEmpty(worksheetPart.Worksheet!.Elements<Spreadsheet.LegacyDrawing>());
    }

    [Test]
    [Issue("207")]
    public void Save_after_a_failed_save_does_not_write_a_deleted_sheet()
    {
        // The validation fails after the save of all parts.
        var invalidShape = Shape(2, "Shape").Replace("<xdr:sp ", "<xdr:sp unknown=\"1\" ");
        using var ms = CreateWorkbook(TwoCellAnchor(1, 1, invalidShape));
        using (var wb = new XLWorkbook(ms))
        {
            wb.AddWorksheet("Deleted");
            wb.Save();
        }

        using var result = new MemoryStream();
        using (var wb = new XLWorkbook(ms))
        {
            wb.Worksheet("Deleted").Delete();
            Assert.Catch(() => wb.SaveAs(new MemoryStream(), validate: true));
            wb.SaveAs(result, validate: false);
        }

        using var saved = new XLWorkbook(result);
        Assert.AreEqual(1, saved.Worksheets.Count);
    }

    [TestCase("First", false)]
    [TestCase("New", false)]
    [TestCase("New", true)]
    [TestCase("Last", false)]
    [Issue("207")]
    [Issue("349")]
    public void Save_after_a_failed_save_in_place_writes_the_names_of_a_new_sheet(string activeSheet, bool isFirstHidden)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("First");
            wb.AddWorksheet("Last");
            wb.SaveAs(ms);
        }

        using (var wb = new XLWorkbook(ms))
        {
            var ws = wb.AddWorksheet("New", 2);
            foreach (var sheet in wb.Worksheets)
                sheet.DefinedNames.Add($"Name{sheet.Name}", sheet.Range("A1:B2"));

            wb.DefinedNames.Add("Global", ws.Range("A1:B2"));
            ws.PageSetup.PrintAreas.Add("A1:C3");
            ws.PageSetup.SetRowsToRepeatAtTop(1, 2);
            wb.Worksheet(activeSheet).SetTabActive();
            if (isFirstHidden)
                wb.Worksheet("First").Hide();

            using var image = GetImage();
            ws.AddPicture(image, "Broken").ImageStream.Dispose();
            var source = ms.ToArray();
            Assert.Throws<ObjectDisposedException>(() => wb.Save());
            CollectionAssert.AreEqual(source, ms.ToArray());

            ws.Pictures.Delete("Broken");
            wb.Save(validate: true);
        }

        using var saved = new XLWorkbook(ms);
        CollectionAssert.AreEqual(new[] { "First", "New", "Last" }.Select(name => (name, $"Name{name}")), saved.Worksheets.Select(sheet => (sheet.Name, sheet.DefinedNames.Single().Name)));
        Assert.AreEqual(activeSheet, saved.Worksheets.Single(sheet => sheet.TabActive).Name);
        Assert.AreEqual(1, saved.DefinedNames.Count());
    }

    private static byte[] ReadAll(Stream stream)
    {
        var copy = new MemoryStream();
        stream.Position = 0;
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private const string PhotoRelationship = "http://schemas.microsoft.com/office/2007/relationships/hdphoto";
    private const string LinkedImage = "https://example.com/image.png";

    /// <summary>
    /// Create a picture with a link, a linked image, an SVG image, the original image of an effect and a reference to nothing.
    /// </summary>
    private static MemoryStream CreateWorkbookWithAllProperties()
    {
        var picture = Picture(2, "P1", "rId1", descr: "ALT", crop: true, rotation: 5400000)
            .Replace("<a:blip r:embed=\"rId1\"/>",
                "<a:blip r:embed=\"rId1\" r:link=\"rIdImage\"><a:extLst>" +
                "<a:ext uri=\"{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}\"><a14:imgProps xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\"><a14:imgLayer r:embed=\"rIdPhoto\"/></a14:imgProps></a:ext>" +
                "<a:ext uri=\"{96DAC541-7B7A-43D3-8B79-37D633B846F1}\"><asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"rIdSvg\"/></a:ext>" +
                "</a:extLst></a:blip>")
            .Replace("<a:hlinkClick r:id=\"rIdLink\"/>", "<a:hlinkClick r:id=\"rIdLink\"/><a:hlinkHover r:id=\"rIdLost\"/>");
        var ms = CreateWorkbook(TwoCellAnchor(1, 1, picture).Replace("<xdr:clientData/>", "<xdr:clientData fLocksWithSheet=\"0\"/>"));
        using var document = SpreadsheetDocument.Open(ms, true);
        var drawingsPart = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
        drawingsPart.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", new Uri(LinkedImage), "rIdImage");
        drawingsPart.AddImagePart(ImagePartType.Svg, "rIdSvg").FeedData(new MemoryStream(Encoding.UTF8.GetBytes("<svg/>")));
        drawingsPart.AddExtendedPart(PhotoRelationship, "image/vnd.ms-photo", ".wdp", "rIdPhoto").FeedData(new MemoryStream([1, 2, 3]));
        return ms;
    }

    private static void AssertAllProperties(DrawingsPart drawingsPart, OpenXmlElement anchor)
    {
        var picture = anchor.GetFirstChild<Xdr.Picture>()!;
        var properties = picture.NonVisualPictureProperties!.NonVisualDrawingProperties!;
        var blip = picture.BlipFill!.Blip!;
        Assert.AreEqual("ALT", properties.Description!.Value);
        Assert.AreEqual((10000, 20000), (picture.BlipFill.SourceRectangle!.Left!.Value, picture.BlipFill.SourceRectangle.Right!.Value));
        Assert.AreEqual(5400000, picture.ShapeProperties!.Transform2D!.Rotation!.Value);
        Assert.AreEqual(952503, picture.ShapeProperties.Transform2D.Extents!.Cx!.Value);
        Assert.False(anchor.GetFirstChild<Xdr.ClientData>()!.LockWithSheet!.Value);

        Assert.AreEqual(Hyperlink, drawingsPart.HyperlinkRelationships.Single(r => r.Id == properties.HyperlinkOnClick!.Id!.Value).Uri.ToString());
        Assert.AreEqual(LinkedImage, drawingsPart.ExternalRelationships.Single(r => r.Id == blip.Link!.Value).Uri.ToString());
        Assert.AreEqual("image/png", drawingsPart.GetPartById(blip.Embed!.Value!).ContentType);

        var svgPart = drawingsPart.GetPartById(GetEmbeddedId("svgBlip"));
        Assert.AreEqual(("image/svg+xml", "<svg/>"), (svgPart.ContentType, Encoding.UTF8.GetString(ReadPart(svgPart))));
        var photoPart = drawingsPart.GetPartById(GetEmbeddedId("imgLayer"));
        Assert.AreEqual((PhotoRelationship, "image/vnd.ms-photo"), (photoPart.RelationshipType, photoPart.ContentType));
        CollectionAssert.AreEqual(new byte[] { 1, 2, 3 }, ReadPart(photoPart));

        string GetEmbeddedId(string element) => blip.Descendants().Single(e => e.LocalName == element).GetAttributes().Single(a => a.LocalName == "embed").Value;
    }

    private static byte[] ReadPart(OpenXmlPart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static (string Name, uint Id)[] GetShapeIds(Xdr.WorksheetDrawing drawing)
    {
        return drawing.Descendants<Xdr.NonVisualDrawingProperties>().Select(p => (p.Name!.Value, p.Id!.Value)).ToArray();
    }

    private static string Shape(long id, string name)
    {
        return $"<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>";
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

    private static MemoryStream CreateWorkbook(string anchors, Action<IXLWorksheet> prepare = null)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 1;
            prepare?.Invoke(ws);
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
