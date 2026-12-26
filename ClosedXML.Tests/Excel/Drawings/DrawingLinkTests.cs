using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Drawings;

/// <summary>
/// ClosedXML has no model of the shapes and the controls of a loaded file, but the save must update their links to cells. A link has the
/// same rules as the formula of a defined name. A link without a sheet refers to the sheet of the shape or the control.
/// </summary>
[TestFixture]
public class DrawingLinkTests
{
    private static readonly string[] Links = ["Data!$B$2", "Data!$A$2:$A$4", "$C$5"];

    /// <summary>
    /// The change, and the new text of each link in <see cref="Links"/>.
    /// </summary>
    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change, string Cell, string Range, string Local)[]
    {
        ("new cell value", wb => wb.Worksheet("Data").Cell("B2").Value = 7, "Data!$B$2", "Data!$A$2:$A$4", "$C$5"),
        ("rename", wb => wb.Worksheet("Data").Name = "It's <é&>", "'It''s <é&>'!$B$2", "'It''s <é&>'!$A$2:$A$4", "$C$5"),
        ("rename of the sheet with the links", wb => wb.Worksheet("Form").Name = "X", "Data!$B$2", "Data!$A$2:$A$4", "$C$5"),
        ("insert of rows", wb => wb.Worksheet("Data").Row(3).InsertRowsAbove(2), "Data!$B$2", "Data!$A$2:$A$6", "$C$5"),
        ("insert of a row in the sheet with the links", wb => wb.Worksheet("Form").Row(1).InsertRowsAbove(1), "Data!$B$2", "Data!$A$2:$A$4", "$C$6"),
        ("insert before and after a rename of the sheet with the links", wb =>
        {
            wb.Worksheet("Form").Row(1).InsertRowsAbove(1);
            wb.Worksheet("Form").Name = "X";
            wb.AddWorksheet("Form").Row(1).InsertRowsAbove(5);
            wb.Worksheet("X").Column(1).InsertColumnsBefore(1);
        }, "Data!$B$2", "Data!$A$2:$A$4", "$D$6"),
        ("exchange of two names", wb =>
        {
            wb.Worksheet("Data").Name = "X";
            wb.Worksheet("Form").Name = "Data";
            wb.Worksheet("X").Name = "Form";
            wb.Worksheet("Data").Row(5).Delete();
        }, "Form!$B$2", "Form!$A$2:$A$4", "#REF!"),
        ("delete of a column", wb => wb.Worksheet("Data").Column(1).Delete(), "Data!$A$2", "#REF!", "$C$5"),
        ("delete of the sheet", wb => wb.Worksheet("Data").Delete(), "#REF!", "#REF!", "$C$5"),
        ("delete of a different sheet", wb => wb.Worksheet("Other").Delete(), "Data!$B$2", "Data!$A$2:$A$4", "$C$5"),
    }.Select(data => new TestCaseData(data.Change, data.Cell, data.Range, data.Local).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("274")]
    public void Link_follows_its_cells(Action<XLWorkbook> change, string cell, string range, string local)
    {
        using var file = DrawingLinkFile.Create(Links);
        using var wb = new XLWorkbook(file);

        change(wb);

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            AssertLinks(saved, cell, range, local);
            using var loaded = new XLWorkbook(saved);
            loaded.AddWorksheet("New");
            using var savedAfterLoad = PackageEditor.Save(loaded);
            AssertLinks(savedAfterLoad, cell, range, local);
        }
    }

    /// <summary>
    /// The save must not change a name, a reference to a different file, and a text that is not a formula.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Link_that_is_not_a_reference_stays()
    {
        using var file = DrawingLinkFile.Create(["=Data!$B$2", "Range", "[1]Data!$B$2", "Data!$B$2 + (", ""]);
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Name = "New";

        using var saved = PackageEditor.Save(wb);
        foreach (var (place, links) in DrawingLinkFile.ReadLinks(saved))
            CollectionAssert.AreEqual(new[] { "=New!$B$2", "Range", "[1]Data!$B$2", "Data!$B$2 + (", "" }, links, place);
    }

    /// <summary>
    /// ClosedXML writes the shapes of the comments and the anchors of the pictures. The other shapes of these parts must also get the new
    /// links.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Link_follows_its_cells_in_a_sheet_with_comments_and_pictures([Values] bool isInFile)
    {
        using var file = DrawingLinkFile.Create(Links, isInFile ? AddContent : null);
        using var wb = new XLWorkbook(file);
        if (!isInFile)
            AddContent(wb);

        for (var row = 3; row < 5; row++)
        {
            wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
            using var saved = PackageEditor.Save(wb);
            AssertLinks(saved, $"Data!$B${row}", $"Data!$A${row}:$A${row + 2}", "$C$5");
            using var loaded = new XLWorkbook(saved);
            Assert.AreEqual("text", loaded.Worksheet("Form").Cell("A1").GetComment().Text);
            Assert.AreEqual(1, loaded.Worksheet("Form").Pictures.Count);
        }

        static void AddContent(XLWorkbook wb)
        {
            var ws = wb.Worksheet("Form");
            ws.Cell("A1").CreateComment().AddText("text");
            using var image = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\ImageHandling.png"));
            ws.AddPicture(image);
        }
    }

    /// <summary>
    /// Excel writes some VML parts that are not valid XML. Other programs can use a different encoding.
    /// </summary>
    [TestCase("utf-8", "<br>")]
    [TestCase("utf-16", "<br>")]
    [TestCase("utf-16", "")]
    [TestCase("iso-8859-1", "<br>")]
    [TestCase("iso-8859-1", "")]
    [Issue("274")]
    public void Link_in_vml_follows_its_cells(string encoding, string text)
    {
        using var file = DrawingLinkFile.Create(
            ["é!$B$2"],
            workbook => workbook.Worksheet("Data").Name = "é",
            vml => $"<?xml version=\"1.0\" encoding=\"{encoding}\"?>" + vml.Replace("<x:ClientData", $"<v:textbox>{text}é</v:textbox><x:ClientData"),
            Encoding.GetEncoding(encoding));
        using var wb = new XLWorkbook(file);

        wb.Worksheet("é").Row(1).InsertRowsAbove(1);
        wb.Worksheet("é").Name = "éè";

        using var saved = PackageEditor.Save(wb);
        foreach (var (place, links) in DrawingLinkFile.ReadLinks(saved))
            CollectionAssert.AreEqual(new[] { "éè!$B$3" }, links, place);
    }

    /// <summary>
    /// In UTF-8, some characters have a byte that is a white space in a different encoding, for example <c>à</c> and <c>Å</c>. The links of
    /// the VML part must be the same as in the drawing, and the other text must stay.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Link_in_vml_can_start_and_end_with_each_character([Values] bool isDelete, [Values] bool hasComments, [Values] bool isXml)
    {
        const string text = "\u00A0à Å\u0085 \u0420 \u2005";
        using var file = DrawingLinkFile.Create(
            ["Åà!Qualità", "Åà!Å", "Åà!$B$2:Åà!Р", "à+Åà!$B$2+Å"],
            workbook =>
            {
                workbook.Worksheet("Data").Name = "Åà";
                if (hasComments)
                    workbook.Worksheet("Form").Cell("A1").CreateComment().AddText("à");
            },
            vml => vml.Replace("<x:ClientData", $"<v:textbox data-à='à' id=\"à\">{(isXml ? "" : "<br>")}{text}</v:textbox><x:ClientData"));
        using var wb = new XLWorkbook(file);
        var original = ReadVml(file);

        if (isDelete)
            wb.Worksheet("Åà").Delete();
        else
            wb.Worksheet("Åà").Name = "àÅ";

        using var saved = PackageEditor.Save(wb);
        var links = DrawingLinkFile.ReadLinks(saved);
        CollectionAssert.AreEqual(
            isDelete ? new[] { "#REF!", "#REF!", "#REF!:#REF!", "à+#REF!+Å" } : ["àÅ!Qualità", "àÅ!Å", "àÅ!$B$2:àÅ!Р", "à+àÅ!$B$2+Å"],
            links["sp@textlink"]);
        foreach (var place in new[] { "FmlaLink", "FmlaRange", "FmlaGroup", "FmlaTxbx", "FmlaPict" })
            CollectionAssert.AreEqual(links["sp@textlink"], links[place], place);

        var vml = ReadVml(saved);
        CollectionAssert.AreEqual(
            XElement.Parse(GetTextWithoutLinks(original)).Elements().Where(IsControl).Select(element => element.ToString()),
            XElement.Parse(GetTextWithoutLinks(vml)).Elements().Where(IsControl).Select(element => element.ToString()));
        if (!isXml && !hasComments)
            Assert.AreEqual(Regex.Replace(original, @"(<x:Fmla(?!Macro)\w+>\s*)[^<]*", "$1"), Regex.Replace(vml, @"(<x:Fmla(?!Macro)\w+>\s*)[^<]*", "$1"));

        static string GetTextWithoutLinks(string vml) => Regex.Replace(vml.Replace("<br>", ""), @"(<x:Fmla(?!Macro)\w+>)[^<]*", "$1");

        static bool IsControl(XElement element) => element.Attribute("type")?.Value == "#_x0000_t201";

        static string ReadVml(MemoryStream stream)
        {
            using var document = SpreadsheetDocument.Open(stream, false);
            using var reader = new StreamReader(DrawingLinkFile.GetSheetPart(document.WorkbookPart, "Form").VmlDrawingParts.Single().GetStream(), new UTF8Encoding(false, throwOnInvalidBytes: true));
            return reader.ReadToEnd();
        }
    }

    /// <summary>
    /// A VML part in Windows-1252 has characters in the range of the control characters of Latin-1. The other bytes must stay.
    /// </summary>
    [TestCase("")]
    [TestCase("<?xml version=\"1.0\" encoding=\"windows-1252\"?>")]
    [Issue("274")]
    public void Link_in_vml_with_windows_1252_follows_its_cells(string declaration)
    {
        // The bytes 0x80 to 0x9F without the five bytes that have no character.
        const string name = "€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ é";
        const string bytes = "\u0080\u0082\u0083\u0084\u0085\u0086\u0087\u0088\u0089\u008A\u008B\u008C\u008E\u0091\u0092\u0093\u0094\u0095\u0096\u0097\u0098\u0099\u009A\u009B\u009C\u009E\u009F é";
        using var file = DrawingLinkFile.Create(
            [$"'{name}'!$B$2"],
            workbook => workbook.Worksheet("Data").Name = name,
            vml => declaration + vml.Replace("<x:ClientData", $"<v:textbox>{name}</v:textbox><x:ClientData").Replace(name, bytes),
            Encoding.Latin1);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(name).Row(1).InsertRowsAbove(1);

        using var saved = PackageEditor.Save(wb);
        foreach (var (place, links) in DrawingLinkFile.ReadLinks(saved))
            CollectionAssert.AreEqual(new[] { $"'{name}'!$B$3" }, links, place);

        using var document = SpreadsheetDocument.Open(saved, false);
        using var reader = new StreamReader(DrawingLinkFile.GetSheetPart(document.WorkbookPart, "Form").VmlDrawingParts.Single().GetStream(), Encoding.Latin1);
        var text = reader.ReadToEnd();
        StringAssert.StartsWith(declaration + "<xml", text);
        StringAssert.Contains($"<v:textbox>{bytes}</v:textbox>", text);
    }

    /// <summary>
    /// The characters of the name are not known in this encoding, so the text must stay. A link in ASCII is known.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Link_in_vml_with_unknown_encoding_keeps_its_characters()
    {
        const string name = "Лист";
        const string bytes = "\u00CB\u00E8\u00F1\u00F2";
        using var file = DrawingLinkFile.Create(
            [$"({name}!$B$2,Other!$B$2)", "$C$5"],
            workbook => workbook.Worksheet("Data").Name = name,
            vml => "<?xml version=\"1.0\" encoding='windows-1251'?>" + vml.Replace(name, bytes),
            Encoding.Latin1);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(name).Row(1).InsertRowsAbove(1);
        wb.Worksheet("Form").Row(1).InsertRowsAbove(1);
        wb.Worksheet("Other").Row(1).InsertRowsAbove(1);

        using var saved = PackageEditor.Save(wb);
        using var document = SpreadsheetDocument.Open(saved, false);
        using var reader = new StreamReader(DrawingLinkFile.GetSheetPart(document.WorkbookPart, "Form").VmlDrawingParts.Single().GetStream(), Encoding.Latin1);
        var text = reader.ReadToEnd();
        StringAssert.Contains($"({bytes}!$B$2,Other!$B$2)<", text);
        StringAssert.Contains("$C$6<", text);
    }

    /// <summary>
    /// Some programs write a picture of cells without an alternate content. ClosedXML loads it as a picture. A copy of the picture must
    /// have the link after the changes before and after a save.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Copy_of_a_picture_of_cells_has_the_current_link([Values] bool isTemplate, [Values] bool isCopyToOtherSheet, [Values] bool isSavedInPlace)
    {
        using var file = DrawingLinkFile.CreateCameraPicture("Data!$B$2");
        using var temporaryFile = new TemporaryFile();
        File.WriteAllBytes(temporaryFile.Path, file.ToArray());
        using var wb = isTemplate ? XLWorkbook.OpenFromTemplate(temporaryFile.Path) : new XLWorkbook(file);
        using var output = new MemoryStream();
        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
        wb.SaveAs(output);
        var links = new[] { "Data!$B$3" };
        CollectionAssert.AreEqual(links, ReadCameraLinks(output));

        for (var row = 4; row < 7; row++)
        {
            var picture = wb.Worksheet("Form").Pictures.First();
            if (isCopyToOtherSheet)
                picture.CopyTo(wb.AddWorksheet($"Copy {row}"));
            else
                picture.Duplicate();

            wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
            if (isSavedInPlace)
                wb.Save();
            else
                wb.SaveAs(output);

            CollectionAssert.AreEqual(Enumerable.Repeat($"Data!$B${row}", row - 2), ReadCameraLinks(output));
        }
    }

    /// <summary>
    /// The copy has the link of the picture at the time of the copy. The earlier changes of the target must not apply to it. A link without
    /// a sheet refers to the sheet of the copy.
    /// </summary>
    [TestCase("Data!$B$2", "Data!$B$4", "Data!$B$5")]
    [TestCase("$B$2", "$B$3", "$B$5")]
    [Issue("274")]
    public void Copy_of_a_picture_of_cells_has_only_the_later_changes_of_the_target(string link, string copiedLink, string expected)
    {
        using var file = DrawingLinkFile.CreateCameraPicture(link);
        using var source = new XLWorkbook(file);
        source.Worksheet("Data").Row(1).InsertRowsAbove(2);
        source.Worksheet("Form").Row(1).InsertRowsAbove(1);
        using var targetFile = DrawingLinkFile.CreateCameraPicture(link);
        using var wb = new XLWorkbook(targetFile);
        var data = wb.Worksheet("Data");
        data.Row(1).InsertRowsAbove(4);
        foreach (var target in new[] { data, source.Worksheet("Data") })
            source.Worksheet("Form").Pictures.First().CopyTo(target).Name = "Copy";

        // A failed save in place does not write the copy to the source. The copy still has its old changes.
        var failing = wb.AddWorksheet("Failing");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
        Assert.Throws<EmptyTableException>(() => wb.Save());
        failing.Delete();
        CollectionAssert.AreEqual(new[] { copiedLink }, ReadLinksOf(source));

        foreach (var workbook in new[] { wb, source })
        {
            workbook.Worksheet("Data").Row(1).InsertRowsAbove(1);
            if (link == "$B$2")
                workbook.Worksheet("Data").Row(1).InsertRowsAbove(1);

            for (var i = 0; i < 2; i++)
                CollectionAssert.AreEqual(new[] { expected }, ReadLinksOf(workbook));
        }

        static List<string> ReadLinksOf(XLWorkbook workbook)
        {
            using var saved = PackageEditor.Save(workbook);
            using var document = SpreadsheetDocument.Open(saved, false);
            var drawing = DrawingLinkFile.GetSheetPart(document.WorkbookPart, "Data").DrawingsPart;
            return XElement.Parse(DrawingLinkFile.ReadText(drawing)).Descendants().Attributes("cellRange").Select(attribute => attribute.Value).ToList();
        }
    }

    [Test]
    [Issue("274")]
    public void Copy_of_a_picture_of_cells_in_a_different_workbook_follows_the_cells_of_that_workbook()
    {
        using var file = DrawingLinkFile.CreateCameraPicture("Data!$B$2");
        using var source = new XLWorkbook(file);
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Data");
        source.Worksheet("Form").Pictures.Single().CopyTo(wb.AddWorksheet("Form"));
        using var output = new MemoryStream();
        wb.SaveAs(output);

        wb.Worksheet("Data").Name = "New";

        wb.SaveAs(output);
        CollectionAssert.AreEqual(new[] { "New!$B$2" }, ReadCameraLinks(output));
        using var sourceOutput = new MemoryStream();
        source.SaveAs(sourceOutput);
        CollectionAssert.AreEqual(new[] { "Data!$B$2" }, ReadCameraLinks(sourceOutput));
    }

    /// <summary>
    /// The save writes the part of the sheet with the ActiveX controls before the other parts. A save that fails between them must not
    /// apply the changes two times.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Failed_save_does_not_change_the_links_of_the_next_save([Values] bool isFailedInPlace)
    {
        using var file = DrawingLinkFile.Create(Links);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("Form");
        ws.Row(1).InsertRowsAbove(1);
        ws.Name = "X";
        var failing = wb.AddWorksheet("Form");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
        for (var i = 0; i < 2; i++)
        {
            ws.Column(1).InsertColumnsBefore(1);
            Assert.Throws<EmptyTableException>(() =>
            {
                if (isFailedInPlace)
                    wb.Save();
                else
                    PackageEditor.Save(wb).Dispose();
            });
        }

        ws.Name = "Y";
        failing.Delete();

        for (var row = 7; row < 9; row++)
        {
            ws.Row(1).InsertRowsAbove(1);
            wb.Save(validate: true);
            AssertLinks(file, Links[0], Links[1], $"$E${row}");
        }
    }

    [Test]
    [Issue("274")]
    public void Part_without_a_changed_link_stays()
    {
        using var file = DrawingLinkFile.Create(Links, changeVml: vml => vml.Replace("<x:ClientData", "<!-- a\n comment --><br><x:ClientData "));
        using var wb = new XLWorkbook(file);
        var original = ReadTexts(file);

        wb.Worksheet("Other").Row(1).InsertRowsAbove(1);
        wb.Worksheet("Other").Name = "New";

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(original, ReadTexts(saved));
    }

    [Test]
    [Issue("274")]
    public void Other_content_of_a_part_with_a_changed_link_stays()
    {
        using var file = DrawingLinkFile.Create(["Data!$B$2"], changeVml: vml => vml.Replace("<x:ClientData", "<!-- a\n comment --><br><x:ClientData "));
        using var wb = new XLWorkbook(file);
        var original = ReadTexts(file);

        wb.Worksheet("Data").Name = "New";

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(original.Select(text => text.Replace("'", "\"").Replace("Data!$B$2", "New!$B$2").Replace(" />", "/>")), ReadTexts(saved).Select(Normalize));

        static string Normalize(string text) => text.Replace("<?xml version=\"1.0\" encoding=\"utf-8\"?>", "").Replace("'", "\"").Replace(" />", "/>");
    }

    /// <summary>
    /// A workbook without links must not keep the changes until the end of its life.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Workbook_without_links_keeps_no_changes()
    {
        using var original = new XLWorkbook();
        var ws = original.AddWorksheet("Data");
        ws.Cell("A1").CreateComment().AddText("text");
        using (var image = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\ImageHandling.png")))
            ws.AddPicture(image);

        using var file = PackageEditor.Save(original);
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);

        Assert.IsFalse(wb.DrawingReferences.HasChanges);
    }

    /// <summary>
    /// The file has only one kind of part with a link.
    /// </summary>
    [TestCase("drawing")]
    [TestCase("camera")]
    [TestCase("control")]
    [TestCase("ActiveX control")]
    [TestCase("VML")]
    [TestCase("VML with comments")]
    [TestCase("invalid VML with comments")]
    [Issue("274")]
    public void Load_finds_each_kind_of_link(string kind)
    {
        using var file = DrawingLinkFile.Create(
            ["Data!$B$2"],
            kind.Contains("comments") ? workbook => workbook.Worksheet("Form").Cell("A1").CreateComment().AddText("text") : null,
            kind.Contains("invalid") ? vml => vml.Replace("<x:ClientData", "<br><x:ClientData") : null);
        using (var document = SpreadsheetDocument.Open(file, true))
            DrawingLinkFile.KeepOnly(document, kind);

        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);

        using var saved = PackageEditor.Save(wb, validate: false);
        var links = DrawingLinkFile.ReadLinks(saved);
        Assert.IsNotEmpty(links);
        foreach (var (place, actual) in links)
            CollectionAssert.AreEqual(new[] { "Data!$B$3" }, actual, place);
    }

    /// <summary>
    /// ClosedXML does not load these sheets. The shape is the only link in the file.
    /// </summary>
    [TestCase("chart sheet", "drawing")]
    [TestCase("dialog sheet", "drawing")]
    [TestCase("macro sheet", "drawing")]
    [TestCase("international macro sheet", "drawing")]
    [TestCase("chart sheet", "VML")]
    [TestCase("dialog sheet", "VML")]
    [TestCase("macro sheet", "VML")]
    [TestCase("international macro sheet", "VML")]
    [TestCase("dialog sheet", "control")]
    [Issue("274")]
    public void Link_on_a_sheet_that_is_not_a_worksheet_follows_its_cells(string sheetKind, string linkKind)
    {
        using var file = DrawingLinkFile.CreateOtherSheet(sheetKind, linkKind, "Data!$B$2");
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
        wb.Worksheet("Data").Name = "New";

        using var saved = PackageEditor.Save(wb, validate: false);
        var links = DrawingLinkFile.ReadLinks(saved);
        Assert.IsNotEmpty(links);
        foreach (var (place, actual) in links)
            CollectionAssert.AreEqual(new[] { "New!$B$3" }, actual, place);
    }

    /// <summary>
    /// The save must read and write a part one time, also if the file uses it more than one time. If two sheets have the part, a link
    /// without a sheet refers to the first sheet.
    /// </summary>
    [TestCase("drawing in two sheets")]
    [TestCase("VML part in two sheets")]
    [TestCase("parts of controls in two sheets")]
    [TestCase("chart in two drawings")]
    [TestCase("sheet with two relationships to each part")]
    [TestCase("sheet part with two relationships")]
    [TestCase("sheet part in two sheets")]
    [TestCase("sheet part in two sheets with two relationships")]
    [Issue("274")]
    public void Link_in_a_part_with_more_than_one_use_follows_its_cells(string kind)
    {
        using var file = DrawingLinkFile.UsePartsAgain(DrawingLinkFile.Create(Links), kind);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Other").Row(1).InsertRowsAbove(4);
        for (var i = 1; i < 3; i++)
        {
            wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
            wb.Worksheet("Form").Row(1).InsertRowsAbove(1);
            for (var j = 0; j < 2; j++)
            {
                using var saved = PackageEditor.Save(wb, validate: false);
                AssertLinks(saved, $"Data!$B${2 + i}", $"Data!$A${2 + i}:$A${4 + i}", $"$C${5 + i}");
            }
        }
    }

    /// <summary>
    /// Two sheets of the file have the same part. The save must keep the part, the other sheet and the order of the sheets.
    /// </summary>
    [TestCase("sheet part in two sheets", "Form")]
    [TestCase("sheet part in two sheets", "Form 2")]
    [TestCase("sheet part in two sheets", null)]
    [TestCase("sheet part in two sheets with two relationships", "Form")]
    [TestCase("sheet part in two sheets with two relationships", "Form 2")]
    [TestCase("sheet part in two sheets with two relationships", null)]
    [Issue("274")]
    public void Sheet_keeps_its_links_after_a_deletion_of_a_sheet_with_the_same_part(string kind, string deletedSheet)
    {
        using var file = DrawingLinkFile.UsePartsAgain(DrawingLinkFile.Create(Links), kind);
        using var wb = new XLWorkbook(file);
        if (deletedSheet is not null)
            wb.Worksheet(deletedSheet).Delete();

        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb, validate: false);
            string[] names = ["Data", "Form", "Form 2", "Other", "Chart"];
            CollectionAssert.AreEqual(names.Where(name => name != deletedSheet), PackageEditor.Read(saved, "xl/workbook.xml").Descendants().Where(element => element.Name.LocalName == "sheet").Select(element => element.Attribute("name")!.Value));
            AssertLinks(saved, "Data!$B$3", "Data!$A$3:$A$5", "$C$5");
        }
    }

    /// <summary>
    /// The sheets of the file have the same part. After each save, the package must have exactly the parts of the sheets that are left. A
    /// failed save must not change the result.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Deletion_of_sheets_with_the_same_part_deletes_only_the_parts_without_a_sheet(
        [Values("sheet part with two relationships", "sheet part in two sheets", "sheet part in two sheets with two relationships")] string kind,
        [Values("Form", "Form 2", "Form,Form 2", "Form 2,Form")] string deletedSheets,
        [Values("no save", "save", "save as", "failed save", "failed save as")] string saveBetween)
    {
        using var file = DrawingLinkFile.UsePartsAgain(DrawingLinkFile.Create(Links), kind);
        using var wb = new XLWorkbook(file);
        var data = wb.Worksheet("Data");
        var names = new List<string> { "Data", "Form", "Form 2", "Other", "Chart" };
        if (kind == "sheet part with two relationships")
            names.Remove("Form 2");

        data.Row(1).InsertRowsAbove(1);
        SaveBetween();
        foreach (var name in deletedSheets.Split(',').Where(names.Contains).ToList())
        {
            wb.Worksheet(name).Delete();
            names.Remove(name);
            SaveBetween();
        }

        data.Row(1).InsertRowsAbove(1);
        using var saved = PackageEditor.Save(wb, validate: false);
        AssertSaved();

        // The saved file is the source now.
        wb.Save(validate: false);
        AssertSaved();

        void SaveBetween()
        {
            switch (saveBetween)
            {
                case "save":
                    wb.Save(validate: false);
                    break;
                case "save as":
                    PackageEditor.Save(wb, validate: false);
                    break;
                case "failed save" or "failed save as":
                    var failing = wb.AddWorksheet("Failing");
                    failing.Cell("A1").InsertData(new[] { "h", "1" });
                    failing.Range("A1:A2").CreateTable();
                    failing.Row(2).Delete();

                    // The save writes only the first sheet with the part before it fails.
                    failing.Position = 3;
                    Assert.Throws<EmptyTableException>(() =>
                    {
                        if (saveBetween == "failed save")
                            wb.Save(validate: false);
                        else
                            PackageEditor.Save(wb, validate: false).Dispose();
                    });
                    failing.Delete();
                    break;
            }
        }

        void AssertSaved()
        {
            using (var document = SpreadsheetDocument.Open(saved, false))
            {
                var workbookPart = document.WorkbookPart!;
                var sheets = workbookPart.Workbook!.Sheets!.Elements<Sheet>().ToList();
                CollectionAssert.AreEqual(names, sheets.Select(sheet => sheet.Name!.Value));

                // The two sheets have one part.
                Assert.AreEqual(names.Count(name => name is "Data" or "Other") + (names.Exists(name => name.StartsWith("Form")) ? 1 : 0), workbookPart.WorksheetParts.Distinct().Count());
            }

            saved.Position = 0;
            if (names.Exists(name => name.StartsWith("Form")))
                AssertLinks(saved, "Data!$B$4", "Data!$A$4:$A$6", "$C$5");
        }
    }

    /// <summary>
    /// The picture is in two sheets, because these sheets have the same drawing part. Each sheet gets a copy.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Copy_of_a_picture_of_cells_in_a_drawing_of_two_sheets_has_the_current_link()
    {
        using var file = DrawingLinkFile.CreateCameraPicture("Data!$B$2", isInTwoSheets: true);
        using var wb = new XLWorkbook(file);
        for (var i = 1; i < 3; i++)
        {
            wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
            foreach (var ws in wb.Worksheets)
                ws.Pictures.First().Duplicate();

            using var saved = PackageEditor.Save(wb);
            CollectionAssert.AreEqual(Enumerable.Repeat($"Data!$B${2 + i}", 1 + 2 * i), ReadCameraLinks(saved));
        }
    }

    private static List<string> ReadCameraLinks(MemoryStream stream)
    {
        return DrawingLinkFile.ReadLinks(new MemoryStream(stream.ToArray())).Single().Value;
    }

    private static string[] ReadTexts(MemoryStream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        var formPart = DrawingLinkFile.GetSheetPart(document.WorkbookPart, "Form");
        var chartPart = formPart.DrawingsPart!.ChartParts.Single();
        return formPart.ControlPropertiesParts
            .Concat<OpenXmlPart>(formPart.VmlDrawingParts)
            .Concat([formPart.DrawingsPart, chartPart, chartPart.ChartDrawingPart])
            .Select(DrawingLinkFile.ReadText)
            .ToArray();
    }

    private static void AssertLinks(MemoryStream stream, params string[] expected)
    {
        var links = DrawingLinkFile.ReadLinks(stream);
        CollectionAssert.AreEquivalent(DrawingLinkFile.Places, links.Keys);
        Assert.Multiple(() =>
        {
            foreach (var (place, actual) in links)
            {
                // A chart sheet has no cells, so no change applies to a link without a sheet.
                var expectedLinks = place == DrawingLinkFile.ChartSheetPlace ? expected[..2].Append(Links[2]) : expected;
                CollectionAssert.AreEqual(expectedLinks, actual, place);
            }
        });
    }
}
