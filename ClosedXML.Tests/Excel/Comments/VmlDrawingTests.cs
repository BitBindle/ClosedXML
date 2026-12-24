using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.IO;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Comments;

/// <summary>
/// Tests of the VML parts of a sheet. The part of <c>legacyDrawing</c> has the shapes of the comments and of the form
/// controls. The part of <c>legacyDrawingHF</c> has the pictures of the header and the footer.
/// </summary>
[TestFixture]
internal class VmlDrawingTests
{
    private const string LegacyDrawingId = "rIdLegacy";
    private const string HeaderFooterId = "rIdHeaderFooter";
    private const string HeaderShape = "<v:shape id=\"CH\" type=\"#_x0000_t75\" style=\"width:100pt;height:50pt\"/>";
    private const string NoteShapeType = "#_x0000_t202";

    [Test]
    [Issue("179")]
    public void Save_keeps_form_controls_with_text_that_is_not_ascii()
    {
        // The size of the part in bytes is larger than its number of characters.
        var buttons = string.Concat(Enumerable.Range(0, 40).Select(i => Button(1025 + i, $"Сохранить изменения {i}")));
        using var ms = CreateWorkbook(ws => AddVmlPart(ws, buttons, LegacyDrawingId));

        using var saved = LoadAndSave(ms);

        var captions = GetLegacyShapes(saved).Select(shape => shape.Value).ToList();
        Assert.AreEqual(Enumerable.Range(0, 40).Select(i => $"Сохранить изменения {i}"), captions);
    }

    [Test]
    [Issue("179")]
    public void Save_with_new_comment_keeps_form_controls_with_text_that_is_not_ascii()
    {
        var buttons = string.Concat(Enumerable.Range(0, 40).Select(i => Button(1025 + i, $"Сохранить изменения {i}")));
        using var ms = CreateWorkbook(ws => AddVmlPart(ws, buttons, LegacyDrawingId));

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").CreateComment().AddText("Note"));

        Assert.AreEqual(40, GetLegacyShapes(saved).Count(shape => shape.Value.StartsWith("Сохранить")));
        Assert.AreEqual(1, GetLegacyShapes(saved).Count(IsNote));
    }

    [Test]
    [Issue("179")]
    public void Save_replaces_all_the_old_content_of_the_vml_part()
    {
        // The save removes the text between the shapes, so the new content is shorter than the old content.
        var vml = new string(' ', 20_000) + "text" + Button(1025, "Button");
        using var ms = CreateWorkbook(ws => AddVmlPart(ws, vml, LegacyDrawingId));

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").CreateComment().AddText("Note"));

        Assert.AreEqual(2, GetLegacyShapes(saved).Length);
    }

    [Test]
    [Issue("179")]
    public void Comment_of_sheet_with_header_picture_gets_its_own_vml_part()
    {
        using var ms = CreateWorkbook(ws => AddVmlPart(ws, HeaderShape, HeaderFooterId));

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").CreateComment().AddText("Note"));

        Assert.True(GetLegacyShapes(saved).All(IsNote));
        Assert.AreEqual("CH", GetShapes(saved, HeaderFooterId).Single().Attribute("id")!.Value);
        AssertElementOrder(saved);
    }

    [Test]
    [Issue("179")]
    public void Comment_shapes_are_loaded_from_and_saved_to_the_legacy_drawing_part()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, HeaderShape, HeaderFooterId);
            AddVmlPart(ws, Note(1025, 0, 0, true, 300), LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>Note</t></r>"));
        });

        using (var wb = new XLWorkbook(ms))
        {
            var comment = wb.Worksheets.Single().Cell("A1").GetComment();
            Assert.True(comment.Visible);
            Assert.AreEqual(40, comment.Style.Size.Width);
        }

        using var saved = LoadAndSave(ms);
        Assert.AreEqual("_x0000_s1025", GetLegacyShapes(saved).Single().Attribute("id")!.Value);
        Assert.AreEqual("CH", GetShapes(saved, HeaderFooterId).Single().Attribute("id")!.Value);
    }

    [Test]
    [Issue("179")]
    public void Delete_of_last_comment_keeps_the_header_picture()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, HeaderShape, HeaderFooterId);
            AddVmlPart(ws, Note(1025, 0, 0, true, 300), LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>Note</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("A1").GetComment().Delete());

        using var document = SpreadsheetDocument.Open(saved, false);
        var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
        Assert.IsEmpty(worksheetPart.Worksheet!.Elements<LegacyDrawing>());
        Assert.AreEqual(HeaderFooterId, worksheetPart.GetIdOfPart(worksheetPart.VmlDrawingParts.Single()));
    }

    [Test]
    [Issue("179")]
    public void Comment_without_vml_part_loads_and_gets_a_shape_in_the_saved_file()
    {
        using var ms = CreateWorkbook(ws => AddComments(ws, ("B2", "<r><t>Note</t></r>")));

        using var saved = LoadAndSave(ms, ws =>
        {
            Assert.AreEqual("Note", ws.Cell("B2").GetComment().Text);
            Assert.False(ws.Cell("B2").GetComment().Visible);
        });

        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
    }

    [Test]
    [Issue("179")]
    public void Legacy_drawing_with_the_id_of_another_part_gets_a_new_vml_part()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddComments(ws, ("B2", "<r><t>Note</t></r>"));
            ws.Worksheet!.AddChild(new LegacyDrawing { Id = ws.GetIdOfPart(ws.WorksheetCommentsPart!) });
        });

        using var saved = LoadAndSave(ms);

        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
    }

    [Test]
    [Issue("179")]
    public void Save_keeps_vml_part_that_is_not_valid_xml()
    {
        // Excel writes a line break in the text of a form control as a tag without an end.
        using var ms = CreateWorkbook(ws => AddVmlPart(ws, Button(1025, "First<br>Second"), LegacyDrawingId));

        using var saved = LoadAndSave(ms);

        using var document = SpreadsheetDocument.Open(saved, false);
        using var reader = new StreamReader(document.WorkbookPart!.WorksheetParts.Single().GetPartById(LegacyDrawingId).GetStream());
        StringAssert.Contains(Button(1025, "First<br>Second"), reader.ReadToEnd());
    }

    [Test]
    [Issue("179")]
    public void Save_keeps_form_controls_and_replaces_comments_of_vml_part_that_is_not_valid_xml()
    {
        // Excel writes a line break in the text of a form control as a tag without an end. The first shape type has
        // no content. The comment of C3 has no shape. The shape of D4 is not valid XML.
        var button = Button(1, "Сохранить<br>все");
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, HeaderShape, HeaderFooterId);
            AddVmlPart(ws, "<v:shapetype id=\"_x0000_t202\"/><v:shapetype id=\"_x0000_t201\"><v:path/></v:shapetype>" + Note(2, 1, 1, true, 300) + button + Note(3, 3, 3, true, 300).Replace("</x:ClientData>", "<br></x:ClientData>"), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"), ("C3", "<r><t>c3</t></r>"), ("D4", "<r><t>d4</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws =>
        {
            Assert.AreEqual((true, 40), (ws.Cell("B2").GetComment().Visible, ws.Cell("B2").GetComment().Style.Size.Width));
            Assert.AreEqual((false, 19.2), (ws.Cell("C3").GetComment().Visible, ws.Cell("C3").GetComment().Style.Size.Width));
            Assert.AreEqual((false, 19.2), (ws.Cell("D4").GetComment().Visible, ws.Cell("D4").GetComment().Style.Size.Width));
            ws.Cell("C3").GetComment().Style.Web.SetAlternateText("Имя");
        });
        using var savedAgain = LoadAndSave(saved, ws =>
        {
            Assert.AreEqual("Имя", ws.Cell("C3").GetComment().Style.Web.AlternateText);
            ws.Cell("E5").CreateComment().AddText("e5");
        });
        using var withoutComments = LoadAndSave(savedAgain, ws => ws.Clear(XLClearOptions.Comments));

        AssertShapes(saved, 2, 4, 5);
        AssertShapes(savedAgain, 2, 3, 4, 5);
        AssertShapes(withoutComments);

        void AssertShapes(MemoryStream workbook, params int[] commentIds)
        {
            using var document = SpreadsheetDocument.Open(workbook, false);
            var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
            using var reader = new StreamReader(worksheetPart.GetPartById(LegacyDrawingId).GetStream());
            var text = reader.ReadToEnd();
            StringAssert.Contains(button, text);

            // Without the tag, the part is valid XML.
            var root = XDocument.Parse(text.Replace("<br>", "")).Root!;
            CollectionAssert.AreEquivalent(
                commentIds.Append(1).Select(id => $"_x0000_s{id}"),
                root.Elements().Where(e => e.Name.LocalName == "shape").Select(e => e.Attribute("id")!.Value));
            Assert.AreEqual(commentIds.Length > 0 ? 1 : 0, root.Elements().Count(e => e.Attribute("id")!.Value == "_x0000_t202"));
            Assert.AreEqual(1, root.Elements().Count(e => e.Attribute("id")!.Value == "_x0000_t201"));
            Assert.AreEqual("CH", ReadShapes(worksheetPart.GetPartById(HeaderFooterId)).Single().Attribute("id")!.Value);
        }
    }

    [Test]
    [Issue("179")]
    public void Save_deletes_vml_part_that_is_not_valid_xml_and_has_no_other_shapes()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1, 1, 1, true, 300).Replace("</x:ClientData>", "<br></x:ClientData>"), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").GetComment().Delete());

        using var document = SpreadsheetDocument.Open(saved, false);
        Assert.IsEmpty(document.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts);
    }

    [TestCase("<v:rect id=\"R\"/>", true)]
    [TestCase("<v:group id=\"G\"><v:oval id=\"O\"/></v:group>", true)]
    [TestCase("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>", false)]
    [TestCase("<o:shapelayout v:ext=\"edit\"/>", false)]
    [TestCase("<o:shapelayout v:ext=\"edit\"/><v:line id=\"L\"/>", true)]
    [Issue("179")]
    public void Delete_of_the_comment_keeps_each_other_element_of_vml_part_that_is_not_valid_xml(string element, bool isKept)
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, element + Note(1, 1, 1, true, 300).Replace("</x:ClientData>", "<br></x:ClientData>"), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").GetComment().Delete());

        using var document = SpreadsheetDocument.Open(saved, false);
        var vmlPart = document.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts.SingleOrDefault();
        Assert.AreEqual(isKept, vmlPart is not null);
        if (vmlPart is null)
            return;

        using var reader = new StreamReader(vmlPart.GetStream());
        var text = reader.ReadToEnd();
        StringAssert.Contains(element, text);
        StringAssert.DoesNotContain("ClientData", text);
    }

    [Test]
    [Issue("179")]
    public async Task Shapes_without_an_end_tag_do_not_make_the_search_slow()
    {
        var text = "<xml>" + string.Concat(Enumerable.Repeat("<v:shape>", 200_000)) + "<a:shape id=\"A\"><br></a:shape >";
        const string commentShapeType = "<v:shapetype id='_x0000_t202'/>";

        var ids = await RunWithTimeLimit(() => VmlDrawingText.GetShapeIds(text + commentShapeType).ToList());
        var otherText = await RunWithTimeLimit(() => VmlDrawingText.RemoveCommentShapes(text + commentShapeType));

        CollectionAssert.AreEqual(new[] { "A", "_x0000_t202" }, ids);
        Assert.AreEqual(text, otherText);
    }

    [TestCase("<o:shapelayout>", true)]
    [TestCase("<o:shapelayout ", true)]
    [TestCase("<o:shapelayout/>", false)]
    [TestCase("<o:shapelayout><o:idmap/></o:shapelayout>", false)]
    [Issue("179")]
    public async Task Many_shape_layouts_do_not_make_the_search_slow(string layout, bool hasShapes)
    {
        var text = "<xml>" + string.Concat(Enumerable.Repeat(layout, 200_000)) + "</xml>";

        Assert.AreEqual(hasShapes, await RunWithTimeLimit(() => VmlDrawingText.HasShapes(text)));
    }

    [TestCase("", "<v:shape a=\"")]
    [TestCase("", "<v:shape a='\" b=\"")]
    [TestCase("", "<v:shape></v:shapetype>")]
    [TestCase("", "</v:shape ")]
    [TestCase("", "<v:shape type=\"#_x0000_t202\"><br></v:shape>")]
    [TestCase("", "<v:shape type=\"#_x0000_t202\"/>")]
    [TestCase("", "<v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape>")]
    [TestCase("", "<v:shape type=\"#_x0000_t202\"><x:ClientData</v:shape>")]
    [TestCase("<v:shape type=\"#_x0000_t202\">", "<x:ClientData a=\"")]
    [TestCase("", "<v:shapetype id=\"_x0000_t202\"/>")]
    [TestCase("", "</xml")]
    [TestCase("", "</xml ")]
    [TestCase("", "<v:group>")]
    [TestCase("", "<v:group><v:shape type=\"#_x0000_t202\"/></v:group>")]
    [TestCase("", "</v:group ")]
    [TestCase("", "<")]
    [TestCase("", " id=\"")]
    [TestCase("", " id=' id=\"")]
    [TestCase("<v:shape", " ")]
    [TestCase("<v:shape", " a=\"b\"")]
    [TestCase("<v:shape ", "a")]
    [TestCase("<", "a")]
    [TestCase("<v:shape id", " ")]
    [TestCase("<v:group", " ")]
    [TestCase("<v:group", " a=\"b\"")]
    [TestCase("</", "a.")]
    [Issue("179")]
    public async Task Repeated_text_does_not_make_the_search_slow(string start, string repeatedText)
    {
        var text = "<xml>" + start + string.Concat(Enumerable.Repeat(repeatedText, 200_000));

        await RunWithTimeLimit(() => VmlDrawingText.HasShapes(text));
        await RunWithTimeLimit(() => VmlDrawingText.GetShapeIds(text).Count());
        await RunWithTimeLimit(() => VmlDrawingText.GetCommentShapes(text).Count());
        await RunWithTimeLimit(() => VmlDrawingText.RemoveCommentShapes(text));
        await RunWithTimeLimit(() => VmlDrawingText.AddElements(text, (writer, _) => writer.WriteElementString("a", "")));
    }

    [TestCase("", false)]
    [TestCase("", true)]
    [TestCase("<br>", false)]
    [TestCase("<br>", true)]
    [Issue("179")]
    public void Text_box_in_a_group_is_not_the_shape_of_a_comment(string caption, bool hasComment)
    {
        const string group = "<v:group id=\"G\"><v:shape id=\"T\" type=\"#_x0000_t202\"><v:textbox/></v:shape></v:group>";
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, group + Button(1, caption), LegacyDrawingId);
            if (hasComment)
                AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("C3").CreateComment().AddText("c3"));

        using var document = SpreadsheetDocument.Open(saved, false);
        using var reader = new StreamReader(document.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts.Single().GetStream());
        var root = XDocument.Parse(reader.ReadToEnd().Replace("<br>", "")).Root!;
        var textBox = root.Elements().Single(e => e.Name.LocalName == "group").Elements().Single();
        Assert.AreEqual("T", textBox.Attribute("id")!.Value);
        Assert.AreEqual(hasComment ? 2 : 1, root.Elements().Count(e => e.Name.LocalName == "shape" && IsNote(e)));
    }

    [TestCase("")]
    [TestCase("<br>")]
    [Issue("179")]
    public void Comment_does_not_get_a_shape_without_client_data(string caption)
    {
        using var ms = CreateWorkbook(ws =>
        {
            var textBox = $"<v:shape id=\"T\" type=\"{NoteShapeType}\"><v:textbox/></v:shape>";
            AddVmlPart(ws, textBox + Button(1, caption) + Note(2, null, null, true, 300), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        var comment = wb.Worksheets.Single().Cell("B2").GetComment();
        Assert.AreEqual((2, true, 40), (comment.ShapeId, comment.Visible, comment.Style.Size.Width));
    }

    // A tag without a partner does not change the other elements.
    [TestCase("</v:shape><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape>", "</v:shape>")]
    [TestCase("<v:group><v:group></v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape></v:group>", "<v:group><v:group></v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape></v:group>")]
    [TestCase("<v:group/><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape></v:group>", "<v:group/></v:group>")]
    [TestCase("<v:group><v:group></v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape>", "<v:group><v:group></v:group>")]
    [TestCase("<v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape></v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape>", "<v:group><v:shape type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"/></v:shape></v:group>")]
    [Issue("179")]
    public void Only_comment_shapes_outside_a_group_are_removed(string text, string expectedText)
    {
        Assert.AreEqual(expectedText, VmlDrawingText.RemoveCommentShapes(text));
    }

    [Test]
    [Issue("179")]
    public void Save_adds_comments_to_vml_part_without_an_end_of_the_root_element()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "", LegacyDrawingId);
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes("<xml>")))
                ws.GetPartById(LegacyDrawingId).FeedData(stream);

            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms);

        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
    }

    [Test]
    [Issue("179")]
    public void Comment_gets_the_shape_with_its_row_and_column()
    {
        // The order of the shapes is different from the order of the comments.
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1025, 4, 1, true, 300) + Note(1026, 0, 0, false, 150), LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"), ("B5", "<r><t>b5</t></r>"), ("C9", "<r><t>c9</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        var sheet = wb.Worksheets.Single();
        Assert.False(sheet.Cell("A1").GetComment().Visible);
        Assert.AreEqual(20, sheet.Cell("A1").GetComment().Style.Size.Width);
        Assert.True(sheet.Cell("B5").GetComment().Visible);
        Assert.AreEqual(40, sheet.Cell("B5").GetComment().Style.Size.Width);

        // No shape has the row and the column of C9, so the comment has the default size.
        Assert.AreEqual(19.2, sheet.Cell("C9").GetComment().Style.Size.Width);
    }

    [Test]
    [Issue("179")]
    public void Comment_does_not_get_the_shape_of_another_cell_at_the_same_index()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1025, 4, 1, true, 300), LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"), ("B5", "<r><t>b5</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        Assert.False(wb.Worksheets.Single().Cell("A1").GetComment().Visible);
        Assert.True(wb.Worksheets.Single().Cell("B5").GetComment().Visible);
    }

    [Test]
    [Issue("179")]
    public void Comment_without_a_shape_gets_an_id_that_no_other_shape_has()
    {
        // The ids of a new workbook start at 1. The second sheet has the ids 1, 2 and 3.
        using var ms = CreateWorkbook(
            ws => AddComments(ws, ("A1", "<r><t>a1</t></r>"), ("A2", "<r><t>a2</t></r>")),
            ws =>
            {
                AddVmlPart(ws, Note(1, 4, 1, true, 300) + Button(2, "Button") + Note(3, 8, 2, true, 300), LegacyDrawingId);
                AddComments(ws, ("A1", "<r><t>a1</t></r>"), ("B5", "<r><t>b5</t></r>"), ("C9", "<r><t>c9</t></r>"));
            });
        using var wb = new XLWorkbook(ms);
        wb.Worksheet(1).Cell("A3").CreateComment().AddText("a3");
        using var saved = new MemoryStream();

        wb.SaveAs(saved);

        using var document = SpreadsheetDocument.Open(saved, false);
        var ids = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.VmlDrawingParts).SelectMany(ReadShapes).Select(s => s.Attribute("id")!.Value);
        CollectionAssert.AreEquivalent(Enumerable.Range(1, 7).Select(id => $"_x0000_s{id}"), ids);
        Assert.AreEqual(1, wb.Worksheet(2).Cell("B5").GetComment().ShapeId);
        Assert.AreEqual(3, wb.Worksheet(2).Cell("C9").GetComment().ShapeId);
    }

    [Test]
    [Issue("179")]
    public void Template_with_vml_part_that_is_not_valid_xml_loads()
    {
        var button = Button(1, "First<br>Second");
        using var file = new TemporaryFile();
        using (var ms = CreateWorkbook(ws =>
               {
                   AddVmlPart(ws, button + Note(2, 1, 1, true, 300), LegacyDrawingId);
                   AddComments(ws, ("B2", "<r><t>b2</t></r>"));
               }))
            File.WriteAllBytes(file.Path, ms.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(file.Path);

        var comment = wb.Worksheets.Single().Cell("B2").GetComment();
        Assert.AreEqual((true, 40, "b2"), (comment.Visible, comment.Style.Size.Width, comment.Text));
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("179")]
    public void Workbook_from_template_without_comments_has_no_legacy_drawing(bool deleteComment)
    {
        using var file = new TemporaryFile();
        using (var ms = CreateWorkbook(ws =>
               {
                   AddVmlPart(ws, Button(1, "Button") + (deleteComment ? Note(2, 1, 1, true, 300) : ""), LegacyDrawingId);
                   if (deleteComment)
                       AddComments(ws, ("B2", "<r><t>b2</t></r>"));
               }))
            File.WriteAllBytes(file.Path, ms.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(file.Path);
        if (deleteComment)
            wb.Worksheets.Single().Cell("B2").GetComment().Delete();

        using var saved = new MemoryStream();
        wb.SaveAs(saved);

        // The new workbook has no form controls, so no relationship has the id of the template.
        using var document = SpreadsheetDocument.Open(saved, false);
        var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();
        Assert.IsEmpty(worksheetPart.Worksheet!.Elements<LegacyDrawing>());
        Assert.IsEmpty(worksheetPart.VmlDrawingParts);
    }

    // The value true of the first two elements means that the comment does not move or does not change its size.
    [TestCase("", true)]
    [TestCase("True", true)]
    [TestCase("t", true)]
    [TestCase("False", false)]
    [TestCase("f", false)]
    [Issue("179")]
    public void Empty_element_of_a_comment_shape_is_true(string value, bool expected)
    {
        var elements = string.Concat(new[] { "MoveWithCells", "SizeWithCells", "Locked", "LockText", "Visible" }.Select(name => $"<x:{name}>{value}</x:{name}>"));
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1, 1, 1, false, 300).Replace("</x:ClientData>", elements + "</x:ClientData>"), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        var comment = wb.Worksheets.Single().Cell("B2").GetComment();
        Assert.AreEqual(expected ? XLDrawingAnchor.Absolute : XLDrawingAnchor.MoveAndSizeWithCells, comment.Style.Properties.Positioning);
        Assert.AreEqual(expected, comment.Style.Protection.Locked);
        Assert.AreEqual(expected, comment.Style.Protection.LockText);
        Assert.AreEqual(expected, comment.Visible);
    }

    [TestCase("<x:MoveWithCells/><x:SizeWithCells/>", 20)]
    [TestCase("<x:SizeWithCells/>", 23)]
    [Issue("179")]
    public void Loaded_position_moves_unless_the_anchor_is_absolute(string elements, int expectedRow)
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1, 1, 1, false, 300).Replace("</x:ClientData>", elements + "<x:Anchor>5, 0, 19, 0, 7, 0, 23, 0</x:Anchor></x:ClientData>"), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });
        using var wb = new XLWorkbook(ms);
        var sheet = wb.Worksheets.Single();

        sheet.Row(1).InsertRowsAbove(3);

        Assert.AreEqual(expectedRow, sheet.Cell("B5").GetComment().Position.Row);
    }

    [TestCase("")]
    [TestCase("<br>")]
    [Issue("179")]
    public void Comment_does_not_get_the_id_of_an_element_other_than_a_shape(string caption)
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "<v:rect id=\"_x0000_s1\"/><v:group id=\"_x0000_s2\"><v:oval id=\"_x0000_s3\"/>" + Button(4, caption) + "</v:group>", LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        Assert.AreEqual(5, wb.Worksheets.Single().Cell("A1").GetComment().ShapeId);
    }

    [TestCase("")]
    [TestCase("<br>")]
    [Issue("179")]
    public void Comment_does_not_get_the_number_in_the_second_id_of_a_shape(string caption)
    {
        using var ms = CreateWorkbook(ws =>
        {
            var button = Button(5, caption).Replace("id=\"_x0000_s5\"", "id=\"Button_x0020_1\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" o:spid=\"_x0000_s1\"");
            AddVmlPart(ws, button, LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        Assert.AreEqual(2, wb.Worksheets.Single().Cell("A1").GetComment().ShapeId);
    }

    [TestCase(14.4, 14.4)]
    [TestCase(15, 30)]
    [Issue("179")]
    public void Default_position_moves_with_the_cell_after_load(double heightAtCreation, double heightAtSave)
    {
        // The save rounds the row offset. The default row offset depends on the height of the row above the cell.
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.RowHeight = heightAtCreation;
            ws.Cell("B2").CreateComment().SetVisible().AddText("Note");
            if (heightAtSave != heightAtCreation)
                ws.Row(1).Height = heightAtSave;

            wb.SaveAs(ms);
        }

        using var saved = LoadAndSave(ms, ws =>
        {
            ws.Row(1).InsertRowsAbove(30);
            ws.Column(1).InsertColumnsBefore(4);
        });

        var anchor = GetLegacyShapes(saved).Single().Descendants().Single(e => e.Name.LocalName == "Anchor").Value;
        StringAssert.StartsWith("6, 15, 30, ", anchor);
    }

    [Test]
    [Issue("179")]
    public void Shapes_without_row_and_column_belong_to_the_comments_in_file_order()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1025, null, null, false, 150) + Note(1026, null, null, true, 300), LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"), ("B5", "<r><t>b5</t></r>"));
        });

        using var wb = new XLWorkbook(ms);

        Assert.AreEqual(20, wb.Worksheets.Single().Cell("A1").GetComment().Style.Size.Width);
        Assert.AreEqual(40, wb.Worksheets.Single().Cell("B5").GetComment().Style.Size.Width);
        Assert.True(wb.Worksheets.Single().Cell("B5").GetComment().Visible);
    }

    [Test]
    [Issue("179")]
    public void Comment_text_without_runs_stays_after_load_and_save()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Note(1025, 0, 0, false, 150), LegacyDrawingId);
            AddComments(ws, ("A1", "<t>plain _x0041_ text</t>"), ("B5", "<t/><r><t>run</t></r>"));
        });

        using var saved = LoadAndSave(ms);

        using var wb = new XLWorkbook(saved);
        Assert.AreEqual("plain A text", wb.Worksheets.Single().Cell("A1").GetComment().Text);
        Assert.AreEqual("run", wb.Worksheets.Single().Cell("B5").GetComment().Text);
        Assert.AreEqual(1, wb.Worksheets.Single().Cell("B5").GetComment().Count);
    }

    [Test]
    [Issue("179")]
    public void Save_replaces_comment_shapes_with_the_shape_type_of_another_producer()
    {
        // Apache POI uses this shape type for its comments.
        using var ms = CreateWorkbook(ws =>
        {
            var shape = "<v:shapetype id=\"_xssf_cell_comment\"/>" + Note(1025, 0, 0, true, 300).Replace(NoteShapeType, "#_xssf_cell_comment");
            AddVmlPart(ws, shape, LegacyDrawingId);
            AddComments(ws, ("A1", "<r><t>a1</t></r>"));
        });

        using var saved = LoadAndSave(ms);

        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
        using var wb = new XLWorkbook(saved);
        Assert.AreEqual(40, wb.Worksheets.Single().Cell("A1").GetComment().Style.Size.Width);
    }

    [TestCase("XFD1", "16383, 15, 0, 0, 16383, 68, ")]
    [TestCase("XFC1", "16383, 15, 0, 0, 16383, 68, ")]
    [TestCase("A1048576", "1, 15, 1048574, 13, 3, 24, 1048575, 20")]
    [TestCase("XFD1048576", "16383, 15, 1048574, 13, 16383, 68, 1048575, 20")]
    [Issue("179")]
    public void Shape_of_comment_stops_at_the_last_column_and_row(string address, string expectedAnchor)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.RowHeight = 20;
            ws.ColumnWidth = 9;
            ws.Cell(address).CreateComment().AddText("Note");
            wb.SaveAs(ms);
        }

        var anchor = GetLegacyShapes(ms).Single().Descendants().Single(e => e.Name.LocalName == "Anchor").Value;
        StringAssert.Contains(expectedAnchor, anchor);

        using var loaded = new XLWorkbook(ms);
        Assert.True(loaded.Worksheets.Single().Cell(address).HasComment);
    }

    [Test]
    [Issue("179")]
    public void Shape_of_comment_starts_in_its_column_and_row()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.RowHeight = 20;
            ws.Column("XFD").Width = 1;
            ws.Cell("XFD1048576").CreateComment().AddText("Note");
            ws.Row(1048575).Height = 5;
            wb.SaveAs(ms);
        }

        var anchor = GetLegacyShapes(ms).Single().Descendants().Single(e => e.Name.LocalName == "Anchor").Value;
        Assert.AreEqual("16383, 8, 1048574, 5, 16383, 8, 1048575, 20", anchor);
    }

    [TestCase("", false)]
    [TestCase("", true)]
    [TestCase("<br>", false)]
    [TestCase("<br>", true)]
    [Issue("214")]
    public void Comment_does_not_get_the_id_of_a_form_control_on_a_sheet_without_comments(string caption, bool isLoadedComment)
    {
        using var ms = CreateWorkbook(
            ws =>
            {
                if (isLoadedComment)
                    AddComments(ws, ("A1", "<r><t>a1</t></r>"));
            },
            ws =>
            {
                AddVmlPart(ws, Button(1, caption), LegacyDrawingId);
                AddVmlPart(ws, HeaderShape.Replace("/>", " xmlns:o=\"urn:schemas-microsoft-com:office:office\" o:spid=\"_x0000_s2\"/>"), HeaderFooterId);
            });

        using var wb = new XLWorkbook(ms);

        var cell = wb.Worksheets.First().Cell("A1");
        var comment = isLoadedComment ? cell.GetComment() : cell.CreateComment();
        Assert.AreEqual(3, comment.ShapeId);
        Assert.AreEqual(4, wb.Worksheets.Last().Cell("A1").CreateComment().ShapeId);
    }

    [Test]
    [Issue("214")]
    public async Task Time_for_a_new_id_does_not_increase_with_the_number_of_ids()
    {
        var ids = new XLIdManager();
        ids.Add(new[] { 2, 4, 5 });
        ids.Add(7);

        CollectionAssert.AreEqual(new[] { 1, 3, 6, 8, 9 }, Enumerable.Range(0, 5).Select(_ => ids.GetNext()));
        var last = await RunWithTimeLimit(() => Enumerable.Range(0, 400_000).Max(_ => ids.GetNext()));

        Assert.AreEqual(400_009, last);
    }

    // The placeholder {0} is for the shapes.
    [TestCase("<xml{1}>{0}</xml>", "utf-8")]
    [TestCase("<xml{1}>{0}", "utf-8")]
    [TestCase("<xml{1}>{0}<v:sha", "utf-8")]
    [TestCase("<XML{1}>{0}</XML >", "utf-8")]
    [TestCase("<root{1}>{0}</root>", "utf-8")]
    [TestCase("<root{1}>{0}</rootOther></root>", "utf-8")]
    [TestCase("<v:xml{1}>{0}</v:xml>", "utf-8")]
    [TestCase("<v:xml{1}>{0}", "utf-8")]
    [TestCase("<xml{1}>{0}</xml>", "utf-16")]
    [TestCase("<?xml version=\"1.0\" encoding=\"utf-16\"?><xml{1}>{0}</xml>", "utf-16")]
    [TestCase("<?xml version=\"1.0\" encoding=\"utf-16\"?><xml{1}>{0}</xml>", "utf-16BE")]
    [Issue("214")]
    public void Save_with_comments_keeps_the_shapes_of_each_vml_part_that_is_not_valid_xml(string format, string encodingName)
    {
        const string namespaces = " xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"";
        var button = Button(1, "Имя<br>Second");
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "", LegacyDrawingId);
            var encoding = Encoding.GetEncoding(encodingName);
            var text = format.Replace("{1}", namespaces).Replace("{0}", button + Note(2, 1, 1, true, 300));
            using var stream = new MemoryStream(encoding.GetPreamble().Concat(encoding.GetBytes(text)).ToArray());
            ws.GetPartById(LegacyDrawingId).FeedData(stream);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws =>
        {
            Assert.AreEqual((2, true, 40), (ws.Cell("B2").GetComment().ShapeId, ws.Cell("B2").GetComment().Visible, ws.Cell("B2").GetComment().Style.Size.Width));
            ws.Cell("C3").CreateComment().AddText("c3");
        });

        var text = ReadLegacyDrawing(saved);
        StringAssert.Contains(button, text);
        var root = XDocument.Parse(text.Replace("<br>", "").Replace("</rootOther>", "")).Root!;
        CollectionAssert.AreEqual(
            new[] { "_x0000_s1", "_x0000_s2", "_x0000_s3" },
            root.Elements().Where(e => e.Name.LocalName == "shape").Select(e => e.Attribute("id")!.Value));
    }

    [TestCase("<v:shape id=\"_x0000_s9\" type=\"#_x0000_t201\"><v:textbox><div>Text</div>")]
    [TestCase("<v:shape id=\"_x0000_s9\" type=\"#_x0000_t202\"><v:textbox><div>Text</div>")]
    [TestCase("<v:shapetype id=\"_x0000_t202\"><v:path/>")]
    [TestCase("<v:group id=\"_x0000_s9\"><v:shape id=\"_x0000_s8\"></v:shape>")]
    [TestCase("<v:group id=\"_x0000_s9\"><v:shapetype id=\"_x0000_t202\"><v:path/></v:shapetype><v:shape id=\"_x0000_s8\" type=\"#_x0000_t202\"></v:shape>")]
    [TestCase("<v:rect id=\"_x0000_s9\"><v:fill/>")]
    [TestCase("<v:shape id=\"_x0000_s9\" title=\"a>b")]
    [TestCase("</v:group><v:shape id=\"_x0000_s9\"></v:rect>")]
    [Issue("214")]
    public void Save_does_not_put_comments_in_a_shape_that_has_no_end(string incompleteShape)
    {
        const string rootTag = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">";
        var otherShapes = "<v:rect id=\"_x0000_s7\"/>" + Button(1, "First<br>Second");
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "", LegacyDrawingId);
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(rootTag + otherShapes + incompleteShape));
            ws.GetPartById(LegacyDrawingId).FeedData(stream);
        });

        using var saved = LoadAndSave(ms, ws =>
        {
            var comment = ws.Cell("B2").CreateComment().SetVisible();
            comment.AddText("b2");
            comment.Style.Size.SetWidth(50);
        });
        using var savedAgain = LoadAndSave(saved, ws =>
        {
            var comment = ws.Cell("B2").GetComment();
            Assert.AreEqual((true, 50), (comment.Visible, comment.Style.Size.Width));
        });

        foreach (var workbook in new[] { saved, savedAgain })
        {
            var text = ReadLegacyDrawing(workbook);
            StringAssert.StartsWith(rootTag + otherShapes, text);
            var elements = XDocument.Parse(text.Replace("<br>", "")).Root!.Elements().ToList();
            CollectionAssert.AreEquivalent(new[] { "rect", "shape", "shapetype", "shape" }, elements.Select(e => e.Name.LocalName));
            Assert.AreEqual(1, elements.Where(e => e.Name.LocalName == "shape").Count(IsNote));
        }
    }

    [TestCase("<v:textbox><x:ClientData ObjectType=\"Note\"/></v:textbox>", "")]
    [TestCase("<!--<x:ClientData ObjectType=\"Note\"/>-->", "")]
    [TestCase("<v:textbox><x:ClientData ObjectType=\"Note\"/></v:textbox>", "First<br>Second")]
    [TestCase("<!--<x:ClientData ObjectType=\"Note\"/>-->", "First<br>Second")]
    [Issue("214")]
    public void Shape_is_a_comment_only_if_the_client_data_is_its_child(string content, string caption)
    {
        // The part with the line break is not valid XML.
        var textBox = $"<v:shape id=\"_x0000_s2\" type=\"{NoteShapeType}\" style=\"width:300pt;height:60pt\">{content}</v:shape>";
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Button(1, caption) + textBox, LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => Assert.AreEqual(19.2, ws.Cell("B2").GetComment().Style.Size.Width));

        var text = ReadLegacyDrawing(saved);
        StringAssert.Contains("_x0000_s2\"", text);
        Assert.AreEqual(2, text.Split("ObjectType=\"Note\"").Length - 1);
    }

    [TestCase("")]
    [TestCase("First<br>Second")]
    [Issue("214")]
    public void Client_data_in_an_xml_comment_does_not_hide_the_client_data_of_a_comment(string caption)
    {
        // The part with the line break is not valid XML.
        var note = $"<v:shape id=\"_x0000_s2\" type=\"{NoteShapeType}\" style=\"width:300pt;height:60pt\"><!--<x:ClientData ObjectType=\"Rect\"/>-->" +
                   "<x:ClientData ObjectType=\"Note\"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Button(1, caption) + note, LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => Assert.AreEqual(40, ws.Cell("B2").GetComment().Style.Size.Width));

        Assert.AreEqual(1, ReadLegacyDrawing(saved).Split("ObjectType=\"Note\"").Length - 1);
    }

    [Test]
    [Issue("214")]
    public void Second_root_element_keeps_the_size_of_a_comment()
    {
        var note = $"<v:shape id=\"_x0000_s2\" type=\"{NoteShapeType}\" style=\"width:300pt;height:60pt\">" +
                   "<x:ClientData ObjectType=\"Note\"><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
        var rectangle = $"<v:rect id=\"_x0000_s3\" type=\"{NoteShapeType}\"><x:ClientData ObjectType=\"Note\"/></v:rect>";
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, Button(1, "") + "<xml>" + note + rectangle + "</xml>", LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").GetComment().Style.Size.Width = 70);
        using var savedAgain = LoadAndSave(saved, ws => Assert.AreEqual(70, ws.Cell("B2").GetComment().Style.Size.Width, 0.1));

        // The rectangle is not a comment, so it stays with its client data.
        var text = ReadLegacyDrawing(savedAgain);
        Assert.AreEqual(2, text.Split("ObjectType=\"Note\"").Length - 1);
        StringAssert.Contains("_x0000_s1\"", text);
        StringAssert.Contains("_x0000_s3\"", text);
    }

    [Test]
    [Issue("214")]
    public void Save_with_comments_replaces_vml_part_that_has_only_an_empty_root_element()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "", LegacyDrawingId);
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes("<v:xml/>"));
            ws.GetPartById(LegacyDrawingId).FeedData(stream);
        });

        using var saved = LoadAndSave(ms, ws => ws.Cell("B2").CreateComment().AddText("b2"));

        Assert.AreEqual(1, GetLegacyShapes(saved).Count(IsNote));
    }

    [Test]
    [Issue("214")]
    public void Save_with_comments_replaces_vml_part_without_a_tag()
    {
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, "", LegacyDrawingId);
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes("text")))
                ws.GetPartById(LegacyDrawingId).FeedData(stream);

            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms);

        Assert.True(IsNote(GetLegacyShapes(saved).Single()));
    }

    [TestCase("", "", false)]
    [TestCase("", "", true)]
    [TestCase("", "<x:ClientData ObjectType=\"Rect\"/>", true)]
    [TestCase("<br>", "", false)]
    [TestCase("<br>", "", true)]
    [TestCase("<br>", "<x:ClientData ObjectType=\"Rect\"/>", true)]
    [Issue("214")]
    public void Save_keeps_text_box_that_is_not_a_comment(string caption, string clientData, bool hasComment)
    {
        const string shapeType = "<v:shapetype id=\"_x0000_t202\" path=\"m,l,21600r21600,l21600,xe\"/>";
        var textBox = $"<v:shape id=\"T\" type=\"{NoteShapeType}\"><v:textbox/>{clientData}</v:shape>";
        using var ms = CreateWorkbook(ws =>
        {
            AddVmlPart(ws, shapeType + Button(1, caption) + textBox + Note(2, 1, 1, true, 300), LegacyDrawingId);
            AddComments(ws, ("B2", "<r><t>b2</t></r>"));
        });

        using var saved = LoadAndSave(ms, ws =>
        {
            Assert.AreEqual((2, 40), (ws.Cell("B2").GetComment().ShapeId, ws.Cell("B2").GetComment().Style.Size.Width));
            if (!hasComment)
                ws.Cell("B2").GetComment().Delete();
        });

        var root = XDocument.Parse(ReadLegacyDrawing(saved).Replace("<br>", "")).Root!;
        CollectionAssert.AreEquivalent(
            hasComment ? new[] { "_x0000_t202", "_x0000_s1", "T", "_x0000_s2" } : new[] { "_x0000_t202", "_x0000_s1", "T" },
            root.Elements().Select(e => e.Attribute("id")!.Value));
    }

    /// <summary>
    /// Fail after some seconds. A search with a time that increases with the square of the length needs minutes.
    /// </summary>
    private static Task<T> RunWithTimeLimit<T>(Func<T> search)
    {
        return Task.Run(search).WaitAsync(TimeSpan.FromSeconds(30));
    }

    private static string Button(int id, string caption)
    {
        return $"<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t201\"><v:textbox><div>{caption}</div></v:textbox><x:ClientData ObjectType=\"Button\"/></v:shape>";
    }

    private static string Note(int id, int? row, int? column, bool visible, int width)
    {
        var cell = $"<x:Row>{row}</x:Row><x:Column>{column}</x:Column>";
        return $"<v:shape id=\"_x0000_s{id}\" type=\"{NoteShapeType}\" style=\"width:{width}pt;height:60pt\"><x:ClientData ObjectType=\"Note\">{(row is null ? "" : cell)}{(visible ? "<x:Visible/>" : "")}</x:ClientData></v:shape>";
    }

    private static MemoryStream CreateWorkbook(params Action<WorksheetPart>[] edits)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            foreach (var _ in edits)
                wb.AddWorksheet().Cell("A1").Value = 1;

            wb.SaveAs(ms);
        }

        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var workbookPart = document.WorkbookPart!;
            var sheets = workbookPart.Workbook!.Sheets!.Elements<Sheet>().ToList();
            for (var i = 0; i < edits.Length; i++)
                edits[i]((WorksheetPart)workbookPart.GetPartById(sheets[i].Id!.Value!));
        }

        return ms;
    }

    private static void AddVmlPart(WorksheetPart worksheetPart, string shapes, string relId)
    {
        var part = worksheetPart.AddNewPart<VmlDrawingPart>(relId);
        var vml = $"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">{shapes}</xml>";
        using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(vml)))
            part.FeedData(stream);

        // AddChild puts the element at its position in the schema.
        if (relId == HeaderFooterId)
            worksheetPart.Worksheet!.AddChild(new LegacyDrawingHeaderFooter { Id = relId });
        else
            worksheetPart.Worksheet!.AddChild(new LegacyDrawing { Id = relId });
    }

    private static void AddComments(WorksheetPart worksheetPart, params (string Reference, string Text)[] comments)
    {
        var part = worksheetPart.AddNewPart<WorksheetCommentsPart>();
        var list = string.Concat(comments.Select(c => $"<comment ref=\"{c.Reference}\" authorId=\"0\"><text>{c.Text}</text></comment>"));
        var xml = $"<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors><author>Author</author></authors><commentList>{list}</commentList></comments>";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(stream);
    }

    private static MemoryStream LoadAndSave(MemoryStream input, Action<IXLWorksheet> edit = null)
    {
        using var wb = new XLWorkbook(input);
        edit?.Invoke(wb.Worksheets.Single());
        var output = new MemoryStream();
        wb.SaveAs(output);
        return output;
    }

    private static string ReadLegacyDrawing(MemoryStream workbook)
    {
        using var document = SpreadsheetDocument.Open(workbook, false);
        using var reader = new StreamReader(document.WorkbookPart!.WorksheetParts.Single().GetPartById(LegacyDrawingId).GetStream());
        return reader.ReadToEnd();
    }

    private static XElement[] GetLegacyShapes(MemoryStream workbook)
    {
        string relId;
        using (var document = SpreadsheetDocument.Open(workbook, false))
            relId = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Elements<LegacyDrawing>().Single().Id!.Value;

        return GetShapes(workbook, relId);
    }

    private static XElement[] GetShapes(MemoryStream workbook, string relId)
    {
        using var document = SpreadsheetDocument.Open(workbook, false);
        return ReadShapes(document.WorkbookPart!.WorksheetParts.Single().GetPartById(relId));
    }

    private static XElement[] ReadShapes(OpenXmlPart vmlPart)
    {
        using var stream = vmlPart.GetStream();
        return XDocument.Load(stream).Root!.Elements().Where(e => e.Name.LocalName == "shape").ToArray();
    }

    private static bool IsNote(XElement shape)
    {
        return shape.Attribute("type")!.Value == NoteShapeType;
    }

    private static void AssertElementOrder(MemoryStream workbook)
    {
        using var document = SpreadsheetDocument.Open(workbook, false);
        var names = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.ChildElements.Select(e => e.LocalName).ToList();
        Assert.AreEqual(names.IndexOf("legacyDrawing") + 1, names.IndexOf("legacyDrawingHF"));
    }
}
