using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using Drawing = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Tests.Excel.Loading;

/// <summary>
/// Tests of valid content that Excel or another program writes, but ClosedXML does not write.
/// </summary>
[Issue("181")]
internal class OtherProducerTests
{
    private const string WorkbookPart = "xl/workbook.xml";
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string StylesPart = "xl/styles.xml";
    private const string TablePart = "xl/tables/table1.xml";
    private const string CustomPropertiesPart = "docProps/custom.xml";
    private const string PrintArea = "_xlnm.Print_Area";

    #region Chart sheet

    [Test]
    public void Sheet_added_after_load_does_not_get_id_of_chart_sheet()
    {
        using var file = CreateFileWithChartSheet(position: 1);
        using var wb = new XLWorkbook(file);
        wb.AddWorksheet("New").Cell("A1").Value = "new";
        wb.AddWorksheet("First", 1);

        using var saved = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(saved, false))
        {
            var sheets = document.WorkbookPart.Workbook.Sheets.Elements<Sheet>().ToList();
            Assert.AreEqual(new[] { "First", "S1", "Chart1", "New" }, sheets.Select(s => s.Name.Value).ToArray());
            Assert.AreEqual(4, sheets.Select(s => s.SheetId.Value).Distinct().Count());
            Assert.IsInstanceOf<ChartsheetPart>(document.WorkbookPart.GetPartById(sheets[2].Id));
        }

        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual("new", reloaded.Worksheet("New").Cell("A1").Value);
    }

    [Test]
    public void Worksheet_cannot_have_name_of_chart_sheet()
    {
        using var file = CreateFileWithChartSheet(position: 1, chartSheetName: "Sheet2");
        using var wb = new XLWorkbook(file);

        Assert.Throws<ArgumentException>(() => wb.AddWorksheet("sheet2"));
        Assert.Throws<ArgumentException>(() => wb.AddWorksheet("Sheet2", 1));
        Assert.Throws<ArgumentException>(() => wb.Worksheet("S1").Name = "Sheet2");
        Assert.AreEqual("S1", wb.Worksheets.Single().Name);
        Assert.AreEqual("Sheet3", wb.AddWorksheet().Name);
    }

    [Test]
    [Issue("20")]
    public void Sheet_functions_count_chart_sheet()
    {
        using var file = CreateFileWithChartSheet(position: 0);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual(2, ws.Evaluate("SHEET()"));
        Assert.AreEqual(2, ws.Evaluate("SHEET(A1)"));
        Assert.AreEqual(1, ws.Evaluate("SHEET(\"chart1\")"));
        Assert.AreEqual(2, ws.Evaluate("SHEETS()"));

        // The result with a chart sheet in the range is recorded in Excel 16 for Windows. The other results are not recorded.
        wb.AddWorksheet("S0", 1).Cell("A1").Value = 4;
        ws.Cell("A1").Value = 2;
        Assert.AreEqual(3, ws.Evaluate("SHEETS(S0:S1!A1)"));
        Assert.AreEqual(6, ws.Evaluate("SUM(S0:S1!A1)"));
        Assert.AreEqual(1, ws.Evaluate("SHEETS(S1:S1!A1)"));
        Assert.AreEqual(1, ws.Evaluate("SHEETS(A1)"));
    }

    [Test]
    public void File_with_same_name_of_worksheet_and_chart_sheet_loads()
    {
        using var file = CreateFileWithChartSheet(position: 1, chartSheetName: "S1");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("S1").Name = "s1";
        Assert.AreEqual("s1", wb.Worksheets.Single().Name);
    }

    // Rate is also a function. A save adds the prefix of a function only if no sheet has a defined name with this text.
    [TestCase("Rate", "ISNUMBER(Rate)")]
    [TestCase("Other", "ISNUMBER(_xleta.Rate)")]
    [Issue("338")]
    public void Defined_name_with_scope_of_chart_sheet_has_priority_over_a_function(string name, string expected)
    {
        using var file = CreateFileWithChartSheet(position: 0);
        PackageEditor.Edit(file, WorkbookPart, xml => AddDefinedNames(xml,
            $"""<definedName name="{name}" localSheetId="0">5</definedName><definedName name="Test">ISNUMBER(Rate)</definedName>"""));
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        using var savedWb = new XLWorkbook(saved);
        Assert.AreEqual(expected, savedWb.DefinedNames.DefinedName("Test").RefersTo);
    }

    [Test]
    public void Defined_name_with_scope_of_chart_sheet_is_kept()
    {
        using var file = CreateFileWithChartSheet(position: 0);
        PackageEditor.Edit(file, WorkbookPart, xml => AddDefinedNames(xml,
            """<definedName name="Other" comment="Text" hidden="1" localSheetId="0">'S1'!$B$2</definedName>""" +
            """<definedName name="_xlnm.Print_Area" localSheetId="0">'S1'!$A$1:$B$2</definedName>""" +
            """<definedName name="Name" localSheetId="1">'S1'!$C$3</definedName>"""));
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual(new[] { "Name" }, ws.DefinedNames.Select(n => n.Name).ToArray());
        Assert.IsEmpty(wb.DefinedNames);
        Assert.IsEmpty(ws.PageSetup.PrintAreas);

        // The formula follows the changes of the sheet.
        ws.Name = "Data";
        ws.Row(1).InsertRowsAbove(1);
        wb.AddWorksheet("First", 1);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[]
        {
            """<definedName name="Name" localSheetId="2">Data!$C$4</definedName>""",
            """<definedName name="Other" comment="Text" localSheetId="1" hidden="1">Data!$B$3</definedName>""",
            """<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$2:$B$3</definedName>""",
        }, PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));

        ws.Delete();
        using var savedWithoutSheet = PackageEditor.Save(wb);
        StringAssert.Contains("#REF!", PackageEditor.ReadElements(savedWithoutSheet, WorkbookPart, "definedName")[0]);
    }

    [Test]
    [Issue("220")]
    public void Workbook_from_template_has_no_chart_sheet([Values(0, 1)] int position, [Values] bool isActive)
    {
        using var file = CreateFileWithChartSheet(position);
        PackageEditor.Edit(file, WorkbookPart, xml =>
        {
            xml = AddDefinedNames(xml, $"""<definedName name="Name" localSheetId="{1 - position}">'S1'!$C$3</definedName><definedName name="Other" localSheetId="{position}">'S1'!$C$3</definedName>""");
            return ReplaceElement(xml, "workbookView", $"""<x:workbookView activeTab="{(isActive ? position : 1 - position)}"/>""");
        });
        using var template = new TemporaryFile();
        File.WriteAllBytes(template.Path, file.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(template.Path);
        wb.AddWorksheet("Chart1").Cell("A1").Value = 1;
        using var saved = PackageEditor.Save(wb);

        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(new[] { ("S1", 1), ("Chart1", 2) }, reloaded.Worksheets.Select(ws => (ws.Name, ws.Position)).ToArray());
        Assert.True(reloaded.Worksheet("S1").TabActive);
        Assert.AreEqual("Name", reloaded.Worksheet("S1").DefinedNames.Single().Name);
        Assert.IsEmpty(reloaded.Worksheet("Chart1").DefinedNames);
    }

    [Test]
    [Issue("220")]
    public void Workbook_from_template_with_only_visible_chart_sheet_has_a_visible_sheet()
    {
        using var file = CreateFileWithChartSheet(0);
        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace("name=\"S1\"", "name=\"S1\" state=\"hidden\""));
        using var template = new TemporaryFile();
        File.WriteAllBytes(template.Path, file.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(template.Path);

        Assert.AreEqual(XLWorksheetVisibility.Visible, wb.Worksheet("S1").Visibility);
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(PackageEditor.ReadElements(saved, WorkbookPart, "sheet").Where(sheet => sheet.Contains("hidden")));
    }

    #endregion Chart sheet

    #region Print area

    [TestCase("OFFSET('S1'!$A$1,0,0,5,2)")]
    [TestCase("MyArea")]
    [TestCase("'S1'!MyArea")]
    [TestCase("'S1'!$A$1:$B$2,MyArea")]
    [TestCase("[1]Sheet1!$A$1:$B$2")]
    // The column YTD is after the last column XFD, so this text is a name.
    [TestCase("YTD2024")]
    [TestCase("S1!YTD2024")]
    [TestCase("'S1'!YTD2024")]
    public void Print_area_with_formula_is_kept(string formula)
    {
        using var file = CreateFileWithDefinedNames(
            $"""<definedName name="_xlnm.Print_Area" localSheetId="0">{formula}</definedName>""" +
            """<definedName name="MyArea">'S1'!$A$1:$B$5</definedName><definedName name="YTD2024">'S1'!$A$1:$B$5</definedName>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.IsEmpty(ws.PageSetup.PrintAreas);
        Assert.AreEqual(formula, ws.DefinedNames.DefinedName(PrintArea).RefersTo);

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(
            $"""<definedName name="_xlnm.Print_Area" localSheetId="0">{formula}</definedName>""",
            PackageEditor.ReadElements(saved, WorkbookPart, "definedName").First());
        Assert.False(PackageEditor.Read(saved, "docProps/app.xml").Value.Contains(PrintArea));
    }

    [TestCase("YTD2024")]
    [TestCase("A1048577")]
    public void Name_that_looks_like_an_address_outside_of_the_sheet_gives_its_range(string name)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add(name, ws.Range("A1:B5"));
        Assert.AreEqual("A1:B5", ws.Range(name).RangeAddress.ToStringRelative());
    }

    [Test]
    public void Print_area_with_formula_can_be_replaced()
    {
        using var file = CreateFileWithDefinedNames("""<definedName name="_xlnm.Print_Area" localSheetId="0">OFFSET('S1'!$A$1,0,0,5,2)</definedName>""");
        var addMethods = new Action<IXLWorksheet>[]
        {
            ws => ws.PageSetup.PrintAreas.Add("A1:B2"),
            ws => ws.PageSetup.PrintAreas.Add("A1", "B2"),
            ws => ws.PageSetup.PrintAreas.Add(1, 1, 2, 2),
            ws => ws.PageSetup.PrintAreas.Add(ws.Cell("A1").Address, ws.Cell("B2").Address),
        };
        foreach (var add in addMethods)
        {
            file.Position = 0;
            using var wb = new XLWorkbook(file);
            add(wb.Worksheet("S1"));
            using var saved = PackageEditor.Save(wb);
            Assert.AreEqual(
                new[] { """<definedName name="_xlnm.Print_Area" localSheetId="0">'S1'!$A$1:$B$2</definedName>""" },
                PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));
        }

        file.Position = 0;
        using (var wb = new XLWorkbook(file))
        {
            wb.Worksheet("S1").PageSetup.PrintAreas.Clear();
            using var saved = PackageEditor.Save(wb);
            Assert.IsEmpty(PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));
        }
    }

    [TestCase("'S1'!$A$1:$B$2,'S1'!$D:$E", "A1:B2,D:E")]
    [TestCase("'S1'!$1:$3", "1:3")]
    [TestCase("'S1'!$C$3", "C3:C3")]
    [TestCase("'S1'!#REF!,'S1'!$A$1:$B$2", "A1:B2")]
    [TestCase("#REF!", "")]
    [TestCase("$A$1:$B$2", "")]
    public void Print_area_with_references_gives_ranges(string formula, string expected)
    {
        using var file = CreateFileWithDefinedNames($"""<definedName name="_xlnm.Print_Area" localSheetId="0">{formula}</definedName>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual(expected, string.Join(',', ws.PageSetup.PrintAreas.Select(a => a.RangeAddress.ToStringRelative())));
        Assert.IsEmpty(ws.DefinedNames);
    }

    [Test]
    public void Print_area_with_structured_reference_is_kept()
    {
        using var file = CreateFile(ws => ws.Cell("A1").InsertTable(new[] { new { Name = "a", Age = 1 } }, "Data"));
        PackageEditor.Edit(file, WorkbookPart, xml => AddDefinedNames(xml, """<definedName name="_xlnm.Print_Area" localSheetId="0">Data[Name]</definedName>"""));

        using var wb = new XLWorkbook(file);
        Assert.IsEmpty(wb.Worksheet("S1").PageSetup.PrintAreas);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(
            new[] { """<definedName name="_xlnm.Print_Area" localSheetId="0">Data[Name]</definedName>""" },
            PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));
    }

    [TestCase("$A$1:$B$2,$D$1:$E$2", "")]
    [TestCase("OFFSET($A$1,0,0,5,2)", "")]
    [TestCase("OFFSET('S1'!$A$1", "")]
    [TestCase("'S1'!$A$1:$B$2,$D$1,$E$2", "A1:B2")]
    // An older version of ClosedXML writes this text after a delete of a part of a print area.
    [TestCase("S1!#REF!:$C$1", "")]
    [TestCase("S1!#REF!:$C$1,S1!$A$1:$B$2", "A1:B2")]
    public void Print_area_that_is_not_a_valid_name_does_not_stop_load(string formula, string expected)
    {
        using var file = CreateFileWithDefinedNames($"""<definedName name="_xlnm.Print_Area" localSheetId="0">{formula}</definedName>""");
        using var wb = new XLWorkbook(file);
        AssertAreas(wb);
        using var saved = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(saved);
        AssertAreas(reloaded);

        void AssertAreas(XLWorkbook workbook)
        {
            var ws = workbook.Worksheet("S1");
            Assert.AreEqual(expected, string.Join(',', ws.PageSetup.PrintAreas.Select(a => a.RangeAddress.ToStringRelative())));
            Assert.IsEmpty(ws.DefinedNames);
        }
    }

    [TestCase("S1!$A$1:$ZZZ$5")]
    [TestCase("S1!$A$1:$B$1048577")]
    [TestCase("S1!$A:$ZZZ")]
    [TestCase("S1!$1:$1048577")]
    [TestCase("S1!$A$0")]
    public void Area_outside_of_sheet_does_not_stop_load(string area)
    {
        using var file = CreateFileWithDefinedNames(
            $"""<definedName name="_xlnm.Print_Area" localSheetId="0">{area},S1!$A$1:$B$2</definedName>""" +
            $"""<definedName name="_xlnm.Print_Titles" localSheetId="0">{area},S1!$1:$2</definedName>""");
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(0, wb.Worksheet("S1").PageSetup.PrintAreas.Count(a => a.RangeAddress.ToStringRelative() != "A1:B2"));
        using var saved = PackageEditor.Save(wb);
        Assert.DoesNotThrow(() => new XLWorkbook(saved).Dispose());
    }

    [Test]
    public void Name_with_scope_of_sheet_has_priority_for_print_settings([Values] bool isOwnNameFirst, [Values] bool isFormula)
    {
        var ownArea = isFormula ? "OFFSET('S2'!$A$1,0,0,5,2)" : "'S2'!$C$3:$D$4";
        var ownTitles = isFormula ? "OFFSET('S2'!$1:$1,0,0,2)" : "'S2'!$5:$6";

        // The names of S1 refer to S2, and no sheet has the index 7.
        var otherNames =
            """<definedName name="_xlnm.Print_Area" localSheetId="0">'S2'!$A$1:$B$2</definedName>""" +
            """<definedName name="_xlnm.Print_Titles" localSheetId="0">'S2'!$1:$2</definedName>""" +
            """<definedName name="_xlnm.Print_Area" localSheetId="7">'S2'!$A$1:$B$3</definedName>""" +
            """<definedName name="_xlnm.Print_Titles" localSheetId="7">'S2'!$1:$3</definedName>""";
        var ownNames =
            $"""<definedName name="_xlnm.Print_Area" localSheetId="1">{ownArea}</definedName>""" +
            $"""<definedName name="_xlnm.Print_Titles" localSheetId="1">{ownTitles}</definedName>""";

        using var file = CreateFile(ws => ws.Workbook.AddWorksheet("S2"));
        PackageEditor.Edit(file, WorkbookPart, xml => AddDefinedNames(xml, isOwnNameFirst ? ownNames + otherNames : otherNames + ownNames));
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(
            new[]
            {
                $"""<definedName name="_xlnm.Print_Area" localSheetId="1">{ownArea}</definedName>""",
                $"""<definedName name="_xlnm.Print_Titles" localSheetId="1">{ownTitles.Replace("'S2'!$5:$6", "'S2'!5:6")}</definedName>""",
            },
            PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));
    }

    [Test]
    public void Save_writes_one_print_area_for_two_names_with_same_scope([Values] bool isFormulaFirst)
    {
        const string formula = """<definedName name="_xlnm.Print_Area" localSheetId="0">OFFSET('S1'!$A$1,0,0,5,2)</definedName>""";
        const string area = """<definedName name="_xlnm.Print_Area" localSheetId="0">'S1'!$A$1:$B$2</definedName>""";
        using var file = CreateFileWithDefinedNames(isFormulaFirst ? formula + area : area + formula);
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { area }, PackageEditor.ReadElements(saved, WorkbookPart, "definedName"));
    }

    [TestCase("3")]
    [TestCase("4294967295")]
    public void Name_with_wrong_sheet_index_does_not_stop_load(string index)
    {
        using var file = CreateFileWithDefinedNames(
            $"""<definedName name="Lost" localSheetId="{index}">'S1'!$A$1</definedName><definedName name="Kept" localSheetId="0">'S1'!$A$1</definedName>""");
        using var wb = new XLWorkbook(file);
        Assert.IsEmpty(wb.DefinedNames);
        Assert.AreEqual(new[] { "Kept" }, wb.Worksheet("S1").DefinedNames.Select(n => n.Name).ToArray());
    }

    [Test]
    public void Print_settings_with_wrong_sheet_index_do_not_stop_load()
    {
        using var file = CreateFileWithDefinedNames(
            """<definedName name="_xlnm.Print_Area" localSheetId="3">'S1'!$A$1:$B$2</definedName>""" +
            """<definedName name="_xlnm.Print_Area" localSheetId="4">MyArea</definedName>""" +
            """<definedName name="_xlnm.Print_Titles" localSheetId="3">'S1'!$1:$2</definedName>""" +
            """<definedName name="_xlnm.Print_Titles" localSheetId="4">MyTitles</definedName>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual("A1:B2", ws.PageSetup.PrintAreas.Single().RangeAddress.ToStringRelative());
        Assert.AreEqual((1, 2), (ws.PageSetup.FirstRowToRepeatAtTop, ws.PageSetup.LastRowToRepeatAtTop));
        Assert.IsEmpty(ws.DefinedNames);
    }

    [Test]
    public void Print_area_of_chart_sheet_that_is_not_a_valid_name_does_not_stop_load()
    {
        using var file = CreateFileWithChartSheet(position: 0);
        PackageEditor.Edit(file, WorkbookPart, xml => AddDefinedNames(xml, """<definedName name="_xlnm.Print_Area" localSheetId="0">$A$1:$B$2</definedName>"""));
        Assert.DoesNotThrow(() => new XLWorkbook(file).Dispose());
    }

    [TestCase("OFFSET('S1'!$1:$1,0,0,2)")]
    [TestCase("MyTitles")]
    [TestCase("'S1'!MyTitles")]
    [TestCase("'S1'!$1:$2,MyTitles")]
    public void Print_titles_with_formula_are_kept(string formula)
    {
        using var file = CreateFileWithDefinedNames(
            $"""<definedName name="_xlnm.Print_Titles" localSheetId="0">{formula}</definedName><definedName name="MyTitles">'S1'!$A:$B</definedName>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual((0, 0), (ws.PageSetup.FirstRowToRepeatAtTop, ws.PageSetup.FirstColumnToRepeatAtLeft));

        using (var saved = PackageEditor.Save(wb))
        {
            Assert.AreEqual(
                $"""<definedName name="_xlnm.Print_Titles" localSheetId="0">{formula}</definedName>""",
                PackageEditor.ReadElements(saved, WorkbookPart, "definedName").First());
            Assert.False(PackageEditor.Read(saved, "docProps/app.xml").Value.Contains("_xlnm"));
        }

        ws.PageSetup.SetRowsToRepeatAtTop(1, 3);
        using var changed = PackageEditor.Save(wb);
        Assert.AreEqual(
            """<definedName name="_xlnm.Print_Titles" localSheetId="0">'S1'!1:3</definedName>""",
            PackageEditor.ReadElements(changed, WorkbookPart, "definedName").First());
    }

    [TestCase("'S1'!$A:$B,'S1'!$2:$3", 1, 2)]
    [TestCase("'S1'!$2:$3", 0, 2)]
    [TestCase("S1!$3:$2,S1!$B:$A", 1, 2)]
    [TestCase("'S1'!#REF!,'S1'!$A:$B", 1, 0)]
    [TestCase("'S1'!$A:$B,$2:$3", 1, 0)]
    [TestCase("#REF!", 0, 0)]
    public void Print_titles_with_references_set_rows_and_columns(string formula, int firstColumn, int firstRow)
    {
        using var file = CreateFileWithDefinedNames($"""<definedName name="_xlnm.Print_Titles" localSheetId="0">{formula}</definedName>""");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual((firstColumn, firstRow), (ws.PageSetup.FirstColumnToRepeatAtLeft, ws.PageSetup.FirstRowToRepeatAtTop));
        Assert.IsEmpty(ws.DefinedNames);
    }

    #endregion Print area

    #region Styles

    [Test]
    public void Pivot_table_style_with_format_is_kept()
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, StylesPart, _ => CreateStyles("",
            """
            <dxfs count="1"><dxf><font><b/></font></dxf></dxfs>
            <tableStyles count="1"><tableStyle name="MyPivot" table="0" count="1"><tableStyleElement type="headerRow" dxfId="0"/></tableStyle></tableStyles>
            """));
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(
            new[] { """<tableStyle name="MyPivot" table="0" count="1"><tableStyleElement type="headerRow" dxfId="0" /></tableStyle>""" },
            PackageEditor.ReadElements(saved, StylesPart, "tableStyle"));
        Assert.AreEqual(1, PackageEditor.ReadElements(saved, StylesPart, "dxf").Length);
    }

    [TestCase(1, "RowLevel_1", 0)]
    [TestCase(1, "RowLevel_3", 2)]
    [TestCase(1, "RowLevel_7", 6)]
    [TestCase(2, "ColLevel_1", 0)]
    [TestCase(2, "ColLevel_3", 2)]
    [TestCase(2, "ColLevel_7", 6)]
    public void Level_of_outline_style_does_not_change(int builtinId, string name, int level)
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, StylesPart, _ => CreateStyles($"""<cellStyle name="{name}" xfId="1" builtinId="{builtinId}" iLevel="{level}"/>""", ""));
        AssertLevel(file, level);
    }

    [Test]
    public void Outline_style_without_level_is_first_level()
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, StylesPart, _ => CreateStyles("""<cellStyle name="RowLevel_1" xfId="1" builtinId="1"/>""", ""));
        AssertLevel(file, 0);
    }

    private static void AssertLevel(MemoryStream file, int level)
    {
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(saved, false))
        {
            var style = document.WorkbookPart.WorkbookStylesPart.Stylesheet.CellStyles.Elements<CellStyle>().Single(s => s.Name != "Normal");
            Assert.AreEqual(level, style.OutlineLevel.Value);
        }

        Assert.DoesNotThrow(() => new XLWorkbook(saved).Dispose());
    }

    private static string CreateStyles(string cellStyles, string end)
    {
        return $"""
            <styleSheet xmlns="{PackageEditor.Main}">
            <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
            <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
            <borders count="1"><border/></borders>
            <cellStyleXfs count="2"><xf/><xf/></cellStyleXfs>
            <cellXfs count="1"><xf xfId="0"/></cellXfs>
            <cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/>{cellStyles}</cellStyles>
            {end}
            </styleSheet>
            """;
    }

    #endregion Styles

    #region Custom properties

    [TestCase("<vt:i1>-5</vt:i1>", -5d)]
    [TestCase("<vt:i2>5</vt:i2>", 5d)]
    [TestCase("<vt:i4>5</vt:i4>", 5d)]
    [TestCase("<vt:i8>5</vt:i8>", 5d)]
    [TestCase("<vt:int>5</vt:int>", 5d)]
    [TestCase("<vt:ui1>5</vt:ui1>", 5d)]
    [TestCase("<vt:ui2>5</vt:ui2>", 5d)]
    [TestCase("<vt:ui4>5</vt:ui4>", 5d)]
    [TestCase("<vt:ui8>5</vt:ui8>", 5d)]
    [TestCase("<vt:uint>5</vt:uint>", 5d)]
    [TestCase("<vt:r4>1.5</vt:r4>", 1.5)]
    [TestCase("<vt:r8>1.5</vt:r8>", 1.5)]
    [TestCase("<vt:decimal>1.5</vt:decimal>", 1.5)]
    [TestCase("<vt:lpstr>text</vt:lpstr>", "text")]
    [TestCase("<vt:lpwstr>12</vt:lpwstr>", "12")]
    [TestCase("<vt:bstr>text</vt:bstr>", "text")]
    [TestCase("<vt:bool>1</vt:bool>", true)]
    [TestCase("<vt:bool>false</vt:bool>", false)]
    public void Custom_property_keeps_type_and_value(string xml, object expected)
    {
        using var file = CreateFileWithCustomProperty(xml);
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(expected, wb.CustomProperty("Prop").Value);
        wb.CustomProperty("Prop").Name = "Renamed";

        using var saved = PackageEditor.Save(wb);
        var property = PackageEditor.Read(saved, CustomPropertiesPart).Elements().Single();
        Assert.AreEqual("Renamed", property.Attribute("name")!.Value);
        Assert.AreEqual(xml, $"<vt:{property.Elements().Single().Name.LocalName}>{property.Value}</vt:{property.Elements().Single().Name.LocalName}>");
    }

    [TestCase("2020-01-02T03:04:05Z", 0)]
    [TestCase("2020-01-02T03:04:05.123Z", 123)]
    [TestCase("2020-01-02T05:04:05.5+02:00", 500)]
    public void Custom_property_with_time_keeps_text(string text, int milliseconds)
    {
        using var file = CreateFileWithCustomProperty($"<vt:filetime>{text}</vt:filetime>");
        using var wb = new XLWorkbook(file);
        var expected = new DateTime(2020, 1, 2, 3, 4, 5, milliseconds, DateTimeKind.Utc);
        Assert.AreEqual(expected, wb.CustomProperty("Prop").GetValue<DateTime>().ToUniversalTime());

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(text, PackageEditor.Read(saved, CustomPropertiesPart).Value);
    }

    [TestCase("True", true)]
    [TestCase("FALSE", false)]
    public void Boolean_custom_property_ignores_case(string text, bool expected)
    {
        using var file = CreateFileWithCustomProperty($"<vt:bool>{text}</vt:bool>");
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(expected, wb.CustomProperty("Prop").Value);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(expected ? "true" : "false", PackageEditor.Read(saved, CustomPropertiesPart).Value);
    }

    [Test]
    public void Changed_custom_property_gets_new_value()
    {
        using var file = CreateFileWithCustomProperty("<vt:i4>5</vt:i4>");
        using var wb = new XLWorkbook(file);
        wb.CustomProperty("Prop").Value = "text";
        using var saved = PackageEditor.Save(wb);
        var value = PackageEditor.Read(saved, CustomPropertiesPart).Elements().Elements().Single();
        Assert.AreEqual(("lpwstr", "text"), (value.Name.LocalName, value.Value));
    }

    [TestCase("""<vt:vector size="1" baseType="i4"><vt:i4>5</vt:i4></vt:vector>""")]
    [TestCase("<vt:i4>text</vt:i4>")]
    public void Custom_property_without_a_supported_value_is_kept(string xml)
    {
        using var file = CreateFileWithCustomProperty(xml);
        using var wb = new XLWorkbook(file);
        Assert.IsEmpty(wb.CustomProperties);

        // The file has an invalid integer, so the validation can't be used.
        using var saved = PackageEditor.Save(wb, validate: false);
        Assert.AreEqual(1, PackageEditor.Read(saved, CustomPropertiesPart).Elements().Count());
        Assert.False(PackageEditor.Read(saved, CustomPropertiesPart).Elements().Elements().Single().IsEmpty);

        wb.CustomProperties.Add("Prop", 7);
        using var replaced = PackageEditor.Save(wb);
        Assert.AreEqual("7", PackageEditor.Read(replaced, CustomPropertiesPart).Value);

        wb.CustomProperties.Delete("Prop");
        using var deleted = PackageEditor.Save(wb);
        using var reloaded = SpreadsheetDocument.Open(deleted, false);
        Assert.Null(reloaded.CustomFilePropertiesPart);
    }

    [Test]
    public void Custom_property_without_name_is_ignored()
    {
        using var file = CreateFileWithCustomProperty("<vt:i4>5</vt:i4>", name: "");
        using var wb = new XLWorkbook(file);
        Assert.IsEmpty(wb.CustomProperties);
    }

    private static MemoryStream CreateFileWithCustomProperty(string value, string name = "Prop")
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("S1");
        wb.CustomProperties.Add("Prop", "text");
        return PackageEditor.Edit(PackageEditor.Save(wb), CustomPropertiesPart, _ => $$"""
            <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
            <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="{{name}}">{{value}}</property></Properties>
            """);
    }

    #endregion Custom properties

    #region Table

    [Test]
    public void Load_of_table_without_header_row_does_not_change_cells()
    {
        using var source = new XLWorkbook();
        var sheet = source.AddWorksheet("S1");
        sheet.Cell("A1").Value = "A";
        sheet.Cell("B1").Value = "B";
        sheet.Cell("B2").Value = 21;
        sheet.Range("A1:B2").CreateTable("T").ShowHeaderRow = false;
        sheet.Cell("A3").Value = "below";

        using var file = PackageEditor.Save(source);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        Assert.AreEqual("A2:B2", table.RangeAddress.ToString());
        Assert.AreEqual("A2:B2", table.DataRange.RangeAddress.ToString());
        Assert.AreEqual(new[] { "A", "B" }, table.Fields.Select(f => f.Name).ToArray());
        Assert.False(table.ShowHeaderRow);
        Assert.True(ws.Cell("A2").IsEmpty());
        Assert.AreEqual(21, ws.Cell("B2").Value);
        Assert.AreEqual("below", ws.Cell("A3").Value);

        using var saved = PackageEditor.Save(wb);
        var tableXml = PackageEditor.Read(saved, "xl/tables/table1.xml");
        Assert.AreEqual(("A2:B2", "0"), (tableXml.Attribute("ref")!.Value, tableXml.Attribute("headerRowCount")!.Value));

        table.ShowHeaderRow = true;
        Assert.AreEqual("A1:B2", table.RangeAddress.ToString());
        Assert.AreEqual("A", ws.Cell("A1").Value);
        Assert.AreEqual("below", ws.Cell("A3").Value);
    }

    [Test]
    public void New_table_with_one_row_gets_data_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "A";
        ws.Cell("A2").Value = "below";
        var table = ws.Range("A1:A1").CreateTable();
        Assert.AreEqual("A1:A2", table.RangeAddress.ToString());
        Assert.AreEqual("below", ws.Cell("A3").Value);
    }

    [Test]
    [Issue("220")]
    public void Load_of_table_with_only_header_row_does_not_move_cells([Values] bool isRowFree)
    {
        using var file = CreateFileWithTable("A1:B2", "A1:B1", ws =>
        {
            ws.Cell("A2").Value = isRowFree ? Blank.Value : "value";
            ws.Cell("C2").Value = "beside";
            ws.Cell("A4").Value = "below";
            ws.Range("A4:B4").Merge();
        });

        using var wb = new XLWorkbook(file);
        AssertContent(wb);
        wb.Worksheet(1).CopyTo("Copy");
        AssertContent(wb, "Copy");
        using var saved = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(saved);
        AssertContent(reloaded);
        AssertContent(reloaded, "Copy");

        void AssertContent(XLWorkbook workbook, string sheetName = "S1")
        {
            var ws = workbook.Worksheet(sheetName);
            var table = ws.Tables.Single();
            Assert.AreEqual(isRowFree ? "A1:B2" : "A1:B1", table.RangeAddress.ToString());
            Assert.AreEqual(isRowFree ? "A2:B2" : null, table.DataRange?.RangeAddress.ToString());
            Assert.AreEqual(isRowFree ? "" : "value", ws.Cell("A2").Value.ToString());
            Assert.AreEqual("beside", ws.Cell("C2").Value);
            Assert.AreEqual("below", ws.Cell("A4").Value);
            Assert.AreEqual("A4:B4", ws.MergedRanges.Single().RangeAddress.ToString());
        }
    }

    [Test]
    [Issue("220")]
    public void New_data_moves_the_cells_below_a_table_with_only_header_row([Values] bool isReplaced, [Values] bool isDataTable)
    {
        using var file = CreateFileWithTable("A1:B2", "A1:B1", ws =>
        {
            ws.Cell("A2").Value = "value";
            ws.Cell("C2").Value = "beside";
        });
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        using var data = new System.Data.DataTable();
        data.Columns.Add("A");
        data.Columns.Add("B");
        data.Rows.Add("a1", "b1");
        data.Rows.Add("a2", "b2");
        var items = new[] { new { A = "a1", B = "b1" }, new { A = "a2", B = "b2" } };

        if (isReplaced)
            _ = isDataTable ? table.ReplaceData(data) : table.ReplaceData(items);
        else
            _ = isDataTable ? table.AppendData(data) : table.AppendData(items);

        // A table without data gets a blank data row before the new rows, as a table with a free row does.
        var firstRow = isReplaced ? 2 : 3;
        Assert.AreEqual($"A1:B{firstRow + 1}", table.RangeAddress.ToString());
        Assert.AreEqual(("a1", "b2"), (ws.Cell(firstRow, 1).GetText(), ws.Cell(firstRow + 1, 2).GetText()));
        Assert.AreEqual("value", ws.Cell(firstRow + 2, 1).Value);
        Assert.AreEqual("beside", ws.Cell("C2").Value);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual($"A1:B{firstRow + 1}", PackageEditor.Read(saved, TablePart).Attribute("ref")!.Value);
    }

    [TestCase("header", false, "A2:B2")]
    [TestCase("header", true, "A2:B3")]
    [TestCase("totals", false, "A1:B3")]
    [TestCase("append", false, "A1:B3")]
    [TestCase("append", true, "A1:B4")]
    [Issue("220")]
    public void Table_without_data_rows_gets_a_data_row_when_a_row_changes(string change, bool hasTotalsRow, string area)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        Assert.IsNull(table.DataRange);

        if (change == "header")
            table.ShowHeaderRow = false;
        else if (change == "totals")
            table.ShowTotalsRow = true;
        else
            table.AppendData(new[] { new { A = 1, B = 2 } });

        AssertTable(wb);
        using var saved = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(saved);
        AssertTable(reloaded);

        void AssertTable(XLWorkbook workbook)
        {
            var sheet = workbook.Worksheet(1);
            Assert.AreEqual(area, sheet.Table("T").RangeAddress.ToString());
            Assert.IsNotNull(sheet.Table("T").DataRange);
            Assert.AreEqual(new[] { "A", "B" }, sheet.Table("T").Fields.Select(f => f.Name).ToArray());
            Assert.AreEqual("value", sheet.Table("T").LastRow().RowBelow().FirstCell().Value);
            Assert.AreEqual("beside", sheet.Cell("C2").Value);
        }
    }

    [Test]
    [Issue("220")]
    public void Table_with_only_header_row_in_last_row_keeps_its_header_row()
    {
        using var file = CreateFileWithTable("A1048575:B1048576", "A1048576:B1048576", ws => ws.Cell("A1048576").Value = "A");
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");

        Assert.Throws<InvalidOperationException>(() => table.ShowHeaderRow = false);

        Assert.AreEqual(("A1048576:B1048576", true), (table.RangeAddress.ToString(), table.ShowHeaderRow));
        Assert.AreEqual("A", wb.Worksheet(1).Cell("A1048576").Value);
    }

    [Test]
    [Issue("220")]
    public void Members_that_read_a_table_without_data_rows_do_not_change_it([Values] bool hasTotalsRow)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        var area = hasTotalsRow ? "A1:B2" : "A1:B1";
        var below = hasTotalsRow ? "A3" : "A2";
        ws.Cell(below).Value = 5;

        Assert.AreEqual(area, table.Sort("A").RangeAddress.ToString());
        Assert.AreEqual(area, table.Sort(1).RangeAddress.ToString());
        Assert.AreEqual(area, table.Sort().RangeAddress.ToString());
        table.AutoFilter.Sort(1);
        table.AutoFilter.Column(1).AboveAverage();
        Assert.True(double.IsNaN(table.AutoFilter.Column(1).DynamicValue));
        table.AutoFilter.Column(1).Top(1);
        table.AutoFilter.Reapply();
        table.AutoFilter.Clear();
        Assert.IsEmpty(table.AsDynamicEnumerable());
        Assert.AreEqual((2, 0), (table.AsNativeDataTable().Columns.Count, table.AsNativeDataTable().Rows.Count));
        Assert.IsEmpty(table.Field(0).DataCells);
        Assert.AreEqual("A", table.Field("A").HeaderCell.GetText());
        Assert.False(table.Field(0).IsConsistentDataType() || table.Field(0).IsConsistentFormula() || table.Field(0).IsConsistentStyle());

        Assert.AreEqual((area, "A", 5), (table.RangeAddress.ToString(), ws.Cell("A1").GetText(), ws.Cell(below).Value.GetNumber()));
        Assert.False(ws.Row(2).IsHidden);
        table.Field(1).Delete();
        Assert.AreEqual(area.Replace('B', 'A'), table.RangeAddress.ToString());
    }

    [Test]
    [Issue("220")]
    public void Loaded_table_that_loses_its_data_rows_after_a_resize_can_not_be_saved()
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: false);
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");

        table.Resize("A1:C1");
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual("A1:C1", PackageEditor.Read(saved, TablePart).Attribute("ref")!.Value);

        table.Resize("A1:C2");
        table.DataRange.Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.IsNull(table.DataRange);
        Assert.Throws<EmptyTableException>(() => wb.SaveAs(new MemoryStream()));
    }

    [Test]
    [Issue("220")]
    public void Copy_of_table_with_one_row_and_no_header_row_can_be_saved([Values] bool copySheet, [Values] bool isLoaded)
    {
        using var source = new XLWorkbook();
        var ws = source.AddWorksheet();
        ws.Cell("A1").Value = "First";
        ws.Cell("B1").Value = "Second";
        ws.Cell("A2").Value = "x";
        ws.Cell("B2").Value = 1;
        ws.Range("A1:B2").CreateTable("T").ShowHeaderRow = false;
        using var file = PackageEditor.Save(source);
        using var loaded = new XLWorkbook(file);
        ws = (isLoaded ? loaded : source).Worksheet(1);

        using var target = new XLWorkbook();
        if (copySheet)
            ws.CopyTo(target, "Copy");
        else
            ws.Table("T").CopyTo(target.AddWorksheet("Copy"));

        AssertTable(target);
        using var saved = PackageEditor.Save(target);
        using var reloaded = new XLWorkbook(saved);
        AssertTable(reloaded);

        static void AssertTable(XLWorkbook workbook)
        {
            var sheet = workbook.Worksheet("Copy");
            var table = sheet.Tables.Single();
            Assert.AreEqual(("A2:B2", false), (table.RangeAddress.ToString(), table.ShowHeaderRow));
            Assert.AreEqual(new[] { "First", "Second" }, table.Fields.Select(f => f.Name).ToArray());
            Assert.AreEqual(("x", 1), (sheet.Cell("A2").GetText(), sheet.Cell("B2").Value.GetNumber()));
        }
    }

    [TestCase("SUM(T[])", false, "#REF!")]
    [TestCase("SUM(T[A])", false, "#REF!")]
    [TestCase("SUM(T[[#Data],[A]])", false, "#REF!")]
    [TestCase("SUM(T[[#Data],[#Totals]])", false, "#REF!")]
    [TestCase("ROWS(T[[#Headers],[#Data]])", false, "1")]
    [TestCase("ROWS(T[#All])", false, "1")]
    [TestCase("SUM(INDIRECT(\"T[A]\"))", false, "#REF!")]
    [TestCase("SUM(Data)", false, "#REF!")]
    [TestCase("SUM(T[A])", true, "#REF!")]
    [TestCase("ROWS(T[[#Data],[#Totals]])", true, "1")]
    [TestCase("ROWS(T[[#Headers],[#Data]])", true, "1")]
    [TestCase("ROWS(T[#All])", true, "2")]
    [Issue("220")]
    public void Reference_to_the_data_of_a_table_without_data_rows_is_an_error(string formula, bool hasTotalsRow, string expected)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        wb.DefinedNames.Add("Data", "T[A]");
        ws.Cell("D1").FormulaA1 = formula;

        wb.RecalculateAllFormulas();

        Assert.IsNull(ws.Table("T").DataRange);
        Assert.AreEqual(expected, ws.Cell("D1").Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    [Test]
    [Issue("220")]
    public void Totals_of_a_table_without_data_rows_are_an_error()
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: true);
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;

        wb.RecalculateAllFormulas();

        Assert.AreEqual("SUBTOTAL(109,[A])", table.TotalsRow().Cell(1).FormulaA1);
        Assert.AreEqual(XLError.CellReference, table.TotalsRow().Cell(1).Value.GetError());
    }

    [Test]
    [Issue("220")]
    public void Reference_to_the_data_of_a_table_without_a_header_row_starts_at_the_first_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertTable(new[] { 5 }).ShowHeaderRow = false;
        ws.Cell("D1").FormulaA1 = $"SUM({ws.Tables.Single().Name}[])";

        Assert.AreEqual(5, ws.Cell("D1").Value.GetNumber());
    }

    [Test]
    [Issue("220")]
    public void Other_features_accept_a_table_without_data_rows([Values] bool hasTotalsRow)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        wb.DefinedNames.Add("Data", "T[A]");
        ws.Cell("F1").CreateDataValidation().List("=INDIRECT(\"T[A]\")", true);
        var pivotTable = wb.AddWorksheet("Pivot").PivotTables.Add("P", ws.Cell("A1"), table);
        pivotTable.RowLabels.Add("A");
        pivotTable.Values.Add("B");

        Assert.IsEmpty(wb.DefinedName("Data").Ranges);
        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual(1, loaded.Worksheet("Pivot").PivotTables.Count());
        Assert.IsNull(loaded.Worksheet(1).Table("T").DataRange);
    }

    [Test]
    [Issue("220")]
    public void Totals_row_of_a_table_with_one_row_is_ignored([Values] bool isRowFree)
    {
        using var file = CreateFileWithTable("A1:B2", "A1:B1", ws =>
        {
            if (!isRowFree)
                ws.Cell("A2").Value = "below";
        });
        PackageEditor.Edit(file, TablePart, xml => xml
            .Replace("totalsRowShown=\"0\"", "totalsRowCount=\"1\"")
            .Replace("name=\"A\"", "name=\"A\" totalsRowFunction=\"sum\""));
        StringAssert.Contains("totalsRowCount=\"1\"", PackageEditor.Read(file, TablePart).ToString());
        StringAssert.Contains("totalsRowFunction=\"sum\"", PackageEditor.Read(file, TablePart).ToString());

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        Assert.IsFalse(table.ShowTotalsRow);
        Assert.AreEqual("A", ws.Cell("A1").Value.GetText());
        Assert.IsFalse(ws.Cell("A1").HasFormula);
        Assert.AreEqual(isRowFree ? "A1:B2" : "A1:B1", table.RangeAddress.ToString());
        PackageEditor.Save(wb).Dispose();
    }

    [Test]
    [Issue("220")]
    public void Table_with_a_totals_row_in_the_last_row_gets_no_data_row()
    {
        using var file = CreateFileWithTable("A1048574:B1048575", "A1048574:B1048575", ws => ws.Table("T").ShowTotalsRow = true);
        PackageEditor.Edit(file, TablePart, xml => xml.Replace("A1048574:B1048576", "A1048575:B1048576"));
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Cell("A1048575").Value = "A";
        ws.Cell("B1048575").Value = "B";
        ws.Cell("A1048576").Value = "Total";
        var table = ws.Table("T");
        Assert.IsNull(table.DataRange);

        Assert.Throws<InvalidOperationException>(() => table.AppendData(new[] { new { A = 1, B = 2 } }));

        Assert.AreEqual("A1048575:B1048576", table.RangeAddress.ToString());
        Assert.AreEqual("Total", ws.Cell("A1048576").Value.GetText());
    }

    // The end of the sheet has no space for one of the new rows. The value below the table also needs its row.
    [TestCase("A1048576:B1048576", "totals")]
    [TestCase("A1048576:B1048576", "header")]
    [TestCase("A1048576:B1048576", "append")]
    [TestCase("A1048576:B1048576", "append table")]
    [TestCase("A1048576:B1048576", "replace")]
    [TestCase("A1048576:B1048576", "replace table")]
    [TestCase("A1048575:B1048575", "totals")]
    [TestCase("A1048575:B1048575", "header")]
    [TestCase("A1048575:B1048575", "append")]
    [TestCase("A1048575:B1048575", "replace")]
    [TestCase("A1048574:B1048574", "totals")]
    [TestCase("A1048574:B1048574", "append")]
    [TestCase("A1048574:B1048574", "replace")]
    [Issue("220")]
    public void Table_without_data_rows_does_not_change_if_the_sheet_has_no_space(string area, string change)
    {
        var firstRow = int.Parse(area[1..8]);
        var rangeWithData = $"A{firstRow - 1}:B{firstRow}";
        using var file = CreateFileWithTable(rangeWithData, area, ws =>
        {
            ws.Cell(firstRow, 1).Value = "A";
            ws.Cell(firstRow, 2).Value = "B";
            for (var row = firstRow + 1; row <= XLHelper.MaxRowNumber; row++)
                ws.Cell(row, 2).Value = row;
        });
        using var wb = new XLWorkbook(file);

        AssertNoSpace(wb.Worksheet(1), change);
    }

    [Test]
    [Issue("220")]
    public void Totals_row_is_not_shown_if_the_sheet_has_no_space([Values(0, 1)] int rowsBelow)
    {
        AssertNoSpaceAtEndOfSheet("totals", rowsBelow, hasTotalsRow: false);
    }

    [Test]
    [Issue("220")]
    public void Table_does_not_change_if_the_sheet_has_no_space_for_new_rows(
        [Values("append", "append table", "replace", "replace table")] string change,
        [Values(0, 1)] int rowsBelow, [Values] bool hasTotalsRow)
    {
        AssertNoSpaceAtEndOfSheet(change, rowsBelow, hasTotalsRow);
    }

    private static void AssertNoSpaceAtEndOfSheet(string change, int rowsBelow, bool hasTotalsRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var lastRow = XLHelper.MaxRowNumber - rowsBelow;
        var firstRow = hasTotalsRow ? lastRow - 2 : lastRow - 1;
        ws.Cell(firstRow, 1).InsertTable(new[] { new { A = "a", B = "b" } }, "T").ShowTotalsRow = hasTotalsRow;
        if (hasTotalsRow)
            ws.Table("T").Field(0).TotalsRowLabel = "Total";
        if (rowsBelow > 0)
            ws.Cell(XLHelper.MaxRowNumber, 2).Value = "below";

        AssertNoSpace(ws, change);
    }

    private static void AssertNoSpace(IXLWorksheet ws, string change)
    {
        var table = ws.Table("T");
        var state = GetState();
        using var data = new System.Data.DataTable();
        data.Columns.Add("A");
        data.Columns.Add("B");
        data.Rows.Add("a1", "b1");
        data.Rows.Add("a2", "b2");
        var items = new[] { new { A = "a1", B = "b1" }, new { A = "a2", B = "b2" } };

        Assert.Throws<InvalidOperationException>(() =>
        {
            switch (change)
            {
                case "totals": table.ShowTotalsRow = true; break;
                case "header": table.ShowHeaderRow = false; break;
                case "append": table.AppendData(items); break;
                case "append table": table.AppendData(data); break;
                case "replace": table.ReplaceData(items); break;
                case "replace table": table.ReplaceData(data); break;
            }
        });

        Assert.AreEqual(state, GetState());

        string GetState()
        {
            var cells = ws.CellsUsed().Select(c => $"{c.Address}={c.Value}");
            return $"{table.RangeAddress} {table.ShowHeaderRow} {table.ShowTotalsRow} {string.Join(",", cells)}";
        }
    }

    [Test]
    [Issue("220")]
    public void Table_can_use_the_last_free_row_of_the_sheet([Values("totals", "append", "replace")] string change)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1048574").InsertTable(new[] { new { A = "a", B = "b" } }, "T");

        if (change == "totals")
            table.ShowTotalsRow = true;
        else if (change == "append")
            table.AppendData(new[] { new { A = 1, B = 2 } });
        else
            table.ReplaceData(new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } });

        Assert.AreEqual("A1048574:B1048576", table.RangeAddress.ToString());
    }

    [Test]
    [Issue("220")]
    public void Header_row_is_not_shown_if_the_sheet_has_no_space()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1048574").InsertTable(new[] { new { A = "a1", B = "b1" }, new { A = "a2", B = "b2" } }, "T");
        table.ShowHeaderRow = false;
        ws.Cell("A1048574").Value = "above";

        Assert.Throws<InvalidOperationException>(() => table.ShowHeaderRow = true);

        Assert.AreEqual(("A1048575:B1048576", false), (table.RangeAddress.ToString(), table.ShowHeaderRow));
        Assert.AreEqual(("a1", "b2"), (ws.Cell("A1048575").GetText(), ws.Cell("B1048576").GetText()));

        ws.Cell("A1048574").Clear();
        table.ShowHeaderRow = true;
        Assert.AreEqual("A1048574:B1048576", table.RangeAddress.ToString());
        Assert.AreEqual(("A", "b2"), (ws.Cell("A1048574").GetText(), ws.Cell("B1048576").GetText()));
    }

    [Test]
    [Issue("220")]
    public void Resize_can_move_the_totals_row_to_the_last_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1048573").InsertTable(new[] { new { A = "a", B = "b" } }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowLabel = "Total";

        table.Resize("A1048573:B1048576");

        Assert.AreEqual("A1048573:B1048576", table.RangeAddress.ToString());
        Assert.AreEqual("Total", ws.Cell("A1048576").GetText());
    }

    [Test]
    [Issue("220")]
    public void Resize_to_more_rows_keeps_the_value_in_the_last_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { new { A = "a", B = "b" } }, "T");
        table.ShowTotalsRow = true;
        ws.Cell("A5").Value = "below";
        ws.Cell("D1").FormulaA1 = "A5";
        ws.Cell("A1048576").Value = "last";

        table.Resize("A1:B4");

        Assert.AreEqual("A1:B4", table.RangeAddress.ToString());
        Assert.AreEqual(("below", "last"), (ws.Cell("A5").GetText(), ws.Cell("A1048576").GetText()));
        Assert.AreEqual("A5", ws.Cell("D1").FormulaA1);
    }

    [Test]
    [Issue("220")]
    public void Table_with_only_a_totals_row_can_get_a_header_row([Values] bool isRowAboveFree)
    {
        using var file = CreateFileWithTable("A3:B4", "A4:B4", ws =>
        {
            ws.Table("T").ShowHeaderRow = false;
            ws.Cell("A3").Value = isRowAboveFree ? Blank.Value : "above";
        });
        PackageEditor.Edit(file, TablePart, xml => xml.Replace("totalsRowShown=\"0\"", "totalsRowCount=\"1\""));
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");
        Assert.AreEqual((false, true), (table.ShowHeaderRow, table.ShowTotalsRow));
        Assert.IsNull(table.DataRange);

        table.ShowHeaderRow = true;

        var area = isRowAboveFree ? "A3:B4" : "A4:B5";
        Assert.AreEqual(area, table.RangeAddress.ToString());
        Assert.IsNull(table.DataRange);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(area, PackageEditor.Read(saved, TablePart).Attribute("ref")!.Value);
    }

    private static MemoryStream CreateFileWithoutDataRow(bool hasTotalsRow)
    {
        var file = CreateFileWithTable("A1:B2", hasTotalsRow ? "A1:B2" : "A1:B1", ws =>
        {
            if (hasTotalsRow)
                ws.Table("T").ShowTotalsRow = true;

            ws.Cell(hasTotalsRow ? "A3" : "A2").Value = "value";
            ws.Cell("C2").Value = "beside";
        });
        return hasTotalsRow ? PackageEditor.Edit(file, TablePart, xml => xml.Replace("A1:B3", "A1:B2")) : file;
    }

    private static readonly TestCaseData[] ChangesWithTwoInserts = new (string Name, Action<IXLTable> Change, string Filter)[]
    {
        ("append", table => table.AppendData(Enumerable.Range(1, 5)), "A12:A13"),
        ("append without a type", table => table.AppendData((System.Collections.IEnumerable)Enumerable.Range(1, 5)), "A12:A13"),
        ("replace", table => table.ReplaceData(Enumerable.Range(1, 5)), "A11:A12"),
        ("replace without a type", table => table.ReplaceData((System.Collections.IEnumerable)Enumerable.Range(1, 5)), "A11:A12"),
        ("totals row", table => table.ShowTotalsRow = true, "A8:A9")
    }.Select(x => new TestCaseData(x.Change, x.Filter).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(ChangesWithTwoInserts))]
    [Issue("198")]
    public void Row_that_a_filter_only_crosses_stays_hidden_when_a_table_without_data_rows_gets_rows(Action<IXLTable> change, string expectedFilter)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: false);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        ws.Cell("A6").Value = "Name";
        ws.Cell("A7").Value = "b";
        ws.Range("A6:A7").SetAutoFilter().Column(1).EqualTo("a");
        ws.Row(8).Hide();

        change(ws.Table("T"));

        Assert.AreEqual(expectedFilter, ws.AutoFilter.Range.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 8 }, Enumerable.Range(1, 15).Where(row => ws.Row(row).IsHidden).ToArray());
    }

    [TestCase("merge")]
    [TestCase("table")]
    [TestCase("filter")]
    [TestCase("last row")]
    [Issue("220")]
    public void Table_with_only_header_row_does_not_use_a_row_that_is_not_free(string below)
    {
        var (range, savedRange) = below == "last row" ? ("A1048575:B1048576", "A1048576:B1048576") : ("A1:B2", "A1:B1");
        using var file = CreateFileWithTable(range, savedRange, ws =>
        {
            if (below == "merge")
            {
                ws.Range("A2:A3").Merge();
            }
            else if (below == "table")
            {
                ws.Range("A3:B5").CreateTable("U").ShowHeaderRow = false;
            }
            else if (below == "filter")
            {
                ws.Range("A3:B4").SetAutoFilter();
            }
        });
        if (below == "table")
            PackageEditor.Edit(file, "xl/tables/table2.xml", xml => xml.Replace("A4:B5", "A2:B3"));
        else if (below == "filter")
            PackageEditor.Edit(file, SheetPart, xml => xml.Replace("A3:B4", "A2:B4"));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual(savedRange, wb.Worksheet(1).Table("T").RangeAddress.ToString());
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(savedRange, PackageEditor.Read(saved, TablePart).Attribute("ref")!.Value);
    }

    [Test]
    [Issue("205")]
    public void Table_without_data_rows_can_be_saved_after_an_insert_moves_its_totals_row_out_of_the_sheet()
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: true);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(1).InsertRowsAbove(XLHelper.MaxRowNumber - 1);

        using var saved = PackageEditor.Save(wb);
        var part = PackageEditor.Read(saved, TablePart);
        Assert.AreEqual(("A1048576:B1048576", "0"), (part.Attribute("ref")!.Value, part.Attribute("totalsRowCount")?.Value ?? "0"));
    }

    [Test]
    [Issue("209")]
    public void Table_without_data_rows_can_be_saved_after_the_delete_of_its_totals_row([Values] bool isSheetRow)
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: true);
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");

        if (isSheetRow)
            wb.Worksheet(1).Row(2).Delete();
        else
            table.TotalsRow().Delete();

        Assert.IsFalse(table.ShowTotalsRow);
        using var saved = PackageEditor.Save(wb);
        var part = PackageEditor.Read(saved, TablePart);
        Assert.AreEqual(("A1:B1", "0"), (part.Attribute("ref")!.Value, part.Attribute("totalsRowCount")?.Value ?? "0"));
        table.ShowTotalsRow = true;
        Assert.AreEqual(("A1:B3", "A2:B2"), (table.RangeAddress.ToString(), table.DataRange.RangeAddress.ToString()));
    }

    [Test]
    [Issue("220")]
    public void Table_without_data_rows_can_hide_its_totals_row()
    {
        using var file = CreateFileWithoutDataRow(hasTotalsRow: true);
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");

        table.ShowTotalsRow = false;

        using var saved = PackageEditor.Save(wb);
        var part = PackageEditor.Read(saved, TablePart);
        Assert.AreEqual(("A1:B1", "0"), (part.Attribute("ref")!.Value, part.Attribute("totalsRowCount")?.Value ?? "0"));
        table.ShowTotalsRow = true;
        Assert.AreEqual(("A1:B3", "A2:B2"), (table.RangeAddress.ToString(), table.DataRange.RangeAddress.ToString()));
    }

    [Test]
    [Issue("220")]
    public void Table_without_data_rows_is_kept()
    {
        using var file = CreateFileWithTable("A1:B2", "A1:B2", ws => ws.Table("T").ShowTotalsRow = true);
        PackageEditor.Edit(file, TablePart, xml => xml.Replace("A1:B3", "A1:B2"));
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");
        Assert.IsNull(table.DataRange);

        wb.Worksheet(1).CopyTo("Copy");
        using var saved = PackageEditor.Save(wb);
        foreach (var part in new[] { TablePart, "xl/tables/table2.xml" })
            Assert.AreEqual("A1:B2", PackageEditor.Read(saved, part).Attribute("ref")!.Value);
    }

    private static MemoryStream CreateFileWithTable(string range, string savedRange, Action<IXLWorksheet> change)
    {
        var file = CreateFile(ws =>
        {
            var tableRange = ws.Range(range);
            tableRange.Cell(1, 1).Value = "A";
            tableRange.Cell(1, 2).Value = "B";
            tableRange.CreateTable("T");
            change(ws);
        });
        return PackageEditor.Edit(file, TablePart, xml => xml.Replace($"ref=\"{range}\"", $"ref=\"{savedRange}\""));
    }

    #endregion Table

    #region Conditional format

    [TestCase("")]
    [TestCase(""" aboveAverage="0" """)]
    [TestCase(""" aboveAverage="0" equalAverage="1" """)]
    [TestCase(""" stdDev="2" """)]
    public void Average_rule_is_kept(string attributes)
    {
        using var file = CreateFile(ws => ws.Range("A1:A10").AddConditionalFormat().WhenIsBlank().Font.Bold = true);
        PackageEditor.Edit(file, SheetPart, xml => ReplaceElement(xml, "conditionalFormatting",
            $"""<x:conditionalFormatting sqref="A1:A10"><x:cfRule type="aboveAverage" dxfId="0" priority="1"{attributes}/></x:conditionalFormatting>"""));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual(XLConditionalFormatType.AboveAverage, wb.Worksheet(1).ConditionalFormats.Single().ConditionalFormatType);
        wb.Worksheet(1).CopyTo("Copy");
        using var saved = PackageEditor.Save(wb);
        foreach (var part in new[] { SheetPart, "xl/worksheets/sheet2.xml" })
        {
            var rule = PackageEditor.Read(saved, part).Descendants().Single(e => e.Name.LocalName == "cfRule");
            var expected = attributes.Split(' ', StringSplitOptions.RemoveEmptyEntries).Append("dxfId=\"0\"").Append("type=\"aboveAverage\"").Order();
            Assert.AreEqual(expected, rule.Attributes().Where(a => a.Name != "priority").Select(a => a.ToString()).Order());
        }
    }

    [Test]
    public void Data_bar_can_have_theme_and_indexed_colors()
    {
        using var file = CreateFile(ws =>
        {
            ws.Range("A1:A10").AddConditionalFormat().DataBar(XLColor.FromTheme(XLThemeColor.Accent1)).LowestValue().HighestValue();
            ws.Range("B1:B10").AddConditionalFormat().DataBar(XLColor.Red, XLColor.FromTheme(XLThemeColor.Accent2, 0.5)).LowestValue().HighestValue();
            ws.Range("C1:C10").AddConditionalFormat().DataBar(XLColor.FromIndex(10)).LowestValue().HighestValue();
        });
        Assert.AreEqual(new[] { """theme="4" """, """theme="5" tint="0.5" """, """indexed="10" """ }, ReadNegativeColors(file));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent1), wb.Worksheet(1).ConditionalFormats.First().Colors[1]);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(ReadNegativeColors(file), ReadNegativeColors(saved));

        static string[] ReadNegativeColors(MemoryStream file) => PackageEditor.Read(file, SheetPart).Descendants()
            .Where(e => e.Name.LocalName == "negativeFillColor").Select(e => string.Concat(e.Attributes().Select(a => a + " "))).ToArray();
    }

    [TestCase(XLCFContentType.Number, "num 10")]
    [TestCase(XLCFContentType.Percent, "percent 10")]
    [TestCase(XLCFContentType.Percentile, "percentile 10")]
    [TestCase(XLCFContentType.Formula, "formula 10")]
    public void Both_rules_of_data_bar_have_same_threshold(XLCFContentType type, string expected)
    {
        using var file = CreateFile(ws => ws.Range("A1:A10").AddConditionalFormat().DataBar(XLColor.Red).Minimum(type, 10).Maximum(type, 10));
        Assert.AreEqual(new[] { expected, expected, expected, expected }, ReadThresholds(file));
    }

    [Test]
    public void Lowest_and_highest_value_of_data_bar_are_not_numbers()
    {
        using var file = CreateFile(ws => ws.Range("A1:A10").AddConditionalFormat().DataBar(XLColor.Red).LowestValue().HighestValue());
        Assert.AreEqual(new[] { "min 0", "max 0", "min", "max" }, ReadThresholds(file));
    }

    [TestCase("min", "max")]
    [TestCase("autoMin", "autoMax")]
    public void Load_and_save_keep_automatic_threshold_of_data_bar(string min, string max)
    {
        using var file = CreateFile(ws => ws.Range("A1:A10").AddConditionalFormat().DataBar(XLColor.Red).LowestValue().HighestValue());
        PackageEditor.Edit(file, SheetPart, xml => xml
            .Replace("<x14:cfvo type=\"min\"", $"<x14:cfvo type=\"{min}\"")
            .Replace("<x14:cfvo type=\"max\"", $"<x14:cfvo type=\"{max}\""));
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "min 0", "max 0", min, max }, ReadThresholds(saved));

        // A new data bar replaces the thresholds of the file.
        wb.Worksheets.First().ConditionalFormats.Single().DataBar(XLColor.Red).LowestValue().HighestValue();
        using var savedWithNewDataBar = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "min 0", "max 0", "min", "max" }, ReadThresholds(savedWithNewDataBar));
    }

    private static string[] ReadThresholds(MemoryStream file) => PackageEditor.Read(file, SheetPart).Descendants()
        .Where(e => e.Name.LocalName == "cfvo")
        .Select(e => (e.Attribute("type")!.Value + " " + (e.Attribute("val")?.Value ?? e.Value)).TrimEnd()).ToArray();

    #endregion Conditional format

    #region Filter

    [TestCase("""<x:dynamicFilter type="thisMonth" val="45413" maxVal="45444" />""")]
    [TestCase("""<x:dynamicFilter type="today" val="45000" maxVal="45001" />""")]
    [TestCase("""<x:dynamicFilter type="Q1" />""")]
    [TestCase("""<x:dynamicFilter type="null" />""")]
    public void Other_dynamic_filter_is_kept(string filter)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").Value = "Header";
            ws.Cell("A2").Value = 1;
            ws.Cell("A3").Value = 3;
            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
        });
        PackageEditor.Edit(file, SheetPart, xml => ReplaceElement(xml, "dynamicFilter", filter));

        using var wb = new XLWorkbook(file);
        var autoFilter = wb.Worksheet(1).AutoFilter;
        var column = autoFilter.Column(1);
        Assert.AreEqual((XLFilterType.Dynamic, XLFilterDynamicType.Other), (column.FilterType, column.DynamicType));

        // ClosedXML does not apply the filter, so it shows all rows.
        autoFilter.Reapply();
        Assert.False(wb.Worksheet(1).Row(2).IsHidden);

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { filter.Replace("x:", "") }, PackageEditor.ReadElements(saved, SheetPart, "dynamicFilter"));

        using var other = new XLWorkbook();
        wb.Worksheet(1).CopyTo(other).AutoFilter.Reapply();
        using var savedCopy = PackageEditor.Save(other);
        Assert.AreEqual(new[] { filter.Replace("x:", "") }, PackageEditor.ReadElements(savedCopy, SheetPart, "dynamicFilter"));

        column.BelowAverage();
        using var changed = PackageEditor.Save(wb);
        StringAssert.Contains("belowAverage", PackageEditor.ReadElements(changed, SheetPart, "dynamicFilter").Single());
    }

    [TestCase("""<x:colorFilter cellColor="0" />""")]
    [TestCase("""<x:iconFilter iconSet="3Arrows" iconId="1" />""")]
    [Issue("220")]
    public void Filter_for_color_or_icon_is_kept(string filter)
    {
        using var file = CreateFile(ws =>
        {
            foreach (var column in new[] { "A", "C" })
            {
                ws.Cell($"{column}1").Value = "Header";
                ws.Cell($"{column}2").Value = 1;
                ws.Cell($"{column}3").Value = 3;
            }

            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
            ws.Range("C1:C3").CreateTable("T").AutoFilter.Column(1).AboveAverage();
        });
        PackageEditor.Edit(file, SheetPart, xml => ReplaceElement(xml, "dynamicFilter", filter));
        PackageEditor.Edit(file, TablePart, xml => ReplaceElement(xml, "dynamicFilter", filter));

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var name = filter[3..filter.IndexOf(' ')];
        foreach (var (autoFilter, part) in new[] { (ws.AutoFilter, SheetPart), (ws.Table("T").AutoFilter, TablePart) })
        {
            Assert.AreEqual(XLFilterType.Other, autoFilter.Column(1).FilterType);

            // ClosedXML does not apply the filter, so it shows all rows.
            autoFilter.Reapply();
            Assert.False(ws.Row(2).IsHidden);

            // The schema has an optional format id, but the validator wants the id.
            var validate = name != "colorFilter";
            using var saved = PackageEditor.Save(wb, validate);
            Assert.AreEqual(new[] { filter.Replace("x:", "") }, PackageEditor.ReadElements(saved, part, name));

            autoFilter.Column(1).AddFilter(1);
            using var changed = PackageEditor.Save(wb, validate);
            Assert.IsEmpty(PackageEditor.ReadElements(changed, part, name));
        }
    }

    [Test]
    [Issue("220")]
    public void Color_filter_keeps_its_color()
    {
        using var file = CreateFile(ws =>
        {
            // The save does not write the format of a deleted rule, so the ids of the other formats change.
            ws.Range("E1:E2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
            ws.Range("F1:F2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Blue);
            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
            ws.Range("C1:C3").CreateTable("T").AutoFilter.Column(1).AboveAverage();
        });
        var ids = PackageEditor.Read(file, SheetPart).Descendants().Where(e => e.Name.LocalName == "cfRule").Select(e => e.Attribute("dxfId")!.Value).ToArray();
        foreach (var part in new[] { SheetPart, TablePart })
            PackageEditor.Edit(file, part, xml => ReplaceElement(xml, "dynamicFilter", $"""<x:colorFilter dxfId="{ids[1]}" />"""));

        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).ConditionalFormats.RemoveAll();
        using var saved = PackageEditor.Save(wb);

        var format = PackageEditor.ReadElements(saved, StylesPart, "dxf").Single();
        StringAssert.Contains(XLColor.Blue.Color.ToArgb().ToString("X"), format);
        foreach (var part in new[] { SheetPart, TablePart })
            Assert.AreEqual(new[] { """<colorFilter dxfId="0" />""" }, PackageEditor.ReadElements(saved, part, "colorFilter"));
    }

    [TestCase("""<font><color auto="1" /></font>""", "cellColor=\"0\"")]
    [TestCase("""<font><charset val="0" /></font>""", "cellColor=\"0\"")]
    [TestCase("""<font><family val="0" /></font>""", "cellColor=\"0\"")]
    [TestCase("""<font><scheme val="none" /></font>""", "cellColor=\"0\"")]
    [TestCase("""<font><u val="none" /><vertAlign val="baseline" /></font>""", "cellColor=\"0\"")]
    [TestCase("""<fill><patternFill patternType="none"><fgColor indexed="64" /><bgColor indexed="65" /></patternFill></fill>""", "")]
    [TestCase("""<border><left /><right /></border>""", "")]
    [Issue("220")]
    public void Color_filter_keeps_each_part_of_its_format(string format, string attribute)
    {
        using var file = CreateFile(ws =>
        {
            ws.Range("E1:E2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
        });
        PackageEditor.Edit(file, SheetPart, xml => ReplaceElement(xml, "dynamicFilter", $"""<x:colorFilter dxfId="0" {attribute}/>"""));
        PackageEditor.Edit(file, StylesPart, xml => System.Text.RegularExpressions.Regex.Replace(xml, "<(x:)?dxfs.*</(x:)?dxfs>", $"""<dxfs xmlns="{PackageEditor.Main}" count="1"><dxf>{format}</dxf></dxfs>"""));

        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);

        Assert.AreEqual(new[] { $"<dxf>{format}</dxf>" }, PackageEditor.ReadElements(saved, StylesPart, "dxf"));
    }

    [Test]
    [Issue("220")]
    public void Copy_of_a_sheet_has_the_filters_of_the_file(
        [Values("""<x:colorFilter dxfId="0" />""", """<x:iconFilter iconSet="3Arrows" iconId="1" />""", """<x:dynamicFilter type="thisMonth" val="45413" maxVal="45444" />""")] string filter,
        [Values] bool isOtherWorkbook)
    {
        using var file = CreateFileWithFilters(filter);
        using var wb = new XLWorkbook(file);
        using var otherWb = new XLWorkbook();

        // The other workbook has a different format with the same id.
        otherWb.AddWorksheet("Formats").Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        var targetWb = isOtherWorkbook ? otherWb : wb;

        // Only the filters use the format now.
        wb.Worksheet(1).ConditionalFormats.RemoveAll();
        var copy = wb.Worksheet(1).CopyTo(targetWb, "Copy");
        if (!isOtherWorkbook)
            wb.Worksheet(1).AutoFilter.Clear();

        var expectedType = filter.Contains("dynamic") ? XLFilterType.Dynamic : XLFilterType.Other;
        Assert.AreEqual((expectedType, expectedType), (copy.AutoFilter.Column(1).FilterType, copy.Tables.Single().AutoFilter.Column(1).FilterType));
        foreach (var format in ((XLFilterColumn)copy.AutoFilter.Column(1)).OtherFilter!.Formats)
            Assert.IsTrue(targetWb.Styles.DifferentialFormats.ContainsValue(format));

        using var saved = PackageEditor.Save(targetWb);
        var name = filter[3..filter.IndexOf(' ')];
        foreach (var part in new[] { "xl/worksheets/sheet2.xml", isOtherWorkbook ? TablePart : "xl/tables/table2.xml" })
        {
            var savedFilter = PackageEditor.ReadElements(saved, part, name).Single();
            if (name != "colorFilter")
            {
                Assert.AreEqual(filter.Replace("x:", ""), savedFilter);
                continue;
            }

            var formatId = int.Parse(System.Text.RegularExpressions.Regex.Match(savedFilter, "dxfId=\"(\\d+)\"").Groups[1].Value);
            StringAssert.Contains(XLColor.Blue.Color.ToArgb().ToString("X"), PackageEditor.ReadElements(saved, StylesPart, "dxf")[formatId]);
        }
    }

    [Test]
    [Issue("235")]
    public void Copy_of_a_table_has_the_conditions_of_its_filter(
        [Values("""<x:colorFilter dxfId="0" />""", """<x:iconFilter iconSet="3Arrows" iconId="1" />""", """<x:dynamicFilter type="thisMonth" />""", """<x:dynamicFilter type="aboveAverage" />""")] string filter,
        [Values] bool isOtherWorkbook)
    {
        using var file = CreateFileWithFilters(filter);
        using var wb = new XLWorkbook(file);
        using var otherWb = new XLWorkbook();
        var targetWb = isOtherWorkbook ? otherWb : wb;
        var target = targetWb.AddWorksheet("Copy");

        var copy = wb.Worksheet(1).Table("T").CopyTo(target);

        Assert.IsTrue(copy.ShowAutoFilter);
        var expectedType = filter.Contains("dynamic") ? XLFilterType.Dynamic : XLFilterType.Other;
        Assert.AreEqual(expectedType, copy.AutoFilter.Column(1).FilterType);

        using var saved = PackageEditor.Save(targetWb);
        var name = filter[3..filter.IndexOf(' ')];
        Assert.AreEqual(1, PackageEditor.ReadElements(saved, isOtherWorkbook ? TablePart : "xl/tables/table2.xml", name).Count());
    }

    private static MemoryStream CreateFileWithFilters(string filter)
    {
        var file = CreateFile(ws =>
        {
            ws.Range("E1:E2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Blue);
            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
            ws.Range("C1:C3").CreateTable("T").AutoFilter.Column(1).AboveAverage();
        });
        foreach (var part in new[] { SheetPart, TablePart })
            PackageEditor.Edit(file, part, xml => ReplaceElement(xml, "dynamicFilter", filter));

        return file;
    }

    [Test]
    [Issue("220")]
    public void Color_filter_with_unknown_format_does_not_stop_load([Values("5", "4294967295", "-1", "abc", "")] string formatId)
    {
        using var file = CreateFile(ws => ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage());
        PackageEditor.Edit(file, SheetPart, xml => ReplaceElement(xml, "dynamicFilter", $"""<x:colorFilter dxfId="{formatId}" />"""));

        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(PackageEditor.ReadElements(saved, SheetPart, "colorFilter"));
    }

    [TestCase("""<x:dynamicFilter type="unknown" />""", XLFilterType.Dynamic)]
    [TestCase("""<x:iconFilter iconSet="unknown" iconId="-1" />""", XLFilterType.Other)]
    [TestCase("""<x:colorFilter cellColor="unknown" />""", XLFilterType.Other)]
    [Issue("220")]
    public void Filter_with_invalid_attribute_is_kept(string filter, XLFilterType expectedType)
    {
        using var file = CreateFile(ws =>
        {
            ws.Range("A1:A3").SetAutoFilter().Column(1).AboveAverage();
            ws.Range("C1:C3").CreateTable("T").AutoFilter.Column(1).AboveAverage();
        });
        foreach (var part in new[] { SheetPart, TablePart })
            PackageEditor.Edit(file, part, xml => ReplaceElement(xml, "dynamicFilter", filter));

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        Assert.AreEqual((expectedType, expectedType), (ws.AutoFilter.Column(1).FilterType, ws.Table("T").AutoFilter.Column(1).FilterType));

        using var saved = PackageEditor.Save(wb, validate: false);
        foreach (var part in new[] { SheetPart, TablePart })
            Assert.AreEqual(new[] { filter.Replace("x:", "") }, PackageEditor.ReadElements(saved, part, filter[3..filter.IndexOf(' ')]));
    }

    #endregion Filter

    private static MemoryStream CreateFile(Action<IXLWorksheet> change = null)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S1");
        change?.Invoke(ws);
        return PackageEditor.Save(wb);
    }

    private static MemoryStream CreateFileWithDefinedNames(string definedNames)
    {
        return PackageEditor.Edit(CreateFile(), WorkbookPart, xml => AddDefinedNames(xml, definedNames));
    }

    private static string AddDefinedNames(string xml, string definedNames)
    {
        const string end = "</x:sheets>";
        return xml.Replace("<x:definedNames />", "").Replace(end, $"""{end}<definedNames xmlns="{PackageEditor.Main}">{definedNames}</definedNames>""");
    }

    private static string ReplaceElement(string xml, string name, string replacement)
    {
        return System.Text.RegularExpressions.Regex.Replace(xml, $"<x:{name}[ >].*?(</x:{name}>|/>(?!.*</x:{name}>))", replacement);
    }

    private static MemoryStream CreateFileWithChartSheet(int position, string chartSheetName = "Chart1")
    {
        var file = CreateFile();
        using var document = SpreadsheetDocument.Open(file, true);
        var workbookPart = document.WorkbookPart;
        var chartSheetPart = workbookPart.AddNewPart<ChartsheetPart>();
        var drawingsPart = chartSheetPart.AddNewPart<DrawingsPart>();
        drawingsPart.WorksheetDrawing = new Drawing.WorksheetDrawing();
        chartSheetPart.Chartsheet = new Chartsheet(
            new ChartSheetViews(new ChartSheetView { WorkbookViewId = 0 }),
            new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = chartSheetPart.GetIdOfPart(drawingsPart) });
        workbookPart.Workbook.Sheets.InsertAt(new Sheet { Name = chartSheetName, SheetId = 2, Id = workbookPart.GetIdOfPart(chartSheetPart) }, position);
        return file;
    }
}
