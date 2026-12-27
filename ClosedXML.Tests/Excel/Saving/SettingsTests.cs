using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Saving;

/// <summary>
/// Tests that a save writes the settings of a workbook, also after a load or after an earlier save.
/// </summary>
[Issue("182")]
internal class SettingsTests
{
    private const string WorkbookPart = "xl/workbook.xml";
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string StylesPart = "xl/styles.xml";

    #region Hyperlink

    [Test]
    public void External_hyperlink_keeps_location()
    {
        using var file = CreateFile(ws => ws.Cell("A1").SetHyperlink(new XLHyperlink("https://example.com/p", "Text")));
        PackageEditor.Edit(file, SheetPart, xml => xml.Replace("<x:hyperlink ", "<x:hyperlink location=\"sec\" "));

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var link = ws.Cell("A1").GetHyperlink();
        Assert.AreEqual("https://example.com/p", link.ExternalAddress.ToString());
        ws.Cell("A1").CopyTo("A2");
        ws.Cell("A3").SetHyperlink(new XLHyperlink("https://example.com/other"));

        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { "sec", "sec", null }, ReadLocations(saved));

        // The location is a place in the old target.
        link.ExternalAddress = new Uri("https://example.com/other");
        using var changed = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { null, "sec", null }, ReadLocations(changed));

        static string[] ReadLocations(MemoryStream file) => PackageEditor.Read(file, SheetPart).Descendants()
            .Where(e => e.Name.LocalName == "hyperlink").Select(e => e.Attribute("location")?.Value).ToArray();
    }

    #endregion Hyperlink

    #region Fit to pages

    [Test]
    public void Scale_after_save_replaces_fit_to_pages()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.PageSetup.FitToPages(1, 0);
        using (var file = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { """<pageSetUpPr fitToPage="1" />""", null, null, "0" }, ReadPageSetup(file));

        ws.PageSetup.AdjustTo(80);
        using (var file = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { null, "80", null, null }, ReadPageSetup(file));

        ws.PageSetup.FitToPages(2, 1);
        using (var file = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { """<pageSetUpPr fitToPage="1" />""", null, "2", null }, ReadPageSetup(file));
    }

    [Test]
    public void Fit_to_pages_keeps_other_page_setup_properties()
    {
        using var file = CreateFile(ws => ws.PageSetup.FitToPages(1, 0));
        PackageEditor.Edit(file, SheetPart, xml => xml.Replace("<x:pageSetUpPr fitToPage=\"1\"", "<x:pageSetUpPr autoPageBreaks=\"0\""));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual((0, 0), (wb.Worksheet(1).PageSetup.PagesWide, wb.Worksheet(1).PageSetup.PagesTall));
        wb.Worksheet(1).PageSetup.FitToPages(1, 1);
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { """<pageSetUpPr autoPageBreaks="0" fitToPage="1" />""", null, null, null }, ReadPageSetup(saved));

        wb.Worksheet(1).PageSetup.Scale = 80;
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual(new[] { """<pageSetUpPr autoPageBreaks="0" />""", "80", null, null }, ReadPageSetup(saved));
    }

    [Test]
    public void Fit_to_page_without_page_setup_element_is_one_page()
    {
        using var file = CreateFile(ws => ws.PageSetup.FitToPages(1, 0));
        PackageEditor.Edit(file, SheetPart, xml => System.Text.RegularExpressions.Regex.Replace(xml, "<x:pageSetup [^>]*/>", ""));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual((1, 1), (wb.Worksheet(1).PageSetup.PagesWide, wb.Worksheet(1).PageSetup.PagesTall));
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { """<pageSetUpPr fitToPage="1" />""", null, null, null }, ReadPageSetup(saved));
    }

    [Test]
    public void Fit_to_page_with_automatic_width_and_height_is_kept()
    {
        using var file = CreateFile(ws => ws.PageSetup.FitToPages(1, 0));
        PackageEditor.Edit(file, SheetPart, xml => xml.Replace("<x:pageSetup ", "<x:pageSetup fitToWidth=\"0\" "));
        var expected = new[] { """<pageSetUpPr fitToPage="1" />""", null, "0", "0" };
        Assert.AreEqual(expected, ReadPageSetup(file));

        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(expected, ReadPageSetup(saved));
    }

    /// <returns>The page setup properties, the scale, the width and the height in pages.</returns>
    private static string[] ReadPageSetup(MemoryStream file)
    {
        var pageSetup = PackageEditor.Read(file, SheetPart).Descendants().Single(e => e.Name.LocalName == "pageSetup");
        return [PackageEditor.ReadElements(file, SheetPart, "pageSetUpPr").SingleOrDefault(),
            pageSetup.Attribute("scale")?.Value, pageSetup.Attribute("fitToWidth")?.Value, pageSetup.Attribute("fitToHeight")?.Value];
    }

    #endregion Fit to pages

    #region Theme

    [Test]
    public void Second_save_writes_changed_theme_color()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet();
        PackageEditor.Save(wb).Dispose();
        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        wb.Theme.Text1 = XLColor.FromHtml("#FF445566");

        using var file = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(file);
        Assert.AreEqual(XLColor.FromHtml("#FF112233"), reloaded.Theme.Accent1);
        Assert.AreEqual(XLColor.FromHtml("#FF445566"), reloaded.Theme.Text1);
        Assert.AreEqual(XLColor.FromHtml("#FFC0504D"), reloaded.Theme.Accent2);
    }

    [Test]
    public void First_save_writes_all_changed_theme_colors()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet();
        var colors = ChangeAllColors(wb);
        using var file = PackageEditor.Save(wb);
        using var reloaded = new XLWorkbook(file);
        Assert.AreEqual(colors, ReadAllColors(reloaded));
    }

    [Test]
    public void Change_of_loaded_theme_keeps_other_content()
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, ThemePart, xml => xml
            .Replace("lastClr=\"000000\"", "lastClr=\"010101\"")
            .Replace("typeface=\"Calibri\"", "typeface=\"Arial\""));
        using var wb = new XLWorkbook(file);
        using (var unchanged = PackageEditor.Save(wb))
            Assert.AreEqual(PackageEditor.Read(file, ThemePart).ToString(), PackageEditor.Read(unchanged, ThemePart).ToString());

        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        using (var changed = PackageEditor.Save(wb))
        {
            Assert.AreEqual(
                PackageEditor.Read(file, ThemePart).ToString().Replace("4F81BD", "112233"),
                PackageEditor.Read(changed, ThemePart).ToString());
        }

        var colors = ChangeAllColors(wb);
        using var saved = PackageEditor.Save(wb);
        StringAssert.Contains("Arial", PackageEditor.Read(saved, ThemePart).ToString());
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(colors, ReadAllColors(reloaded));
    }

    [Test]
    public void Change_of_theme_color_does_not_add_other_missing_color()
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, ThemePart, xml => System.Text.RegularExpressions.Regex.Replace(xml, "<a:folHlink>.*?</a:folHlink>", ""));
        Assert.IsNull(ReadThemeColor(file, "folHlink"));

        using var wb = new XLWorkbook(file);
        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        using (var saved = new MemoryStream())
        {
            // The schema requires the color, so the save can't validate the file.
            wb.SaveAs(saved);
            Assert.AreEqual("112233", ReadThemeColor(saved, "accent1"));
            Assert.IsNull(ReadThemeColor(saved, "folHlink"));
        }

        wb.Theme.FollowedHyperlink = XLColor.FromHtml("#FF445566");
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual("445566", ReadThemeColor(saved, "folHlink"));

        static string ReadThemeColor(MemoryStream file, string name)
        {
            var color = PackageEditor.Read(file, ThemePart).Descendants().SingleOrDefault(e => e.Name.LocalName == name);
            return color?.Elements().Single().Attribute("val")?.Value;
        }
    }

    [Test]
    public void Save_after_failed_save_writes_changed_theme_color()
    {
        using var file = CreateFileWithInvalidAttribute();
        using var wb = new XLWorkbook(file);
        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        Assert.Catch(() => wb.SaveAs(new MemoryStream(), validate: true));

        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: false);
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual(XLColor.FromHtml("#FF112233"), reloaded.Theme.Accent1);
    }

    [Test]
    public void Save_after_failed_save_in_place_writes_theme_color([Values("file", "stream")] string source, [Values] bool isOldColor)
    {
        using var input = CreateFileWithInvalidAttribute();
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, input.ToArray());
        using var wb = source == "file" ? new XLWorkbook(file.Path) : new XLWorkbook(input);
        var oldColor = wb.Theme.Accent1;
        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        Assert.Catch(() => wb.Save(validate: true));
        if (isOldColor)
            wb.Theme.Accent1 = oldColor;

        wb.Save(validate: false);
        using var reloaded = source == "file" ? new XLWorkbook(file.Path) : new XLWorkbook(input);
        Assert.AreEqual(wb.Theme.Accent1.Color, reloaded.Theme.Accent1.Color);
    }

    [Test]
    public void Save_after_failed_save_to_other_file_writes_changed_theme_color()
    {
        using var input = CreateFileWithInvalidAttribute();
        using var file = new TemporaryFile();
        using var other = new TemporaryFile();
        File.WriteAllBytes(file.Path, input.ToArray());
        using var wb = new XLWorkbook(file.Path);
        wb.Theme.Accent1 = XLColor.FromHtml("#FF112233");
        Assert.Catch(() => wb.SaveAs(other.Path, validate: true));

        // The failed save does not change the source, so the next save must also write the changed color.
        wb.Save(validate: false);
        using var reloaded = new XLWorkbook(file.Path);
        Assert.AreEqual(XLColor.FromHtml("#FF112233"), reloaded.Theme.Accent1);
    }

    /// <summary>
    /// The save keeps the wrong attribute, so a save with a validation fails.
    /// </summary>
    private static MemoryStream CreateFileWithInvalidAttribute()
    {
        var file = CreateFile();
        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace("<x:bookViews>", "<x:fileVersion wrong=\"1\"/><x:bookViews>"));
        return file;
    }

    private const string ThemePart = "xl/theme/theme1.xml";

    private static XLColor[] ChangeAllColors(XLWorkbook wb)
    {
        var theme = wb.Theme;
        theme.Background1 = XLColor.FromArgb(1, 1, 1);
        theme.Text1 = XLColor.FromArgb(2, 1, 1);
        theme.Background2 = XLColor.FromArgb(3, 1, 1);
        theme.Text2 = XLColor.FromArgb(4, 1, 1);
        theme.Accent1 = XLColor.FromArgb(5, 1, 1);
        theme.Accent2 = XLColor.FromArgb(6, 1, 1);
        theme.Accent3 = XLColor.FromArgb(7, 1, 1);
        theme.Accent4 = XLColor.FromArgb(8, 1, 1);
        theme.Accent5 = XLColor.FromArgb(9, 1, 1);
        theme.Accent6 = XLColor.FromArgb(10, 1, 1);
        theme.Hyperlink = XLColor.FromArgb(11, 1, 1);
        theme.FollowedHyperlink = XLColor.FromArgb(12, 1, 1);
        return ReadAllColors(wb);
    }

    private static XLColor[] ReadAllColors(XLWorkbook wb)
    {
        return Enum.GetValues<XLThemeColor>().Select(wb.Theme.ResolveThemeColor).ToArray();
    }

    #endregion Theme

    #region Calculation flags

    [Test]
    public void Calculation_flags_can_be_turned_off()
    {
        using var file = CreateFile(ws =>
        {
            ws.Workbook.ForceFullCalculation = true;
            ws.Workbook.FullCalculationOnLoad = true;
        });
        Assert.AreEqual(new[] { null, "1", "1", null }, ReadFlags(file));

        using var wb = new XLWorkbook(file);
        wb.CalculationOnSave = false;
        wb.ForceFullCalculation = false;
        wb.FullCalculationOnLoad = false;
        wb.FullPrecision = false;

        // The default value of the first and the last attribute is true.
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "0", null, null, "0" }, ReadFlags(saved));

        // A load and a save do not change the attributes.
        using var reloaded = new XLWorkbook(saved);
        using var savedAgain = PackageEditor.Save(reloaded);
        Assert.AreEqual(new[] { "0", null, null, "0" }, ReadFlags(savedAgain));
    }

    [Test]
    [Issue("218")]
    public void Calculation_flags_have_the_default_values_of_the_file_format()
    {
        using var file = CreateFile(ws => AssertDefaults(ws.Workbook));
        Assert.AreEqual(new string[] { null, null, null, null }, ReadFlags(file));

        using var wb = new XLWorkbook(file);
        AssertDefaults(wb);

        static void AssertDefaults(IXLWorkbook workbook)
        {
            Assert.IsTrue(workbook.CalculationOnSave);
            Assert.IsFalse(workbook.ForceFullCalculation);
            Assert.IsFalse(workbook.FullCalculationOnLoad);
            Assert.IsTrue(workbook.FullPrecision);
        }
    }

    [Test]
    [Issue("218")]
    public void Calculation_flags_that_are_turned_on_again_keep_their_attributes()
    {
        using var file = CreateFile(ws =>
        {
            ws.Workbook.CalculationOnSave = false;
            ws.Workbook.FullPrecision = false;
        });
        Assert.AreEqual(new[] { "0", null, null, "0" }, ReadFlags(file));

        using var wb = new XLWorkbook(file);
        Assert.IsFalse(wb.CalculationOnSave);
        Assert.IsFalse(wb.FullPrecision);
        wb.CalculationOnSave = true;
        wb.FullPrecision = true;

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { "1", null, null, "1" }, ReadFlags(saved));
    }

    private static string[] ReadFlags(MemoryStream file)
    {
        var properties = PackageEditor.Read(file, WorkbookPart).Descendants().Single(e => e.Name.LocalName == "calcPr");
        return [properties.Attribute("calcOnSave")?.Value, properties.Attribute("forceFullCalc")?.Value,
            properties.Attribute("fullCalcOnLoad")?.Value, properties.Attribute("fullPrecision")?.Value];
    }

    #endregion Calculation flags

    #region Conditional format

    [Test]
    public void Conditional_format_can_turn_font_properties_off()
    {
        using var file = CreateFile(ws => ws.Cell("A1").AddConditionalFormat().WhenEquals(1)
            .Font.SetBold(false).Font.SetItalic(false).Font.SetStrikethrough(false).Font.SetUnderline(XLFontUnderlineValues.None).Font.SetFontColor(XLColor.Red));
        const string expected = """<font><b val="0" /><i val="0" /><strike val="0" /><u val="none" /><color rgb="FFFF0000" /></font>""";
        Assert.AreEqual(expected, ReadFont(file));

        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(expected, ReadFont(saved));

        static string ReadFont(MemoryStream file) => PackageEditor.ReadElements(file, StylesPart, "dxf").Single()
            .Replace("<dxf>", "").Replace("</dxf>", "");
    }

    [Test]
    public void Conditional_format_without_font_property_does_not_write_it()
    {
        using var file = CreateFile(ws => ws.Cell("A1").AddConditionalFormat().WhenEquals(1).Font.SetBold(true));
        Assert.AreEqual(new[] { "<dxf><font><b /></font></dxf>" }, PackageEditor.ReadElements(file, StylesPart, "dxf"));
    }

    #endregion Conditional format

    #region Sheet view

    [TestCase(XLSheetViewOptions.PageBreakPreview, "zoomScaleSheetLayoutView")]
    [TestCase(XLSheetViewOptions.PageLayout, "zoomScalePageLayoutView")]
    public void View_mode_is_kept(XLSheetViewOptions view, string zoomAttribute)
    {
        using var file = CreateFile(ws =>
        {
            ws.SheetView.View = view;
            ws.SheetView.ZoomScale = 60;
        });
        PackageEditor.Edit(file, SheetPart, xml => xml.Replace(zoomAttribute + "=\"60\"", ""));
        using var wb = new XLWorkbook(file);
        var sheetView = wb.Worksheet(1).SheetView;
        Assert.AreEqual((view, 60, 100), (sheetView.View, sheetView.ZoomScale, sheetView.ZoomScaleNormal));

        using var saved = PackageEditor.Save(wb);
        var savedView = PackageEditor.Read(saved, SheetPart).Descendants().Single(e => e.Name.LocalName == "sheetView");
        Assert.AreEqual(view == XLSheetViewOptions.PageLayout ? "pageLayout" : "pageBreakPreview", savedView.Attribute("view")!.Value);
        Assert.AreEqual("60", savedView.Attribute("zoomScale")!.Value);
        Assert.AreEqual("60", savedView.Attribute(zoomAttribute)!.Value);
    }

    [Test]
    public void Copy_of_sheet_keeps_view_mode_and_zoom()
    {
        using var wb = new XLWorkbook();
        var view = wb.AddWorksheet("A").SheetView;
        view.View = XLSheetViewOptions.PageLayout;
        view.ZoomScale = 50;
        view.ZoomScaleNormal = 60;
        view.ZoomScaleSheetLayoutView = 70;

        var copy = wb.Worksheet("A").CopyTo("B").SheetView;
        Assert.AreEqual(
            (XLSheetViewOptions.PageLayout, 50, 60, 50, 70),
            (copy.View, copy.ZoomScale, copy.ZoomScaleNormal, copy.ZoomScalePageLayoutView, copy.ZoomScaleSheetLayoutView));
    }

    #endregion Sheet view

    #region Workbook protection

    [Test]
    public void Lock_properties_lock_workbook()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet();
        wb.Protect("p");
        wb.LockStructure = true;
        wb.LockWindows = true;
        Assert.True(wb.LockStructure);
        Assert.True(wb.LockWindows);

        using (var file = PackageEditor.Save(wb))
        {
            var protection = PackageEditor.Read(file, WorkbookPart).Descendants().Single(e => e.Name.LocalName == "workbookProtection");
            Assert.AreEqual(("1", "1"), (protection.Attribute("lockStructure")?.Value, protection.Attribute("lockWindows")?.Value));
        }

        wb.SetLockStructure(false).SetLockWindows(false);
        Assert.False(wb.LockStructure);
        Assert.False(wb.LockWindows);
    }

    #endregion Workbook protection

    #region Tabs

    [Test]
    public void Hidden_sheet_is_not_active()
    {
        using var file = CreateFileWithSheets();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("A").Hide();
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual((1u, 1u, ""), ReadTabs(saved));

        using var reloaded = new XLWorkbook(saved);
        Assert.True(reloaded.Worksheet("B").TabActive);
    }

    [Test]
    public void Save_removes_selection_of_hidden_sheet()
    {
        using var file = CreateFileWithSheets("A", "C");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("C").Hide();
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((0u, 0u, "A"), ReadTabs(saved));

        Assert.False(wb.Worksheet("C").TabSelected);
        wb.Worksheet("C").Unhide();
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((0u, 0u, "A"), ReadTabs(saved));
    }

    [Test]
    public void New_active_sheet_replaces_selection()
    {
        using var file = CreateFileWithSheets("A");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("B").SetTabActive();
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual((1u, 0u, "B"), ReadTabs(saved));
    }

    [Test]
    public void Selection_with_active_sheet_is_kept()
    {
        using var file = CreateFileWithSheets("A", "C");
        using var wb = new XLWorkbook(file);
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((0u, 0u, "A,C"), ReadTabs(saved));

        wb.Worksheet("C").SetTabActive();
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((2u, 0u, "A,C"), ReadTabs(saved));
    }

    [Test]
    public void Worksheet_can_replace_active_chart_sheet()
    {
        using var file = CreateFileWithSheets();
        AddActiveChartSheet(file);
        using var wb = new XLWorkbook(file);
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((0u, 0u, "Chart"), ReadTabs(saved));

        wb.Worksheet("B").SetTabActive();
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((2u, 0u, "B"), ReadTabs(saved));

        // The second save does not remove the selection of the first save.
        Assert.True(wb.Worksheet("B").TabSelected);
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((2u, 0u, "B"), ReadTabs(saved));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Worksheet_replaces_selection_of_dialog_and_macro_sheet(bool isMacroSheet)
    {
        using var file = CreateFileWithSheets();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart;
            var views = new SheetViews(new SheetView { WorkbookViewId = 0, TabSelected = true });
            OpenXmlPart part;
            if (isMacroSheet)
            {
                var macroSheetPart = workbookPart.AddNewPart<MacroSheetPart>();
                macroSheetPart.Macrosheet = new DocumentFormat.OpenXml.Office.Excel.Macrosheet(views, new SheetData());
                part = macroSheetPart;
            }
            else
            {
                var dialogSheetPart = workbookPart.AddNewPart<DialogsheetPart>();
                dialogSheetPart.DialogSheet = new DialogSheet(views);
                part = dialogSheetPart;
            }

            workbookPart.Workbook.Sheets.InsertAt(new Sheet { Name = "Other", SheetId = 9, Id = workbookPart.GetIdOfPart(part) }, 0);
        }

        using var wb = new XLWorkbook(file);
        using (var saved = PackageEditor.Save(wb, validate: false))
            Assert.AreEqual((0u, 0u, "Other"), ReadTabs(saved));

        wb.Worksheet("B").SetTabActive();
        using (var saved = PackageEditor.Save(wb, validate: false))
            Assert.AreEqual((2u, 0u, "B"), ReadTabs(saved));
    }

    [Test]
    public void File_without_active_tab_has_first_tab_active()
    {
        using var file = CreateFileWithSheets();
        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace(" activeTab=\"0\"", ""));
        using (var wb = new XLWorkbook(file))
            Assert.True(wb.Worksheet("A").TabActive);

        AddActiveChartSheet(file);
        using (var wb = new XLWorkbook(file))
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((0u, 0u, "Chart"), ReadTabs(saved));
    }

    [Test]
    public void Hidden_chart_sheet_is_not_active([Values("hidden", "veryHidden")] string state, [Values] bool hasActiveTab)
    {
        using var file = CreateFileWithSheets("A");
        AddActiveChartSheet(file);
        PackageEditor.Edit(file, WorkbookPart, xml =>
        {
            xml = xml.Replace("name=\"Chart\"", $"name=\"Chart\" state=\"{state}\"");
            return hasActiveTab ? xml : xml.Replace(" activeTab=\"0\"", "");
        });
        using var wb = new XLWorkbook(file);
        using var saved = PackageEditor.Save(wb);
        var (active, first, _) = ReadTabs(saved);
        Assert.AreEqual((1u, 1u), (active, first));
    }

    [Test]
    public void Selected_worksheet_replaces_selection_of_active_chart_sheet()
    {
        using var file = CreateFileWithSheets();
        AddActiveChartSheet(file);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("B").SetTabActive().SetTabSelected();
        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((2u, 0u, "B"), ReadTabs(saved));

        using (var saved = PackageEditor.Save(wb))
            Assert.AreEqual((2u, 0u, "B"), ReadTabs(saved));
    }

    [Test]
    public void Save_after_failed_save_in_place_keeps_selection_of_active_sheet()
    {
        using var file = CreateFileWithSheets();
        AddActiveChartSheet(file);
        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace("<x:bookViews>", "<x:fileVersion wrong=\"1\"/><x:bookViews>"));
        using var wb = new XLWorkbook(file);
        wb.Worksheet("B").SetTabActive();

        // The failed save does not remove the selection of the chart sheet from the source.
        Assert.Catch(() => wb.Save(validate: true));
        wb.Save(validate: false);
        Assert.AreEqual((2u, 0u, "B"), ReadTabs(file));
    }

    [Test]
    public void First_visible_tab_can_be_chart_sheet()
    {
        using var file = CreateFileWithSheets();
        AddActiveChartSheet(file);
        using var wb = new XLWorkbook(file);
        wb.Worksheet("A").SetTabActive().Hide();
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual((0u, 0u, "Chart"), ReadTabs(saved));
    }

    private static MemoryStream CreateFileWithSheets(params string[] selected)
    {
        using var wb = new XLWorkbook();
        foreach (var name in new[] { "A", "B", "C" })
            wb.AddWorksheet(name).TabSelected = selected.Contains(name);

        wb.Worksheet("A").SetTabActive();
        return PackageEditor.Save(wb);
    }

    private static void AddActiveChartSheet(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, true);
        var workbookPart = document.WorkbookPart;
        var part = workbookPart.AddNewPart<ChartsheetPart>();
        var drawingsPart = part.AddNewPart<DrawingsPart>();
        drawingsPart.WorksheetDrawing = new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing();
        part.Chartsheet = new Chartsheet(
            new ChartSheetViews(new ChartSheetView { WorkbookViewId = 0, TabSelected = true }),
            new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = part.GetIdOfPart(drawingsPart) });
        workbookPart.Workbook.Sheets.InsertAt(new Sheet { Name = "Chart", SheetId = 9, Id = workbookPart.GetIdOfPart(part) }, 0);
    }

    private static (uint Active, uint First, string Selected) ReadTabs(MemoryStream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart;
        var view = workbookPart.Workbook.BookViews.Elements<WorkbookView>().Single();
        var selected = workbookPart.Workbook.Sheets.Elements<Sheet>().Where(s => workbookPart.GetPartById(s.Id) switch
        {
            WorksheetPart part => part.Worksheet.SheetViews.Elements<SheetView>().Single().TabSelected?.Value == true,
            ChartsheetPart part => part.Chartsheet.ChartSheetViews.Elements<ChartSheetView>().Single().TabSelected?.Value == true,
            DialogsheetPart part => part.DialogSheet.SheetViews.Elements<SheetView>().Single().TabSelected?.Value == true,
            MacroSheetPart part => part.Macrosheet.SheetViews.Elements<SheetView>().Single().TabSelected?.Value == true,
            _ => false,
        });
        return (view.ActiveTab.Value, view.FirstSheet.Value, string.Join(',', selected.Select(s => s.Name.Value)));
    }

    #endregion Tabs

    #region Filter

    [Test]
    public void Filter_of_blank_cells_is_kept()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Header";
        ws.Cell("A2").Value = "x";
        ws.Cell("A4").Value = "y";
        ws.Range("A1:A4").SetAutoFilter().Column(1).AddFilter("x").AddFilter(Blank.Value);

        using var file = PackageEditor.Save(wb);
        const string expected = """<filters blank="1"><filter val="x" /></filters>""";
        Assert.AreEqual(new[] { expected }, PackageEditor.ReadElements(file, SheetPart, "filters"));

        using var reloaded = new XLWorkbook(file);
        ws = reloaded.Worksheets.Single();
        ws.AutoFilter.Reapply();
        Assert.AreEqual(new[] { false, false, true }, ws.Rows(2, 4).Select(r => r.IsHidden).ToArray());
        using var saved = PackageEditor.Save(reloaded);
        Assert.AreEqual(new[] { expected }, PackageEditor.ReadElements(saved, SheetPart, "filters"));
    }

    [Test]
    public void Loaded_table_filter_can_be_applied()
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Name = "b" }, new { Name = "a" }, new { Name = "c" } }, "T");
            ws.Table("T").AutoFilter.Column(1).AddFilter("a", false);
        });
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var filter = ws.Table("T").AutoFilter;
        Assert.True(filter.IsEnabled);

        filter.Reapply();
        Assert.AreEqual(new[] { true, false, true }, ws.Rows(2, 4).Select(r => r.IsHidden).ToArray());

        filter.Sort(1);
        Assert.AreEqual("a", ws.Cell("A2").Value);
        Assert.AreEqual(new[] { false, true, true }, ws.Rows(2, 4).Select(r => r.IsHidden).ToArray());
    }

    #endregion Filter

    private static MemoryStream CreateFile(Action<IXLWorksheet> change = null)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S1");
        change?.Invoke(ws);
        return PackageEditor.Save(wb);
    }
}
