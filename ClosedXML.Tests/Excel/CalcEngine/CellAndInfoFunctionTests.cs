using System.IO;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class CellAndInfoFunctionTests
{
    // The table of the documentation of Excel
    [TestCase("General", "G")]
    [TestCase("0", "F0")]
    [TestCase("#,##0", ",0")]
    [TestCase("0.00", "F2")]
    [TestCase("#,##0.00", ",2")]
    [TestCase("$#,##0_);($#,##0)", "C0")]
    [TestCase("$#,##0_);[Red]($#,##0)", "C0-")]
    [TestCase("$#,##0.00_);($#,##0.00)", "C2")]
    [TestCase("$#,##0.00_);[Red]($#,##0.00)", "C2-")]
    [TestCase("0%", "P0")]
    [TestCase("0.00%", "P2")]
    [TestCase("0.00E+00", "S2")]
    [TestCase("# ?/?", "G")]
    [TestCase("# ??/??", "G")]
    [TestCase("m/d/yy", "D4")]
    [TestCase("m/d/yy h:mm", "D4")]
    [TestCase("mm/dd/yy", "D4")]
    [TestCase("d-mmm-yy", "D1")]
    [TestCase("dd-mmm-yy", "D1")]
    [TestCase("d-mmm", "D2")]
    [TestCase("dd-mmm", "D2")]
    [TestCase("mmm-yy", "D3")]
    [TestCase("mm/dd", "D5")]
    [TestCase("h:mm AM/PM", "D7")]
    [TestCase("h:mm:ss AM/PM", "D6")]
    [TestCase("h:mm", "D9")]
    [TestCase("h:mm:ss", "D8")]
    // The rules for other formats
    [TestCase("@", "G")]
    [TestCase("0.0#", "F2")]
    [TestCase("0.00E+000", "S2")]
    [TestCase("0.0E-0", "S1")]
    [TestCase("#,##0;[Red]-#,##0", ",0-")]
    [TestCase("#,##0;[Color 10]-#,##0", ",0-")]
    [TestCase("[Red]0;-0", "F0")] // Only a color of the second section has an effect
    [TestCase("0;-0;[Red]0", "F0")]
    [TestCase("(0.0)", "F1()")]
    [TestCase("\\(0\\)", "F0()")]
    [TestCase("0_);(0)", "F0")]
    [TestCase("0;[Blue](0)", "F0-")]
    [TestCase("\"US$\" 0.00", "C2")]
    [TestCase("\\$0", "C0")]
    [TestCase("[$€-407]0.00", "C2")]
    [TestCase("[$EUR] 0", "C0")]
    [TestCase("0.00 \"kg\"", "F2")]
    [TestCase("0.0,,", "F1")]
    [TestCase("0,000", ",0")]
    [TestCase("[>100]0.0;0", "F1")]
    [TestCase("[$-409]d-mmm-yy", "D1")]
    [TestCase("[h]:mm", "D9")]
    [TestCase("mm:ss", "G")]
    [TestCase("yyyy", "G")]
    [TestCase("yyyy-mm-dd", "G")]
    [TestCase("mmm yyyy", "D3")]
    [TestCase("h AM/PM", "G")]
    [TestCase("dddd, mmmm dd, yyyy", "D2")]
    [TestCase("\"text\"", "G")]
    [TestCase("\"unclosed", "G")]
    [TestCase("[unclosed", "G")]
    [TestCase("0_", "F0")]
    [TestCase("0\\", "F0")]
    public void Format_has_code(string format, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Style.NumberFormat.Format = format;
        Assert.AreEqual((XLCellValue)expected, ws.Evaluate("CELL(\"format\",A1)"));
    }

    [TestCase("CELL(\"address\",B2:C3)", "$B$2")]
    [TestCase("CELL(\"ADDRESS\",B2)", "$B$2")] // The case has no effect
    [TestCase("CELL(\"address\",Data!B2)", "Data!$B$2")]
    [TestCase("CELL(\"address\",'My data'!AB20)", "'My data'!$AB$20")]
    [TestCase("CELL(\"coord\",C3)", "$A:$C$3")]
    [TestCase("CELL(\"contents\",A1:A2)", "text")]
    [TestCase("CELL(\"type\",A1)", "l")]
    [TestCase("CELL(\"type\",A2)", "v")]
    [TestCase("CELL(\"type\",A4)", "v")]
    [TestCase("CELL(\"type\",Z1)", "b")]
    [TestCase("CELL(\"type\",Data!B2)", "l")]
    [TestCase("CELL(\"prefix\",A1)", "'")]
    [TestCase("CELL(\"prefix\",A2)", "")]
    [TestCase("CELL(\"prefix\",Z1)", "")]
    [TestCase("CELL(\"prefix\",B1)", "'")]
    [TestCase("CELL(\"prefix\",B2)", "\"")]
    [TestCase("CELL(\"prefix\",B3)", "^")]
    [TestCase("CELL(\"prefix\",B4)", "\\")]
    [TestCase("CELL(\"prefix\",B5)", "")]
    [TestCase("CELL(\"format\",A2)", "F2")]
    [TestCase("CELL(\"filename\",A1)", "")]
    public void Result_is_text(string formula, string expected)
    {
        Assert.AreEqual((XLCellValue)expected, Evaluate(formula));
    }

    [TestCase("CELL(\"col\",C7)", 3)]
    [TestCase("CELL(\"row\",C7:D9)", 7)]
    [TestCase("CELL(\"sheet\",A1)", 1)]
    [TestCase("CELL(\"contents\",A2)", 12)]
    [TestCase("CELL(\"contents\",Z1)", 0)]
    [TestCase("CELL(\"protect\",A1)", 1)]
    [TestCase("CELL(\"protect\",A2)", 0)]
    [TestCase("CELL(\"color\",A3)", 1)]
    [TestCase("CELL(\"color\",A2)", 0)]
    [TestCase("CELL(\"parentheses\",A3)", 1)]
    [TestCase("CELL(\"parentheses\",A2)", 0)]
    [TestCase("SUM(CELL({\"row\",\"col\"},C7))", 10)]
    [TestCase("AREAS(B2:D4)", 1)]
    [TestCase("AREAS((B2:D4,E5,F6:I9))", 3)]
    [TestCase("AREAS(B2:D4 B2)", 1)]
    [TestCase("AREAS(Z1)", 1)]
    [TestCase("AREAS(Data!B2)", 1)]
    [TestCase("INFO(\"numfile\")", 3)]
    [TestCase("INFO(\"mode\")", 1)]
    [TestCase("INFO(\"OSRETURNCODE\")", 0)]
    public void Result_is_number(string formula, double expected)
    {
        Assert.AreEqual((XLCellValue)expected, Evaluate(formula));
    }

    [TestCase("CELL(\"row\")", XLError.NoValueAvailable)] // Excel uses the selected cell
    [TestCase("CELL(\"row\",)", XLError.NoValueAvailable)]
    [TestCase("CELL(\"nothing\",A1)", XLError.IncompatibleValue)]
    [TestCase("CELL(\"\",A1)", XLError.IncompatibleValue)]
    [TestCase("CELL(\"row\",1)", XLError.IncompatibleValue)]
    [TestCase("CELL(\"row\",{1,2})", XLError.IncompatibleValue)]
    [TestCase("CELL(\"row\",(A1,B1))", XLError.IncompatibleValue)]
    [TestCase("CELL(\"row\",Data:'My data'!A1)", XLError.IncompatibleValue)]
    [TestCase("CELL(\"row\",A1 B1)", XLError.NullValue)]
    [TestCase("CELL(\"row\",#REF!)", XLError.CellReference)]
    [TestCase("CELL(#N/A,A1)", XLError.NoValueAvailable)]
    [TestCase("CELL(\"contents\",A4)", XLError.DivisionByZero)]
    [TestCase("AREAS(B2:D4 E5)", XLError.NullValue)]
    [TestCase("AREAS(1)", XLError.IncompatibleValue)]
    [TestCase("AREAS({1,2})", XLError.IncompatibleValue)]
    [TestCase("AREAS(#REF!)", XLError.CellReference)]
    [TestCase("AREAS(Data:'My data'!A1)", XLError.IncompatibleValue)]
    [TestCase("INFO(\"directory\")", XLError.NoValueAvailable)] // The values describe the application
    [TestCase("INFO(\"origin\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"osversion\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"release\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"setlang\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"system\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"memavail\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"memused\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"totmem\")", XLError.NoValueAvailable)]
    [TestCase("INFO(\"nothing\")", XLError.IncompatibleValue)]
    [TestCase("INFO(Z1)", XLError.IncompatibleValue)]
    [TestCase("INFO(#DIV/0!)", XLError.DivisionByZero)]
    public void Invalid_argument_is_error(string formula, XLError expected)
    {
        Assert.AreEqual((XLCellValue)expected, Evaluate(formula));
    }

    [Test]
    public void Reference_to_own_cell_is_not_a_cycle_without_its_value()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B3").FormulaA1 = "CELL(\"row\",B3)";
        ws.Cell("B4").FormulaA1 = "CELL(\"filename\",B4)";
        Assert.AreEqual(3, ws.Cell("B3").Value);
        Assert.AreEqual(string.Empty, ws.Cell("B4").Value);
    }

    [Test]
    public void Width_is_array_with_width_and_default()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Column("B").Width = 12.6;
        ws.Column("C").Hide();
        ws.Cell("E1").SetDynamicFormulaA1("CELL(\"width\",A1)");
        ws.Cell("E2").SetDynamicFormulaA1("CELL(\"width\",B1)");
        ws.Cell("E3").SetDynamicFormulaA1("CELL(\"width\",C1)");
        ws.Cell("E4").FormulaA1 = "CELL(\"width\",B1)";
        Assert.AreEqual(8, ws.Cell("E1").Value);
        Assert.AreEqual(true, ws.Cell("F1").Value);
        Assert.AreEqual(13, ws.Cell("E2").Value);
        Assert.AreEqual(false, ws.Cell("F2").Value);
        Assert.AreEqual(0, ws.Cell("E3").Value);
        Assert.AreEqual(false, ws.Cell("F3").Value);
        Assert.AreEqual(13, ws.Cell("E4").Value);
        Assert.IsTrue(ws.Cell("F4").IsEmpty());
    }

    [Test]
    public void File_name_has_path_and_sheet()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(folder.FullName, "My file.xlsx");
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Report");
            ws.Cell("A1").FormulaA1 = "CELL(\"filename\",B1)";
            wb.SaveAs(path);
            wb.RecalculateAllFormulas();
            Assert.AreEqual($"{folder.FullName}{Path.DirectorySeparatorChar}[My file.xlsx]Report", ws.Cell("A1").Value);

            using var loaded = new XLWorkbook(path);
            loaded.RecalculateAllFormulas();
            Assert.AreEqual(ws.Cell("A1").Value, loaded.Worksheet(1).Cell("A1").Value);
        }
        finally
        {
            folder.Delete(true);
        }
    }

    [Test]
    public void New_sheet_name_changes_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Report");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").FormulaA1 = "CELL(\"address\",Report!B1)";
        other.Cell("A2").FormulaA1 = "A1";
        other.Cell("A3").FormulaA1 = "CELL(\"address\",name)";
        other.Range("A4:A5").FormulaArrayA1 = "CELL(\"address\",name)";
        wb.DefinedNames.Add("name", "Report!$C$1");
        Assert.AreEqual("Report!$B$1", other.Cell("A2").Value);
        Assert.AreEqual("Report!$C$1", other.Cell("A3").Value);
        Assert.AreEqual("Report!$C$1", other.Cell("A5").Value);

        ws.Name = "New";
        Assert.AreEqual("New!$B$1", other.Cell("A2").Value);
        Assert.AreEqual("New!$C$1", other.Cell("A3").Value);
        Assert.AreEqual("New!$C$1", other.Cell("A5").Value);
    }

    [TestCase(XLCalculateMode.Manual, "Manual")]
    [TestCase(XLCalculateMode.Auto, "Automatic")]
    [TestCase(XLCalculateMode.Default, "Automatic")]
    public void Info_has_calculation_mode(XLCalculateMode mode, string expected)
    {
        using var wb = new XLWorkbook();
        wb.CalculateMode = mode;
        Assert.AreEqual((XLCellValue)expected, wb.AddWorksheet().Evaluate("INFO(\"recalc\")"));
    }

    private static XLCellValue Evaluate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        wb.AddWorksheet("Data").Cell("B2").Value = "x";
        wb.AddWorksheet("My data");
        ws.Cell("A1").Value = "text";
        ws.Cell("A2").Value = 12;
        ws.Cell("A2").Style.NumberFormat.Format = "0.00";
        ws.Cell("A2").Style.Protection.Locked = false;
        ws.Cell("A3").Style.NumberFormat.Format = "(0);[Red]0";
        ws.Cell("A4").FormulaA1 = "1/0";
        ws.Range("B1:B5").Value = "text";
        ws.Cell("B1").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell("B2").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        ws.Cell("B3").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell("B4").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Fill;
        ws.Cell("B5").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Justify;

        // The value of a cell converts a blank result to 0.
        ws.Cell("J1").SetDynamicFormulaA1(formula);
        return ws.Cell("J1").Value;
    }
}
