// Keep this file CodeMaid organised and cleaned
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;
using System;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    [SetCulture("en-US")]
    public class LookupTests
    {
        private IXLWorksheet ws;

        #region Setup and teardown

        [OneTimeTearDown]
        public void Dispose()
        {
            ws.Workbook.Dispose();
        }

        [SetUp]
        public void Init()
        {
            ws = SetupWorkbook();
        }

        private IXLWorksheet SetupWorkbook()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            var data = new object[]
            {
                new {Id=1, OrderDate = DateTime.Parse("2015-01-06"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 95, UnitCost = 1.99, Total = 189.05 },
                new {Id=2, OrderDate = DateTime.Parse("2015-01-23"), Region = "Central", Rep = "Kivell", Item = "Binder", Units = 50, UnitCost = 19.99, Total = 999.5},
                new {Id=3, OrderDate = DateTime.Parse("2015-02-09"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 36, UnitCost = 4.99, Total = 179.64},
                new {Id=4, OrderDate = DateTime.Parse("2015-02-26"), Region = "Central", Rep = "Gill", Item = "Pen", Units = 27, UnitCost = 19.99, Total = 539.73},
                new {Id=5, OrderDate = DateTime.Parse("2015-03-15"), Region = "West", Rep = "Sorvino", Item = "Pencil", Units = 56, UnitCost = 2.99, Total = 167.44},
                new {Id=6, OrderDate = DateTime.Parse("2015-04-01"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 4.99, Total = 299.4},
                new {Id=7, OrderDate = DateTime.Parse("2015-04-18"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 75, UnitCost = 1.99, Total = 149.25},
                new {Id=8, OrderDate = DateTime.Parse("2015-05-05"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
                new {Id=9, OrderDate = DateTime.Parse("2015-05-22"), Region = "West", Rep = "Thompson", Item = "Pencil", Units = 32, UnitCost = 1.99, Total = 63.68},
                new {Id=10, OrderDate = DateTime.Parse("2015-06-08"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 8.99, Total = 539.4},
                new {Id=11, OrderDate = DateTime.Parse("2015-06-25"), Region = "Central", Rep = "Morgan", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
                new {Id=12, OrderDate = DateTime.Parse("2015-07-12"), Region = "East", Rep = "Howard", Item = "Binder", Units = 29, UnitCost = 1.99, Total = 57.71},
                new {Id=13, OrderDate = DateTime.Parse("2015-07-29"), Region = "East", Rep = "Parent", Item = "Binder", Units = 81, UnitCost = 19.99, Total = 1619.19},
                new {Id=14, OrderDate = DateTime.Parse("2015-08-15"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 35, UnitCost = 4.99, Total = 174.65},
                new {Id=15, OrderDate = DateTime.Parse("2015-09-01"), Region = "Central", Rep = "Smith", Item = "Desk", Units = 2, UnitCost = 125, Total = 250},
                new {Id=16, OrderDate = DateTime.Parse("2015-09-18"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 16, UnitCost = 15.99, Total = 255.84},
                new {Id=17, OrderDate = DateTime.Parse("2015-10-05"), Region = "Central", Rep = "Morgan", Item = "Binder", Units = 28, UnitCost = 8.99, Total = 251.72},
                new {Id=18, OrderDate = DateTime.Parse("2015-10-22"), Region = "East", Rep = "Jones", Item = "Pen", Units = 64, UnitCost = 8.99, Total = 575.36},
                new {Id=19, OrderDate = DateTime.Parse("2015-11-08"), Region = "East", Rep = "Parent", Item = "Pen", Units = 15, UnitCost = 19.99, Total = 299.85},
                new {Id=20, OrderDate = DateTime.Parse("2015-11-25"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 96, UnitCost = 4.99, Total = 479.04},
                new {Id=21, OrderDate = DateTime.Parse("2015-12-12"), Region = "Central", Rep = "Smith", Item = "Pencil", Units = 67, UnitCost = 1.29, Total = 86.43},
                new {Id=22, OrderDate = DateTime.Parse("2015-12-29"), Region = "East", Rep = "Parent", Item = "Pen Set", Units = 74, UnitCost = 15.99, Total = 1183.26},
                new {Id=23, OrderDate = DateTime.Parse("2016-01-15"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 46, UnitCost = 8.99, Total = 413.54},
                new {Id=24, OrderDate = DateTime.Parse("2016-02-01"), Region = "Central", Rep = "Smith", Item = "Binder", Units = 87, UnitCost = 15, Total = 1305},
                new {Id=25, OrderDate = DateTime.Parse("2016-02-18"), Region = "East", Rep = "Jones", Item = "Binder", Units = 4, UnitCost = 4.99, Total = 19.96},
                new {Id=26, OrderDate = DateTime.Parse("2016-03-07"), Region = "West", Rep = "Sorvino", Item = "Binder", Units = 7, UnitCost = 19.99, Total = 139.93},
                new {Id=27, OrderDate = DateTime.Parse("2016-03-24"), Region = "Central", Rep = "Jardine", Item = "Pen Set", Units = 50, UnitCost = 4.99, Total = 249.5},
                new {Id=28, OrderDate = DateTime.Parse("2016-04-10"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 66, UnitCost = 1.99, Total = 131.34},
                new {Id=29, OrderDate = DateTime.Parse("2016-04-27"), Region = "East", Rep = "Howard", Item = "Pen", Units = 96, UnitCost = 4.99, Total = 479.04},
                new {Id=30, OrderDate = DateTime.Parse("2016-05-14"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 53, UnitCost = 1.29, Total = 68.37},
                new {Id=31, OrderDate = DateTime.Parse("2016-05-31"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 80, UnitCost = 8.99, Total = 719.2},
                new {Id=32, OrderDate = DateTime.Parse("2016-06-17"), Region = "Central", Rep = "Kivell", Item = "Desk", Units = 5, UnitCost = 125, Total = 625},
                new {Id=33, OrderDate = DateTime.Parse("2016-07-04"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 62, UnitCost = 4.99, Total = 309.38},
                new {Id=34, OrderDate = DateTime.Parse("2016-07-21"), Region = "Central", Rep = "Morgan", Item = "Pen Set", Units = 55, UnitCost = 12.49, Total = 686.95},
                new {Id=35, OrderDate = DateTime.Parse("2016-08-07"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 42, UnitCost = 23.95, Total = 1005.9},
                new {Id=36, OrderDate = DateTime.Parse("2016-08-24"), Region = "West", Rep = "Sorvino", Item = "Desk", Units = 3, UnitCost = 275, Total = 825},
                new {Id=37, OrderDate = DateTime.Parse("2016-09-10"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 7, UnitCost = 1.29, Total = 9.03},
                new {Id=38, OrderDate = DateTime.Parse("2016-09-27"), Region = "West", Rep = "Sorvino", Item = "Pen", Units = 76, UnitCost = 1.99, Total = 151.24},
                new {Id=39, OrderDate = DateTime.Parse("2016-10-14"), Region = "West", Rep = "Thompson", Item = "Binder", Units = 57, UnitCost = 19.99, Total = 1139.43},
                new {Id=40, OrderDate = DateTime.Parse("2016-10-31"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 14, UnitCost = 1.29, Total = 18.06},
                new {Id=41, OrderDate = DateTime.Parse("2016-11-17"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 11, UnitCost = 4.99, Total = 54.89},
                new {Id=42, OrderDate = DateTime.Parse("2016-12-04"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 94, UnitCost = 19.99, Total = 1879.06},
                new {Id=43, OrderDate = DateTime.Parse("2016-12-21"), Region = "Central", Rep = "Andrews", Item = "Binder", Units = 28, UnitCost = 4.99, Total = 139.72}
            };
            ws.FirstCell()
                .CellBelow()
                .CellRight()
                .InsertTable(data);

            return ws;
        }

        #endregion Setup and teardown

        [TestCase("ADDRESS(2,3)", "$C$2")]
        [TestCase("ADDRESS(2,3,2)", "C$2")]
        [TestCase("ADDRESS(2,3,3)", "$C2")]
        [TestCase("ADDRESS(2,3,4)", "C2")]
        [TestCase("ADDRESS(2,3,2,FALSE)", "R2C[3]")]
        [TestCase("ADDRESS(2,3,4,FALSE)", "R[2]C[3]")]
        [TestCase("ADDRESS(2,3,1,FALSE,\"[Book1]Sheet1\")", "'[Book1]Sheet1'!R2C3")]
        [TestCase("ADDRESS(2,3,1,FALSE,\"EXCEL SHEET\")", "'EXCEL SHEET'!R2C3")]
        [TestCase("ADDRESS(2.9,3.9,1,TRUE,\"Sheet1\")", "Sheet1!$C$2")]
        [TestCase("ADDRESS(1048576,16384)", "$XFD$1048576")]
        [TestCase("ADDRESS(1,1,,,)", "$A$1")]
        [TestCase("ADDRESS(1,1,1,TRUE,\"\")", "!$A$1")]
        [TestCase("ADDRESS(1,1,1,TRUE,\"TRUE\")", "'TRUE'!$A$1")]
        [TestCase("ADDRESS(1,1,1,TRUE,\"FALSE\")", "'FALSE'!$A$1")]
        public void Address(string formula, string expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [TestCase("ADDRESS(0,1)")]
        [TestCase("ADDRESS(1,0)")]
        [TestCase("ADDRESS(1048577,1)")]
        [TestCase("ADDRESS(1,16385)")]
        [TestCase("ADDRESS(1,1,0)")]
        [TestCase("ADDRESS(1,1,5)")]
        public void Address_out_of_range_arguments_return_value_error(string formula)
        {
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Choose()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A2").InsertData(new[] { "1st", "2nd", "3rd", "Finished" });
            sheet.Cell("B2").InsertData(new[] { "Nails", "Screws", "Nuts", "Bolts" });
            sheet.Cell("C2").InsertData(new[] { 23, 45, 12, 10 });

            // Examples from the documentation
            Assert.AreEqual("2nd", sheet.Evaluate("CHOOSE(2,A2,A3,A4,A5)"));
            Assert.AreEqual("Bolts", sheet.Evaluate("CHOOSE(4,B2,B3,B4,B5)"));
            Assert.AreEqual("world", sheet.Evaluate("CHOOSE(3,\"Wide\",115,\"world\",8)"));

            // CHOOSE returns a reference, so it can be a part of a range
            Assert.AreEqual(80, sheet.Evaluate("SUM(C2:CHOOSE(2,C3,C4,C5))"));
        }

        [TestCase("CHOOSE(2.9,1,2)", 2)]
        [TestCase("CHOOSE(2,1,)", 0)]
        [TestCase("CHOOSE(0,1)", XLError.IncompatibleValue)]
        [TestCase("CHOOSE(3,1,2)", XLError.IncompatibleValue)]
        [TestCase("CHOOSE(#DIV/0!,1,2)", XLError.DivisionByZero)]
        public void Choose_index(string formula, object expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Column()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            wb.AddWorksheet("Other");

            // If no argument, function uses the address of the cell that contains the formula
            Assert.AreEqual(4, ws.Cell("D1").SetFormulaA1("COLUMN()").Value);

            // With a reference, it returns the column number
            Assert.AreEqual(26, ws.Cell("A1").SetFormulaA1("COLUMN(Z14)").Value);

            // If a single column is used, return the column number 
            Assert.AreEqual(3, ws.Cell("A2").SetFormulaA1("COLUMN(C:C)").Value);

            // Return a horizontal array for multiple columns. Use SUM to verify content of an array since ROWS/COLUMNS don't work yet.
            Assert.AreEqual(3 + 4, ws.Cell("A3").SetFormulaA1("SUM(COLUMN(C:D))").Value);
            Assert.AreEqual(5 + 6 + 7, ws.Cell("A3").SetFormulaA1("SUM(COLUMN(E1:G10))").Value);

            // Not contiguous range (multiple areas) returns #REF!
            Assert.AreEqual(XLError.CellReference, ws.Cell("A4").SetFormulaA1("COLUMN((D5:G10,I8:K12))").Value);

            // Invalid references return #REF!
            Assert.AreEqual(XLError.CellReference, ws.Cell("A5").SetFormulaA1("COLUMN(NonExistent!F10)").Value);

            // Return column number even for different worksheet
            Assert.AreEqual(5, ws.Cell("A6").SetFormulaA1("COLUMN(Other!E7)").Value);

            // Unexpected types return error
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A8").SetFormulaA1("COLUMN(TRUE)").Value);
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A7").SetFormulaA1("COLUMN(5)").Value);
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A8").SetFormulaA1("COLUMN(\"C5\")").Value);
            Assert.AreEqual(XLError.DivisionByZero, ws.Cell("A9").SetFormulaA1("COLUMN(#DIV/0!)").Value);
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A10").SetFormulaA1("COLUMN(\"C5\")").Value);
        }

        [Test]
        public void Columns_Blank_ReturnsValueError()
        {
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("COLUMNS(IF(TRUE,,))"));
        }

        [TestCase("0")]
        [TestCase("1")]
        [TestCase("99")]
        [TestCase("-10")]
        [TestCase("TRUE")]
        [TestCase("FALSE")]
        [TestCase("\"\"")]
        [TestCase("\"A\"")]
        [TestCase("\"Hello World\"")]
        public void Columns_ScalarValues_ReturnsOne(string value)
        {
            Assert.AreEqual(1, XLWorkbook.EvaluateExpr($"COLUMNS({value})"));
        }

        [Test]
        public void Columns_Error_ReturnsError()
        {
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("COLUMNS(#DIV/0!)"));
        }

        [TestCase("{1}", 1)]
        [TestCase("{1;2;3}", 1)]
        [TestCase("{1,2,3,4;5,6,7,8}", 4)]
        [TestCase("{TRUE,\"Z\";#DIV/0!,4}", 2)]
        public void Columns_Arrays_ReturnsNumberOfColumns(string array, int expectedColumnCount)
        {
            Assert.AreEqual(expectedColumnCount, XLWorkbook.EvaluateExpr($"COLUMNS({array})"));
        }

        [TestCase("A1", 1)]
        [TestCase("A1:A6", 1)]
        [TestCase("B2:D6", 3)]
        [TestCase("E7:AA14", 23)]
        public void Columns_References_ReturnsNumberOfColumns(string range, int expectedColumnCount)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            Assert.AreEqual(expectedColumnCount, sheet.Evaluate($"COLUMNS({range})"));
        }

        [Test]
        public void Columns_NonContiguousReferences_ReturnsReferenceError()
        {
            // Spec says #NULL!, but Excel says #REF!
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("COLUMNS((A1,C3))"));
        }

        [Test]
        public void Hlookup()
        {
            // Since HLOOKUP requires values to be sorted, we can't use created data.
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("B2").InsertData(new[]
            {
                new object[] { 1, 3, 5, 10 },
                new object[] { "A", "B", "C", "D" },
            });

            // Range lookup false = exact match
            var value = sheet.Evaluate(@"HLOOKUP(3,B2:E3,2,FALSE)");
            Assert.AreEqual("B", value);

            // Text values are looked up case insensitive.
            value = sheet.Evaluate(@"HLOOKUP(""c"",B3:E3,1,FALSE)");
            Assert.AreEqual("C", value);

            // Value not present in the range for exact search
            // Empty string is not same as blank.
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"HLOOKUP("""",A2:E2,1,FALSE)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"HLOOKUP(50,B2:E3,1,FALSE)"));

            // Value in approximate search that is lower than first element
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"HLOOKUP(-10,B2:E3,2,TRUE)"));
        }

        [Test]
        public void Hlookup_UnexpectedArguments()
        {
            // Lookup value can't be an error
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr(@"HLOOKUP(#DIV/0!,{1,2},1)"));

            // Text value can't be over 255 chars
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"HLOOKUP(\"{new string('A', 256)}\",{{\"A\"}},1)"));

            // Range can only be array or a reference. If other type, it returns the error #N/A
            Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr(@"HLOOKUP(""value"",1,1)"));
            Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr(@"HLOOKUP(""value"",TRUE,1)"));

            // If range is a non-contiguous range, #N/A
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"HLOOKUP(""Units"",(B2:I5,B6:I10),1)"));

            // The row index number must be at most the same as height of the range. It is 5 here, but range is 4 cell high.
            Assert.AreEqual(XLError.CellReference, ws.Evaluate(@"HLOOKUP(""value"",B2:I5,5,FALSE)"));

            // The row index number must be at least 1. It is 0 here.
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr(@"HLOOKUP(1,{1,2},0,FALSE)"));
        }

        [Test]
        public void Hlookup_truncates_row_index_number_parameter()
        {
            // If row index number is not a whole number, it is truncated, so here 1.9 is truncated to 1
            Assert.AreEqual(7, ws.Evaluate(@"HLOOKUP(7,{5,7,9},1.9)"));
        }

        [Test]
        public void Hlookup_converts_blank_lookup_value_to_number_zero()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A1").InsertData(new[]
            {
                new object[] { -1, 0, 1 },
                new object[] { "-one", "zero", "one"},
            });

            var actual = worksheet.Evaluate("HLOOKUP(IF(TRUE,,),A1:C2,2)");

            Assert.AreEqual("zero", actual);
        }

        [Test]
        public void Hlookup_approximate_search_omits_values_with_different_type()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A1").Value = "0";
            worksheet.Cell("B1").Value = "1";
            worksheet.Cell("C1").Value = 1;
            worksheet.Cell("D1").Value = "0";
            worksheet.Cell("E1").Value = "text";
            worksheet.Cell("F1").Value = Blank.Value;
            worksheet.Cell("G1").Value = 2;
            worksheet.Cell("A2").InsertData(Enumerable.Range(1, 7).Select(x => $"Column {x}"), true);

            var actual = worksheet.Evaluate("HLOOKUP(1.9,A1:G2,2,TRUE)");
            Assert.AreEqual("Column 3", actual);
        }

        [TestCase(@"HLOOKUP(""b*"",{""apple"",""banana"";1,2},2,FALSE)", 2)]
        [TestCase(@"HLOOKUP(""?pple"",{""banana"",""apple"";1,2},2,FALSE)", 2)]
        [TestCase(@"HLOOKUP(""~*"",{""a*"",""*"";1,2},2,FALSE)", 2)]
        [TestCase(@"HLOOKUP(""1*"",{1,""10"";1,2},2,FALSE)", 2)]
        [TestCase(@"HLOOKUP(""*"",{1,TRUE;1,2},2,FALSE)", XLError.NoValueAvailable)]
        public void Hlookup_exact_search_uses_wildcards_for_text(string formula, object expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Hlookup_approximate_search_matches_excel_for_unsorted_values()
        {
            // Data and Excel result from Apache POI test data FormulaEvalTestData.xls. The last text
            // "AREA (rows)" is less than the lookup value, but Excel returns the column found by bisection.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[]
            {
                new object[] { "INTEGRAL", "DOUBLE", "BLANK", "STRING", "REF", "AREA (rows)" },
                new object[] { 1, 2, 3, 4, 5, 6, 7 },
            });

            Assert.AreEqual(4, ws.Evaluate(@"HLOOKUP(""STRING"",A1:G2,2,TRUE)"));
        }

        [Test]
        public void Hlookup_with_range_containing_only_cells_with_different_type_returns_NA_error()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = "text";
            Assert.AreEqual(XLError.NoValueAvailable, sheet.Evaluate("HLOOKUP(1,A1,1,TRUE)"));
        }

        [Test]
        public void Hlookup_approximate_search_returns_last_column_for_multiple_equal_values()
        {
            var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").InsertData(new object[]
            {
                new object[] { 1, 3, 3, 3, 3, 3, 3, 9 },
                new object[] { "A", "B", "C", "D", "E", "F", "G", "H" },
            });

            // If there is a section of values with same value, return the value at the highest column
            var actual = sheet.Evaluate("HLOOKUP(3, A1:H2, 2, TRUE)");
            Assert.AreEqual("G", actual);

            // If the last value is in the highest column, just return value outright
            actual = sheet.Evaluate("HLOOKUP(3, B1:G2, 2, TRUE)");
            Assert.AreEqual("G", actual);
        }

        [Test]
        public void Hyperlink()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();

            var cell = sheet.Cell("B3");
            cell.FormulaA1 = "HYPERLINK(\"http://github.com/ClosedXML/ClosedXML\")";
            Assert.AreEqual("http://github.com/ClosedXML/ClosedXML", cell.Value);
            Assert.False(cell.HasHyperlink);

            cell = sheet.Cell("B4");
            cell.FormulaA1 = "HYPERLINK(\"mailto:jsmith@github.com\", \"jsmith@github.com\")";
            Assert.AreEqual("jsmith@github.com", cell.Value);
            Assert.False(cell.HasHyperlink);

            cell = sheet.Cell("B5");
            cell.FormulaA1 = "HYPERLINK(\"[Test.xlsx]Sheet1!A5\", \"Cell A5\")";
            Assert.AreEqual("Cell A5", cell.Value);
            Assert.False(cell.HasHyperlink);
        }

        [Test]
        public void Index_reference()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("B2").Value = "B2";
            sheet.Cell("B4").Value = "B4";
            sheet.Cell("B5").Value = "B5";
            sheet.Cell("E2").Value = "E2";
            sheet.Cell("E4").Value = "E4";

            // A single cell
            AssertIndex("INDEX(B2:J12, 3, 4)", 1, 1, "E4");

            // Row number is omitted, so take all rows from the range. The result is a column E2:E12
            AssertIndex("INDEX(B2:J12, 0, 4)", 11, 1, "E2");
            AssertIndex("INDEX(B2:J12, , 4)", 11, 1, "E2");

            // Column number is omitted, so take all column from the range. The result is a column B4:J4
            AssertIndex("INDEX(B2:J12, 3, 0)", 1, 9, "B4");
            AssertIndex("INDEX(B2:J12, 3, )", 1, 9, "B4");

            // The range is a row and there is only one parameter. Take the index from the row.
            AssertIndex("INDEX(B2:I2, 4)", 1, 1, "E2");

            // The range is a column and there is only one parameter. Take the index from the column.
            AssertIndex("INDEX(B2:B12, 4)", 1, 1, "B5");

            // Take whole range.
            AssertIndex("INDEX(B2:J12, 0, 0)", 11, 9, "B2");

            // Select second area from multi-area reference
            AssertIndex("INDEX((H4:J10, B2:J12, A1), 1, 1, 2)", 1, 1, "B2");
            return;

            void AssertIndex(string formula, int rows, int cols, XLCellValue value)
            {
                Assert.AreEqual(value, sheet.Evaluate($"INDEX({formula},1,1)"));
                Assert.AreEqual(rows, sheet.Evaluate($"ROWS({formula})"));
                Assert.AreEqual(cols, sheet.Evaluate($"COLUMNS({formula})"));
                Assert.AreEqual(true, sheet.Evaluate($"ISREF({formula})"));
            }
        }

        [Test]
        public void Index_reference_errors()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();

            // Row bounds
            Assert.AreEqual(XLError.IncompatibleValue, sheet.Evaluate("INDEX(A1, -1, 1)"));

            // An error value is the result for each position.
            Assert.AreEqual(XLError.DivisionByZero, sheet.Evaluate("INDEX(1/0, 2)"));
            Assert.AreEqual(XLError.NumberInvalid, sheet.Evaluate("INDEX(GEOMEAN({3,3},4,,6,7), 2)"));
            Assert.AreEqual(XLError.CellReference, sheet.Evaluate("INDEX({#DIV/0!}, 2)"));
            Assert.AreEqual(XLError.CellReference, sheet.Evaluate("INDEX(B3:C5, 4, 1)"));

            // Column bounds
            Assert.AreEqual(XLError.IncompatibleValue, sheet.Evaluate("INDEX(A1, 1, -1)"));
            Assert.AreEqual(XLError.CellReference, sheet.Evaluate("INDEX(B3:C5, 1, 3)"));

            // Area bounds
            Assert.AreEqual(XLError.IncompatibleValue, sheet.Evaluate("INDEX((A1, B1, C1), 1, 1, 0)"));
            Assert.AreEqual(XLError.CellReference, sheet.Evaluate("INDEX((A1, B1, C1),1, 1, 4)"));
        }

        [Test]
        public void Index_array()
        {
            // A single element
            AssertIndex("INDEX({1,2,3;4,5,6}, 2, 3)", 1, 1, 6);

            // Row number is omitted, so take all rows from the array at third column. The result is a column {3;6}
            AssertIndex("INDEX({1,2,3;4,5,6}, 0, 3)", 2, 1, 3);
            AssertIndex("INDEX({1,2,3;4,5,6}, , 3)", 2, 1, 3);

            // Column number is omitted, so take all columns from the array at second row. The result is a row {4,5,6}
            AssertIndex("INDEX({1,2,3;4,5,6}, 2, 0)", 1, 3, 4);
            AssertIndex("INDEX({1,2,3;4,5,6}, 2, )", 1, 3, 4);

            // The array is a row and there is only one parameter. Take the index from the row.
            AssertIndex("INDEX({1,2,3,4,5,6,7}, 5)", 1, 1, 5);

            // The array is a column and there is only one parameter. Take the index from the column.
            AssertIndex("INDEX({1;2;3;4;5;6;7}, 6)", 1, 1, 6);

            // Take whole range.
            AssertIndex("INDEX({1,2,3;4,5,6}, 0, 0)", 2, 3, 1);

            return;

            void AssertIndex(string formula, int rows, int cols, XLCellValue value)
            {
                Assert.AreEqual(value, XLWorkbook.EvaluateExpr(formula));
                Assert.AreEqual(rows, XLWorkbook.EvaluateExpr($"ROWS({formula})"));
                Assert.AreEqual(cols, XLWorkbook.EvaluateExpr($"COLUMNS({formula})"));
                Assert.AreEqual(false, XLWorkbook.EvaluateExpr($"ISREF({formula})"));
            }
        }

        [Test]
        public void Index_array_errors()
        {
            // Row bounds
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX({1}, -1, 1)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX({1,2;3,4;5,6}, 4, 1)"));

            // Column bounds
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX({1}, 1, -1)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX({1,2;3,4;5,6}, 1, 3)"));

            // Area bounds
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX({1}, 1, 1, 0)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX({1}, 1, 1, 2)"));
        }

        [Test]
        public void Index_scalar()
        {
            Assert.AreEqual("Text", XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1)"));
            Assert.AreEqual("Text", XLWorkbook.EvaluateExpr("INDEX(\"Text\", 0, 0)"));
            Assert.AreEqual(2, XLWorkbook.EvaluateExpr("TYPE(INDEX(\"Text\", 1, 1))"));
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX(IF(TRUE,), 1, 1)"));

            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX(\"Text\", -1, 1)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX(\"Text\", 2, 1)"));
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, -1)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 2)"));
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1, 0)"));
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX(\"Text\", 1, 1, 2)"));
        }

        [TestCase(@"MATCH(""Rep"", B2:I2, 0)", 4)]
        [TestCase(@"MATCH(""Rep"", A2:Z2, 0)", 5)]
        [TestCase(@"MATCH(""REP"", B2:I2, 0)", 4)]
        [TestCase(@"MATCH(95, B3:I3, 0)", 6)]
        [TestCase(@"MATCH(DATE(2015,1,6), B3:I3, 0)", 2)]
        [TestCase(@"MATCH(1.99, 3:3, 0)", 8)]
        [TestCase(@"MATCH(43, B:B, 0)", 45)]
        [TestCase(@"MATCH(""cENtraL"", D3:D45, 0)", 2)]
        [TestCase(@"MATCH(4.99, H:H, 0)", 5)]
        [TestCase(@"MATCH(""Rapture"", B2:I2, 1)", 2)]
        [TestCase(@"MATCH(22.5, B3:B45, 1)", 22)]
        [TestCase(@"MATCH(""Rep"", B2:I2)", 4)]
        [TestCase(@"MATCH(""Rep"", B2:I2, 1)", 4)]
        [TestCase(@"MATCH(E2, B2:I2, 0)", 4)]
        [TestCase(@"MATCH(40, G3:G6, -1)", 2)]
        [TestCase(@"MATCH(""Rep"", B2:I5)", XLError.NoValueAvailable)]
        [TestCase(@"MATCH(""Dummy"", B2:I2, 0)", XLError.NoValueAvailable)]
        [TestCase(@"MATCH(4.5,B3:B45,-1)", XLError.NoValueAvailable)]
        public void Match_demo_sheet(string formula, object result)
        {
            var actual = ws.Evaluate(formula);
            Assert.AreEqual(result, actual);
        }

        [Test]
        public void Match_examples()
        {
            // Examples from specification
            Assert.AreEqual(2, XLWorkbook.EvaluateExpr("MATCH(39,{25,38,40,41},1)"));
            Assert.AreEqual(4, XLWorkbook.EvaluateExpr("MATCH(41,{25,38,40,41},0)"));

            // Example from office website
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").InsertData(new object[]
            {
                ("Product", "Count"),
                ("Bananas", 25),
                ("Oranges", 38),
                ("Apples", 40),
                ("Pears", 41),
            });

            Assert.AreEqual(2, sheet.Evaluate("MATCH(39,B2:B5,1)"));
            Assert.AreEqual(4, sheet.Evaluate("MATCH(41,B2:B5,0)"));
            Assert.AreEqual(XLError.NoValueAvailable, sheet.Evaluate("MATCH(40,B2:B5,-1)"));
        }

        [TestCase("MATCH(5, {10,5,4,5,5,5,5,5}, -1)", 2)] // Doesn't use bisection, otherwise it would pick later position
        [TestCase("MATCH(5, {10,4,5}, -1)", 1)] // Because 4 is less than the target, search stops. Values should be descending.
        [TestCase("MATCH(5, {\"5\",10,\"4\",FALSE,TRUE,#DIV/0!,5,3}, -1)", 7)] // Non-target values are ignored
        [TestCase("MATCH(6, {\"4\",10,\"4\",FALSE,TRUE,#DIV/0!,5,3}, -1)", 2)] // Returned position is of the correct type, not just before less than target.
        [TestCase("MATCH(5, {\"5\"}, -1)", XLError.NoValueAvailable)] // String values are not converted to numbers
        [TestCase("MATCH(5, {4}, -1)", XLError.NoValueAvailable)]
        [TestCase("MATCH(5, {10}, -1)", 1)]
        [TestCase("MATCH(5, {TRUE}, -1)", XLError.NoValueAvailable)]
        [TestCase("MATCH(\"c\", {\"E\",4,\"D\",\"B\"}, -1)", 3)]
        [TestCase("MATCH(FALSE, {TRUE,TRUE,\"FALSE\",0,FALSE,FALSE}, -1)", 5)]
        public void Match_from_descending(string formula, object result)
        {
            var actual = XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(result, actual);
        }

        [TestCase("MATCH(35,{25,38,24,35,70},0)", 4)] // Finds value even in unsorted
        [TestCase("MATCH(35,{\"35\",38,24,35,70},0)", 4)] // String values are not converted, must match type
        [TestCase("MATCH(1,{5},0)", XLError.NoValueAvailable)] // Nothing found
        [TestCase("MATCH(\"35\",{35,38,24,\"35\",70},0)", 4)] // String target is not converted, must match type
        [TestCase("MATCH(\"c*\",{\"a\",\"cd\"},0)", 2)] // Consider string targets wildcards
        [TestCase("MATCH(TRUE, {0,\"TRUE\",FALSE,TRUE,1},0)", 4)]
        [TestCase("MATCH(\">5\",{9,\">5\"},0)", 2)] // String target is not a comparison
        [TestCase("MATCH(\"TRUE\",{TRUE,\"TRUE\"},0)", 2)] // String target is not a logical value
        [TestCase("MATCH(\"5\",{5,\"05\",\"5\"},0)", 3)] // String target is not a number
        [TestCase("MATCH(\"~*\",{\"a\",\"*\"},0)", 2)] // Tilde escapes a wildcard
        public void Match_from_unsorted(string formula, object result)
        {
            var actual = XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(result, actual);
        }

        [TestCase("MATCH(39,{25,38,38,38,40,41},1)", 4)] // When there is a sequence of target values, return last one
        [TestCase("MATCH(20,{25,38,40},1)", XLError.NoValueAvailable)] // Nothing found, even smallest value is greater than target
        [TestCase("MATCH(25,{20,TRUE,FALSE,38,40},1)", 1)] // If found value is <= target, return position of value, not subsequent types that are ignored
        [TestCase("MATCH(8, {FALSE;FALSE}, 1)", XLError.NoValueAvailable)] // Not even one value of target type
        [TestCase("MATCH(5, {1,2,3}, 1)", 3)] // If target value is greater than the last element of same type, return the position of the last element
        [TestCase("MATCH(\"b\",{\"a\",1,\"z\"},1)", 1)] // Bisection ends at a value of a different type, return the position of a value with the target type
        public void Match_from_ascending(string formula, object result)
        {
            var actual = XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(result, actual);
        }

        [TestCase("MATCH(17, {14;5;3;5;11;12;11;13;13;4})", 10)]
        [TestCase("MATCH(12, {5;15;18;18;11;1;15;17})", 1)]
        [TestCase("MATCH(4, {10,3,FALSE, FALSE,FALSE})", XLError.NoValueAvailable)]
        [TestCase("MATCH(8, {14;0;17;FALSE;8})", XLError.NoValueAvailable)]
        public void Match_from_ascending_matches_excel(string formula, object result)
        {
            // The bisection algorithm should match Excel. That is checked by supplying
            // non-ascending data and checking the result against Excel result. Use random
            // generator to generate formulas + compare with Excel when modifying the algorithm.
            var actual = XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(result, actual);
        }

        [TestCase("MATCH(,A1:A3,0)", 2)]
        [TestCase("MATCH(C1,A1:A3,0)", 2)]
        [TestCase("MATCH(C1,{-1,2,3},1)", 1)]
        [TestCase("MATCH(C1,{3,2,1},-1)", 3)]
        public void Match_reads_blank_lookup_value_as_zero(string formula, int expected)
        {
            // Excel reads a blank lookup value as 0, as VLOOKUP does. Excel was checked only for match type 0.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { 1, 0, 3 });

            Assert.AreEqual(expected, ws.Evaluate(formula));
        }

        [Issue("166")]
        [TestCase("MATCH(\"zebra\",{\"apple\";\"éclair\";\"zebra\"},1)", 3)]
        [TestCase("MATCH(\"éclair\",{\"apple\";\"éclair\";\"zebra\"},1)", 2)]
        [TestCase("MATCH(\"f\",{\"apple\";\"ÉCLAIR\";\"zebra\"},1)", 2)]
        [TestCase("MATCH(\"apple\",{\"zebra\";\"éclair\";\"apple\"},-1)", 3)]
        [TestCase("MATCH(\"f\",{\"zebra\";\"éclair\";\"apple\"},-1)", 1)]
        [TestCase("VLOOKUP(\"zebra\",{\"apple\",1;\"éclair\",2;\"zebra\",3},2,TRUE)", 3)]
        [TestCase("HLOOKUP(\"zebra\",{\"apple\",\"éclair\",\"zebra\";1,2,3},2,TRUE)", 3)]
        [TestCase("LOOKUP(\"zebra\",{\"apple\";\"éclair\";\"zebra\"},{1;2;3})", 3)]
        [TestCase("LOOKUP(\"zebra\",{\"apple\",1;\"éclair\",2;\"zebra\",3})", 3)]
        public void Approximate_search_uses_text_order_of_language(string formula, int expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        [Issue("166")]
        [SetCulture("sv-SE")]
        public void Approximate_search_uses_culture_of_calculation()
        {
            // The letter ö is after z in Swedish.
            using var wb = new XLWorkbook();
            Assert.AreEqual(2, wb.Evaluate("MATCH(\"z\",{\"a\";\"z\";\"ö\"},1)"));
            Assert.AreEqual(3, wb.Evaluate("MATCH(\"ö\",{\"a\";\"z\";\"ö\"},1)"));
        }

        [TestCase("MATCH(#DIV/0!,{1,2,3},1)", XLError.DivisionByZero)] // Scalar argument is error -> propagate
        [TestCase("MATCH(IF(TRUE,),{1,2,3},1)", XLError.NoValueAvailable)] // Blank value is 0, which is less than each value
        [TestCase("MATCH(1,{1,2;3,4},1)", XLError.NoValueAvailable)] // Must be either row or column, the array is 2x2
        [TestCase("MATCH(1,{3,2,1},-2)", 3)] // Match type can be negative for match type -1
        [TestCase("MATCH(1,{1,2,3}, 2)", 1)] // Match type can be positive for match type 1
        [TestCase("MATCH(2,{1;2;3}, 2)", 2)] // Match returns position from start both in row or column
        [TestCase("MATCH(2,{1,2,3}, 2)", 2)] // Match returns position from start both in row or column
        [TestCase("MATCH(3,{1,2,3,4,5})", 3)] // Default match type is 1 (ascending bisection)
        [TestCase("MATCH(3,3)", XLError.NoValueAvailable)] // Scalar values are not converted to 1x1 array
        public void Match_edge_conditions(string formula, object result)
        {
            var actual = XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(result, actual);
        }

        [Test]
        public void Indirect()
        {
            // Example from the documentation
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet("Data");
            sheet.Cell("A2").InsertData(new object[] { "B2", "B3", "George", 5 });
            sheet.Cell("B2").InsertData(new[] { 1.333, 45, 10, 62 });
            wb.DefinedNames.Add("George", "Data!$B$4");

            Assert.AreEqual(1.333, sheet.Evaluate("INDIRECT(A2)"));
            Assert.AreEqual(45, sheet.Evaluate("INDIRECT(A3)"));
            Assert.AreEqual(10, sheet.Evaluate("INDIRECT(A4)"));
            Assert.AreEqual(62, sheet.Evaluate("INDIRECT(\"B\"&A5)"));
        }

        [TestCase("INDIRECT(\"B3\")", 45)]
        [TestCase("INDIRECT(\"$B$3\")", 45)]
        [TestCase("SUM(INDIRECT(\"B2:B3\"))", 46)]
        [TestCase("INDIRECT(\"'Other Sheet'!B3\")", 77)]
        [TestCase("INDIRECT(\"R3C2\",FALSE)", 45)]
        [TestCase("INDIRECT(\"R[-1]C[-1]\",FALSE)", 1)]
        [TestCase("SUM(INDIRECT(\"Tbl[Amount]\"))", 7)]
        [TestCase("INDIRECT(\"Range\")", 45)]
        [TestCase("INDIRECT(\"Number\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"Missing\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"1+1\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"%%%\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"B3\",FALSE)", XLError.CellReference)]
        [TestCase("INDIRECT(\"Missing!A1\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"[1]Data!A1\")", XLError.CellReference)]
        [TestCase("INDIRECT(\"INDIRECT(\"\"B3\"\")\")", XLError.CellReference)]
        [TestCase("INDIRECT(#DIV/0!)", XLError.DivisionByZero)]
        public void Indirect_reference_text(string formula, object expected)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet("Data");
            sheet.Cell("B2").Value = 1;
            sheet.Cell("B3").Value = 45;
            wb.AddWorksheet("Other Sheet").Cell("B3").Value = 77;
            sheet.Cell("E1").InsertTable(new[] { new { Amount = 3 }, new { Amount = 4 } }, "Tbl");
            wb.DefinedNames.Add("Range", "Data!$B$3");
            wb.DefinedNames.Add("Number", "5");

            Assert.AreEqual(expected, sheet.Evaluate(formula, "C3"));
        }

        [Test]
        public void Indirect_refuses_text_longer_than_255_characters()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet("S");
            sheet.Cell("A1").Value = 5;
            var name253 = new string('n', 253);
            var name254 = new string('n', 254);
            sheet.DefinedNames.Add(name253, "S!$A$1");
            sheet.DefinedNames.Add(name254, "S!$A$1");

            // Both names are valid, only the length of the text is different.
            Assert.AreEqual(5, sheet.Evaluate($"S!{name254}"));
            Assert.AreEqual(5, sheet.Evaluate($"INDIRECT(\"S!{name253}\")"));
            Assert.AreEqual(XLError.CellReference, sheet.Evaluate($"INDIRECT(\"S!{name254}\")"));
        }

        [TestCase(64, 5)]
        [TestCase(65, XLError.CellReference)]
        public void Indirect_refuses_text_with_more_than_64_levels(int levels, object expected)
        {
            // A text of more than 64 levels gives #REF! on each stack size. Excel allows 64 nested levels of functions.
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 5;
            sheet.Cell("B1").Value = new string('(', levels) + "A1" + new string(')', levels);

            Assert.AreEqual(expected, sheet.Evaluate("INDIRECT(B1)"));
        }

        [Test]
        public void Indirect_counts_a_minus_sign_of_a_reference_as_a_level()
        {
            // The count includes the minus sign of a relative R1C1 reference, although it does not start a level.
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 5;
            sheet.Cell("B1").Value = 5;
            sheet.Cell("C1").Value = new string('(', 63) + "R[-1]C" + new string(')', 63);
            sheet.Cell("C2").Value = new string('(', 64) + "R[-1]C" + new string(')', 64);
            sheet.Cell("A2").FormulaA1 = "INDIRECT(C1,FALSE)";
            sheet.Cell("B2").FormulaA1 = "INDIRECT(C2,FALSE)";

            Assert.AreEqual(5, sheet.Cell("A2").Value);
            Assert.AreEqual(XLError.CellReference, sheet.Cell("B2").Value);
        }

        [Test]
        public void Indirect_does_not_count_characters_in_a_quoted_sheet_name()
        {
            // A character in quotes cannot start a level, so a valid reference keeps its value.
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet("S({+-@");
            sheet.Cell("A1").Value = 5;
            sheet.Cell("B1").Value = new string('(', 64) + "'S({+-@'!A1" + new string(')', 64);

            Assert.AreEqual(5, sheet.Evaluate("INDIRECT(B1)"));
        }

        [TestCase(256 * 1024)]
        [TestCase(16 * 1024 * 1024)]
        public void Indirect_refuses_text_with_more_than_64_levels_on_each_stack_size(int stackSize)
        {
            // Without the limit, the parser stops with an error on a small stack, and the same text gives a value on a large stack.
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 5;
            sheet.Cell("B1").Value = new string('(', 126) + "A1" + new string(')', 126);

            XLCellValue result = default;
            var thread = new Thread(() => result = sheet.Evaluate("INDIRECT(B1)"), stackSize);
            thread.Start();
            thread.Join();

            Assert.AreEqual(XLError.CellReference, result);
        }

        [Test]
        public void Indirect_in_name_formula_with_r1c1_text()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("B2").Value = 7;
            wb.DefinedNames.Add("AbsName", "INDIRECT(\"R2C2\",FALSE)");
            wb.DefinedNames.Add("RelName", "INDIRECT(\"R[1]C[1]\",FALSE)");
            sheet.Cell("A1").FormulaA1 = "AbsName";
            sheet.Cell("A2").FormulaA1 = "RelName";
            sheet.Cell("A3").FormulaA1 = "B2*2";

            Assert.AreEqual(7, sheet.Cell("A1").Value);

            // A name formula has no cell, so a relative R1C1 text has no anchor.
            Assert.AreEqual(XLError.CellReference, sheet.Cell("A2").Value);
            Assert.AreEqual(14, sheet.Cell("A3").Value);
        }

        [Test]
        public void Indirect_of_name_that_refers_to_itself_is_a_cycle()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            wb.DefinedNames.Add("Loop", "INDIRECT(\"Loop\")");
            sheet.Cell("A1").FormulaA1 = "Loop";

            Assert.Throws<InvalidOperationException>(() => _ = sheet.Cell("A1").Value);
        }

        [TestCase("INDIRECT(\"A1\")", "Sheet")]
        [TestCase("INDIRECT(\"Other!A1\")", "Other")]
        [TestCase("OFFSET(B2,-1,-1)", "Sheet")]
        [TestCase("OFFSET(Other!B2,-1,-1)", "Other")]
        public void Indirect_and_offset_are_recalculated_when_target_cell_changes(string formula, string targetSheet)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet("Sheet");
            var target = wb.AddWorksheet("Other").Cell("A1");
            if (targetSheet == "Sheet")
                target = sheet.Cell("A1");

            target.Value = 1;
            var cell = sheet.Cell("C3");
            cell.FormulaA1 = formula;
            Assert.AreEqual(1, cell.Value);

            // The formula doesn't refer to A1 directly, it must be dirty anyway.
            target.Value = 2;
            Assert.AreEqual(2, cell.Value);
        }

        [Test]
        public void Edit_with_many_indirect_formulas_is_fast()
        {
            // Each INDIRECT formula depends on the full sheet, i.e. also on the other INDIRECT
            // formulas. Without a check of visited areas, one edit took quadratic time (seconds).
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            const int count = 10000;
            for (var row = 1; row <= count; row++)
                sheet.Cell(row, 2).FormulaA1 = $"INDIRECT(\"A{row}\")";
            wb.RecalculateAllFormulas();

            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
            sheet.Cell("A1").Value = 1;
            stopwatch.Stop();

            Assert.Less(stopwatch.ElapsedMilliseconds, 1000);
            Assert.AreEqual(1, sheet.Cell("B1").Value);
        }

        [Test]
        public void Lookup_vector_form()
        {
            // Example from the documentation
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A2").InsertData(new[] { 4.14, 4.19, 5.17, 5.77, 6.39 });
            sheet.Cell("B2").InsertData(new[] { "red", "orange", "yellow", "green", "blue" });
            sheet.Cell("D2").InsertData(new[] { "a", "b", "c", "d", "e" }, true);

            Assert.AreEqual("orange", sheet.Evaluate("LOOKUP(4.19,A2:A6,B2:B6)"));
            Assert.AreEqual("yellow", sheet.Evaluate("LOOKUP(5.75,A2:A6,B2:B6)"));
            Assert.AreEqual("blue", sheet.Evaluate("LOOKUP(7.66,A2:A6,B2:B6)"));
            Assert.AreEqual(XLError.NoValueAvailable, sheet.Evaluate("LOOKUP(0,A2:A6,B2:B6)"));

            // Lookup and result vectors can have different orientation
            Assert.AreEqual("c", sheet.Evaluate("LOOKUP(5.17,A2:A6,D2:H2)"));
            Assert.AreEqual("yellow", sheet.Evaluate("LOOKUP(\"c\",D2:H2,B2:B6)"));

            // A shorter result vector is read further in its direction
            Assert.AreEqual("yellow", sheet.Evaluate("LOOKUP(5.17,A2:A6,B2:B3)"));
            Assert.AreEqual("yellow", sheet.Evaluate("LOOKUP(5.17,A2:A6,B2)"));
            Assert.AreEqual("c", sheet.Evaluate("LOOKUP(5.17,A2:A6,D2:E2)"));
        }

        [TestCase("LOOKUP(2,{1,2,2,3},{\"a\",\"b\",\"c\",\"d\"})", "c")]
        [TestCase("LOOKUP(2.5,{1;2;3},{\"a\";\"b\";\"c\"})", "b")]
        [TestCase("LOOKUP(2.5,{1,\"x\",2,TRUE,3},{1,2,3,4,5})", 3)]
        [TestCase("LOOKUP(3,{1,2,3},{\"a\",\"b\"})", XLError.NoValueAvailable)]
        [TestCase("LOOKUP(2,{1,2;3,4},{\"a\",\"b\"})", XLError.NoValueAvailable)]
        [TestCase("LOOKUP(#DIV/0!,{1,2},{3,4})", XLError.DivisionByZero)]
        public void Lookup_vector_form_with_arrays(string formula, object expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [TestCase("LOOKUP(\"C\",{\"a\",\"b\",\"c\",\"d\";1,2,3,4})", 3)]
        [TestCase("LOOKUP(\"bump\",{\"a\",1;\"b\",2;\"c\",3})", 2)]
        [TestCase("LOOKUP(2,{1,\"x\";2,\"y\"})", "y")]
        [TestCase("LOOKUP(0,{1,\"x\";2,\"y\"})", XLError.NoValueAvailable)]
        public void Lookup_array_form(string formula, object expected)
        {
            // Examples from the documentation
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Match_accepts_single_cell_as_values()
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 5;
            Assert.AreEqual(1, sheet.Evaluate("MATCH(5, A1)"));
        }

        [TestCase("OFFSET(D3,3,-2,1,1)", 6)]
        [TestCase("SUM(OFFSET(D3:F5,3,-2,3,3))", 63)]
        [TestCase("OFFSET(D3,-3,-3)", XLError.CellReference)]
        [TestCase("OFFSET(D3,2.9,-1.9)", 13)]
        [TestCase("SUM(OFFSET(B6,0,0,2))", 13)]
        [TestCase("SUM(OFFSET(B6,0,0,,2))", 11)]
        [TestCase("SUM(OFFSET(B6:C7,0,0,,))", 26)]
        [TestCase("SUM(OFFSET(C7,0,0,-2,-2))", 26)]
        [TestCase("OFFSET(B6,0,0,0)", XLError.CellReference)]
        [TestCase("OFFSET(B6,0,0,1,0)", XLError.CellReference)]
        [TestCase("SUM(OFFSET(B6,0,0,3,0.9))", 23)] // Only the size zero has no cells
        [TestCase("SUM(OFFSET(B6,0,0,0.1,3))", 15)]
        [TestCase("OFFSET(B6,0,0,1,-0.9)", XLError.CellReference)]
        [TestCase("OFFSET(B6,1048571,0)", XLError.CellReference)]
        [TestCase("OFFSET(B6,0,0,1048572)", XLError.CellReference)]
        [TestCase("OFFSET(B6,0,16383)", XLError.CellReference)]
        [TestCase("OFFSET(1,0,0)", XLError.IncompatibleValue)]
        [TestCase("OFFSET((B6,C6),0,0)", XLError.IncompatibleValue)]
        [TestCase("OFFSET(#REF!,0,0)", XLError.CellReference)]
        [TestCase("OFFSET(INDIRECT(\"bad\"),0,0)", XLError.CellReference)]
        [TestCase("OFFSET(B6,#DIV/0!,0)", XLError.DivisionByZero)]
        public void Offset(string formula, object expected)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            var data = new[,] { { 6, 5, 4 }, { 7, 8, 9 }, { 10, 11, 3 } };
            for (var row = 0; row < 3; ++row)
                for (var column = 0; column < 3; ++column)
                    sheet.Cell(6 + row, 2 + column).Value = data[row, column];

            sheet.Cell("C5").Value = 13;

            Assert.AreEqual(expected, sheet.Evaluate(formula, "A1"));
        }

        [Test]
        public void Row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Data");
            wb.AddWorksheet("Other");

            // If no argument, function uses the address of the cell that contains the formula
            Assert.AreEqual(60, ws.Cell("M60").SetFormulaA1("ROW()").Value);

            // With a reference, it returns the row number
            Assert.AreEqual(12, ws.Cell("A1").SetFormulaA1("ROW(C12)").Value);

            // If a full row reference to a single row is used, return the row number 
            Assert.AreEqual(40, ws.Cell("A2").SetFormulaA1("ROW(40:40)").Value);

            // Return a vertical array for multiple rows. Use SUM to verify content of an array since ROWS/COLUMNS don't work yet.
            Assert.AreEqual(4 + 5 + 6 + 7, ws.Cell("A3").SetFormulaA1("SUM(ROW(4:7))").Value);
            Assert.AreEqual(2 + 3 + 4, ws.Cell("A4").SetFormulaA1("SUM(ROW(C2:Z4))").Value);

            // Not contiguous range (multiple areas) returns #REF!
            Assert.AreEqual(XLError.CellReference, ws.Cell("A5").SetFormulaA1("ROW((D5:G10,I8:K12))").Value);

            // Invalid references return #REF!
            Assert.AreEqual(XLError.CellReference, ws.Cell("A6").SetFormulaA1("ROW(NonExistent!F10)").Value);

            // Return row number even for different worksheet
            Assert.AreEqual(14, ws.Cell("A7").SetFormulaA1("ROW(Other!E14)").Value);

            // Unexpected types return error
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A8").SetFormulaA1("ROW(IF(TRUE,TRUE))").Value);
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A9").SetFormulaA1("ROW(IF(TRUE,5))").Value);
            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A10").SetFormulaA1("ROW(IF(TRUE,\"G15\"))").Value);
            Assert.AreEqual(XLError.DivisionByZero, ws.Cell("A11").SetFormulaA1("ROW(#DIV/0!)").Value);

            // Properly works even in array formulas, where border between references and arrays blurs.
            ws.Range("A12:A13").FormulaArrayA1 = "ROW(2:3)";
            Assert.AreEqual(2, ws.Cell("A12").Value);
            Assert.AreEqual(3, ws.Cell("A13").Value);
        }

        [Test]
        public void Rows_Blank_ReturnsValueError()
        {
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("ROWS(IF(TRUE,,))"));
        }

        [TestCase("0")]
        [TestCase("1")]
        [TestCase("99")]
        [TestCase("-10")]
        [TestCase("TRUE")]
        [TestCase("FALSE")]
        [TestCase("\"\"")]
        [TestCase("\"A\"")]
        [TestCase("\"Hello World\"")]
        public void Rows_ScalarValues_ReturnsOne(string value)
        {
            Assert.AreEqual(1, XLWorkbook.EvaluateExpr($"ROWS({value})"));
        }

        [Test]
        public void Rows_Error_ReturnsError()
        {
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("ROWS(#DIV/0!)"));
        }

        [TestCase("{1}", 1)]
        [TestCase("{1;2;3}", 3)]
        [TestCase("{1,2,3,4;5,6,7,8;9,10,11,12}", 3)]
        [TestCase("{TRUE;#DIV/0!}", 2)]
        public void Rows_Arrays_ReturnsNumberOfRows(string array, int expectedColumnCount)
        {
            Assert.AreEqual(expectedColumnCount, XLWorkbook.EvaluateExpr($"ROWS({array})"));
        }

        [TestCase("C3", 1)]
        [TestCase("B3:E12", 10)]
        [TestCase("AA21:AC400", 380)]
        public void Rows_References_ReturnsNumberOfColumns(string range, int expectedColumnCount)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            Assert.AreEqual(expectedColumnCount, sheet.Evaluate($"ROWS({range})"));
        }

        [Test]
        public void Rows_NonContiguousReferences_ReturnsReferenceError()
        {
            // Spec says #NULL!, but Excel says #REF!
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("ROWS((A1,C3))"));
        }

        [Test]
        public void Vlookup()
        {
            // Range lookup false = exact match
            var value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,3,FALSE)");
            Assert.AreEqual("Central", value);

            value = ws.Evaluate("=VLOOKUP(DATE(2015,5,22),Data!C:I,7,FALSE)");
            Assert.AreEqual(63.68, value);

            value = ws.Evaluate(@"=VLOOKUP(""Central"",Data!D:E,2,FALSE)");
            Assert.AreEqual("Kivell", value);

            // Case insensitive lookup
            value = ws.Evaluate(@"=VLOOKUP(""central"",Data!D:E,2,FALSE)");
            Assert.AreEqual("Kivell", value);

            // Range lookup true = approximate match
            value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8,TRUE)");
            Assert.AreEqual(179.64, value);

            value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8)");
            Assert.AreEqual(179.64, value);

            value = ws.Evaluate("=VLOOKUP(3,Data!$B$2:$I$71,8,)");
            Assert.AreEqual(179.64, value);

            value = ws.Evaluate("=VLOOKUP(14.5,Data!$B$2:$I$71,8,TRUE)");
            Assert.AreEqual(174.65, value);

            value = ws.Evaluate("=VLOOKUP(50,Data!$B$2:$I$71,8,TRUE)");
            Assert.AreEqual(139.72, value);
        }

        [Test]
        public void Vlookup_ElementNotFound_ReturnsNotAvailableError()
        {
            // Value not present in the range for exact search
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"=VLOOKUP("""",Data!$B$2:$I$71,3,FALSE)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"=VLOOKUP(50,Data!$B$2:$I$71,3,FALSE)"));

            // Value in approximate search that is lower than first element
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"=VLOOKUP(-1,Data!$B$2:$I$71,2,TRUE)"));
        }

        [Test]
        public void Vlookup_UnexpectedArguments()
        {
            // Lookup value can't be an error
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("=VLOOKUP(#DIV/0!,B2:I71,1)"));

            // Text value can't be over 255 chars
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate($"=VLOOKUP(\"{new string('A', 256)}\",B2:I71,1)"));

            // Range can only be array or a reference. If other type, it returns the error #N/A
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("=VLOOKUP(1,1,1)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("=VLOOKUP(1,TRUE,1)"));

            // If range is a non-contiguous range, #N/A
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("=VLOOKUP(1,(B2:I5,B6:I10),1)"));

            // The column index must be at most the same as width of the range. It is 9 here, but range is 8 cell wide.
            Assert.AreEqual(XLError.CellReference, ws.Evaluate("=VLOOKUP(20,B2:I71,9,FALSE)"));
            // The column index must be at least 1. It is 0 here.
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("=VLOOKUP(20,B2:I71,0,FALSE)"));
        }

        [Test]
        public void Vlookup_ColumnIndexParameter_UsesValueSemantic()
        {
            // If column index is not a whole number, it is truncated, so here 1.9 is truncated to 1
            Assert.AreEqual(14.0, ws.Evaluate("=VLOOKUP(14,B2:I71,1.9)"));

            // Column index is evaluated using a VALUE semantic
            Assert.AreEqual(@"Jardine", ws.Evaluate("=VLOOKUP(3,B2:I71,\"2 5/2\")"));
        }

        [TestCase("\"TRUE\"")]
        [TestCase("1")]
        [TestCase("TRUE")]
        public void Vlookup_FlagParameter_CoercedToBoolean(string flagValue)
        {
            Assert.AreEqual(5.0, ws.Evaluate($"VLOOKUP(5,B2:I71,1,{flagValue})"));
        }

        [Test]
        public void Vlookup_BlankLookupValue_BehavesAsZero()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A1").InsertData(Enumerable.Range(-5, 10).Select(x => new object[] { x, $"Row with value {x}" }));

            var actual = worksheet.Evaluate("VLOOKUP(IF(TRUE,,),A1:B10,2)");

            Assert.AreEqual("Row with value 0", actual);
        }

        [Test]
        public void Vlookup_ApproximateSearch_OmitsValuesWithDifferentType()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A1").Value = "0";
            worksheet.Cell("A2").Value = "1";
            worksheet.Cell("A3").Value = 1;
            worksheet.Cell("A4").Value = "0";
            worksheet.Cell("A5").Value = "text";
            worksheet.Cell("A6").Value = Blank.Value;
            worksheet.Cell("A7").Value = 2;
            worksheet.Cell("B1").InsertData(Enumerable.Range(1, 7).Select(x => $"Row {x}"));

            var actual = worksheet.Evaluate("VLOOKUP(1.9,A1:B7,2,TRUE)");
            Assert.AreEqual("Row 3", actual);
        }

        [Test]
        public void Vlookup_OnlyCellsWithDifferentType_ReturnsNotAvailable()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            Assert.AreEqual(XLError.NoValueAvailable, worksheet.Evaluate("VLOOKUP(1,A1,1,TRUE)"));
        }

        [Test]
        public void Vlookup_OnlyOneValueSurroundedByIgnoredTypes()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A3").Value = 5;

            Assert.AreEqual(5, worksheet.Evaluate("VLOOKUP(6,A1:A5,1,TRUE)"));
        }

        [Test]
        public void Vlookup_ResultAtTheHighestCellWithTrailingDifferentTypeAtTheEnd()
        {
            using var wb = new XLWorkbook();
            var worksheet = wb.AddWorksheet();
            worksheet.Cell("A1").Value = 1;
            worksheet.Cell("A2").Value = 2;
            worksheet.Cell("A3").Value = 3;
            worksheet.Cell("A4").Value = Blank.Value;

            Assert.AreEqual(3, worksheet.Evaluate("VLOOKUP(3,A1:A4,1,TRUE)"));
        }

        [Test]
        public void Vlookup_ApproximateSearch_ReturnsLastRowForMultipleEqualValues()
        {
            var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 1;
            sheet.Cell("A2").Value = 3;
            sheet.Cell("A3").Value = 3;
            sheet.Cell("A4").Value = 3;
            sheet.Cell("A5").Value = 3;
            sheet.Cell("A6").Value = 3;
            sheet.Cell("A7").Value = 3;
            sheet.Cell("A8").Value = 9;
            sheet.Cell("B1").InsertData(Enumerable.Range(1, 8));

            // If there is a section of values with same value, return the value at the highest row
            var actual = sheet.Evaluate("VLOOKUP(3, A1:B8, 2, TRUE)");
            Assert.AreEqual(7, actual);

            // If the last value is in the highest row, just return value outright
            actual = sheet.Evaluate("VLOOKUP(3, A2:B7, 2, TRUE)");
            Assert.AreEqual(7, actual);
        }

        [TestCase(@"VLOOKUP(""b*"",{""apple"",1;""banana"",2},2,FALSE)", 2)]
        [TestCase(@"VLOOKUP(""?pple"",{""banana"",1;""apple"",2},2,FALSE)", 2)]
        [TestCase(@"VLOOKUP(""~*"",{""a*"",1;""*"",2},2,FALSE)", 2)]
        [TestCase(@"VLOOKUP(""1*"",{1,1;""10"",2},2,FALSE)", 2)]
        [TestCase(@"VLOOKUP(""*"",{1,1;TRUE,2},2,FALSE)", XLError.NoValueAvailable)]
        public void Vlookup_exact_search_uses_wildcards_for_text(string formula, object expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Vlookup_exact_text_search_does_not_match_blank_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A2").Value = string.Empty;
            ws.Cell("A3").Value = "x";
            ws.Cell("B1").InsertData(new[] { 1, 2, 3 });

            Assert.AreEqual(2, ws.Evaluate(@"VLOOKUP("""",A1:B3,2,FALSE)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"VLOOKUP("""",A1:B1,2,FALSE)"));
            Assert.AreEqual(2, ws.Evaluate(@"VLOOKUP(""*"",A1:B3,2,FALSE)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"VLOOKUP(""*"",A1:B1,2,FALSE)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(@"HLOOKUP(""*"",C1:D2,2,FALSE)"));
        }

        [Test]
        public void Vlookup_approximate_search_matches_excel_for_unsorted_values()
        {
            // Excel result from Apache POI test data FormulaEvalTestData.xls.
            var actual = XLWorkbook.EvaluateExpr(@"VLOOKUP(534,{""INTEGRAL"",1;0,2;1,3;2,4;534,5;9999999999,6;-9999999999,7},2)");
            Assert.AreEqual(5, actual);
        }

        [Test]
        public void Vlookup_CanSearchArrays()
        {
            Assert.AreEqual(2, XLWorkbook.EvaluateExpr("VLOOKUP(4, {1,2; 3,2; 5,3; 7,4}, 2)"));
        }

        // The documentation of INDEX: an array with rows and columns and only one index gives the entire row.
        [TestCase("SUM(INDEX({1,2;3,4},2))", 7)]
        [TestCase("INDEX({1,2;3,4},2)", 3)]
        [TestCase("SUM(INDEX({1,2;3,4},0))", 10)]
        [TestCase("SUM(INDEX(A1:B2,2))", 7)]
        [TestCase("INDEX({1,2,3},2)", 2)]
        [TestCase("INDEX({1;2;3},2)", 2)]
        [Issue("189")]
        public void Index_with_one_index_selects_a_row_of_a_two_dimensional_array(string formula, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { (1, 2), (3, 4) });
            Assert.AreEqual(expected, (double)ws.Evaluate(formula));
        }

        [Test]
        [Issue("189")]
        public void Index_with_one_index_after_the_last_row_is_an_error()
        {
            Assert.AreEqual(XLError.CellReference, XLWorkbook.EvaluateExpr("INDEX({1,2,3;4,5,6},3)"));
        }

        [Test]
        [Issue("190")]
        public void Search_gives_the_same_result_with_and_without_the_blank_cells_at_the_end()
        {
            // The function FILTER gives an array with all cells of the range. A search in that array reads all
            // elements, so it shows the result of a search that skips nothing.
            const int size = 300;
            var random = new Random(190);
            for (var round = 0; round < 40; ++round)
            {
                using var wb = new XLWorkbook();
                var sheet = wb.AddWorksheet("Data");
                var usedSize = random.Next(0, 12);
                var isSorted = round % 2 == 0;
                for (var i = 1; i <= usedSize; ++i)
                {
                    XLCellValue value = random.Next(7) switch
                    {
                        0 => Blank.Value,
                        1 => random.Next(2) == 0,
                        2 => new[] { "a", "ab", "B", "b*" }[random.Next(4)],
                        3 => XLError.DivisionByZero,
                        _ => isSorted ? i / 2 : random.Next(6),
                    };
                    sheet.Cell(i, 1).Value = value;
                    sheet.Cell(1, i + 1).Value = value;
                    if (random.Next(4) == 0)
                    {
                        sheet.Cell(i, 1).FormulaA1 = "2+1";
                        sheet.Cell(1, i + 1).FormulaA1 = "2+1";
                    }
                }

                var column = $"Data!A1:A{size}";
                var row = $"Data!B1:{XLHelper.GetColumnLetterFromNumber(size + 1)}1";
                foreach (var target in new[] { "0", "2", "2.5", "3", "99", "-1", "\"a\"", "\"b*\"", "\"?\"", "\"zz\"", "TRUE", "FALSE", "Data!ZZ99" })
                {
                    AssertSame($"VLOOKUP({target},#,1,FALSE)", column);
                    AssertSame($"VLOOKUP({target},#,1,TRUE)", column);
                    AssertSame($"HLOOKUP({target},#,1,FALSE)", row);
                    AssertSame($"HLOOKUP({target},#,1,TRUE)", row);
                    foreach (var range in new[] { column, row })
                    {
                        AssertSame($"LOOKUP({target},#)", range);
                        foreach (var type in new[] { -1, 0, 1 })
                            AssertSame($"MATCH({target},#,{type})", range);

                        foreach (var matchMode in new[] { -1, 0, 1, 2 })
                        {
                            AssertSame($"XMATCH({target},#,{matchMode},1)", range);
                            AssertSame($"XMATCH({target},#,{matchMode},-1)", range);
                            AssertSame($"XLOOKUP({target},#,{range},\"none\",{matchMode},1)", range);
                            AssertSame($"XLOOKUP({target},#,{range},\"none\",{matchMode},-1)", range);
                        }
                    }
                }

                void AssertSame(string formula, string range)
                {
                    var all = range == column ? $"SEQUENCE({size})>0" : $"SEQUENCE(1,{size})>0";
                    var expected = sheet.Evaluate(formula.Replace("#", $"FILTER({range},{all})"));
                    Assert.AreEqual(expected, sheet.Evaluate(formula.Replace("#", range)), $"Round {round}: {formula} in {range}");
                }
            }
        }

        // The middle positions of the binary search depend on the size of the range, also when the data are not sorted.
        [TestCase("MATCH(3,A:A,0)", 2)]
        [TestCase("MATCH(9,A:A,1)", 4)]
        [TestCase("MATCH(5,A:A,-1)", 1)]
        [TestCase("MATCH(\"x*\",A:A,0)", 5)]
        [TestCase("MATCH(7,A:A,0)", XLError.NoValueAvailable)]
        [TestCase("MATCH(3,1:1,0)", 3)]
        [TestCase("VLOOKUP(3,A:B,2,FALSE)", 20)]
        [TestCase("VLOOKUP(9,A:B,2)", 40)]
        [TestCase("HLOOKUP(3,1:2,2,FALSE)", 30)]
        [TestCase("LOOKUP(9,A:A,B:B)", 40)]
        [TestCase("XLOOKUP(3,A:A,B:B)", 20)]
        [TestCase("XLOOKUP(3,A:A,B:B,,0,-1)", 40)]
        [TestCase("XLOOKUP(7,A:A,B:B,\"none\")", "none")]
        [TestCase("XMATCH(3,A:A)", 2)]
        [TestCase("XMATCH(3,A:A,0,-1)", 4)]
        [TestCase("XMATCH(\"x*\",A:A,2,-1)", 5)]
        [TestCase("XMATCH(4,A:A,1,-1)", 1)]
        [TestCase("XMATCH(D9,A:A)", 3)]
        [TestCase("XMATCH(D9,A:A,0,-1)", XLHelper.MaxRowNumber)]
        [TestCase("MATCH(3,F:F,0)", XLError.NoValueAvailable)]
        [Issue("190")]
        public void Search_in_a_whole_column_or_row(string formula, object expected)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").Value = 5;
            sheet.Cell("A2").Value = 3;
            sheet.Cell("A4").FormulaA1 = "1+2";
            sheet.Cell("A5").Value = "xyz";
            sheet.Cell("B1").Value = 10;
            sheet.Cell("B2").Value = 20;
            sheet.Cell("B4").Value = 40;
            sheet.Cell("C1").Value = 3;
            sheet.Cell("C2").Value = 30;

            Assert.AreEqual(expected, sheet.Evaluate(formula));
        }

        [TestCase("MATCH(20,A:A,0)", 20)]
        [TestCase("XMATCH(20,A:A)", 20)]
        [TestCase("MATCH(20,A:A,1)", 20)]
        [Issue("190")]
        public void Search_finds_a_value_that_the_calculation_puts_after_the_used_rows(string formula, int expected)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();
            sheet.Cell("A1").SetDynamicFormulaA1("SEQUENCE(20)");
            sheet.Cell("C1").FormulaA1 = formula;

            Assert.AreEqual(expected, sheet.Cell("C1").Value);
        }

        [Test]
        [Issue("190")]
        public void Used_size_of_a_range_ends_at_the_last_cell_with_a_value_or_a_formula()
        {
            using var wb = new XLWorkbook();
            var sheet = (XLWorksheet)wb.AddWorksheet();
            var ctx = new CalcContext(sheet.Workbook.CalcEngine, CultureInfo.InvariantCulture, sheet.Workbook, sheet, null);
            AssertUsedSize("A1:XFD1048576", 0, 0);

            // A cell with a style and without a value is not a used cell.
            sheet.Cell("Z99").Style.Font.Bold = true;
            sheet.Cell("B3").Value = 1;
            AssertUsedSize("A1:XFD1048576", 2, 3);

            sheet.Cell("D7").FormulaA1 = "Z1";
            AssertUsedSize("A1:XFD1048576", 4, 7);
            AssertUsedSize("B3:XFD1048576", 3, 5);
            AssertUsedSize("B3:C4", 2, 2);
            AssertUsedSize("E8:F9", 0, 0);

            sheet.Cell("F9").SetDynamicFormulaA1("SEQUENCE(3,2)");
            wb.RecalculateAllFormulas();
            sheet.Cell("F9").InvalidateFormula();
            AssertUsedSize("A1:XFD1048576", 7, 11);

            void AssertUsedSize(string range, int width, int height)
            {
                var array = new ReferenceArray((XLRangeAddress)sheet.Range(range).RangeAddress, ctx);
                Assert.AreEqual((width, height), (array.UsedWidth, array.UsedHeight));
                var transposed = new TransposedArray(array);
                Assert.AreEqual((height, width), (transposed.UsedWidth, transposed.UsedHeight));
            }
        }
    }
}
