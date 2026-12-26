using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the newer functions that select a value with conditions, and for the functions for sheets, formulas and
/// Unicode characters. Many cases are examples of the Microsoft documentation.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class SelectionFunctionTests
{
    // IFNA
    [TestCase("IFNA(5,1)", "5")]
    [TestCase("IFNA(NA(),1)", "1")]
    [TestCase("IFNA(VLOOKUP(\"Seattle\",A1:B3,2,FALSE),\"Not found\")", "Not found")]
    [TestCase("IFNA(#REF!,1)", "#REF!")]
    [TestCase("IFNA(1/0,1)", "#DIV/0!")]
    [TestCase("IFNA(NA(),NA())", "#N/A")]
    [TestCase("IFNA(NA(),#REF!)", "#REF!")]
    [TestCase("IFNA(1,#REF!)", "1")]
    [TestCase("IFNA(NA(),)", "0")]
    [TestCase("IFNA({1,#N/A,#REF!},\"x\")", "1,x,#REF!")]
    [TestCase("IFNA({1;2}+{1;2;3},0)", "2;4;0")]
    [TestCase("IFNA({#N/A,2;3,#N/A},{8;9})", "8,2;3,9")]
    [TestCase("IFNA(LAMBDA(x,x),1)", "#CALC!")]
    // IFS
    [TestCase("IFS(95>89,\"A\",95>79,\"B\")", "A")]
    [TestCase("IFS(58>89,\"A\",58>79,\"B\",TRUE,\"F\")", "F")]
    [TestCase("IFS(FALSE,1)", "#N/A")]
    [TestCase("IFS(TRUE,)", "0")]
    [TestCase("IFS(Z1,1,2,3)", "3")] // A blank cell is FALSE, and a number that is not 0 is TRUE
    [TestCase("IFS(\"a\",1,TRUE,2)", "#VALUE!")]
    [TestCase("IFS(NA(),1,TRUE,2)", "#N/A")]
    [TestCase("IFS(TRUE,1,NA(),2)", "1")]
    [TestCase("IFS(FALSE,NA(),TRUE,2)", "2")]
    [TestCase("IFS(TRUE,NA())", "#N/A")]
    [TestCase("IFS(TRUE,A1:A3)", "a;b;c")]
    [TestCase("IFS(FALSE,1,TRUE,{1,2})", "1,2")]
    [TestCase("IFS(B1:B3>2,\"high\",B1:B3>1,\"middle\",TRUE,\"low\")", "low;middle;high")]
    [TestCase("IFS({TRUE;FALSE;TRUE},{1;2;3},TRUE,{4;5;6})", "1;5;3")]
    [TestCase("ROW(IFS(FALSE,A1,TRUE,A3))", "3")]
    [TestCase("IFS(FALSE,1,TRUE,LAMBDA(x,x+1))(2)", "3")]
    // SWITCH
    [TestCase("SWITCH(WEEKDAY(2),1,\"Sunday\",2,\"Monday\",3,\"Tuesday\",\"No match\")", "Monday")]
    [TestCase("SWITCH(99,1,\"Sunday\",2,\"Monday\",3,\"Tuesday\")", "#N/A")]
    [TestCase("SWITCH(99,1,\"Sunday\",2,\"Monday\",3,\"Tuesday\",\"No match\")", "No match")]
    [TestCase("SWITCH(2,1,\"Sunday\",7,\"Saturday\",\"weekday\")", "weekday")]
    [TestCase("SWITCH(3,1,\"Sunday\",2,\"Monday\",3,\"Tuesday\",\"No match\")", "Tuesday")]
    [TestCase("SWITCH(\"A\",\"a\",1,2)", "1")]
    [TestCase("SWITCH(1,\"1\",\"text\",TRUE,\"logical\",\"none\")", "none")]
    [TestCase("SWITCH(Z1,0,\"zero\")", "zero")]
    [TestCase("SWITCH(1,2,3,)", "0")]
    [TestCase("SWITCH(NA(),1,2,3)", "#N/A")]
    [TestCase("SWITCH(1,#REF!,2,1,3)", "#REF!")]
    [TestCase("SWITCH(1,1,3,#REF!,2)", "3")]
    [TestCase("SWITCH(1,2,#REF!,3)", "3")]
    [TestCase("SWITCH(1,1,A1:A3,4)", "a;b;c")]
    [TestCase("SWITCH(9,1,2,A1:A3)", "a;b;c")]
    [TestCase("SWITCH(B1:B3,1,\"x\",2,\"y\")", "x;y;#N/A")]
    [TestCase("SWITCH(B1:B3,1,{10;20;30},{40;50;60})", "10;50;60")]
    [TestCase("SWITCH(2,{1,2},\"x\",\"y\")", "y,x")]
    [TestCase("ROW(SWITCH(1,2,A1,A3))", "3")]
    // XOR
    [TestCase("XOR(3>0,2<9)", "FALSE")]
    [TestCase("XOR(3>12,4>6)", "FALSE")]
    [TestCase("XOR(TRUE,FALSE)", "TRUE")]
    [TestCase("XOR(TRUE,TRUE,TRUE)", "TRUE")]
    [TestCase("XOR({TRUE,TRUE},{0;5})", "TRUE")]
    [TestCase("XOR(A1:B3)", "TRUE")] // The texts are ignored
    [TestCase("XOR(A1:A3)", "#VALUE!")]
    [TestCase("XOR(\"a\")", "#VALUE!")]
    [TestCase("XOR(TRUE,\"x\")", "TRUE")]
    [TestCase("XOR(TRUE,{TRUE,#N/A})", "#N/A")]
    // UNICODE and UNICHAR
    [TestCase("UNICODE(\" \")", "32")]
    [TestCase("UNICODE(\"B\")", "66")]
    [TestCase("UNICODE(\"\u20ACuro\")", "8364")]
    [TestCase("UNICODE(\"\U0001F600x\")", "128512")]
    [TestCase("UNICODE(5)", "53")]
    [TestCase("UNICODE(\"\")", "#VALUE!")]
    [TestCase("UNICODE(Z1)", "#VALUE!")]
    [TestCase("UNICODE({\"a\",\"b\"})", "97,98")]
    [TestCase("UNICHAR(66)", "B")]
    [TestCase("UNICHAR(32)", " ")]
    [TestCase("UNICHAR(\"8364.9\")", "\u20AC")]
    [TestCase("UNICHAR(128512)", "\U0001F600")]
    [TestCase("UNICHAR(0)", "#VALUE!")]
    [TestCase("UNICHAR(-1)", "#VALUE!")]
    [TestCase("UNICHAR(1114112)", "#VALUE!")]
    [TestCase("UNICHAR(55296)", "#N/A")]
    [TestCase("UNICHAR(\"a\")", "#VALUE!")]
    public void Function_gives_value(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").SetDynamicFormulaA1(formula);

        _ = ws.Cell("E1").Value;
        var range = ws.Range(ws.Cell("E1").FormulaReference!);
        Assert.AreEqual(expected, string.Join(";", range.Rows().Select(row => string.Join(",", row.Cells().Select(x => x.GetString())))));
    }

    [Test]
    public void Unicode_of_half_of_surrogate_pair_is_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "\uD83D";
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("UNICODE(A1)"));
    }

    // XML does not permit these characters, but each result can be saved.
    [TestCase(1)]
    [TestCase(65534)]
    [TestCase(65535)]
    public void Character_that_is_not_valid_in_xml_can_be_saved(int codePoint)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("A1").FormulaA1 = $"UNICHAR({codePoint})";
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(((char)codePoint).ToString(), loaded.Worksheet(1).Cell("A1").CachedValue);
    }

    [TestCase("IFS(B1:B3>1,A1:A3,TRUE,\"none\")", "b")]
    [TestCase("SWITCH(B1:B3,3,\"three\",2,\"two\")", "two")]
    [TestCase("SWITCH(9,1,2,A1:A3)", "b")]
    [TestCase("IFNA(A1:A3,1)", "b")]
    [TestCase("ISFORMULA(C1:C3)", "TRUE")]
    [TestCase("SUM(IFS(TRUE,B1:B3))", "6")]
    public void Legacy_formula_uses_implicit_intersection(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("C2").FormulaA1 = "1+1";
        ws.Cell("E2").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("E2").GetString());
    }

    [Test]
    public void Result_changes_with_each_argument()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").FormulaA1 = "IFS(B1=1,A1,TRUE,A2)";
        ws.Cell("E2").FormulaA1 = "SWITCH(B1,B2,A1,A3)";
        ws.Cell("E3").FormulaA1 = "MAXIFS(B1:B3,A1:A3,D1)";
        Assert.AreEqual("a", ws.Cell("E1").Value);
        Assert.AreEqual("c", ws.Cell("E2").Value);
        Assert.AreEqual(0, ws.Cell("E3").Value);

        ws.Cell("B1").Value = 2;
        ws.Cell("A2").Value = "new";
        ws.Cell("D1").Value = "n*";
        Assert.AreEqual("new", ws.Cell("E1").Value);
        Assert.AreEqual("a", ws.Cell("E2").Value);
        Assert.AreEqual(2, ws.Cell("E3").Value);
    }

    [TestCase("MAXIFS(A2:A7,D2:D7,100)", 10)]
    [TestCase("MINIFS(A2:A7,D2:D7,100)", 1)]
    [TestCase("MAXIFS(A2:A5,B3:B6,\"a\")", 10)] // The ranges have the same size but not the same rows
    [TestCase("MAXIFS(A2:A7,B2:B7,\"b\",D2:D7,\">100\")", 50)]
    [TestCase("MINIFS(A2:A7,B2:B7,\"b\",D2:D7,\">100\")", 1)]
    [TestCase("MAXIFS(A2:A7,D2:D7,A9)", 0)]
    [TestCase("MINIFS(A2:A7,B2:B7,\"a\",D2:D7,\">900\")", 0)]
    [TestCase("MAXIFS(B2:B7,D2:D7,100)", 0)] // A text is ignored
    public void MaxIfs_and_minIfs_use_cells_that_match_criteria(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateCriteriaSheet(wb);
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [TestCase("MAXIFS(A2:A5,B2:C6,\"a\")", XLError.IncompatibleValue)]
    [TestCase("MINIFS(A2:A5,B2:C6,\"a\")", XLError.IncompatibleValue)]
    [TestCase("MAXIFS({1,2},A2:B2,1)", XLError.IncompatibleValue)]
    [TestCase("MINIFS(A2:A7,{1,2},1)", XLError.IncompatibleValue)]
    [TestCase("MAXIFS(#REF!,A2:B2,1)", XLError.CellReference)]
    [TestCase("MAXIFS(E2:E7,D2:D7,100)", XLError.NoValueAvailable)]
    [TestCase("MINIFS(E2:E7,D2:D7,100)", XLError.NoValueAvailable)]
    public void MaxIfs_and_minIfs_error(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateCriteriaSheet(wb);
        ws.Cell("E2").Value = XLError.NoValueAvailable;
        Assert.AreEqual(expected, ws.Evaluate(formula));
    }

    [Test]
    public void Sheet_and_sheets_use_all_sheets()
    {
        using var wb = new XLWorkbook();
        var first = wb.AddWorksheet("First");
        var ws = wb.AddWorksheet("Second");
        wb.AddWorksheet("Stuff").Visibility = XLWorksheetVisibility.VeryHidden;
        wb.DefinedNames.Add("Sales", "Stuff!$A$1:$B$2");
        wb.DefinedNames.Add("AllCells", "First:Stuff!$A$1");
        first.Cell("A1").InsertTable(new[] { new { Id = 1 } }, "Table1");

        Assert.AreEqual(2, Calculate("SHEET()"));
        Assert.AreEqual(2, Calculate("SHEET(A1:B2)"));
        Assert.AreEqual(3, Calculate("SHEET(Sales)"));
        Assert.AreEqual(1, Calculate("SHEET(Table1[])"));
        Assert.AreEqual(1, Calculate("SHEET(First!A1:B2)"));
        Assert.AreEqual(1, Calculate("SHEET(AllCells)"));
        Assert.AreEqual(3, Calculate("SHEET(\"stuff\")"));
        Assert.AreEqual(4, Calculate("SUM(SHEET({\"First\",\"Stuff\"}))"));
        Assert.AreEqual(XLError.NoValueAvailable, Calculate("SHEET(\"badSheetName\")"));
        Assert.AreEqual(XLError.CellReference, Calculate("SHEET(Missing!A1)"));
        Assert.AreEqual(XLError.NameNotRecognized, Calculate("SHEET(Hi_Temps)"));

        Assert.AreEqual(3, Calculate("SHEETS()"));
        Assert.AreEqual(3, Calculate("SHEETS(AllCells)"));
        Assert.AreEqual(1, Calculate("SHEETS(A1:B2)"));
        Assert.AreEqual(1, Calculate("SHEETS((A1,Second!B2))"));
        Assert.AreEqual(XLError.NoValueAvailable, Calculate("SHEETS(5)"));
        Assert.AreEqual(XLError.NoValueAvailable, Calculate("SHEETS(NA())"));

        XLCellValue Calculate(string formula)
        {
            ws.Cell("D5").FormulaA1 = formula;
            return ws.Cell("D5").Value;
        }
    }

    [Test]
    public void Sheet_number_changes_with_sheets()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Second");
        ws.Cell("A1").FormulaA1 = "SHEET()";
        ws.Cell("A2").FormulaA1 = "SHEETS()";
        ws.Cell("A3").FormulaA1 = "SHEET(\"New\")";
        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(1, ws.Cell("A2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("A3").Value);

        var other = wb.AddWorksheet("First", 1);
        Assert.AreEqual(2, ws.Cell("A1").Value);
        Assert.AreEqual(2, ws.Cell("A2").Value);

        other.Name = "New";
        Assert.AreEqual(1, ws.Cell("A3").Value);

        other.Position = 2;
        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(2, ws.Cell("A3").Value);

        other.Delete();
        Assert.AreEqual(1, ws.Cell("A2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("A3").Value);
    }

    [Test]
    public void IsFormula_finds_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("A1").FormulaA1 = "TODAY()";
        ws.Cell("A2").Value = 7;
        ws.Cell("A3").Value = "Hello, world!";
        ws.Cell("A4").FormulaA1 = "3/0";
        ws.Range("B1:B2").FormulaArrayA1 = "A1:A2";
        wb.DefinedNames.Add("Number", "5");
        wb.DefinedNames.Add("First", "Data!$A$1");
        ws.Cell("D1").SetDynamicFormulaA1("ISFORMULA(A1:B4)");
        ws.Cell("H1").FormulaA1 = "ISFORMULA(H1)";

        Assert.AreEqual(true, ws.Cell("D1").Value);
        Assert.AreEqual(8, ws.Range(ws.Cell("D1").FormulaReference!).Cells().Count());
        CollectionAssert.AreEqual(
            new XLCellValue[] { true, true, false, true, false, false, true, false },
            ws.Range("D1:E4").Cells().Select(x => x.Value));
        Assert.AreEqual(true, ws.Cell("H1").Value);
        Assert.AreEqual(true, ws.Evaluate("ISFORMULA(A4)"));
        Assert.AreEqual(true, ws.Evaluate("ISFORMULA(First)"));
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("ISFORMULA(Number)"));
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("ISFORMULA((A1,A2))", "F9"));
        Assert.AreEqual(XLError.CellReference, ws.Evaluate("ISFORMULA(#REF!)"));

        // The value of the cell stays the same.
        ws.Cell("A2").FormulaA1 = "3+4";
        Assert.AreEqual(true, ws.Cell("D2").Value);
        ws.Cell("A2").Value = 7;
        Assert.AreEqual(false, ws.Cell("D2").Value);
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "a", "b", "c" });
        ws.Cell("B1").InsertData(new[] { 1, 2, 3 });
        return ws;
    }

    private static IXLWorksheet CreateCriteriaSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[]
        {
            new object[] { "Weight", "Grade", "Class", "Level" },
            new object[] { 10, "b", "Business", 100 },
            new object[] { 1, "a", "Technical", 100 },
            new object[] { 100, "a", "Business", 200 },
            new object[] { 1, "b", "Technical", 300 },
            new object[] { 1, "a", "Technical", 100 },
            new object[] { 50, "b", "Business", 400 },
        });
        return ws;
    }
}
