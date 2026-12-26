using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Visitors;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class FormulaTextFunctionTests
{
    [TestCase("_xlfn._xlws.SORT(A1:A9)", "=SORT(A1:A9)")]
    [TestCase("sum(a1:$b$2,  3)", "=SUM(A1:$B$2,  3)")]
    [TestCase("LET(x,1,x+1)", "=LET(x,1,x+1)")]
    [TestCase("LAMBDA(x,[y],x)(1)", "=LAMBDA(x,[y],x)(1)")]
    [TestCase("BYROW(A1:A2,sum)", "=BYROW(A1:A2,SUM)")]
    [TestCase("LET(f,LAMBDA(x,x),f(1))", "=LET(f,LAMBDA(x,x),f(1))")]
    [TestCase("_xlfn.SINGLE(A1:A3)+1", "=@A1:A3+1")]
    [TestCase("SUM(_xlfn.ANCHORARRAY(c1))", "=SUM(C1#)")]
    [TestCase("_xlfn.SINGLE(_xlfn.ANCHORARRAY(C1))", "=@C1#")]
    [TestCase("_xlfn.SINGLE(A1:INDEX(B1:B9,3))", "=@A1:INDEX(B1:B9,3)")]
    [TestCase("_xlfn.SINGLE(A1:B3 B1:B9)", "=@A1:B3 B1:B9")]
    [TestCase("SUM(_xlfn.SINGLE(A1):_xlfn.SINGLE(A3))", "=SUM((@A1):(@A3))")]
    [TestCase("SUM(_xlfn.SINGLE(-A1):A3)", "=SUM((@(-A1)):A3)")]
    [TestCase("SUM(_xlfn.SINGLE(C1)#)", "=SUM((@C1)#)")]
    [TestCase("-_xlfn.SINGLE(A1)%", "=-@A1%")]
    [TestCase("_xlfn.SINGLE(A1:A3+1)", "=@(A1:A3+1)")]
    [TestCase("1.50+true+1E+30", "=1.5+TRUE+1E+30")]
    [TestCase("IFERROR(#n/a,\"true a1\")", "=IFERROR(#N/A,\"true a1\")")]
    [TestCase("{1,true;2.50,#n/a}", "={1,TRUE;2.5,#N/A}")]
    [TestCase("Other!a1+'My Sheet'!b2", "=Other!A1+'My Sheet'!B2")]
    [TestCase("SUM(Other:Sheet1!a1)", "=SUM(Other:Sheet1!A1)")]
    [TestCase("Other!#REF!+'My Sheet'!#REF! +#ref!", "=Other!#REF!+'My Sheet'!#REF! +#REF!")]
    [TestCase("log10(a1)+abc1(a1)", "=LOG10(A1)+abc1(A1)")]
    public void Text_is_formula_that_Excel_shows(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = formula;
        ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
        Assert.AreEqual("_xlfn.FORMULATEXT(H1)", ws.Cell("J1").FormulaA1);
        Assert.AreEqual(expected, ws.Cell("J1").Value);
    }

    // Excel shows the name of the sheet from the workbook and the name of a parameter from its definition.
    [TestCase("oTHER!a1", "=Other!A1")]
    [TestCase("1+ 'other'!$a$2 +'my sheet'!a1", "=1+ Other!$A$2 +'My Sheet'!A1")]
    [TestCase("OTHER!rate+ 'other'!rate +'my sheet'!Rate", "=Other!rate+ Other!rate +'My Sheet'!Rate")]
    [TestCase("'other'!#ref!+OTHER!#REF!", "=Other!#REF!+Other!#REF!")]
    [TestCase("'other'!myFunction(sheet1!a1)", "=Other!myFunction(Sheet1!A1)")]
    [TestCase("SUM(OTHER:sheet1!a2)", "=SUM(Other:Sheet1!A2)")]
    [TestCase("SUM('other:MY sheet'!a2)", "=SUM('Other:My Sheet'!A2)")]
    [TestCase("'it''s'!a1+'IT''S'!A1", "='It''s'!A1+'It''s'!A1")]
    [TestCase("'TRUE'!a1+'true'!A2", "='TRUE'!A1+'TRUE'!A2")]
    [TestCase("SUM('sheet1:true'!a1)", "=SUM('Sheet1:TRUE'!A1)")]
    [TestCase("LET(Xy,1,xY+1)", "=LET(Xy,1,Xy+1)")]
    [TestCase("LAMBDA(Ab,aB+1)(2)", "=LAMBDA(Ab,Ab+1)(2)")]
    [TestCase("LAMBDA(Ab,[Cd],AB+cd)(2)", "=LAMBDA(Ab,[Cd],Ab+Cd)(2)")]
    [TestCase("LET(x,1,LET(X,2,x)+X)+LET(X,1,x)", "=LET(x,1,LET(X,2,X)+x)+LET(X,1,X)")]
    [TestCase("LET(Fn,LAMBDA(x,X),fN(1))", "=LET(Fn,LAMBDA(x,x),Fn(1))")]
    [TestCase("LET(x,1,LET(X,x+1,x))", "=LET(x,1,LET(X,x+1,X))")]
    [TestCase("LET(x,1,LET( X , SUM(X,{1,2})&\",)\"&'my sheet'!a1&Tab[[#All],[a']b(]], y,x,x))", "=LET(x,1,LET( X , SUM(x,{1,2})&\",)\"&'My Sheet'!A1&Tab[[#All],[a']b(]], y,X,X))")]
    [Issue("340")]
    public void Names_have_case_of_definition(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        wb.AddWorksheet("It's");
        wb.AddWorksheet("TRUE");
        ws.Cell("H1").FormulaA1 = formula;
        ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
        Assert.AreEqual(expected, ws.Cell("J1").Value);
    }

    // The calculation does not support these references.
    [TestCase("[1]Other!a1+SUM([1]Other:Sheet1!a1)", "[1]Other!A1+SUM([1]Other:Sheet1!A1)")]
    [TestCase("[1]!name+Other!name+[1]Other!name+[1]!run(a1)", "[1]!name+Other!name+[1]Other!name+[1]!run(A1)")]
    [TestCase("!a1+1", "!A1+1")]
    [TestCase("missing!a1+SUM(missing:sheet1!a1)", "missing!A1+SUM(missing:sheet1!A1)")]
    [TestCase("ROWS([1]!T[])+[1]!T[[#This Row],[a]]", "ROWS([1]!T)+[1]!T[@a]")]
    [TestCase("'a#b'!#REF!+#ref!a1", "'a#b'!#REF!+#REF!A1")]
    public void Text_keeps_names_of_sheets_and_workbooks(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, DisplayTextVisitor.GetText(formula, (XLWorksheet)wb.AddWorksheet(), new Point(1, 1)));
    }

    // Excel shows @ for this row and no name of the table that contains the cell.
    [TestCase("T[[#This Row],[a]]*2", "=[@a]*2", "=T[@a]*2")]
    [TestCase("T[[#This Row],[a b]]", "=[@[a b]]", "=T[@[a b]]")]
    [TestCase("SUM(T[[#This Row],[a]:[a b]] )", "=SUM([@[a]:[a b]] )", "=SUM(T[@[a]:[a b]] )")]
    [TestCase("COLUMNS(T[#This Row])", "=COLUMNS([@])", "=COLUMNS(T[@])")]
    [TestCase("COLUMNS(T[[#This Row]])", "=COLUMNS([@])", "=COLUMNS(T[@])")]
    [TestCase("COLUMNS(T[ [#This Row] ])", "=COLUMNS([@])", "=COLUMNS(T[@])")]
    [TestCase("T[[#This Row],a]", "=[@a]", "=T[@a]")]
    [TestCase("T[[#This Row], bcd]", "=[@bcd]", "=T[@bcd]")]
    [TestCase("T[[#This Row],a'[b]", "=[@[a'[b]]", "=T[@[a'[b]]")]
    [TestCase("SUM(T[[#This Row],a:a b])", "=SUM([@[a]:[a b]])", "=SUM(T[@[a]:[a b]])")]
    [TestCase("SUM(T[[#This Row],[a]:a b])", "=SUM([@[a]:[a b]])", "=SUM(T[@[a]:[a b]])")]
    [TestCase("SUM(T[[#This Row],[a]:b']])", "=SUM([@[a]:[b']]])", "=SUM(T[@[a]:[b']]])")]
    [TestCase("T[[#This Row],,]", "=[@[,]]", "=T[@[,]]")]
    [TestCase("T[[#This Row],,a]", "=[@[,a]]", "=T[@[,a]]")]
    [TestCase("ROWS(T[])", "=ROWS(T)", "=ROWS(T)")]
    [TestCase("ROWS([])", "=ROWS([])", "=ROWS([])")]
    [TestCase("T[[#This Row],[c'#d]]", "=[@[c'#d]]", "=T[@[c'#d]]")]
    [TestCase("COLUMNS([#This Row])", "=COLUMNS([@])", "=COLUMNS([@])")]
    [TestCase("SUM(t[a],T[[#Headers],[a]])", "=SUM([a],[[#Headers],[a]])", "=SUM(t[a],T[[#Headers],[a]])")]
    [TestCase("SUM(Other[a])+Other[[#This Row],[a]]", "=SUM(Other[a])+Other[@a]", "=SUM(Other[a])+Other[@a]")]
    public void Structured_reference_has_short_form(string formula, string inTable, string outsideTable)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("a", "a b", "c#d", "e"), (1, 2, 3, 4), (5, 6, 7, 8) });
        ws.Range("A1:D3").CreateTable("T");
        ws.Cell("D3").FormulaA1 = formula;
        ws.Cell("F3").FormulaA1 = formula;
        ws.Cell("H1").FormulaA1 = "FORMULATEXT(D3)";
        ws.Cell("H2").FormulaA1 = "FORMULATEXT(F3)";
        Assert.AreEqual(inTable, ws.Cell("H1").Value);
        Assert.AreEqual(outsideTable, ws.Cell("H2").Value);
    }

    [Test]
    public void Change_of_table_changes_text()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("a", "b"), (1, 2), (5, 6) });
        var table = ws.Range("A1:B3").CreateTable("T");
        ws.Cell("C2").FormulaA1 = "T[[#This Row],[a]]";
        var other = wb.AddWorksheet();
        other.Cell("A1").FormulaA1 = "FORMULATEXT(Sheet1!C2)";
        Assert.AreEqual("=T[@a]", other.Cell("A1").Value);

        table.Resize("A1:C3");
        Assert.AreEqual("=[@a]", other.Cell("A1").Value);
    }

    [Test]
    public void Array_formula_is_in_braces()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Range("H1:H2").FormulaArrayA1 = "A1:A2*2";
        ws.Cell("I1").SetDynamicFormulaA1("SEQUENCE(2)");
        ws.Cell("K20").SetDynamicFormulaA1("FORMULATEXT(H1:I3)");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("{=A1:A2*2}|=SEQUENCE(2);{=A1:A2*2}|#N/A;#N/A|#N/A", SpilledText.Get(ws, "K20"));
    }

    [TestCase(true, "{=TABLE(A1,)}")]
    [TestCase(false, "{=TABLE(,A1)}")]
    [TestCase(null, "{=TABLE(A1,A2)}")]
    public void Data_table_has_function_with_input_cells(bool? isRowDataTable, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)CreateSheet(wb);
        var range = Area.Parse("B2:C3");
        var formula = isRowDataTable is { } isRow
            ? XLCellFormula.DataTable1D(range, new Point(1, 1), false, isRow)
            : XLCellFormula.DataTable2D(range, new Point(1, 1), false, new Point(2, 1), false);
        ws.Internals.CellsCollection.FormulaSlice.Set(formula.Range.FirstPoint, formula);
        ws.Cell("H1").FormulaA1 = "FORMULATEXT(C3)";
        ws.Cell("H2").FormulaA1 = "ISFORMULA(C3)";
        ws.Range("I1:J2").FormulaArrayA1 = "FORMULATEXT(C3:D4)";
        Assert.AreEqual(expected, ws.Cell("H1").Value);
        Assert.AreEqual(true, ws.Cell("H2").Value);
        Assert.AreEqual(expected, ws.Cell("I1").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("J2").Value);
    }

    [TestCase(true, "{TABLE(A1,)}")]
    [TestCase(false, "{TABLE(,A1)}")]
    [TestCase(null, "{TABLE(A1,A2)}")]
    [Issue("421")]
    public void Formula_of_data_table_has_the_row_input_cell_first(bool? isRowDataTable, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = (XLWorksheet)CreateSheet(wb);
            var range = Area.Parse("B2:C3");
            var formula = isRowDataTable is { } isRow
                ? XLCellFormula.DataTable1D(range, new Point(1, 1), false, isRow)
                : XLCellFormula.DataTable2D(range, new Point(1, 1), false, new Point(2, 1), false);
            ws.Internals.CellsCollection.FormulaSlice.SetArray(range, formula);
            Assert.AreEqual(expected, ws.Cell("B2").FormulaA1);
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(expected, loaded.Worksheet(1).Cell("C3").FormulaA1);
    }

    [Test]
    public void Cell_without_text_of_formula_is_not_available()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "FORMULATEXT(A1)";
        ws.Cell("H2").FormulaA1 = "FORMULATEXT(Z1)";
        ws.Cell("H3").FormulaA1 = "FORMULATEXT(5)";
        ws.Cell("H4").FormulaA1 = "FORMULATEXT(1/0)";
        ws.Cell("H5").FormulaA1 = "FORMULATEXT((A1,A2))";
        ws.Cell("G6").FormulaA1 = "LEN(\"" + new string('a', 200) + "\")" + string.Concat(Enumerable.Repeat("+1000", 1600));
        ws.Cell("H6").FormulaA1 = "FORMULATEXT(G6)";
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("H1").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("H2").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("H3").Value);
        Assert.AreEqual(XLError.DivisionByZero, ws.Cell("H4").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("H5").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("H6").Value);
    }

    [Test]
    public void Hidden_formula_of_protected_sheet_has_no_text()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "1+1";
        ws.Cell("H1").Style.Protection.Hidden = true;
        ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
        Assert.AreEqual("=1+1", ws.Cell("J1").Value);

        ws.Protect();
        wb.RecalculateAllFormulas();
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("J1").Value);
    }

    [Test]
    public void Formula_can_read_its_own_text()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "LEN(FORMULATEXT(H1))";
        Assert.AreEqual(21, ws.Cell("H1").Value);
    }

    [Test]
    public void Change_of_formula_with_same_value_changes_text()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "1+1";
        ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
        ws.Cell("J2").FormulaA1 = "FORMULATEXT(INDIRECT(\"H1\"))";
        ws.Cell("J3").FormulaA1 = "LEN(J1)";
        Assert.AreEqual("=1+1", ws.Cell("J1").Value);
        Assert.AreEqual("=1+1", ws.Cell("J2").Value);
        Assert.AreEqual(4, ws.Cell("J3").Value);

        ws.Cell("H1").FormulaA1 = "1+0+1";
        Assert.AreEqual("=1+0+1", ws.Cell("J1").Value);
        Assert.AreEqual("=1+0+1", ws.Cell("J2").Value);
        Assert.AreEqual(6, ws.Cell("J3").Value);

        ws.Cell("H1").Value = 2;
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("J1").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("J2").Value);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Change_of_sheet_changes_text(bool isLoaded)
    {
        using var stream = new MemoryStream();
        using var created = new XLWorkbook();
        var ws = CreateSheet(created);
        ws.Cell("H1").FormulaA1 = "Other!A5*1";
        ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
        Assert.AreEqual("=Other!A5*1", ws.Cell("J1").Value);
        created.SaveAs(stream);
        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        var wb = isLoaded ? loaded : created;
        ws = wb.Worksheet("Sheet1");

        wb.Worksheet("Other").Name = "New Name";
        Assert.AreEqual("='New Name'!A5*1", ws.Cell("J1").Value);

        wb.Worksheet("New Name").Row(2).InsertRowsAbove(2);
        Assert.AreEqual("='New Name'!A7*1", ws.Cell("J1").Value);

        wb.Worksheet("New Name").Column(1).InsertColumnsBefore(1);
        Assert.AreEqual("='New Name'!B7*1", ws.Cell("J1").Value);

        wb.Worksheet("New Name").Delete();
        Assert.AreEqual("=#REF!*1", ws.Cell("J1").Value);
    }

    [Test]
    public void Saved_text_loads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("H1").FormulaA1 = "MAP(A1:A2,LAMBDA(x,x))";
            ws.Cell("J1").FormulaA1 = "FORMULATEXT(H1)";
            ws.Cell("J20").SetDynamicFormulaA1("FORMULATEXT(H1:H2)");
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            Assert.AreEqual("=MAP(A1:A2,LAMBDA(x,x))", ws.Cell("J1").Value);
            Assert.AreEqual("_xlfn.FORMULATEXT(H1:H2)", ws.Cell("J20").FormulaA1);
            wb.RecalculateAllFormulas();
            Assert.AreEqual("=MAP(A1:A2,LAMBDA(x,x));#N/A", SpilledText.Get(ws, "J20"));
        }
    }

    [Test]
    public void Full_columns_are_fast()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").FormulaA1 = "1+1";
        wb.Worksheet("Other").Cell("A1").SetDynamicFormulaA1("SUM(--ISTEXT(FORMULATEXT(Sheet1!A:J)))");
        var watch = Stopwatch.StartNew();
        Assert.AreEqual(1, wb.Worksheet("Other").Cell("A1").Value);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        wb.AddWorksheet("Other");
        wb.AddWorksheet("My Sheet");
        ws.Cell("A1").InsertData(new[] { 1, 2, 3, 4 });
        return ws;
    }
}
