using System.IO;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Formulas with a name that has the text of a column or of a reference in the R1C1 style, e.g. the parameter <c>a</c> of <c>LET</c>.
/// The expected values are results of Excel for Windows, except where a comment gives a different source.
/// </summary>
[TestFixture]
public class NameRangeTests
{
    [TestCase("LET(a,G8,SUM(a:G10))", 60)]
    [TestCase("SUM(tax:G10)", 60)]
    [TestCase("SUM(tax:INDEX(G8:G10,2))", 30)]
    // Excel for Mac gives this result.
    [TestCase("LAMBDA(r,SUM(r:G10))(G9)", 50)]
    // This result is not recorded.
    [TestCase("LET(c,G8,SUM(c:G10))", 60)]
    // This result is not recorded. The name of the table is longer than the text of a column.
    [TestCase("SUM(tax:Sales[Amount])", 66)]
    [Issue("338")]
    public void Range_starts_with_a_name_that_has_the_text_of_a_column(string formula, double expected)
    {
        using var wb = CreateWorkbook(out var ws);

        ws.Cell("C8").FormulaA1 = formula;

        Assert.AreEqual(expected, ws.Cell("C8").Value);
    }

    [Test]
    [Issue("338")]
    public void Range_from_a_name_to_a_table_with_the_text_of_a_column_is_an_error()
    {
        using var wb = CreateWorkbook(out var ws, "tbl");

        // Excel for Windows refuses the formula.
        ws.Cell("C8").FormulaA1 = "SUM(tax:tbl[Amount])";

        Assert.Throws<ExpressionParseException>(() => _ = ws.Cell("C8").Value);
    }

    [Test]
    [Issue("338")]
    public void Copy_keeps_an_unknown_name_that_is_a_reference_in_the_R1C1_style()
    {
        using var wb = CreateWorkbook(out var ws);
        // This result is not recorded. Excel gives the same error for SUM(A:A1).
        ws.Cell("C8").FormulaA1 = "SUM(C:A1)";

        ws.Cell("C8").CopyTo("C9");

        Assert.AreEqual("SUM(_xlpm.C:A2)", ws.Cell("C9").FormulaA1);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("C9").Value);
    }

    [TestCase("LET(c,1,c+1)")]
    [TestCase("LET(r,1,r+1)")]
    [Issue("338")]
    public void Parameter_can_have_the_name_of_a_reference_in_the_R1C1_style(string formula)
    {
        using var wb = CreateWorkbook(out var ws);

        ws.Cell("C8").FormulaA1 = formula;

        Assert.AreEqual(2, ws.Cell("C8").Value);
    }

    [Test]
    [Issue("338")]
    public void Column_without_a_second_column_is_an_unknown_name()
    {
        using var wb = CreateWorkbook(out var ws);

        ws.Cell("C8").FormulaA1 = "SUM(A:A1)";

        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("C8").Value);
    }

    // These texts are not recorded.
    [TestCase("LET(a,G8,SUM(a:G10))", "_xlfn.LET(_xlpm.a,RC[4],SUM(_xlpm.a:R[2]C[4]))", "_xlfn.LET(_xlpm.a,G9,SUM(_xlpm.a:G11))")]
    [TestCase("LET(c,G8,SUM(c:G10))", "_xlfn.LET(_xlpm.c,RC[4],SUM(_xlpm.c:R[2]C[4]))", "_xlfn.LET(_xlpm.c,G9,SUM(_xlpm.c:G11))")]
    [TestCase("SUM(tax:G10)", "SUM(tax:R[2]C[4])", "SUM(tax:G11)")]
    [Issue("338")]
    public void Copy_keeps_the_name_and_moves_the_other_cells(string formula, string formulaR1C1, string copy)
    {
        using var wb = CreateWorkbook(out var ws);
        ws.Cell("C8").FormulaA1 = formula;

        ws.Cell("C8").CopyTo("C9");

        Assert.AreEqual(formulaR1C1, ws.Cell("C8").FormulaR1C1);
        Assert.AreEqual(copy, ws.Cell("C9").FormulaA1);
    }

    // Excel for Windows gives the first result with the R1C1 reference style. The other results are not recorded.
    [TestCase("LET(x1,5,x1+1)", "_xlfn.LET(_xlpm.x1,5,_xlpm.x1+1)", 6)]
    [TestCase("LET(x1,RC[4],x1+1)", "_xlfn.LET(_xlpm.x1,G8,_xlpm.x1+1)", 11)]
    [TestCase("LET(x1,LAMBDA(y,y*2),x1(RC[4]))", "_xlfn.LET(_xlpm.x1,_xlfn.LAMBDA(_xlpm.y,_xlpm.y*2),_xlpm.x1(G8))", 20)]
    [TestCase("LAMBDA(x,[x1],x+x1)(1,2)", "_xlfn.LAMBDA(_xlpm.x,_xlop.x1,_xlpm.x+_xlpm.x1)(1,2)", 3)]
    [TestCase("LET(x,RC[4],y,R[2]C[4],SUM(x:y))", "_xlfn.LET(_xlpm.x,G8,_xlpm.y,G10,SUM((_xlpm.x):_xlpm.y))", 60)]
    [TestCase("SUM(tax:tax)", "SUM((tax):tax)", 10)]
    [Issue("338")]
    public void Name_in_the_R1C1_style_does_not_change_to_a_reference_of_the_A1_style(string formulaR1C1, string formulaA1, double expected)
    {
        using var wb = CreateWorkbook(out var ws);

        ws.Cell("C8").FormulaR1C1 = formulaR1C1;

        Assert.AreEqual(formulaA1, ws.Cell("C8").FormulaA1);
        Assert.AreEqual(expected, ws.Cell("C8").Value);
    }

    // The results are not recorded.
    [TestCase("SUM(G:G)", "SUM((G):G)")]
    [TestCase("G8+1", "_xlpm.G8+1")]
    [TestCase("SUM(G8:G10)", "SUM(_xlpm.G8:_xlpm.G10)")]
    [Issue("338")]
    public void Text_of_an_A1_reference_is_an_unknown_name_in_the_R1C1_style(string formulaR1C1, string formulaA1)
    {
        using var wb = CreateWorkbook(out var ws);

        ws.Cell("C8").FormulaR1C1 = formulaR1C1;

        Assert.AreEqual(formulaA1, ws.Cell("C8").FormulaA1);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("C8").Value);
    }

    [TestCase("LET(a,G8,SUM(a:G10))", "_xlfn.LET(_xlpm.a,G8,SUM(_xlpm.a:G10))")]
    [TestCase("SUM(tax:G10)", "SUM(tax:G10)")]
    [Issue("338")]
    public void Saved_file_keeps_the_formula(string formula, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = CreateWorkbook(out var ws))
        {
            ws.Cell("C8").FormulaA1 = formula;
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);
        var cell = loaded.Worksheet("Sheet1").Cell("C8");
        loaded.RecalculateAllFormulas();

        Assert.AreEqual(expected, cell.FormulaA1);
        Assert.AreEqual(60, cell.Value);
    }

    private static XLWorkbook CreateWorkbook(out IXLWorksheet ws, string tableName = "Sales")
    {
        var wb = new XLWorkbook();
        ws = wb.AddWorksheet("Sheet1");
        ws.Cell("G8").InsertData(new[] { 10, 20, 30 });
        ws.Cell("I7").Value = "Amount";
        ws.Cell("I8").InsertData(new[] { 1, 2, 3 });
        ws.Range("I7:I10").CreateTable(tableName);
        wb.DefinedNames.Add("tax", "Sheet1!$G$8");
        return wb;
    }
}
