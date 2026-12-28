using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The delimiters, the errors and the size limit of <c>TEXTJOIN</c> and <c>CONCAT</c>.
/// </summary>
[TestFixture]
public class TextJoinTests
{
    // The sources of the repository DnaCalc/DnaCalc have these recorded results of Excel.
    [TestCase("TEXTJOIN(Ja:Ma!A1,1,\"a\",\"b\")", "a1b")]
    [TestCase("TEXTJOIN(Ja:Ma!A1:A2,1,\"a\",\"b\",\"c\")", "a1b100c")]
    [TestCase("TEXTJOIN(Fe:Ma!A1,1,\"a\",\"b\",\"c\")", "a2b3c")]
    [TestCase("TEXTJOIN(Ja:Ma!A1,1,1)", "1")]
    [TestCase("TEXTJOIN(1,1,Ja:Ma!A1)", "11213")]
    [TestCase("TEXTJOIN((Ja!A1:A2,Ja!B1:B3),TRUE,{\"a\";\"b\"})", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(1,Ja:Ma!A1,1)", XLError.CellReference)]
    [TestCase("TEXTAFTER(1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("TEXTBEFORE(1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("TEXTSPLIT(1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("TEXTSPLIT(1,1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("CHOOSECOLS(1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("CHOOSECOLS(1,1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("CHOOSEROWS(1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("CHOOSEROWS(1,1,Ja:Ma!A1)", XLError.CellReference)]
    [TestCase("CHOOSECOLS(Ja:Ma!A1,1)", XLError.IncompatibleValue)]
    [TestCase("CHOOSEROWS(Ja:Ma!A1,1)", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(\",\",FALSE,Ja:Ma!A1:B2)", "1,,100,,2,,200,,3,,300,")] // Not recorded
    [Issue("460")]
    public void Reference_to_sheets_gives_the_result_of_Excel(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var number = 0;
        foreach (var name in new[] { "Ja", "Fe", "Ma" })
        {
            var sheet = wb.AddWorksheet(name);
            sheet.Cell("A1").Value = ++number;
            sheet.Cell("A2").Value = number * 100;
        }

        var ws = wb.AddWorksheet();
        ws.Cell("C5").FormulaA1 = formula;
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("C5").Value);

        // The results of an array formula are not recorded.
        ws.Range("D5:D5").FormulaArrayA1 = formula;
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("D5").Value);
    }

    // Only the results with a dynamic formula are recorded, but not the one of SORT and the one of a second CHOOSECOLS argument.
    [TestCase("TEXTJOIN(IF(TRUE,Ja:Ma!A1),1,\"a\",\"b\")", "a1b", "a1b")]
    [TestCase("TEXTAFTER(1,IF(TRUE,Ja:Ma!A1))", XLError.CellReference, XLError.IncompatibleValue)]
    [TestCase("CHOOSECOLS(IF(TRUE,Ja:Ma!A1),1)", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [TestCase("CHOOSECOLS(1,IF(TRUE,Ja:Ma!A1))", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [TestCase("SORT(IF(TRUE,Ja:Ma!A1))", XLError.CellReference, XLError.IncompatibleValue)]
    [Issue("460")]
    public void Reference_to_sheets_from_a_function_gives_the_result_of_Excel(string formula, object normal, object dynamic)
    {
        using var wb = new XLWorkbook();
        foreach (var name in new[] { "Ja", "Fe", "Ma" })
            wb.AddWorksheet(name).Cell("A1").Value = 1;

        var ws = wb.AddWorksheet();
        ws.Cell("C5").FormulaA1 = formula;
        Assert.AreEqual(XLCellValue.FromObject(normal), ws.Cell("C5").Value);
        ws.Cell("C6").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLCellValue.FromObject(dynamic), ws.Cell("C6").Value);
    }

    [Test]
    [Issue("460")]
    public void List_of_delimiters_and_list_of_switches_give_two_texts()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("TEXTJOIN({\",\",\";\"},{TRUE,FALSE},\"a\",\"\",\"b\")");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("a,b", ws.Cell("A1").Value);
        Assert.AreEqual("a,;b", ws.Cell("B1").Value);
    }

    [TestCase("TEXTJOIN(Large!1:1048576,TRUE,\"a\",\"b\",\"c\")", "abxc")]
    [TestCase("TEXTJOIN(TRANSPOSE(Few!A1:XFD1048576),TRUE,\"a\",\"b\",\"c\")", "abc")]
    [TestCase("TEXTJOIN(TRANSPOSE(Few!B1:XFD1048576),TRUE,\"a\",\"b\",\"c\",\"d\")", "axbycd")]
    [CancelAfter(20_000)]
    [Issue("460")]
    public void Delimiters_of_a_sheet_do_not_need_the_blank_cells(string formula, string expected, CancellationToken testTimeout)
    {
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = testTimeout });
        var ws = wb.AddWorksheet();
        var sheet = wb.AddWorksheet("Large");
        sheet.Cell("B1").Value = "x";
        sheet.Cell("A1048576").Value = "y";
        sheet.Cell("XFD1").Value = "z";
        var few = wb.AddWorksheet("Few");
        few.Cell("B1").Value = "x";
        few.Cell("B2").Value = "y";
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(expected, ws.Cell("A1").Value);
    }

    // The results are not recorded. The sheet Data has "p" in B2 and "q" in XFD1048576.
    [TestCase("LEN(TEXTJOIN(B:B,FALSE,Data!1:1048576))", 16385)]
    [TestCase("LEN(TEXTJOIN(B:B,FALSE,TRANSPOSE(Few!1:1048576)))", 16384)]
    [TestCase("TEXTJOIN(\"\",FALSE,Data!1:1048576)", "pq")]
    [TestCase("TEXTJOIN(\",\",FALSE,Data!1:1048576)", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",FALSE,Data!A1:C3)", ",,,,p,,,,")]
    [TestCase("TEXTJOIN({\",\",\"\",\";\"},FALSE,Data!A1:C3,\"x\",Data!A2:B2)", ",;,p;,;x,p")]
    [TestCase("TEXTJOIN(\",\",FALSE,Data!A1,,\"\",Data!B2,)", ",,,p,")]
    [CancelAfter(20_000)]
    [Issue("475")]
    public void Blank_cells_of_a_sheet_do_not_need_a_step_for_each_cell(string formula, object expected, CancellationToken testTimeout)
    {
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = testTimeout });
        var ws = wb.AddWorksheet();
        ws.Cell("B1048576").Value = ";";
        var data = wb.AddWorksheet("Data");
        data.Cell("B2").Value = "p";
        data.Cell("XFD1048576").Value = "q";
        wb.AddWorksheet("Few").Cell("B2").Value = "p";
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("A1").Value);
    }

    [TestCase(32768, 32767)]
    [TestCase(32769, XLError.Calculation)]
    [Issue("460")]
    public void Delimiters_can_fill_the_result(int textCount, object expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.SetDynamicFormulaA1($"LEN(TEXTJOIN(REPT(\"x\",SEQUENCE(40000)^0),FALSE,REPT(\"x\",SEQUENCE({textCount})*0)))");
        Assert.AreEqual(XLCellValue.FromObject(expected), cell.Value);
    }

    [Test]
    [Issue("460")]
    public void Delimiters_of_a_range_repeat()
    {
        // The documentation of Microsoft for the function has this example.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").InsertData(new[]
        {
            new[] { "Tulsa", "OK", "74133", "US" },
            new[] { "Seattle", "WA", "98109", "US" },
            new[] { "Iselin", "NJ", "08830", "US" },
        });
        ws.Cell("A7").Value = "end";
        ws.Cell("A8").InsertData(new[] { new[] { ",", ",", ",", ";" } });
        Assert.AreEqual("Tulsa,OK,74133,US;Seattle,WA,98109,US;Iselin,NJ,08830,US;end", ws.Evaluate("TEXTJOIN(A8:D8,TRUE,A2:D7)"));
    }

    // Excel 16 for Windows has the results of the same rules.
    [TestCase("TEXTJOIN({\",\",\";\"},TRUE,{\"a\",\"b\";\"c\",\"d\"})", "a,b;c,d")]
    [TestCase("TEXTJOIN({\",\";\";\"},FALSE,\"a\",\"\",\"c\",\"d\")", "a,;c,d")]
    [TestCase("TEXTJOIN({\",\";\";\"},TRUE,\"a\",\"\",\"c\",\"d\")", "a,c;d")]
    [TestCase("TEXTJOIN(B1:B3,TRUE,\"a\",\"b\",\"c\",\"d\",\"e\")", "axbczdxe")]
    [TestCase("TEXTJOIN(A2,TRUE,\"a\",\"b\")", "ab")]
    [TestCase("TEXTJOIN(,TRUE,\"a\",\"b\")", "ab")]
    [TestCase("TEXTJOIN(SEQUENCE(2),TRUE,\"a\",\"b\",\"c\")", "a1b2c")]
    [TestCase("TEXTJOIN({\",\",#N/A},TRUE,\"a\",\"b\")", XLError.NoValueAvailable)]
    [TestCase("TEXTJOIN(LAMBDA(x,x),TRUE,\"a\",\"b\")", XLError.IncompatibleValue)]
    // The results for a full column and a full sheet are not recorded.
    [TestCase("TEXTJOIN(B:B,TRUE,\"a\",\"b\",\"c\",\"d\",\"e\")", "axbczde")]
    [TestCase("TEXTJOIN(1:1048576,TRUE,\"a\",\"b\",\"c\")", "abxc")]
    [TestCase("TEXTJOIN(\"\",FALSE,1:1048576)", "xz")]
    [Issue("460")]
    public void Delimiters_repeat(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Value = "x";
        ws.Cell("B3").Value = "z";
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    // The sources of the repository DnaCalc/DnaCalc have these recorded results of Excel. F1 has 32,767 characters.
    [TestCase("TEXTJOIN(1/0,\"x\",\"a\")", XLError.DivisionByZero)]
    [TestCase("TEXTJOIN(\",\",\"x\",1/0)", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(A5,A8,\"a\")", XLError.NoValueAvailable)]
    [TestCase("TEXTJOIN(\"\",TRUE,F1,A5)", XLError.DivisionByZero)]
    [TestCase("CONCAT(A8,1/0)", XLError.DivisionByZero)]
    [TestCase("CONCAT(F1,\"b\",NA())", XLError.NoValueAvailable)]
    [TestCase("CONCAT(F1,\"b\",A8)", XLError.Calculation)]
    // Excel shows #CALC!. The file has #VALUE! and the type of the error in a different part.
    [TestCase("TEXTJOIN(\",\",TRUE,F1,A2)", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,A2:A3)", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,VSTACK(A2:A3))", XLError.Calculation)]
    [TestCase("LEN(TEXTJOIN(\",\",TRUE,A2:A3,F1))", 32767)]
    // Excel 16 for Windows has these results.
    [TestCase("TEXTJOIN(\",\",TRUE,F1,(A2,A3))", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1:G1)", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,F2:F1048576)", XLError.Calculation)]
    [TestCase("LEN(TEXTJOIN(\"\",TRUE,F1,A2:A3))", 32767)]
    [TestCase("LEN(TEXTJOIN(\",\",TRUE,A2,F1))", 32767)]
    [TestCase("LEN(CONCAT(F1,A2,\"\"))", 32767)]
    [TestCase("TEXTJOIN(\",\",TRUE,A8,1/0)", XLError.DivisionByZero)]
    [TestCase("TEXTJOIN(A5,TRUE,\"a\")", XLError.DivisionByZero)]
    [TestCase("TEXTJOIN(A5:A8,TRUE,\"a\",A8)", XLError.DivisionByZero)]
    [TestCase("TEXTJOIN(\",\",A8,1/0)", XLError.NoValueAvailable)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,\"\")", XLError.Calculation)]
    // Excel has this result in a dynamic array formula. In a normal formula, TRANSPOSE is #VALUE!.
    [TestCase("TEXTJOIN(\",\",TRUE,F1,TRANSPOSE(A2:A3))", XLError.Calculation)]
    // The results are not recorded.
    [TestCase("TEXTJOIN(\"\",TRUE,F1,\"b\")", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,A5)", XLError.Calculation)]
    [TestCase("TEXTJOIN(\",\",TRUE,(A2,A3),F1)", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(\"\",TRUE,F1,(A2,A3))", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(\",\",TRUE,F1,A1:A1048576)", XLError.Calculation)]
    [TestCase("LEN(TEXTJOIN(\",\",TRUE,E1:F1))", 32767)]
    [Issue("460")]
    public void Error_value_comes_before_the_error_of_a_cell(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A5").Value = XLError.DivisionByZero;
        ws.Cell("A8").Value = XLError.NoValueAvailable;
        ws.Cell("F1").Value = new string('a', XLHelper.CellTextLimit);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }
}
