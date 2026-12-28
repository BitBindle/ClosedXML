using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for <c>ARRAYTOTEXT</c>, <c>VALUETOTEXT</c>, <c>ENCODEURL</c>, <c>USDOLLAR</c>, <c>PERCENTOF</c> and
/// <c>TRIMRANGE</c>. The expected values are the examples of the Microsoft documentation and recorded results of Excel.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class ValueConversionFunctionTests
{
    // The cells: A2 TRUE, A3 1234.01234, A4 Hello, A5 #VALUE!, B2 blank, B3 Seattle, B4 1123, D2:E3 has 1, blank, 3, 4.
    [TestCase("ARRAYTOTEXT(A2:B4,0)", "TRUE, , 1234.01234, Seattle, Hello, 1123")]
    [TestCase("ARRAYTOTEXT(A2:B4,1)", "{TRUE,;1234.01234,\"Seattle\";\"Hello\",1123}")]
    [TestCase("ARRAYTOTEXT(A4:A5)", "Hello, #VALUE!")]
    [TestCase("ARRAYTOTEXT(A4:A5,1)", "{\"Hello\";#VALUE!}")]
    [TestCase("ARRAYTOTEXT({1,\"two\",TRUE})", "1, two, TRUE")]
    [TestCase("ARRAYTOTEXT({\"a\"\"b\",\"c\"},1)", "{\"a\"\"b\",\"c\"}")]
    [TestCase("ARRAYTOTEXT(Z1:Z2)", ", ")]
    [TestCase("ARRAYTOTEXT(Z1:Z2,1)", "{;}")]
    [TestCase("ARRAYTOTEXT(42,1)", "{42}")]
    [TestCase("ARRAYTOTEXT(1.23456789E20)", "1.23456789E+20")]
    [TestCase("ARRAYTOTEXT(\"\",1)", "{\"\"}")]
    [TestCase("ARRAYTOTEXT(\"hi\",TRUE)", "{\"hi\"}")]
    [TestCase("ARRAYTOTEXT(\"hi\",\"0\")", "hi")]
    [TestCase("ARRAYTOTEXT(\"hi\",1.9)", "{\"hi\"}")]
    [TestCase("ARRAYTOTEXT(\"hi\",2)", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(\"hi\",-1)", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(\"hi\",\"abc\")", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(\"hi\",1/0)", "#DIV/0!")]
    [TestCase("ARRAYTOTEXT(Z1)", "#VALUE!")] // One blank cell is an error, but a range of blank cells is not
    [TestCase("ARRAYTOTEXT(Z1,1)", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(1/0)", "#DIV/0!")]
    [TestCase("ARRAYTOTEXT((A2,A4))", "#VALUE!")]
    [TestCase("LEN(ARRAYTOTEXT(HSTACK(REPT(\"a\",32765),\"\")))", "32767")]
    [TestCase("ARRAYTOTEXT(HSTACK(REPT(\"a\",32766),\"\"))", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(REPT(\"a\",32764),1)", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(Z:Z)", "#VALUE!")]
    [TestCase("ARRAYTOTEXT(LAMBDA(x,x))", "#VALUE!")]
    // VALUETOTEXT
    [TestCase("VALUETOTEXT(A2,0)", "TRUE")]
    [TestCase("VALUETOTEXT(A3,1)", "1234.01234")]
    [TestCase("VALUETOTEXT(A4,0)", "Hello")]
    [TestCase("VALUETOTEXT(A4,1)", "\"Hello\"")]
    [TestCase("VALUETOTEXT(A5,1)", "#VALUE!")]
    [TestCase("VALUETOTEXT(\"a\"\"b\",1)", "\"a\"\"b\"")]
    [TestCase("VALUETOTEXT(Z1)", "")]
    [TestCase("VALUETOTEXT(Z1,1)", "")]
    [TestCase("VALUETOTEXT(1E19)", "10000000000000000000")]
    [TestCase("VALUETOTEXT(1E20)", "1E+20")]
    [TestCase("VALUETOTEXT(1E-18)", "0.000000000000000001")]
    [TestCase("VALUETOTEXT(1E-19)", "1E-19")]
    [TestCase("VALUETOTEXT(1/3)", "0.333333333333333")]
    [TestCase("VALUETOTEXT({1,\"a\";TRUE,#N/A},1)", "1,\"a\";TRUE,#N/A")]
    [TestCase("VALUETOTEXT(\"a\",{0,1,2})", "a,\"a\",#VALUE!")]
    [TestCase("ISERROR(VALUETOTEXT(NA()))", "TRUE")]
    [TestCase("VALUETOTEXT(#DIV/0!,#NUM!)", "#NUM!")]
    [TestCase("VALUETOTEXT(#DIV/0!,2)", "#VALUE!")]
    [TestCase("VALUETOTEXT(REPT(\"a\",32766),1)", "#VALUE!")]
    [TestCase("VALUETOTEXT(LAMBDA(x,x))", "#VALUE!")]
    // ENCODEURL
    [TestCase(
        "ENCODEURL(\"http://contoso.sharepoint.com/Finance/Profit and Loss Statement.xlsx\")",
        "http%3A%2F%2Fcontoso.sharepoint.com%2FFinance%2FProfit%20and%20Loss%20Statement.xlsx")]
    [TestCase("ENCODEURL(\"ABCabc012-_.~\")", "ABCabc012-_.%7E")]
    [TestCase("ENCODEURL(\"100%\")", "100%25")]
    [TestCase("ENCODEURL(\"日本語\")", "%E6%97%A5%E6%9C%AC%E8%AA%9E")]
    [TestCase("ENCODEURL({TRUE,\"a b\",#N/A})", "TRUE,a%20b,#N/A")]
    [TestCase("ENCODEURL(Z1)", "")]
    [TestCase("ENCODEURL(REPT(\"日\",3641))", "#VALUE!")]
    [TestCase("LEN(ENCODEURL(REPT(\"日\",3640)))", "32760")]
    // USDOLLAR and DOLLAR
    [TestCase("USDOLLAR(1234.567,2)", "$1,234.57")]
    [TestCase("USDOLLAR(1234.567)", "$1,234.57")]
    [TestCase("USDOLLAR(1234.567,-2)", "$1,200")]
    [TestCase("USDOLLAR(-1234.5)", "($1,234.50)")]
    [TestCase("USDOLLAR(-1234.5,-1)", "($1,230)")]
    [TestCase("DOLLAR(-1234.567,4)", "($1,234.5670)")]
    [TestCase("USDOLLAR(-0.001,2)", "($0.00)")]
    [TestCase("USDOLLAR(-0.4,0)", "($0)")]
    [TestCase("USDOLLAR(-4,-1)", "$0")]
    [TestCase("USDOLLAR(0)", "$0.00")]
    [TestCase("USDOLLAR(\"a\")", "#VALUE!")]
    // PERCENTOF
    [TestCase("PERCENTOF(2,10)", "0.2")]
    [TestCase("PERCENTOF({2,3},{2,3,5,10})", "0.25")]
    [TestCase("PERCENTOF(D2:D3,D2:E3)", "0.5")]
    [TestCase("PERCENTOF((D2,E3),D2:E3)", "0.625")]
    [TestCase("PERCENTOF(Z1,10)", "0")]
    [TestCase("PERCENTOF(2,TRUE)", "2")]
    [TestCase("PERCENTOF(50,0)", "#DIV/0!")]
    [TestCase("PERCENTOF({1,2},{\"a\",\"b\"})", "#DIV/0!")]
    [TestCase("PERCENTOF(\"a\",10)", "#VALUE!")]
    [TestCase("PERCENTOF(#N/A,#REF!)", "#N/A")]
    [TestCase("PERCENTOF(1,A2:A5)", "#NUM!")]
    [TestCase("PERCENTOF(1E300,1E-300)", "#NUM!")]
    // TRIMRANGE
    [TestCase("TRIMRANGE(C1:F9)", "1,0;3,4")]
    [TestCase("TRIMRANGE(C1:F9,0)", "0,0;1,0;3,4;0,0;0,0;0,0;0,0;0,0;0,0")]
    [TestCase("TRIMRANGE(C1:F4,1)", "1,0;3,4;0,0")]
    [TestCase("TRIMRANGE(C1:F4,2)", "0,0;1,0;3,4")]
    [TestCase("TRIMRANGE(C1:F4,3,0)", "0,1,0,0;0,3,4,0")]
    [TestCase("TRIMRANGE(C1:F4,,1)", "1,0,0;3,4,0")]
    [TestCase("TRIMRANGE(C1:F4,,2)", "0,1,0;0,3,4")]
    [TestCase("TRIMRANGE(C1:F4,2.9,2.9)", "0,0,0;0,1,0;0,3,4")]
    [TestCase("ROWS(TRIMRANGE(C1:F4,Z1))", "4")] // A blank cell is 0
    [TestCase("TRIMRANGE(C1:F4,4)", "#VALUE!")]
    [TestCase("TRIMRANGE(C1:F4,,-1)", "#VALUE!")]
    [TestCase("TRIMRANGE(C1:F4,#NUM!,#REF!)", "#NUM!")]
    [TestCase("TRIMRANGE(Z1:Z9)", "#REF!")]
    [TestCase("TRIMRANGE(Z1)", "#REF!")]
    [TestCase("TRIMRANGE(#DIV/0!)", "#DIV/0!")]
    [TestCase("TRIMRANGE((A1,A2))", "#VALUE!")]
    [TestCase("TRIMRANGE(5)", "5")]
    [TestCase("TRIMRANGE(VSTACK(Z1:AA1,D2:E3,Z1:AA1))", "1,0;3,4")]
    [TestCase("TRIMRANGE(VSTACK(Z1:Z4,Z5:Z9))", "#REF!")]
    [TestCase("TRIMRANGE(IF({1},Z1:Z2))", "0;0")] // Not recorded. Excel 16 for Windows gives no blank items for IF.
    [TestCase("TRIMRANGE(HSTACK(\"\",1,\"\"))", ",1,")] // An empty text is not a blank value
    [TestCase("ROWS(TRIMRANGE(D:D))", "2")]
    [TestCase("TRIMRANGE(TRANSPOSE(D:E))", "1,3;0,4")] // The array has more columns than a sheet
    [TestCase("COLUMNS(TRIMRANGE(TRANSPOSE(D:E),3,1))", "1048575")]
    [TestCase("ROW(TRIMRANGE(D:D))", "2;3")]
    [TestCase("SUM(D1:TRIMRANGE(D2:E9))", "8")]
    [TestCase("SUM(TRIMRANGE(D1:E9):F9)", "8")]
    [TestCase("SUM(TRIMRANGE($D:$E))", "8")]
    public void Function_gives_result(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").Value = true;
        ws.Cell("A3").Value = 1234.01234;
        ws.Cell("A4").Value = "Hello";
        ws.Cell("A5").Value = XLError.IncompatibleValue;
        ws.Cell("B3").Value = "Seattle";
        ws.Cell("B4").Value = 1123;
        ws.Cell("D2").Value = 1;
        ws.Cell("D3").Value = 3;
        ws.Cell("E3").Value = 4;
        Assert.AreEqual(expected, GetSpill(ws.Cell("R6").SetDynamicFormulaA1(formula)));
    }

    // Excel has other separators for some languages
    [TestCase("de-DE", "ARRAYTOTEXT({1.5,2})", "1,5; 2")]
    [TestCase("de-DE", "ARRAYTOTEXT({1.5,2;\"a\",TRUE},1)", "{1,5\\2;\"a\"\\TRUE}")]
    [TestCase("ja-JP", "ARRAYTOTEXT({1.5,2})", "1.5, 2")]
    [TestCase("de-DE", "VALUETOTEXT(1.5)", "1,5")]
    [TestCase("de-DE", "VALUETOTEXT(1.5,1)", "1,5")]
    [TestCase("es-MX", "USDOLLAR(-1234.5)", "-$1,234.50")]
    [TestCase("en-GB", "USDOLLAR(-1234.5)", "-£1,234.50")]
    public void Concise_text_has_format_of_language(string culture, string formula, string expected)
    {
        var previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        try
        {
            using var wb = new XLWorkbook();
            Assert.AreEqual(expected, wb.AddWorksheet().Evaluate(formula));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Test]
    public void Array_to_text_reports_dependency_on_language()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "ARRAYTOTEXT({1,2})";
        ws.Cell("A2").FormulaA1 = "ENCODEURL(\"a\")";
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);
        Assert.AreEqual("A1", records.Single(x => x.Kind == XLCalculationRecordKind.LocaleOperation).Cell.Address.ToString());
    }

    [Test]
    public void Trimmed_range_changes_with_cells_around_it()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A3").Value = 1;
        ws.Cell("C1").SetDynamicFormulaA1("TRIMRANGE(A:A)");
        ws.Cell("D1").FormulaA1 = "ROWS(TRIMRANGE(A:A))";
        ws.Cell("E1").FormulaA1 = "SUM(OFFSET(TRIMRANGE(A:A),0,1))";
        Assert.AreEqual("1", GetSpill(ws.Cell("C1")));
        Assert.AreEqual(1, ws.Cell("D1").Value);
        Assert.AreEqual(0, ws.Cell("E1").Value);

        ws.Cell("A5").Value = 2;
        Assert.AreEqual("1;0;2", GetSpill(ws.Cell("C1")));
        Assert.AreEqual(3, ws.Cell("D1").Value);

        ws.Cell("B4").Value = 7;
        Assert.AreEqual(7, ws.Cell("E1").Value);

        ws.Cell("A3").Clear();
        Assert.AreEqual("2", GetSpill(ws.Cell("C1")));

        // A formula with a blank result still has a value.
        ws.Cell("A7").FormulaA1 = "IF(TRUE,\"\")";
        Assert.AreEqual("2;0;", GetSpill(ws.Cell("C1")));

        ws.Range("A7:A9").Clear();
        ws.Cell("A7").SetDynamicFormulaA1("SEQUENCE(B7)");
        ws.Cell("B7").Value = 2;
        Assert.AreEqual("2;0;1;2", GetSpill(ws.Cell("C1")));
        ws.Cell("B7").Value = 3;
        Assert.AreEqual("2;0;1;2;3", GetSpill(ws.Cell("C1")));
    }

    [Test]
    public void Trim_of_full_sheet_reads_only_used_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        ws.Cell("C1048576").Value = 5;
        ws.Cell("XFD9").Value = 6;
        var result = wb.AddWorksheet().Cell("A1");
        result.FormulaA1 = "ROWS(TRIMRANGE(Data!A1:XFD1048576))*COLUMNS(TRIMRANGE(Data!A:XFD))";
        var watch = Stopwatch.StartNew();
        Assert.AreEqual(1048568d * 16382, result.Value);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(10)));
    }

    [TestCase("TRIMRANGE(IF({1,1},A1:A1048576))")]
    [TestCase("ARRAYTOTEXT(VSTACK(A1:A9,B1:B9))")]
    public void Cancellation_stops_function(string formula)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        ws.Cell("A1048576").Value = 1;
        ws.Cell("D1").SetDynamicFormulaA1(formula);
        cts.Cancel();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
    }

    [Test]
    public void Legacy_and_array_formula_use_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").InsertData(new[] { 1, 2, 3 });

        // A reference has an implicit intersection.
        ws.Cell("C3").FormulaA1 = "TRIMRANGE(A1:A9)";
        ws.Cell("C9").FormulaA1 = "TRIMRANGE(A1:A9)";
        ws.Cell("D3").FormulaA1 = "VALUETOTEXT(A1:A9)";
        ws.Cell("E3").FormulaA1 = "ARRAYTOTEXT(TRIMRANGE(A1:A9))";
        ws.Range("F1:F4").FormulaArrayA1 = "TRIMRANGE(A1:A9)";
        Assert.AreEqual(2, ws.Cell("C3").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("C9").Value);
        Assert.AreEqual("2", ws.Cell("D3").Value);
        Assert.AreEqual("1, 2, 3", ws.Cell("E3").Value);
        Assert.AreEqual(3, ws.Cell("F3").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("F4").Value);
    }

    [Test]
    public void Saved_formula_has_prefixes_and_loads()
    {
        const string formula = "TRIMRANGE(HSTACK(ARRAYTOTEXT(1),VALUETOTEXT(1),ENCODEURL(1),USDOLLAR(1),PERCENTOF(1,1)))";
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").SetDynamicFormulaA1(formula);
            ws.Cell("A2").FormulaA1 = formula;
            const string saved =
                "_xlfn.TRIMRANGE(_xlfn.HSTACK(_xlfn.ARRAYTOTEXT(1),_xlfn.VALUETOTEXT(1),_xlfn.ENCODEURL(1),USDOLLAR(1),_xlfn.PERCENTOF(1,1)))";
            Assert.AreEqual(saved, ws.Cell("A1").FormulaA1);
            Assert.AreEqual(saved, ws.Cell("A2").FormulaA1);
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("1,1,1,$1.00,1", GetSpill(loaded.Worksheet(1).Cell("A1")));
        Assert.AreEqual("1", loaded.Worksheet(1).Cell("A2").Value);
    }

    private static string GetSpill(IXLCell cell)
    {
        _ = cell.Value;
        var range = cell.Worksheet.Range(cell.FormulaReference!);
        return string.Join(";", range.Rows().Select(row => string.Join(",", row.Cells().Select(x => x.GetString()))));
    }
}
