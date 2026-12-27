using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("158")]
public class DynamicArrayFunctionTests
{
    // SEQUENCE
    [TestCase("SEQUENCE(3)", "1;2;3")]
    [TestCase("SEQUENCE(2,3)", "1,2,3;4,5,6")]
    [TestCase("SEQUENCE(2,2,10,-5)", "10,5;0,-5")]
    [TestCase("SEQUENCE(2.9,\"2\",0.5)", "0.5,1.5;2.5,3.5")]
    [TestCase("SEQUENCE(,3)", "1,2,3")]
    [TestCase("SEQUENCE(2,,5)", "5;6")]
    [TestCase("SEQUENCE(2,1,,3)", "1;4")]
    [TestCase("SEQUENCE(0)", "#CALC!")]
    [TestCase("SEQUENCE(1,0)", "#CALC!")]
    [TestCase("SEQUENCE(Z1)", "#CALC!")] // A blank cell is 0
    [TestCase("SEQUENCE(Z1:Z2)", "#CALC!;#CALC!")]
    [TestCase("SEQUENCE({2;3},1,Z1)", "0;0")]
    [TestCase("SEQUENCE({2;3},1,IF({TRUE;TRUE},Z1:Z2))", "0;0")]
    [TestCase("SEQUENCE({2;3},,5)", "5;5")]
    [TestCase("SEQUENCE(-1)", "#VALUE!")]
    [TestCase("SEQUENCE(1,-1)", "#VALUE!")]
    [TestCase("SEQUENCE(1048577)", "#VALUE!")]
    [TestCase("SEQUENCE(1,16385)", "#VALUE!")]
    [TestCase("SEQUENCE(1048576,17)", "#VALUE!")]
    [TestCase("SEQUENCE(\"a\")", "#VALUE!")]
    [TestCase("SEQUENCE(1,NA())", "#N/A")]
    [TestCase("SEQUENCE(1,1,#REF!)", "#REF!")]
    [TestCase("SEQUENCE(1,1,1,#NUM!)", "#NUM!")]
    [TestCase("SEQUENCE(1,3,1E+308,1E+308)", "1E+308,#NUM!,#NUM!")]
    [TestCase("SUM(SEQUENCE(10))", "55")]
    // SORT
    [TestCase("SORT({3;1;2})", "1;2;3")]
    [TestCase("SORT({3;1;2},,-1)", "3;2;1")]
    [TestCase("SORT({3,1,2},1,1,TRUE)", "1,2,3")]
    [TestCase("SORT({3,1,2})", "3,1,2")]
    [TestCase("SORT({\"b\",1;\"a\",2;\"B\",0},1)", "a,2;b,1;B,0")] // Equal texts keep their order
    [TestCase("SORT({\"b\",1;\"a\",2;\"B\",0},{1,2})", "a,2;B,0;b,1")]
    [TestCase("SORT({\"b\",1;\"a\",2;\"B\",0},{1;2},{-1;1})", "B,0;b,1;a,2")]
    [TestCase("SORT({2,1;1,2},2,-1,TRUE)", "1,2;2,1")]
    [TestCase("SORT({#N/A;TRUE;\"a\";1;FALSE})", "1;a;FALSE;TRUE;#N/A")]
    [TestCase("SORT({#N/A;TRUE;\"a\";1;FALSE},1,-1)", "#N/A;TRUE;FALSE;a;1")]
    [TestCase("SORT(B1:B4)", "2;5;7;0")] // A blank cell is the last one
    [TestCase("SORT(B1:B4,1,-1)", "7;5;2;0")]
    [TestCase("SORT({\"zebra\";\"\u00e9clair\";\"apple\"})", "apple;\u00e9clair;zebra")] // The order of the language
    [TestCase("SORT({\"b\";\"_a\";\"a\"})", "_a;a;b")]
    [TestCase("SORT(5)", "5")]
    [TestCase("SORT({3;1;2},,-1,{FALSE})", "3")]
    [TestCase("SORT(NA(),1,1,{FALSE,FALSE})", "#N/A,#N/A")]
    [TestCase("SORT({1;2},0)", "#VALUE!")]
    [TestCase("SORT({1;2},2)", "#VALUE!")]
    [TestCase("SORT({1;2},\"a\")", "#VALUE!")]
    [TestCase("SORT({1;2},1,2)", "#VALUE!")]
    [TestCase("SORT({1;2},1,\"a\")", "#VALUE!")]
    [TestCase("SORT({3,1,9;1,2,9;3,0,9},{1,1,2},{-1,1,1})", "3,0,9;3,1,9;1,2,9")] // The second key repeats the first one
    [TestCase("SORT({1,2;3,4},{1,2},{1,1,1})", "#VALUE!")]
    [TestCase("SORT({1,2;3,4},{1,2;1,2})", "#VALUE!")]
    [TestCase("SORT({1,2;3,4},{1,2},{1,1;1,1})", "#VALUE!")]
    [TestCase("SORT(NA())", "#N/A")]
    [TestCase("SORT({1;2},1,1,NA())", "#N/A")]
    [TestCase("SORT((B1,B2))", "#VALUE!")]
    // SORTBY
    [TestCase("SORTBY({\"a\";\"b\";\"c\"},{3;1;2})", "b;c;a")]
    [TestCase("SORTBY({\"a\";\"b\";\"c\"},{3;1;2},-1)", "a;c;b")]
    [TestCase("SORTBY({\"a\",\"b\",\"c\"},{3,1,2})", "b,c,a")]
    [TestCase("SORTBY({\"a\",1;\"b\",2;\"c\",3},{1;1;0},1,{1;2;3},-1)", "c,3;b,2;a,1")]
    [TestCase("SORTBY({\"a\";\"b\"},{1;1},,{2;1})", "b;a")]
    [TestCase("SORTBY(A1:A4,B1:B4)", "pear;apple;fig;kiwi")]
    [TestCase("SORTBY({1;2},{1;2;3})", "#VALUE!")]
    [TestCase("SORTBY({1;2},{1;2},0)", "#VALUE!")]
    [TestCase("SORTBY({1;2},{1;2},B1:B2)", "#VALUE!")]
    [TestCase("SORTBY({1;2},{1;2},{-1;1})", "#VALUE!")]
    [TestCase("SORTBY({1;2},{1;2},{-1})", "2;1")]
    [TestCase("SORTBY({1;2},{1;2},NA())", "#N/A")]
    [TestCase("SORTBY({\"b\";\"\u00e9\";\"z\"},{\"b\";\"\u00e9\";\"z\"},-1)", "z;\u00e9;b")]
    [TestCase("SORTBY({1,2;3,4},{1;2},1,{1,2})", "#VALUE!")] // The arrays have different directions
    [TestCase("SORTBY(NA(),{1;2})", "#N/A")]
    [TestCase("SORTBY({1;2},NA())", "#N/A")]
    // UNIQUE
    [TestCase("UNIQUE({1;2;1;3;2})", "1;2;3")]
    [TestCase("UNIQUE({\"a\";\"A\";\"b\"})", "a;b")]
    [TestCase("UNIQUE({\"1\";1;TRUE;1})", "1;1;TRUE")] // Values of different types are different
    [TestCase("UNIQUE({0;FALSE;#N/A;0})", "0;FALSE;#N/A")]
    [TestCase("UNIQUE({1,2;1,3;1,2})", "1,2;1,3")]
    [TestCase("UNIQUE({1,2,1})", "1,2,1")]
    [TestCase("UNIQUE({1,2,1},TRUE)", "1,2")]
    [TestCase("UNIQUE({1;2;1},FALSE,TRUE)", "2")]
    [TestCase("UNIQUE({1;1},,TRUE)", "#CALC!")]
    [TestCase("UNIQUE({#N/A;#REF!;#N/A})", "#N/A;#REF!")]
    [TestCase("UNIQUE({TRUE;FALSE;TRUE})", "TRUE;FALSE")]
    [TestCase("ROWS(UNIQUE(B4:B9))", "1")]
    [TestCase("UNIQUE(NA())", "#N/A")]
    [TestCase("UNIQUE({1},NA())", "#N/A")]
    [TestCase("UNIQUE({1},,\"a\")", "#VALUE!")]
    // FILTER
    [TestCase("FILTER({1;2;3},{1;0;1})", "1;3")]
    [TestCase("FILTER({1,2,3},{TRUE,FALSE,TRUE})", "1,3")]
    [TestCase("FILTER({1,2;3,4},{0;1})", "3,4")]
    [TestCase("FILTER({1,2;3,4},{0,1})", "2;4")]
    [TestCase("FILTER(A1:B4,B1:B4>4)", "apple,5;fig,7")]
    [TestCase("FILTER(A1:B4,(B1:B4>4)*(A1:A4=\"fig\"))", "fig,7")]
    [TestCase("FILTER(A1:A4,B1:B4>9)", "#CALC!")]
    [TestCase("FILTER(A1:A4,B1:B4>9,)", "#CALC!")]
    [TestCase("FILTER(A1:A4,B1:B4>9,\"none\")", "none")]
    [TestCase("FILTER(A1:A4,B1:B4>9,{1,2})", "1,2")]
    [TestCase("FILTER(A1:A4,B1:B4>9,B2:B3)", "5;7")]
    [TestCase("FILTER(A1:A4,B1:B4>9,Z1)", "0")] // A blank cell is not an omitted argument
    [TestCase("FILTER(A1:A4,B1:B4>9,NA())", "#N/A")]
    [TestCase("ROW(FILTER(A1:A4,B1:B4>9,B2))", "#VALUE!")] // The result is not a reference
    [TestCase("FILTER({1;2},{1;2;3})", "#VALUE!")]
    [TestCase("FILTER({1;2},{1;\"a\"})", "#VALUE!")]
    [TestCase("FILTER({1;2},{1;#N/A})", "#N/A")]
    [TestCase("FILTER(NA(),1)", "#N/A")]
    [TestCase("FILTER(1,NA())", "#N/A")]
    [TestCase("SORT(FILTER(A1:B4,B1:B4>1),2,-1)", "fig,7;apple,5;pear,2")]
    // XMATCH
    [TestCase("XMATCH(4,{5,4,3,2,1})", "2")]
    [TestCase("XMATCH(4.5,{5,4,3,2,1},1)", "1")]
    [TestCase("XMATCH(4.5,{5,4,3,2,1},-1)", "2")]
    [TestCase("XMATCH(9,{5,4,3},1)", "#N/A")]
    [TestCase("XMATCH(1,{5,4,3},-1)", "#N/A")]
    [TestCase("XMATCH(2.5,{1;4;2;3;2;3},-1)", "3")]
    [TestCase("XMATCH(2.5,{1;4;2;3;2;3},1)", "4")]
    [TestCase("XMATCH(2.5,{1;4;2;3;2;3},-1,-1)", "5")]
    [TestCase("XMATCH(\"FIG\",A1:A4)", "3")]
    [TestCase("XMATCH(\"f*\",A1:A4)", "#N/A")] // The mode 0 has no wildcards
    [TestCase("XMATCH(\"f*\",A1:A4,2)", "3")]
    [TestCase("XMATCH(\"*\",A1:A4,2,-1)", "4")]
    [TestCase("XMATCH(5,B1:B4,2)", "2")]
    [TestCase("XMATCH(\"z*\",A1:A4,2)", "#N/A")]
    [TestCase("XMATCH(\"b\",{\"a\",\"c\",1},1)", "2")]
    [TestCase("XMATCH(\"f\",{\"\u00e9clair\";\"zebra\"},-1)", "1")]
    [TestCase("XMATCH(\"zebra\",{\"apple\";\"\u00e9clair\";\"zebra\"},0,2)", "3")]
    [TestCase("XMATCH(\"\u00e9clair\",{\"zebra\";\"\u00e9clair\";\"apple\"},0,-2)", "2")]
    [TestCase("XMATCH(1,{\"1\";TRUE;1})", "3")]
    [TestCase("XMATCH(1,{1;2;1},0,-1)", "3")]
    [TestCase("XMATCH(Z1,B1:B4)", "4")] // A blank value finds a blank cell
    [TestCase("XMATCH(Z1:Z2,B1:B4)", "4;4")]
    [TestCase("XMATCH(1,{1,2},0,Z1)", "#VALUE!")] // The search mode is 0
    [TestCase("XMATCH({1;2},{1,2},0,Z1)", "#VALUE!;#VALUE!")]
    [TestCase("XMATCH({1;2},{1,2},,-1)", "1;2")]
    [TestCase("XMATCH(3,{1;2;3;4},0,2)", "3")]
    [TestCase("XMATCH(3,{4;3;2;1},0,-2)", "2")]
    [TestCase("XMATCH(2.5,{1;2;3;4},0,2)", "#N/A")]
    [TestCase("XMATCH(2.5,{1;2;3;4},-1,2)", "2")]
    [TestCase("XMATCH(2.5,{1;2;3;4},1,2)", "3")]
    [TestCase("XMATCH(2.5,{4;3;2;1},-1,-2)", "3")]
    [TestCase("XMATCH(2.5,{4;3;2;1},1,-2)", "2")]
    [TestCase("XMATCH(9,{1;2},1,2)", "#N/A")]
    [TestCase("XMATCH(0,{1;2},-1,2)", "#N/A")]
    [TestCase("XMATCH(9,{1;2;\"a\"},1,2)", "3")] // A text is larger than a number
    [TestCase("XMATCH(1,{1,2;3,4})", "#VALUE!")]
    [TestCase("XMATCH(1,{1,2},4)", "#VALUE!")]
    [TestCase("XMATCH(1,{1,2},0,0)", "#VALUE!")]
    [TestCase("XMATCH(\"a\",{\"a\"},2,2)", "#VALUE!")]
    [TestCase("XMATCH(NA(),{1,2})", "#N/A")]
    [TestCase("XMATCH(#REF!,{1,2})", "#REF!")]
    [TestCase("XMATCH(1,#REF!)", "#REF!")]
    [TestCase("XMATCH(1,{1,2},#REF!)", "#REF!")]
    [TestCase("XMATCH({2;1;9},{1,2})", "2;1;#N/A")]
    [TestCase("XMATCH({2;1},#REF!)", "#REF!;#REF!")]
    [TestCase("XMATCH({2;1},2)", "1;#N/A")]
    // XLOOKUP
    [TestCase("XLOOKUP(\"fig\",A1:A4,B1:B4)", "7")]
    [TestCase("XLOOKUP(7,B1:B4,A1:A4)", "fig")]
    [TestCase("XLOOKUP(\"fig\",A1:A4,A1:B4)", "fig,7")]
    [TestCase("XLOOKUP(2,{1,2,3},{1,2,3;4,5,6})", "2;5")]
    [TestCase("XLOOKUP(2,{1;2;3},{1,2;3,4;5,6})", "3,4")]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4)", "#N/A")]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,)", "#N/A")]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,\"none\")", "none")]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,,2)", "#N/A")]
    [TestCase("XLOOKUP(6,B1:B4,A1:A4,,1)", "fig")]
    [TestCase("XLOOKUP(6,B1:B4,A1:A4,,-1)", "apple")]
    [TestCase("XLOOKUP(\"*p*\",A1:A4,B1:B4,,2,-1)", "5")]
    [TestCase("XLOOKUP({\"fig\";\"x\"},A1:A4,B1:B4)", "7;#N/A")]
    [TestCase("XLOOKUP({\"fig\";\"x\"},A1:A4,B1:B4,)", "7;#N/A")]
    [TestCase("XLOOKUP({\"fig\";\"x\"},A1:A4,B1:B4,0)", "7;0")]
    [TestCase("XLOOKUP({\"fig\";\"pear\"},A1:A4,A1:B4)", "fig;pear")] // One value for each lookup value
    [TestCase("XLOOKUP({1;2},#REF!,{1;2},\"none\")", "#REF!;#REF!")]
    [TestCase("XLOOKUP({1;2},{1;2},#REF!)", "#REF!;#REF!")]
    [TestCase("XLOOKUP({1;2},FILTER(A1:A4,B1:B4>9),B1:B3,\"none\")", "#CALC!;#CALC!")]
    [TestCase("XLOOKUP({\"x\";\"fig\";\"y\"},A1:A4,B1:B4,{10;20;30})", "#VALUE!;7;#VALUE!")] // Only one value for the missing items
    [TestCase("XLOOKUP({\"x\";\"fig\"},A1:A4,B1:B4,{10,20})", "#VALUE!;7")]
    [TestCase("XLOOKUP({\"x\";\"fig\";\"y\"},A1:A4,B1:B4,A1:A3)", "#VALUE!;7;#VALUE!")]
    [TestCase("XLOOKUP({\"x\";\"y\"},A1:A4,B1:B4,XLOOKUP({\"x\";\"y\"},{\"x\";\"y\"},{8;9}))", "#VALUE!;#VALUE!")]
    [TestCase("XLOOKUP({\"x\";\"y\"},A1:A4,B1:B4,Z1:Z2)", "#VALUE!;#VALUE!")]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,{10,20})", "10,20")]
    [TestCase("XLOOKUP(\"fig\",A1:A4,A1:B4,{10,20})", "fig,7")]
    [TestCase("ROW(XLOOKUP(\"fig\",A1:A4,B1:B4))", "3")]
    [TestCase("XLOOKUP(5,B2:C2,A3:B4)", "fig;kiwi")]
    [TestCase("XLOOKUP(\"fig\",A1:A4,B1:B3)", "#VALUE!")]
    [TestCase("XLOOKUP(1,{1,2},#REF!)", "#REF!")]
    [TestCase("XLOOKUP(#NUM!,{1,2},{1,2})", "#NUM!")]
    [TestCase("XLOOKUP(\"Q2\",{\"Q1\",\"Q2\"},XLOOKUP(\"b\",{\"a\";\"b\"},{1,2;3,4}))", "4")]
    public void Function_gives_array(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").SetDynamicFormulaA1(formula);

        Assert.AreEqual(expected, GetSpill(ws.Cell("E1")));
        Assert.IsFalse(ws.Cell("E1").FormulaA1.Contains("_xlfn._xlfn"));
    }

    [Test]
    public void Unique_finds_each_value_of_long_list()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(0, 5000).Select(x => x * 7 % 1000));
        Assert.AreEqual(1000, ws.Evaluate("ROWS(UNIQUE(A1:A5000))"));
        Assert.AreEqual(499500, ws.Evaluate("SUM(UNIQUE(A1:A5000))"));
        Assert.AreEqual(XLError.Calculation, ws.Evaluate("UNIQUE(A1:A5000,,TRUE)"));
    }

    [Test]
    public void Legacy_formula_uses_first_value_of_result()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").FormulaA1 = "SEQUENCE(3,1,5)";
        ws.Cell("F1").FormulaA1 = "SUM(FILTER(B1:B4,B1:B4>4))";
        Assert.AreEqual(5, ws.Cell("E1").Value);
        ws.Cell("G5").FormulaA1 = "FILTER(A1:A4,B1:B4>9,B2:B3)";
        Assert.AreEqual(12, ws.Cell("F1").Value);
        Assert.AreEqual(5, ws.Cell("G5").Value);
        Assert.IsTrue(ws.Cell("E2").IsEmpty());

        // The result is a reference, so the formula uses the implicit intersection.
        ws.Cell("E4").FormulaA1 = "XLOOKUP(\"fig\",A1:A4,A1:B4)";
        ws.Cell("B12").FormulaA1 = "XLOOKUP(\"fig\",A1:A4,A1:B4)";
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("E4").Value);
        Assert.AreEqual(7, ws.Cell("B12").Value);
    }

    [Test]
    public void Spill_changes_with_source_of_functions()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("E1").SetDynamicFormulaA1("SORT(UNIQUE(FILTER(A1:A4,B1:B4>1)))");
        ws.Cell("F1").FormulaA1 = "ROWS(E1#)";
        ws.Cell("G1").FormulaA1 = "XLOOKUP(\"fig\",A1:A4,B1:B4)";
        Assert.AreEqual("apple;fig;pear", GetSpill(ws.Cell("E1")));
        Assert.AreEqual(3, ws.Cell("F1").Value);
        Assert.AreEqual(7, ws.Cell("G1").Value);

        ws.Cell("A1").Value = "fig";
        ws.Cell("B1").Value = 20;
        Assert.AreEqual("apple;fig", GetSpill(ws.Cell("E1")));
        Assert.AreEqual(2, ws.Cell("F1").Value);
        Assert.AreEqual(20, ws.Cell("G1").Value);
    }

    [Test]
    public void Saved_formula_has_prefixes_and_loads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("E1").SetDynamicFormulaA1("SORT(FILTER(B1:B4,B1:B4>2))");
            ws.Cell("F1").SetDynamicFormulaA1("XMATCH(7,SEQUENCE(9))");
            Assert.AreEqual("_xlfn._xlws.SORT(_xlfn._xlws.FILTER(B1:B4,B1:B4>2))", ws.Cell("E1").FormulaA1);
            Assert.AreEqual("_xlfn.XMATCH(7,_xlfn.SEQUENCE(9))", ws.Cell("F1").FormulaA1);
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("5;7", GetSpill(loaded.Worksheet(1).Cell("E1")));
        Assert.AreEqual(7, loaded.Worksheet(1).Cell("F1").Value);
    }

    [Test]
    public void Binary_search_and_linear_search_find_same_item()
    {
        var random = new Random(158);
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 0; i < 100; ++i)
        {
            var descending = i % 2 == 0;
            var numbers = Enumerable.Range(0, random.Next(1, 12)).Select(_ => random.Next(0, 40)).Distinct().Order().ToList();
            if (descending)
                numbers.Reverse();

            var array = "{" + string.Join(";", numbers) + "}";
            var target = random.Next(-1, 41);
            foreach (var mode in new[] { -1, 0, 1 })
            {
                var linear = ws.Evaluate($"XMATCH({target},{array},{mode})");
                var binary = ws.Evaluate($"XMATCH({target},{array},{mode},{(descending ? -2 : 2)})");
                Assert.AreEqual(linear, binary, $"{target} in {array}, mode {mode}");
            }
        }
    }

    [TestCase("XMATCH(REPT(\"a\",256),{\"a\"},2)", true)]
    [TestCase("XMATCH(REPT(\"a\",255),{\"a\"},2)", false)]
    [TestCase("XLOOKUP(\"a~b\",{\"a\"},{\"a\"},,2)", false)]
    public void Wildcard_that_is_different_in_excel_is_recorded(string formula, bool isRecorded)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").SetDynamicFormulaA1(formula);
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);
        Assert.AreEqual(isRecorded, records.Any(x => x.Kind == XLCalculationRecordKind.EngineDifference));
    }

    // The blank result of a nested function is a value, not an omitted argument.
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,VLOOKUP(\"kiwi\",A1:B4,2,FALSE))", 0)]
    [TestCase("XLOOKUP(\"x\",A1:A4,B1:B4,INDEX({1,2},1,Z1))", 1)]
    [TestCase("FILTER(A1:A4,B1:B4>9,IFERROR(Z1,\"none\"))", 0)]
    [TestCase("XMATCH(1,{1,2},0,VLOOKUP(\"kiwi\",A1:B4,2,FALSE))", XLError.IncompatibleValue)]
    [TestCase("SEQUENCE(IFERROR(Z1,1))", XLError.Calculation)]
    [TestCase("SORT({1;2},IFERROR(Z1,1))", XLError.IncompatibleValue)]
    [TestCase("SORTBY({1;2},{1;2},IFERROR(Z1,1))", XLError.IncompatibleValue)]
    [TestCase("SUM(UNIQUE({1;1;2},IFERROR(Z1,1),IFERROR(Z1,1)))", 3)]
    [TestCase("SUM(XLOOKUP(\"fig\",A1:A4,A1:B4,IFERROR(Z1,1),IFERROR(Z1,1)))", 7)]
    [TestCase("XMATCH(IFERROR(Z1,1),B1:B4)", 4)]
    [TestCase("SEQUENCE(1,,5)", 5)]
    [TestCase("LEN(XLOOKUP(\"x\",A1:A4,B1:B4,VLOOKUP(\"kiwi\",A1:B4,2,FALSE)))", 0)]
    [TestCase("LEN(XLOOKUP(\"x\",A1:A4,B1:B4,IFERROR(Z1,1)))", 0)]
    public void Blank_result_is_not_an_omitted_argument(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("F1").FormulaA1 = formula;
        ws.Cell("G1").SetDynamicFormulaA1(formula);
        var expectedValue = expected is XLError error ? error : (XLCellValue)(int)expected;
        Assert.AreEqual(expectedValue, ws.Cell("F1").Value);
        Assert.AreEqual(expectedValue, ws.Cell("G1").Value);
    }

    [TestCase("LEN(SORT(A1:A4))", "5")]
    [TestCase("UPPER(UNIQUE(A1:A4))", "PEAR")]
    [TestCase("LEFT(FILTER(A1:A4,B1:B4>4),2)", "ap")]
    [TestCase("UPPER(XLOOKUP(\"fig\",A1:A4,A1:A4&\"x\"))", "FIGX")]
    [TestCase("UPPER(SORTBY(A1:A4,B1:B4,-1))", "FIG")]
    [TestCase("LEN(SEQUENCE(2,1,100))", "3")]
    [TestCase("ROUND(SEQUENCE(2,1,1.26),1)", "1.3")]
    [TestCase("IF(SEQUENCE(2)=1,\"a\",\"b\")", "a")]
    [TestCase("TEXT(SEQUENCE(2),\"0.0\")", "1.0")]
    [TestCase("SUBSTITUTE(SORT(A1:A4),\"a\",UNIQUE(A1:A4))", "pearpple")]
    [TestCase("REPT(SORT(A1:A4),SEQUENCE(2,1,2))", "appleapple")]
    [TestCase("NOT(SEQUENCE(2))", "FALSE")]
    [TestCase("CHOOSE(SEQUENCE(2),\"a\",\"b\")", "a")]
    [TestCase("IFERROR(SORT(A1:A4),1)", "apple")]
    [TestCase("VLOOKUP(UNIQUE(A1:A4),A1:B4,2,FALSE)", "2")]
    [TestCase("MATCH(SORT(A1:A4),A1:A4,0)", "2")]
    [TestCase("COUNTIF(A1:A4,SORT(A1:A4))", "1")]
    [TestCase("INDEX(A1:A4,SEQUENCE(2,1,3))", "fig")]
    [TestCase("DATE(SEQUENCE(1,1,2020),1,1)", "43831")]
    public void Function_in_legacy_formula_uses_first_value_of_array(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("F1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F1").GetString());
    }

    [Test]
    public void Cancellation_stops_sort()
    {
        using var cts = new CancellationTokenSource();

        // The function gets the comparer of the culture after it reads the values, just before the sort.
        var culture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CancelCulture(cts);
        try
        {
            using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
            var ws = CreateSheet(wb);
            ws.Cell("C1").SetDynamicFormulaA1("SORT(A1:A4)");
            var ex = Assert.Throws<OperationCanceledException>(() => _ = ws.Cell("C1").Value);
            StringAssert.Contains("CompareLines", ex?.StackTrace);
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }
    }

    [TestCase("UNIQUE({\"i\";\"a\"})", true)]
    [TestCase("UNIQUE({\"b\";\"a\"})", false)]
    [TestCase("XMATCH(\"i\",{\"a\",\"I\"})", true)]
    [TestCase("XMATCH(\"b\",{\"a\",\"b\"})", false)]
    [TestCase("UNIQUE({\"\u00E6\";\"ae\"})", true)]
    [TestCase("UNIQUE({\"\uFB01\";\"FI\"})", true)]
    [TestCase("UNIQUE({\"\u00F6\";\"oe\"})", false)]
    [TestCase("XMATCH(\"\u00E6\",{\"b\",\"ae\"})", true)]
    [TestCase("XMATCH(\"\u00E6\",{\"b\",\"\u00C6\"})", false)]
    [TestCase("SORT({\"b\";\"a\"})", true)]
    public void Operation_that_depends_on_language_is_recorded(string formula, bool isRecorded)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").SetDynamicFormulaA1(formula);
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);
        Assert.AreEqual(isRecorded, records.Any(x => x.Kind == XLCalculationRecordKind.LocaleOperation));
    }

    private sealed class CancelCulture(CancellationTokenSource cts) : CultureInfo("en-US")
    {
        public override CompareInfo CompareInfo
        {
            get
            {
                // Other steps of the calculation also use the culture.
                if (Environment.StackTrace.Contains("GetSortedLines", StringComparison.Ordinal))
                    cts.Cancel();

                return base.CompareInfo;
            }
        }
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { "pear", "apple", "fig", "kiwi" });
        ws.Cell("B1").InsertData(new[] { 2, 5, 7 });
        return ws;
    }

    private static string GetSpill(IXLCell cell)
    {
        _ = cell.Value;
        var range = cell.Worksheet.Range(cell.FormulaReference!);
        return string.Join(";", range.Rows().Select(row => string.Join(",", row.Cells().Select(x => x.GetString()))));
    }
}
