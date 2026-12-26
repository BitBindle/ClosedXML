using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;
using NUnit.Framework.Legacy;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The search of XLOOKUP, XMATCH, LOOKUP and MATCH in arrays with values of different types, and with regular expressions.
/// </summary>
[TestFixture]
[Issue("337")]
internal class ArrayLookupTests
{
    // The nearest item is in the order numbers, texts, logical values, errors, blank values.
    [TestCase("XMATCH(35,{10;#VALUE!;30;#DIV/0!;50;#N/A;60;70},1)", 5)]
    [TestCase("XMATCH(80,{10;#VALUE!;30;#DIV/0!;50;#N/A;60;70},1)", 4)]
    [TestCase("XMATCH(80,{10;#VALUE!;30;#DIV/0!;50;#N/A;60;70},-1)", 8)]
    [TestCase("XMATCH(80,{#NUM!;10;#VALUE!;20;#N/A;30;#DIV/0!;40},1)", 7)]
    [TestCase("XMATCH(80,{#N/A;#NUM!;#NAME?;#REF!;#VALUE!;#DIV/0!;#NULL!;1},1)", 7)] // The order of ERROR.TYPE
    [TestCase("XMATCH(80,{#N/A;#NUM!;#N/A;#NUM!},1,-1)", 4)]
    [TestCase("XMATCH(9,{1;TRUE;\"a\"},1)", 3)]
    [TestCase("XMATCH(9,{1;TRUE;#N/A},1)", 2)]
    [TestCase("XMATCH(\"b\",{1;TRUE;3},-1)", 3)]
    [TestCase("XMATCH(TRUE,{1;\"a\";3},-1)", 2)]
    [TestCase("XMATCH(FALSE,{#N/A;TRUE},1)", 2)]
    [TestCase("XMATCH(1,{\"1\";TRUE;#N/A},-1)", XLError.NoValueAvailable)] // All items are larger
    [TestCase("XMATCH(1,{\"1\";TRUE;#N/A})", XLError.NoValueAvailable)] // An exact match has the type of the target
    [TestCase("XLOOKUP(80,{10;#VALUE!;30},{1;2;3},,1)", 2)]
    [TestCase("ERROR.TYPE(XLOOKUP(80,{10;#VALUE!;30},{10;#VALUE!;30},\"none\",1))", 3)]
    // A binary search compares also an error with the target.
    [TestCase("XMATCH(80,{10;#VALUE!;30;#DIV/0!;50;#N/A;60;70},1,2)", 2)]
    [TestCase("XMATCH(9,{1;2;\"a\"},1,2)", 3)]
    [TestCase("XMATCH(9,{1;2;\"a\"},-1,2)", 2)]
    [TestCase("XMATCH(9,{TRUE;\"a\";3},1,-2)", 2)]
    [TestCase("XMATCH(9,{TRUE;\"a\";3},-1,-2)", 3)]
    [TestCase("XMATCH(2,{1;2;2;2;3},0,2)", 2)]
    [TestCase("XMATCH(2,{3;2;2;2;1},0,-2)", 4)]
    [TestCase("XMATCH(Z1,{3;2;1},-1,-2)", 1)] // All values are smaller than a blank value
    [TestCase("XMATCH(Z1,{3;2;1},1,-2)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(Z1,{3;2;1},0,-2)", XLError.NoValueAvailable)]
    public void Nearest_item_can_have_different_type(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(XLCellValue.FromObject(expected), wb.AddWorksheet().Evaluate(formula));
    }

    // Only A1:A6 have values: 7, blank, "x", TRUE, blank, 3.
    [TestCase("XMATCH(Z1,A1:A9)", 2)]
    [TestCase("XMATCH(Z1,A1:A9,0,-1)", 9)]
    [TestCase("XMATCH(Z1,A1:A6,0,-1)", 5)]
    [TestCase("XMATCH(Z1,A3:A4,-1)", 2)] // All values are smaller than a blank value
    [TestCase("XMATCH(Z1,A3:A4,1)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(Z1,A3:A4)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(TRUE,Z1,1)", 1)]
    [TestCase("XMATCH(TRUE,A3:A4,1)", 2)]
    [TestCase("XMATCH(TRUE,A1:A1,1)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(TRUE,A6:A9,1)", 2)]
    [TestCase("XMATCH(TRUE,A6:A9,1,-1)", 4)]
    [TestCase("XMATCH(8,A1:A9,1)", 3)] // The text is nearer than the logical value and the blank value
    [TestCase("XMATCH(8,A6:A9,-1)", 1)]
    [TestCase("XMATCH(8,A5:A9,1)", 1)]
    [TestCase("XMATCH(8,A5:A9,1,-1)", 5)]
    [TestCase("XMATCH(8,A6:A9,1,2)", 2)]
    [TestCase("XMATCH(2,A6:A9,-1,-2)", XLError.NoValueAvailable)] // A blank value is not smaller
    [TestCase("XMATCH(8,A6:A9,1,-2)", 4)] // A blank value is larger also in the descending order
    [TestCase("XLOOKUP(Z1,A1:A4,B1:B4,,-1)", 2)]
    [TestCase("XLOOKUP(8,A1:C1,A1:C1,\"none\",1)", 0)] // The found cell is blank
    public void Blank_value_is_largest_value(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    [Test]
    public void Nearest_item_is_same_as_in_sorted_list()
    {
        var values = new XLCellValue[]
        {
            1, 2, 3, "a", "B", "c", false, true, XLError.NullValue, XLError.DivisionByZero, XLError.IncompatibleValue,
            XLError.CellReference, XLError.NameNotRecognized, XLError.NumberInvalid, XLError.NoValueAvailable, Blank.Value,
        };
        var random = new Random(337);
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var i = 0; i < 300; ++i)
        {
            var orders = Enumerable.Range(0, 8).Select(_ => random.Next(values.Length)).ToArray();
            for (var row = 0; row < orders.Length; ++row)
                ws.Cell(row + 1, 1).Value = values[orders[row]];

            // An error is not a target.
            var target = random.Next(9);
            target = target == 8 ? values.Length - 1 : target;
            ws.Cell("C1").Value = values[target];
            foreach (var mode in new[] { -1, 1 })
            {
                foreach (var direction in new[] { 1, -1 })
                {
                    var candidates = orders.Where(x => mode < 0 ? x <= target : x >= target).ToList();
                    var nearest = candidates.Count == 0 ? -1 : mode < 0 ? candidates.Max() : candidates.Min();
                    XLCellValue expected = nearest < 0
                        ? XLError.NoValueAvailable
                        : 1 + (direction > 0 ? System.Array.IndexOf(orders, nearest) : System.Array.LastIndexOf(orders, nearest));
                    var formula = $"XMATCH(C1,A1:A8,{mode},{direction})";
                    Assert.AreEqual(expected, ws.Evaluate(formula), $"{formula}, {string.Join(";", orders)}, {target}");
                }
            }
        }
    }

    [TestCase("XMATCH(\"a.c\",{\"xabcx\";\"abc\"},3)", 1)] // A part of the text is enough
    [TestCase("XMATCH(\"^a.c$\",{\"xabcx\";\"abc\"},3)", 2)]
    [TestCase("XMATCH(\"^a.c$\",{\"xabcx\",\"abc\"},3)", 2)]
    [TestCase("XMATCH(\"abc\",{\"ABC\";\"abc\"},3)", 2)]
    [TestCase("XMATCH(\"(?i)abc\",{\"ABC\";\"abc\"},3)", 1)]
    [TestCase("XMATCH(\"b\",{\"abc\";\"abc\";\"x\"},3,-1)", 2)]
    [TestCase("XMATCH(\"\",{\"a\";\"b\"},3)", 1)]
    [TestCase("XMATCH(\"12\",{123;\"x123\"},3)", 1)] // A number is a text for the search
    [TestCase("XMATCH(\"TRUE\",{TRUE;\"TRUE\"},3)", 1)]
    [TestCase("XMATCH(42,{\"x\";\"42\"},3)", 2)]
    [TestCase("XMATCH(\"N/A\",{#N/A;\"N/A\"},3)", 2)] // An error has no text
    [TestCase("XMATCH(\"z\",{\"a\";\"b\"},3)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(\"(\",{\"a\";\"b\"},3)", XLError.IncompatibleValue)]
    [TestCase("XMATCH(\"a\",{\"a\";\"b\"},3,2)", XLError.IncompatibleValue)] // A binary search has no patterns
    [TestCase("XMATCH(\"a\",{\"a\";\"b\"},3,-2)", XLError.IncompatibleValue)]
    [TestCase("XMATCH(\"a\",{\"a\";\"b\"},4)", XLError.IncompatibleValue)]
    [TestCase("XMATCH(#REF!,{\"a\";\"b\"},3)", XLError.CellReference)]
    [TestCase("XLOOKUP(\"a.c\",{\"xabcx\";\"abc\"},{1;2},\"none\",3)", 1)]
    [TestCase("XLOOKUP(\"z\",{\"x\";\"y\"},{1;2},,3)", XLError.NoValueAvailable)]
    [TestCase("XLOOKUP(\"z\",{\"x\";\"y\"},{1;2},\"none\",3)", "none")]
    [TestCase("XLOOKUP(\"(\",{\"x\";\"y\"},{1;2},\"none\",3)", XLError.IncompatibleValue)]
    [TestCase("SUMPRODUCT(XMATCH({\"b\";\"^c\"},{\"ab\";\"ac\";\"c\"},3))", 4)]
    // A blank cell is an empty text.
    [TestCase("XMATCH(\"^$\",A1:A9,3)", 2)]
    [TestCase("XMATCH(\"^$\",A1:A9,3,-1)", 9)]
    [TestCase("XMATCH(\"^$\",A3:A9,3)", 3)]
    [TestCase("XMATCH(\"^$\",A6:A9,3)", 2)]
    [TestCase("XMATCH(\"^$\",A3:A4,3)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(\"x\",A1:A9,3,-1)", 3)]
    public void Regular_expression_finds_part_of_text(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    [TestCase("XMATCH(\"(\",{\"a\"},3)")] // The pattern is not correct
    [TestCase("XMATCH(\"^(a+)+$\",REPT(\"a\",100)&{\"b\";\"c\"},3)")] // The time limit
    public void Regular_expression_without_result_is_recorded(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);

        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);

        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("A1").Value);
        Assert.AreEqual(1, records.Count(x => x.Kind == XLCalculationRecordKind.EngineDifference));
    }

    [TestCase("XMATCH(\"value 9\",A:A,3)", 10)]
    [TestCase("XMATCH(\"value 9\",A:A,3,-1)", 10000)]
    [TestCase("XMATCH(\"^$\",A:A,3)", 10001)]
    [TestCase("XMATCH(\"^$\",A:A,3,-1)", XLHelper.MaxRowNumber)]
    [TestCase("XMATCH(\"none\",A:A,3)", XLError.NoValueAvailable)]
    [TestCase("XMATCH(\"value 0 \",A:A,1)", 2)]
    [TestCase("XMATCH(TRUE,A:A,1)", 10001)]
    [TestCase("XMATCH(TRUE,A:A,1,-1)", XLHelper.MaxRowNumber)]
    [TestCase("XMATCH(TRUE,A:A,-1)", 10000)]
    [TestCase("XMATCH(Z1,A:A)", 10001)]
    [TestCase("XMATCH(Z1,A:A,,-1)", XLHelper.MaxRowNumber)]
    [CancelAfter(60000)]
    public void Whole_column_does_not_read_each_blank_cell(string formula, object expected, CancellationToken testTimeout)
    {
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = testTimeout });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(0, 10000).Select(x => $"value {x}"));

        // Each formula of the column needs a search, so a search of all rows of the sheet needs too much time.
        ws.Range("C1:C100").FormulaA1 = formula;
        ws.RecalculateAllFormulas();
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("C100").Value);
    }

    [TestCase("XMATCH(\"(a|b|ab)*c$\",A:A,3)")]
    [TestCase("XMATCH(9,A:A,1)")]
    [TestCase("XMATCH(\"z\",A:A,-1)")]
    [TestCase("XMATCH(9,A:A,1,2)")]
    public void Cancellation_stops_search(string formula)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Repeat("abababab", 10));
        ws.Cell("C1").FormulaA1 = formula;
        cts.Cancel();

        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
    }

    [Test]
    public void Changed_cell_changes_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "a1", "b2", "c3" });
        ws.Cell("B1").InsertData(new[] { 10, 20, 30 });
        ws.Cell("C1").Value = "^b";
        ws.Cell("D1").FormulaA1 = "XLOOKUP(C1,A1:A5,B1:B5,\"none\",3)";
        ws.Cell("D2").FormulaA1 = "XMATCH(\"z\",A1:A5,1)";
        ws.Cell("D3").FormulaA1 = "LOOKUP(Z1,B1:B3)";
        Assert.AreEqual(20, ws.Cell("D1").Value);
        Assert.AreEqual(4, ws.Cell("D2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("D3").Value);

        ws.Cell("C1").Value = "3$";
        Assert.AreEqual(30, ws.Cell("D1").Value);

        ws.Cell("A1").Value = 13;
        ws.Cell("A4").Value = "zz";
        ws.Cell("B1").Value = 0;
        Assert.AreEqual(0, ws.Cell("D1").Value);
        Assert.AreEqual(4, ws.Cell("D2").Value);
        Assert.AreEqual(0, ws.Cell("D3").Value);

        ws.Cell("A4").Value = "y";
        Assert.AreEqual(5, ws.Cell("D2").Value);
    }

    // The argument if_not_found has one value for all lookup values.
    [TestCase("XLOOKUP({1;9;3},{1;2;3},{10;20;30},{7;8;9})", "10;#VALUE!;30")]
    [TestCase("XLOOKUP({1,9,3},{1;2;3},{10;20;30},E1:E3)", "10|#VALUE!|30")]
    [TestCase("XLOOKUP({1;9},{1;2;3},{10;20;30},{7})", "10;7")]
    [TestCase("XLOOKUP({1;9},{1;2;3},{10;20;30},E1)", "10;5")]
    [TestCase("XLOOKUP({1;9},{1;2;3},{10;20;30},1/0)", "10;#DIV/0!")]
    [TestCase("XLOOKUP({1;9},{1;2;3},{10;20;30},)", "10;#N/A")]
    [TestCase("XLOOKUP({1;9},{1;2;3},{10;20;30},Z1)", "10;0")]
    [TestCase("XLOOKUP(9,{1;2;3},{10;20;30},{7;8;9})", "7;8;9")]
    [TestCase("XLOOKUP({9},{1;2;3},{10;20;30},{7;8;9})", "7;8;9")]
    [TestCase("XLOOKUP(1,{1;2;3},{10;20;30},{7;8;9})", "10")]
    // A single value is not an array.
    [TestCase("MATCH({\"a\";\"b\"},\"a\",0)", "#VALUE!;#VALUE!")]
    [TestCase("MATCH({1;2},1,0)", "#N/A;#N/A")]
    [TestCase("MATCH({1;2},{1},0)", "1;#N/A")]
    [TestCase("MATCH({1;2},{2;1},Z1)", "2;1")]
    // An error value as the result vector is the result.
    [TestCase("LOOKUP({100;-1},{0;90},1/0)", "#DIV/0!;#DIV/0!")]
    [TestCase("LOOKUP({100;-1},{0;90},{1;#DIV/0!})", "#DIV/0!;#N/A")]
    [TestCase("LOOKUP({#N/A;-1},{0;90},1/0)", "#N/A;#DIV/0!")]
    [TestCase("LOOKUP(Y1:Y2,{0;90},{1;2})", "1;1")]
    public void Array_of_lookup_values_gives_array(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E1").InsertData(new[] { 5, 6, 7 });
        ws.Cell("G9").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, SpilledText.Get(ws, "G9"));
    }

    // An error value has no position, also with an array of positions.
    [TestCase("INDEX(1/0,{1;2})", "#DIV/0!;#DIV/0!")]
    [TestCase("INDEX(1/0,{1,2},1)", "#DIV/0!|#DIV/0!")]
    [TestCase("INDEX({#DIV/0!},{1;2})", "#DIV/0!;#REF!")]
    [TestCase("INDEX(5,{1;2})", "5;#REF!")]
    [TestCase("INDEX({5;6;7},Y1:Y2)", "5;5")] // A blank cell is the position 0
    [TestCase("INDEX({5;6;7},{3;1},)", "7;5")]
    [TestCase("INDEX(,{1;2})", "#VALUE!;#VALUE!")]
    [TestCase("INDEX(Z1,{1;1})", "0;0")]
    [TestCase("INDEX(IF(TRUE,),{1;1})", "#VALUE!;#VALUE!")]
    [TestCase("OFFSET(1/0,{0;1},0)", "#DIV/0!;#DIV/0!")]
    [TestCase("CHOOSECOLS(1/0,{1;2})", "#DIV/0!")]
    [TestCase("DSUM(1/0,{1;2},E1:E2)", "#DIV/0!;#DIV/0!")]
    [TestCase("DSUM(E1:E3,{1;2},1/0)", "#DIV/0!;#DIV/0!")]
    public void Array_of_positions_keeps_error_value(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E1").InsertData(new[] { 5, 6, 7 });
        ws.Cell("G9").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, SpilledText.Get(ws, "G9"));
    }

    [TestCase("MATCH(\"c3\",\"c3\",0)", XLError.IncompatibleValue)] // A text is not an array
    [TestCase("MATCH(\"c3\",\"c\"&\"3\",0)", XLError.IncompatibleValue)]
    [TestCase("MATCH(\"x\",A3&\"\",1)", XLError.IncompatibleValue)]
    [TestCase("MATCH(1,\"1\",0)", XLError.IncompatibleValue)]
    [TestCase("MATCH(#REF!,\"c3\",0)", XLError.CellReference)]
    [TestCase("MATCH(\"c3\",{\"c3\"},0)", 1)]
    [TestCase("MATCH(\"x\",A3,0)", 1)]
    [TestCase("MATCH(1,1,0)", XLError.NoValueAvailable)]
    [TestCase("MATCH(1,1+0,1)", XLError.NoValueAvailable)]
    [TestCase("MATCH(TRUE,1=1,0)", XLError.NoValueAvailable)]
    [TestCase("LOOKUP(Z1,{0;7;\"x\"},{20;10;30})", 20)] // The lookup value of a blank cell is zero
    [TestCase("LOOKUP(Z1,{0;7;\"x\"})", 0)]
    [TestCase("LOOKUP(Z1,{1;7;\"x\"},{20;10;30})", XLError.NoValueAvailable)]
    [TestCase("LOOKUP(9,A1:A1,Z1)", 0)]
    public void Single_value_in_lookup_function(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 7;
        ws.Cell("A3").Value = "x";
        ws.Cell("A4").Value = true;
        ws.Cell("A6").Value = 3;
        ws.Cell("B1").InsertData(new[] { 1, 2, 3, 4, 5, 6 });
        return ws;
    }
}
