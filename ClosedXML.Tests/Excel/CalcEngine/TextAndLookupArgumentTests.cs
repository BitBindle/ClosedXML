using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc. They are for unusual arguments of text, lookup and
/// statistical functions.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("446")]
public class TextAndLookupArgumentTests
{
    // An instance is a whole number, also if it is negative.
    [TestCase("TEXTBEFORE(\"a-b-c\",\"-\",-0.5)", "a-b")]
    [TestCase("TEXTAFTER(\"a-b-c\",\"-\",1.9999999)", "c")]
    // From the end of the text, the shortest delimiter comes first.
    [TestCase("TEXTAFTER(\"xabab\",{\"b\",\"ab\"},-2)", "")]
    [TestCase("TEXTBEFORE(\"aaa\",\"aa\",-1)", "a")]
    // An empty delimiter in a text of one character has no limit for the instance.
    [TestCase("TEXTBEFORE(\"a\",\"\",100)", "a")]
    [TestCase("TEXTAFTER(\"a\",\"\",100)", "")]
    // The text must have room for the instance and the shortest delimiter.
    [TestCase("TEXTBEFORE(\"abc\",\"zz\",3)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"abc\",\"zz\",2)", "#N/A")]
    [TestCase("TEXTBEFORE(\"a\",\"zz\",1)", "#VALUE!")]
    [TestCase("TEXTBEFORE(\"a\",\"zz\")", "#N/A")]
    [TestCase("TEXTBEFORE(\"abcdefghij\",{\"zzz\",\"yyyyy\"},8,0,0,\"NF\")", "NF")]
    [TestCase("TEXTBEFORE(\"abcdefghij\",{\"zzz\",\"yyyyy\"},9,0,0,\"NF\")", "#VALUE!")]
    [TestCase("LEFT(\"abcdef\",2.9999999)", "abc")]
    [TestCase("RIGHT(\"abcdef\",2.9999999)", "def")]
    [TestCase("MID(\"abcdef\",2.9999999,1)", "b")]
    [TestCase("MID(\"abcdef\",2147483648.5,3)", "")]
    [TestCase("MID(\"abcdef\",2147483649,3)", "#VALUE!")]
    [TestCase("TEXT(-0.005,\"0\")", "0")]
    [TestCase("TEXT(-0.005,\"0.00\")", "-0.01")]
    [TestCase("TEXT(-0.005,\"0;-0\")", "-0")]
    [TestCase("REGEXEXTRACT(\"abc\",\"[0-9]+\",2)", "#VALUE!")]
    public void Text_function_has_the_result_of_Excel(string formula, string expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula).ToString());
    }

    // Excel accepts only spaces around a number.
    [TestCase("ATAN(CHAR(9)&\"1\")", "#VALUE!")]
    [TestCase("ADDRESS(1,1,CHAR(13)&\"1\"&CHAR(13))", "#VALUE!")]
    [TestCase("NORM.DIST(CHAR(9)&\"1\",0,1,FALSE)", "#VALUE!")]
    // An empty argument is not a blank cell.
    [TestCase("XMATCH(1,)", "#VALUE!")]
    [TestCase("XMATCH(#N/A,)", "#N/A")]
    [TestCase("XMATCH(1,,#DIV/0!)", "#VALUE!")]
    [TestCase("XLOOKUP(1,,A1:A3)", "#VALUE!")]
    [TestCase("XLOOKUP(1,A1:A3,,,#DIV/0!)", "#VALUE!")]
    [TestCase("LOOKUP(1,)", "#VALUE!")]
    [TestCase("LOOKUP(1,A1:A3,)", "#VALUE!")]
    [TestCase("LOOKUP(1,#DIV/0!,)", "#DIV/0!")]
    [TestCase("XMATCH(2,(A1:A2,A3))", "#N/A")]
    [TestCase("XLOOKUP(2,A1:A3,(B1:B2,B3))", "#N/A")]
    [TestCase("XLOOKUP(2,A1:B2,(C1:C2,D1:D2),,-1)", "#VALUE!")]
    [TestCase("XLOOKUP(2,A1:B2,(C1:C2,D1:D2),,0)", "#VALUE!")]
    [TestCase("XLOOKUP(2,A1:B2,(C1:C2,D1:D2),,1)", "#VALUE!")]
    [TestCase("XLOOKUP(2,A1:B2,(C1:C2,D1:D2),,2)", "#VALUE!")]
    [TestCase("XLOOKUP(2,A1:B2,(C1:C2,D1:D2),,3)", "#VALUE!")]
    [TestCase("XLOOKUP(2,A1:A2,(C1:C2,D1:D2),,3)", "#N/A")]
    [TestCase("XMATCH(2,(A1:A2,C1:C2),3)", "#N/A")]
    // The arguments are arrays, so the function does not read one cell of a range in them.
    [TestCase("LOOKUP(1,A1:A3*1)", "1")]
    [TestCase("LOOKUP(1,1,A1:A3*1)", "1")]
    [TestCase("MIRR(A1:A3*1,1,1)", "#DIV/0!")]
    [TestCase("SHEETS(A1:A3*1)", "#N/A")]
    // The index and the order are rounded down.
    [TestCase("SORT(A1:B3,1.9999999,-1)", "3")]
    [TestCase("SORT(A1:A3,1,-0.5)", "3")]
    // The search goes before the check of the column.
    [TestCase("VLOOKUP(99,A1:B3,0,FALSE)", "#N/A")]
    [TestCase("VLOOKUP(99,A1:B3,3,FALSE)", "#N/A")]
    [TestCase("VLOOKUP(3,A1:B3,0,FALSE)", "#VALUE!")]
    [TestCase("VLOOKUP(3,A1:B3,3,FALSE)", "#REF!")]
    [TestCase("VLOOKUP(3,A1:B3,-2147483647,FALSE)", "#VALUE!")]
    [TestCase("VLOOKUP(3,A1:B3,-2147483648,FALSE)", "#REF!")]
    // A function with a criterion has one area.
    [TestCase("COUNTBLANK((A5,A6))", "#VALUE!")]
    [TestCase("SUMIF((A1:A2,A3),1)", "#VALUE!")]
    [TestCase("COUNTIF((A1:A2,A3),1)", "#VALUE!")]
    // Without a pair of numbers, the result is a division by zero.
    [TestCase("PROB(2,TRUE,2)", "#DIV/0!")]
    [TestCase("FORECAST(2,FALSE,2)", "#DIV/0!")]
    [TestCase("FORECAST.LINEAR(2,\"x\",2)", "#DIV/0!")]
    // The function adds the probabilities and compares the sum with 1 at 15 digits.
    [TestCase("PROB({1,2,3},{0.1,0.2,0.7},2)", "0.2")]
    [TestCase("PROB({1,2},{0.5,0.4999999999},2)", "#NUM!")]
    // A probability can be negative or more than 1.
    [TestCase("PROB({0,1},{-0.25,1.25},0,0)", "-0.25")]
    [TestCase("PROB({0,1},{-0.25,1.25},1,1)", "1.25")]
    [TestCase("PROB({0,1},{-0.25,1.25},0,1)", "1")]
    [TestCase("PROB({0,1},{-0.25,1.25},1,0)", "0")]
    [TestCase("PROB({0,1,2},{1E16,-1E16,1},0,2)", "1")]
    [TestCase("PROB({0,1,2},{1E16,1,-1E16},0,2)", "#NUM!")]
    // WORKDAY.INTL reads a blank cell in the holidays as the first day of the calendar. The other functions ignore it.
    [TestCase("WORKDAY.INTL(1,-1,11,D1)", "#NUM!")]
    [TestCase("NETWORKDAYS.INTL(0,2,11,D1:D2)", "2")]
    // The results of the next formulas are not recorded. They follow the same rules.
    [TestCase("XMATCH(2,(A1:A2,A3),5)", "#VALUE!")]
    [TestCase("XMATCH(2,(A1:A2,A3),1/0)", "#DIV/0!")]
    [TestCase("XLOOKUP(1,#DIV/0!,)", "#DIV/0!")]
    [TestCase("XLOOKUP(1,,#DIV/0!)", "#VALUE!")]
    [TestCase("XLOOKUP(1,(A1:A2,A3),#DIV/0!)", "#DIV/0!")]
    [TestCase("XLOOKUP(1,#DIV/0!,(B1:B2,B3))", "#DIV/0!")]
    [TestCase("LOOKUP(1,,#DIV/0!)", "#VALUE!")]
    [TestCase("PROB({1,2},{0,1},1)", "0")]
    public void Function_has_the_result_of_Excel(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= 3; ++row)
        {
            ws.Cell(row, 1).Value = row;
            ws.Cell(row, 2).Value = 10 * row;
        }

        Assert.AreEqual(expected, ws.Evaluate(formula, "F9").ToString());
    }

    // The result of ROW is an array also for one row, so the operator needs the first item of it.
    [TestCase("SUM(@ROW(B3:B5))", 3)]
    [TestCase("SUM(@COLUMN(B3:D3))", 2)]
    public void Intersection_uses_the_first_item_of_an_array(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("F9");
        cell.FormulaA1 = formula;
        Assert.AreEqual(expected, (double)cell.Value);
    }
}
