using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the rules that Excel uses for the arguments of many functions: whole numbers, omitted arguments, logical values
/// and texts. The results of Excel 365 are the source of the rules.
/// </summary>
[TestFixture]
[Issue("20")]
[SetCulture("en-US")]
public class ArgumentRuleTests
{
    // The difference to the next whole number is 2^-22 or less.
    [TestCase("DATE(2024,2,9.9999999)-DATE(2024,2,10)", 0)]
    [TestCase("DATE(2024,2.9999999,1)-DATE(2024,3,1)", 0)]
    [TestCase("DATE(2023.9999999,1,1)-DATE(2024,1,1)", 0)]
    [TestCase("DATE(2024,3,-2.0000001)-DATE(2024,3,-2)", 0)]
    [TestCase("TIME(0,2.9999999,0)-TIME(0,3,0)", 0)]
    [TestCase("FACT(4.9999999)", 120)]
    [TestCase("VLOOKUP(5,{5,6,7},1.9999999,FALSE)", 6)]
    [TestCase("HLOOKUP(5,{5;6;7},2.9999999,FALSE)", 7)]
    [TestCase("INDEX({4,5,6},2.9999999)", 6)]
    [TestCase("ADDRESS(2.9999999,3.9999999)", "$D$3")]
    [TestCase("FIND(\"a\",\"banana\",2.9999999)", 4)]
    [TestCase("SEARCH(\"a\",\"banana\",2.9999999)", 4)]
    [TestCase("LEFT(\"excel\",1.9999999)", "ex")]
    [TestCase("RIGHT(\"excel\",1.9999999)", "el")]
    [TestCase("REPLACE(\"excel\",2.9999999,1,\"-\")", "ex-el")]
    [TestCase("SUBSTITUTE(\"a-a-a\",\"a\",\"x\",2.9999999)", "a-a-x")]
    [TestCase("FIXED(2.34567,2.9999999)", "2.346")]
    [TestCase("DOLLAR(2.34567,2.9999999)", "$2.346")]
    [TestCase("ROUND(2.34567,2.9999999)", 2.346)]
    [TestCase("SUM(SEQUENCE(2.9999999))", 6)]
    [TestCase("COLUMNS(SEQUENCE(1,2.9999999))", 3)]
    [TestCase("WEEKDAY(DATE(2024,1,1),1.9999999)", 1)]
    [TestCase("WEEKNUM(DATE(2024,1,7),1.9999999)", 1)]
    // The difference is larger.
    [TestCase("DATE(2024,2,9.9999997)-DATE(2024,2,9)", 0)]
    [TestCase("DATE(2024,3,-1.5)-DATE(2024,3,-2)", 0)]
    [TestCase("FACT(4.9999997)", 24)]
    [TestCase("INDEX({4,5,6},2.9999997)", 5)]
    // Excel removes the fraction in these functions.
    [TestCase("MID(\"excel\",1.9999999,2)", "ex")]
    [TestCase("REPT(\"a\",2.9999999)", "aa")]
    [TestCase("COMBIN(4.9999999,2)", 6)]
    [TestCase("ROUNDUP(2.34567,1.9999999)", 2.4)]
    [TestCase("CHOOSE(1.9999999,\"a\",\"b\")", "a")]
    public void Nearly_whole_argument_is_next_whole_number(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [Test]
    public void Database_field_that_is_nearly_whole_number_is_next_column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new object[] { "k", "x", "y" }, new object[] { 1, 10, 100 }, new object[] { 2, 20, 200 } });
        ws.Cell("E1").Value = "k";
        ws.Cell("E2").Value = 2;
        ws.Cell("F1").Value = 2.9999999;
        ws.Cell("G1").FormulaA1 = "DSUM(A1:C3,F1,E1:E2)";
        Assert.AreEqual(200, ws.Cell("G1").Value);

        ws.Cell("F1").Value = 2.9999997;
        Assert.AreEqual(20, ws.Cell("G1").Value);
    }

    // The date and the time of the serial number have whole seconds.
    [TestCase("DAY(45000.9999999)", 16)]
    [TestCase("DAY(45000.999995)", 16)]
    [TestCase("DAY(45000.99999)", 15)]
    [TestCase("MONTH(45016.9999999)", 4)]
    [TestCase("YEAR(45291.9999999)", 2024)]
    [TestCase("WEEKDAY(45000.9999999)", 5)]
    [TestCase("DAYS360(45000.9999999,45016)", 15)]
    [TestCase("DAYS360(45000,45015.9999999)", 16)]
    [TestCase("HOUR(0.249999999)", 6)]
    [TestCase("MINUTE(0.249999999)", 0)]
    [TestCase("HOUR(0.24999)", 5)]
    [TestCase("YEAR(2958465.99)", 9999)]
    [TestCase("YEAR(2958465.999999)", XLError.NumberInvalid)]
    [TestCase("HOUR(2958465.999999)", XLError.NumberInvalid)]
    [TestCase("HOUR(-0.0000001)", XLError.NumberInvalid)]
    [TestCase("DAY(-0.0000001)", XLError.NumberInvalid)]
    public void Parts_of_date_and_time_use_nearest_second(string formula, object expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    private static XLCellValue Evaluate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = true;
        return ws.Evaluate(formula);
    }
}
