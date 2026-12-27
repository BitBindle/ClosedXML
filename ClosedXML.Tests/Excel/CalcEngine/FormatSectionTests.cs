using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
public class FormatSectionTests
{
    // The recorded formats of Excel from DnaCalc/DnaCalc.
    private static readonly string[] RefusedFormats =
    [
        "_", "4_", "-_", "*", "\\", "\"", "/", "/0", "X/Y", "%/0", "-/0", "0/a", "0/", "E", "0E", "aE", "Y0", "0Y", "Y1", "1Y",
        "e0", "0e", ".Y", "Y.#", "Y.1", "b10", "b1#", "@0", "0@", "@.", "@%", "Y@", "@Y", "@;", "@;0", "c/ac./c", "1e2",
        "/4_YXZab-1", "E-0", "0E-", "%E-", "E-;", "Y2a", "5b", "40ab", " b1", "/Y", "/b", "[Foo]0", "[Color57]0", "[Color0]0",
        "[Color]0", "[Color100]0", "[ Red]0", "[Re d]0", "[DBNum0]0", "[DBNum5]0", "[NatNum1]0", "[]0", "[ ]0", "[1]0", "[0",
        "[Red][Blue]0", "[Red]0[Blue]", "[Red][Color3]0", "[DBNum1][DBNum2]0", "[>1][<5]0", "[ >1]0", "[!=5]0", "0;0;0;0;0",
        ";;;;", "0;0;0;0", "0;0;0;%", "0;0;0;.", "0;0;0;d", "[>1]0;[Foo]0", "0;0;[Foo]0", "[>1]@", "[Red][Blue]@",
        "[>9]0;0;[>2]0", "%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%", "0%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%",
        "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0", "0.0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x", "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x.0",
        "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0E+0", "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0/0", "d-d-d-d-d-d-d-d-d-d-d-d-d-d-d-d-d",
        "@x@x@x@x@x@x@x@x@x@x@x@x@x@x@x@x@", "0x;0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0",
    ];

    // The recorded formats of Excel from DnaCalc/DnaCalc.
    private static readonly string[] AcceptedFormats =
    [
        "", " ", "a", "aa", "aaa", "0", "1", ".", "%", "@", "@@", ";@", ";;;", "Y.", "Y.0", "e.0", "b.0", "Y/", "b1", "b1%",
        "b1.", "b1/", "b1Y", "0/0", "1/0", "_/0", "0_/", "43,-1/02", "_ b.c", "b,", "-__b_X.", "aY", "hh:mm:ss", "[h]:mm:ss",
        "0.00;-0.00;\"zero\";@", "yyyy-mm-dd", "General", "0.0E+0", "\"@\"", "0 \"h\"", "b1B1yyyy-mm-dd", "[$-41E]B1bbbb",
        "[Color56]0", "[Color 10]0", "[Color056]0", "[color9]0", "[Red ]0", "[RED]0", "[DBNum1]0", "[dbnum4]0", "0[Red]",
        "[Red][>1]0", "[Red][DBNum1]0", "[$R-1C09][Red]0", "[> 1]0", "[>a]0", "[>]0", "[=>5]0", "[><5]0", "[==5]0",
        "0;0;0;General", "0;0;0;\"t\"", "0;0;0;[Red]", "[Red]", "[>1];[<0]", "%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%",
        "0%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%", "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x", "x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0",
        "0.0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x", "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0.0", "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0x0,",
        "0x0x0x0x0x0x0x0x0x0x0x0x0x0x0E+0", "d-d-d-d-d-d-d-d-d-d-d-d-d-d-d-d-", "dddddddddddddddddddddddddddddddddddddddd",
        "@x@x@x@x@x@x@x@x@x@x@x@x@x@x@x@x", "xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx",
        "0000000000000000000000000000000000000000",
    ];

    [TestCaseSource(nameof(RefusedFormats))]
    [Issue("359")]
    public void Format_that_excel_refuses_is_an_error_for_each_value(string format)
    {
        var text = format.Replace("\"", "\"\"");
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"TEXT(\"a\",\"{text}\")"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"TEXT(1.25,\"{text}\")"));
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"TEXT(TRUE,\"{text}\")"));
    }

    [TestCaseSource(nameof(AcceptedFormats))]
    [Issue("359")]
    public void Format_that_excel_accepts_is_valid(string format)
    {
        Assert.IsTrue(XLWorkbook.EvaluateExpr($"TEXT(\"a\",\"{format.Replace("\"", "\"\"")}\")").IsText);
    }

    // Excel reads the longest number after the sign.
    [TestCase("[>a]", "[>0]")]
    [TestCase("[>]", "[>0]")]
    [TestCase("[>1,5]", "[>1]")]
    [TestCase("[>1 000]", "[>1]")]
    [TestCase("[>1.5.5]", "[>1.5]")]
    [TestCase("[>1e3]", "[>1000]")]
    [TestCase("[>1E+20]", "[>1E+20]")]
    [TestCase("[>+5]", "[>5]")]
    [TestCase("[>9.99e307]", "[>9.99E+307]")]
    [TestCase("[>1e-309]", "[>0]")]
    [TestCase("[=1e308]", null)]
    [TestCase("[<1e309]", null)]
    [TestCase("[>1e-400]", null)]
    [TestCase("[>1a]", "[>1]")]
    [TestCase("[>--1]", "[>0]")]
    [TestCase("[>  -2.5]", "[>-2.5]")]
    [TestCase("[=>5]", "[=0]")]
    [TestCase("[==5]", "[=0]")]
    [TestCase("[><5]", "[>0]")]
    [TestCase("[<>5]", "[<>5]")]
    [TestCase("[>1e]", null)]
    [TestCase("[>1e+]", null)]
    [Issue("359")]
    public void Condition_has_the_longest_number(string condition, string expected)
    {
        Assert.AreEqual(expected, TextFormat.ReadCondition(condition, '.'));
    }

    // These results are not recorded. A German condition has a comma as the decimal separator.
    [TestCase("TEXT(1.2,\"[>1.5]0,00;0,0\")", "1,20")]
    [TestCase("TEXT(1.2,\"[>1,5]0,00;0,0\")", "1,2")]
    [TestCase("TEXT(1.2,\"[>1,5e]0,00;0,0\")", "#VALUE!")]
    [TestCase("TEXT(500,\"[>1e3]0,0;0\")", "500")]
    [TestCase("TEXT(5000,\"[>1e3]0,0;0\")", "5000,0")]
    [TestCase("TEXT(6,\"[>+5]0,0;0\")", "6,0")]
    // The mark for the long date has no effect in a section for a text.
    [TestCase("TEXT(45000.75,\"[$-F800]@\")", "45000,75")]
    [TestCase("TEXT(\"abc\",\"[$-F800]\"\"x\"\"@\")", "xabc")]
    [TestCase("TEXT(45000.75,\"[$-F400]0,00\")", "18:00:00")]
    [Issue("359")]
    [SetCulture("de-DE")]
    public void Condition_and_mark_of_the_operating_system_have_the_rules_of_excel(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, wb.AddWorksheet().Evaluate(formula).ToString(CultureInfo.InvariantCulture));
    }

    [Test]
    [Issue("359")]
    public void Mark_of_the_operating_system_replaces_a_number_format_in_each_culture()
    {
        Assert.AreEqual(XLWorkbook.EvaluateExprCurrent("TEXT(45000.75,\"[$-F800]dddd\")"), XLWorkbook.EvaluateExprCurrent("TEXT(45000.75,\"[$-F800]0\")"));
    }
}
