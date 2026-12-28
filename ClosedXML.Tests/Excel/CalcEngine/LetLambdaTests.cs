using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The functions <c>LET</c> and <c>LAMBDA</c>.
/// </summary>
[TestFixture]
[Issue("158")]
[SetCulture("en-US")]
public class LetLambdaTests
{
    [TestCase("LET(x,1,x+1)", 2)]
    [TestCase("LET(x,1,y,x+1,x*10+y)", 12)]
    [TestCase("let(X,2,x*x)", 4)]
    [TestCase("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", 2)]
    [TestCase("LET(x,1,LET(x,x+1,x*10)+x)", 21)]
    [TestCase("LET(x,{1;2;3},SUM(x))", 6)]
    [TestCase("SUMPRODUCT(LET(x,{1;2;3},x*2))", 12)]
    [TestCase("LET(x,,x+1)", 1)]
    [TestCase("LET(f,LAMBDA(x,x*2),f(4))", 8)]
    [TestCase("LET(f,LAMBDA(3),f())", 3)]
    [TestCase("_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),_xlpm.f(4))", 8)]
    [TestCase("LET(f,LAMBDA(x,y,x-y),f(5,3))", 2)]
    [TestCase("LET(f,LAMBDA(x,y,x+y+1),f(5,))", 6)]
    [TestCase("LET(a,10,f,LAMBDA(x,x+a),a,20,f(1))", 11)]
    [TestCase("LET(add,LAMBDA(a,LAMBDA(b,a+b)),addTwo,add(2),addTwo(5))", 7)]
    [TestCase("LET(twice,LAMBDA(f,x,f(f(x))),g,LAMBDA(n,n*3),twice(g,2))", 18)]
    [TestCase("LET(f,IF(TRUE,LAMBDA(x,x+1),LAMBDA(x,x-1)),f(1))", 2)]
    [TestCase("LAMBDA(x,x+1)(5)", 6)]
    [TestCase("LAMBDA(x,x+1)(5)*2", 12)]
    [TestCase("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)", 6)]
    [TestCase("LAMBDA(a,LAMBDA(b,a-b))(5)(3)", 2)]
    [TestCase("IF(TRUE,LAMBDA(x,x+1),LAMBDA(x,x-1))(1)", 2)]
    [TestCase("LET(a,10,LAMBDA(x,x+a)(a))", 20)]
    [TestCase("LET(sum,LAMBDA(x,x*100)(2),sum(sum,3))", 203)]
    [TestCase("LET(f,2,sum,f,sum(sum,3))", 5)]
    [TestCase("LET(x,5,f,LAMBDA(x,x+1),f(1)+x)", 7)]
    [TestCase("LET(f,LAMBDA(x,IF(x>1,\"a\",1/0)),IF(f(2)=\"a\",1,2))", 1)]
    public void Formula_uses_local_names(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(expected, ws.Evaluate(formula));
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));

        ws.Cell("B2").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("B2").Value);
    }

    [TestCase("LAMBDA(x,x+1)", XLError.Calculation)]
    [TestCase("LAMBDA(x,x+1)+1", XLError.IncompatibleValue)]
    [TestCase("SUM(LAMBDA(x,x+1))", XLError.IncompatibleValue)]
    [TestCase("LET(f,LAMBDA(x,x+1),f)", XLError.Calculation)]
    [TestCase("LET(f,LAMBDA(x,x+1),f(1,2))", XLError.IncompatibleValue)]
    [TestCase("LET(f,LAMBDA(x,x+1),f())", XLError.IncompatibleValue)]
    [TestCase("LET(f,5,f(1))", XLError.IncompatibleValue)]
    [TestCase("LAMBDA(x,x+1)(1,2)", XLError.IncompatibleValue)]
    [TestCase("SUM(1,2)(3)", XLError.IncompatibleValue)]
    [TestCase("LAMBDA(x,LAMBDA(y,x+y))(1)", XLError.Calculation)]
    [TestCase("LAMBDA(x,1/0)(1)", XLError.DivisionByZero)]
    [TestCase("LET(f,1/0,f(1))", XLError.DivisionByZero)]
    [TestCase("LET(x,1,y)", XLError.NameNotRecognized)]
    [TestCase("LET(x,1,x)+x", XLError.NameNotRecognized)]
    [TestCase("LET(x,y,y,1,x)", XLError.NameNotRecognized)]
    [TestCase("LET(A1,1,A1)", XLError.IncompatibleValue)]
    [TestCase("LAMBDA(1,2)", XLError.IncompatibleValue)]
    [TestCase("LAMBDA(A2,x)", XLError.Calculation)] // The function has no call, so the parameter is not the problem
    [TestCase("LAMBDA(x,A2,x)", XLError.Calculation)]
    [TestCase("LAMBDA(A2,A2)(1)", XLError.IncompatibleValue)]
    [TestCase("LAMBDA(x,A2,x)(1,2)", XLError.IncompatibleValue)]
    [TestCase("unknown(1)", XLError.NameNotRecognized)]
    [TestCase("_xlpm.x", XLError.NameNotRecognized)]
    [TestCase("LET(x,1,INDIRECT(\"x\"))", XLError.CellReference)]
    [TestCase("LET(f,LAMBDA(x,IF(1/0,1,2)),f(1))", XLError.DivisionByZero)]
    [TestCase("[1]!other(1)", XLError.NameNotRecognized)]
    public void Incorrect_use_is_error(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(expected, ws.Evaluate(formula));
        ws.Cell("B2").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("B2").Value);
    }

    // Excel 16 gave each result.
    [TestCase("ISERROR({0})", false)]
    [TestCase("ISERR({0})", false)]
    [TestCase("ISNA({0})", false)]
    [TestCase("ISBLANK({0})", false)]
    [TestCase("ISNUMBER({0})", false)]
    [TestCase("ISTEXT({0})", false)]
    [TestCase("ISLOGICAL({0})", false)]
    [TestCase("ISREF({0})", false)]
    [TestCase("ISNONTEXT({0})", true)]
    [TestCase("TYPE({0})", 128)]
    [TestCase("COUNT({0})", 0)]
    [TestCase("COUNTA({0})", 1)]
    [TestCase("ROWS({0})", 1)]
    [TestCase("INDEX({0},1)(5)", 5)]
    [TestCase("CHOOSE(1,{0})(5)", 5)]
    [TestCase("ERROR.TYPE({0})", XLError.NoValueAvailable)]
    [TestCase("MATCH(1,{0},0)", XLError.NoValueAvailable)]
    [TestCase("ERROR.TYPE({0}+1)", 3)]
    [TestCase("ERROR.TYPE(SUM({0}))", 3)]
    [TestCase("ERROR.TYPE(IF({0},1))", 3)]
    [TestCase("-{0}", XLError.IncompatibleValue)]
    [TestCase("{0}&\"a\"", XLError.IncompatibleValue)]
    [TestCase("{0}=1", XLError.IncompatibleValue)]
    [TestCase("{0}={0}", XLError.IncompatibleValue)]
    [TestCase("SUM({0},1)", XLError.IncompatibleValue)]
    [TestCase("IF({0},1,2)", XLError.IncompatibleValue)]
    [TestCase("AND({0})", XLError.IncompatibleValue)]
    [TestCase("NOT({0})", XLError.IncompatibleValue)]
    [TestCase("N({0})", XLError.IncompatibleValue)]
    [TestCase("T({0})", XLError.IncompatibleValue)]
    [TestCase("ABS({0})", XLError.IncompatibleValue)]
    [TestCase("LEN({0})", XLError.IncompatibleValue)]
    [TestCase("MAX({0},1)", XLError.IncompatibleValue)]
    [TestCase("AVERAGE({0},1)", XLError.IncompatibleValue)]
    [TestCase("SUMPRODUCT({0})", XLError.IncompatibleValue)]
    [TestCase("TEXTJOIN(\",\",TRUE,{0})", XLError.IncompatibleValue)]
    [TestCase("CONCAT({0})", XLError.IncompatibleValue)]
    [TestCase("SEQUENCE({0})", XLError.IncompatibleValue)]
    [TestCase("IF(TRUE,{0})", XLError.Calculation)]
    [TestCase("IFERROR({0},1)", XLError.Calculation)]
    [TestCase("INDEX({0},1)", XLError.Calculation)]
    [TestCase("TRANSPOSE({0})", XLError.Calculation)]

    // Excel did not calculate these formulas. They follow from the results above.
    [TestCase("SINGLE({0})", XLError.Calculation)]
    [TestCase("IFERROR(1/0,{0})", XLError.Calculation)]
    [TestCase("XLOOKUP(9,{1;2},{3;4},{0})", XLError.Calculation)]
    [TestCase("XLOOKUP(9,{1;2},{3;4},{0})(5)", 5)]
    [TestCase("XLOOKUP(1,{1},{0})(5)", 5)]
    [TestCase("SORT({0})(5)", 5)]
    [TestCase("UNIQUE({0})(5)", 5)]
    [TestCase("FILTER({0},TRUE)(5)", 5)]
    [TestCase("FILTER({1;2},{FALSE;FALSE},{0})(5)", 5)]
    [TestCase("ISERROR(XLOOKUP(9,{1;2},{3;4},{0}))", false)]
    [Issue("254")]
    public void Lambda_is_not_an_error(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("Same", "LAMBDA(x,x)");
        var value = expected switch
        {
            int number => number,
            bool logical => logical,
            _ => (XLCellValue)(XLError)expected
        };

        foreach (var lambda in new[] { "LAMBDA(x,x)", "Same", "LET(f,LAMBDA(x,x),f)" })
        {
            var text = formula.Replace("{0}", lambda);
            ws.Cell("B2").FormulaA1 = text;
            Assert.AreEqual(value, ws.Cell("B2").Value, text);
            ws.Cell("B4").SetDynamicFormulaA1(text);
            Assert.AreEqual(value, ws.Cell("B4").Value, text);
            ws.Range("C2:C3").FormulaArrayA1 = text;
            Assert.AreEqual(value, ws.Cell("C3").Value, text);
        }
    }

    [TestCase("IF({TRUE;FALSE},LAMBDA(x,x),1)", XLError.Calculation, 1)]
    [TestCase("CHOOSE({1;2},LAMBDA(x,x),1)", XLError.Calculation, 1)]
    [TestCase("IFERROR({1;#N/A},LAMBDA(x,x))", 1, XLError.Calculation)]
    [TestCase("XLOOKUP({1;9},{1;2},{3;4},LAMBDA(x,x))", 3, XLError.Calculation)]
    [TestCase("{1;2}+LAMBDA(x,x)", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [TestCase("ROUND({1;2},LAMBDA(x,x))", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [Issue("254")]
    public void Item_that_is_a_lambda_is_an_error(string formula, object first, object second)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").SetDynamicFormulaA1(formula);
        ws.Range("C2:C3").FormulaArrayA1 = formula;
        foreach (var column in new[] { "B", "C" })
        {
            Assert.AreEqual(ToValue(first), ws.Cell($"{column}2").Value);
            Assert.AreEqual(ToValue(second), ws.Cell($"{column}3").Value);
        }

        static XLCellValue ToValue(object value) => value is int number ? number : (XLCellValue)(XLError)value;
    }

    [Test]
    [Issue("254")]
    public void Result_that_is_a_lambda_is_a_value()
    {
        using var wb = new XLWorkbook();
        var result = wb.AddWorksheet().EvaluateFormula("LAMBDA(x,x)");
        Assert.AreEqual(XLFormulaResultType.Value, result.Type);
        Assert.AreEqual(XLError.Calculation, result.Value);
    }

    [TestCase("IFERROR(5,1)", 5)]
    [TestCase("IFERROR(1/0,1)", 1)]
    [TestCase("IFERROR((A1,B1),1)", 1)]
    [TestCase("IFERROR(1/0,(A1,B1))", XLError.IncompatibleValue)]
    [TestCase("ERROR.TYPE((A1,B1))", 3)]
    [Issue("254")]
    public void Value_without_a_lambda_keeps_its_result(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var value = expected is int number ? number : (XLCellValue)(XLError)expected;
        ws.Cell("D5").SetDynamicFormulaA1(formula);
        Assert.AreEqual(value, ws.Cell("D5").Value);
    }

    [TestCase("LET(x,1)")]
    [TestCase("LET(x,1,y,2)")]
    [TestCase("LAMBDA()+LET(1)")]
    public void Wrong_number_of_arguments_is_parse_error(string formula)
    {
        Assert.Throws<ExpressionParseException>(() => XLWorkbook.EvaluateExpr(formula));
        using var wb = new XLWorkbook(new LoadOptions { WrongArgumentCountAsErrorValue = true });
        Assert.AreEqual(XLError.IncompatibleValue, wb.AddWorksheet().Evaluate(formula));
    }

    [Test]
    public void Local_name_can_be_reference()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("B1").InsertData(new[] { 10, 20, 30 });

        Assert.AreEqual(6, ws.Evaluate("LET(x,A1:A3,SUM(x))"));
        Assert.AreEqual(3, ws.Evaluate("LET(x,A3,ROW(x))"));
        Assert.AreEqual(66, ws.Evaluate("LET(first,A1,SUM(first:B3))"));
        Assert.AreEqual(50, ws.Evaluate("LET(sumOver,LAMBDA(r,limit,SUMIF(r,\">\"&limit,B1:B3)),sumOver(A1:A3,1))"));
    }

    [Test]
    public void Result_array_spills()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("C1").SetDynamicFormulaA1("LET(double,LAMBDA(x,x*2),double(A1:A3))");
        ws.Cell("E1").FormulaA1 = "LET(x,C1,SUM(x#))";

        Assert.AreEqual(6, ws.Cell("C3").Value);
        Assert.AreEqual(12, ws.Cell("E1").Value);
        Assert.AreEqual("C1:C3", ws.Cell("C1").FormulaReference!.ToString());

        ws.Cell("A3").Value = 10;
        Assert.AreEqual(20, ws.Cell("C3").Value);
        Assert.AreEqual(26, ws.Cell("E1").Value);
    }

    [Test]
    public void Defined_name_can_be_lambda()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").Value = 5;
        wb.DefinedNames.Add("Factorial", "LAMBDA(n,IF(n<2,1,n*Factorial(n-1)))");
        wb.DefinedNames.Add("AddFirst", "=LAMBDA(x, x + Sheet1!$A$1)");
        ws.DefinedNames.Add("Local", "LAMBDA(x,x*2)");
        wb.DefinedNames.Add("Number", "4");

        Assert.AreEqual("_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Factorial(_xlpm.n-1)))", wb.DefinedName("Factorial")!.RefersTo);
        ws.Cell("B1").FormulaA1 = "Factorial(A1)";
        ws.Cell("B2").FormulaA1 = "AddFirst(1)+Sheet1!Local(3)";
        ws.Cell("B3").FormulaA1 = "Factorial";
        ws.Cell("B4").FormulaA1 = "Number(1)";
        ws.Cell("B5").FormulaA1 = "LET(f,Factorial,x,3,f(x)+Local(x))";
        ws.Cell("B6").FormulaA1 = "Missing!Local(3)";

        Assert.AreEqual(120, ws.Cell("B1").Value);
        Assert.AreEqual(12, ws.Cell("B2").Value);
        Assert.AreEqual(XLError.Calculation, ws.Cell("B3").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("B4").Value);
        Assert.AreEqual(12, ws.Cell("B5").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("B6").Value);

        ws.Cell("A1").Value = 4;
        Assert.AreEqual(24, ws.Cell("B1").Value);
        Assert.AreEqual(11, ws.Cell("B2").Value);
        Assert.IsFalse(ws.Cell("B5").NeedsRecalculation);
    }

    [Test]
    public void Defined_name_with_lambda_is_not_affected_by_local_names_of_caller()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("rate", "2");
        wb.DefinedNames.Add("Scale", "LAMBDA(x,x*rate)");
        ws.Cell("A1").FormulaA1 = "LET(rate,100,Scale(3)+rate)";
        Assert.AreEqual(106, ws.Cell("A1").Value);
    }

    [TestCase("LAMBDA(n,F(n+1))")]
    [TestCase("LAMBDA(n,F(n+1)+F(n+2))")]
    [TestCase("LAMBDA(n,IFERROR(F(n+1),0))")]
    [TestCase("LAMBDA(n,SUMPRODUCT(F(n+1)*{1;2}))")]
    [TestCase("LAMBDA(n,((((((((((((((((F(n+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1)+1))")]
    public void Endless_recursion_is_error(string lambda)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("F", lambda);
        XLCellValue result = Blank.Value;
        XLCellValue next = Blank.Value;

        // A small stack is full before the lambda gets to the maximum number of calls.
        var thread = new Thread(() =>
        {
            result = ws.Evaluate("F(1)");
            next = ws.Evaluate("SUM(1,2)+IFERROR(5,F(1))");
        }, 512 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual(XLError.NumberInvalid, result);
        Assert.AreEqual(8, next);

        ws.Cell("A1").FormulaA1 = "F(1)";
        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("A1").Value);
    }

    // The lambda is in the formula itself, so all calls have the same context.
    [TestCase("LET(f,LAMBDA(g,n,IF(n<=0,0,1+g(g,n-1))),IFERROR(f(f,5000),7))")]
    [TestCase("LET(f,LAMBDA(g,n,IF(n<=0,0,1+g(g,n-1))),IFERROR(LAMBDA(x,x)(f(f,5000)),7))")]
    [TestCase("SUM(MAP({1;2},LAMBDA(x,IFERROR(F(x),7))))")]
    [Issue("501")]
    public void Recursion_that_fills_the_stack_stops_the_formula(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("F", "LAMBDA(n,F(n+1))");

        XLCellValue result = Blank.Value;
        var thread = new Thread(() => result = ws.Evaluate(formula), 512 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual(XLError.NumberInvalid, result);
    }

    // The results are not recorded. IF does not read a reference in an array, so it uses no other argument.
    [TestCase("LAMBDA(x,IF(OFFSET(A1,{0},0,2,1),1,2))(1)")]
    [TestCase("LAMBDA(n,IF(OFFSET(A1,{0},0),F(n),2))(1)")]
    [Issue("501")]
    public void Reference_in_an_array_is_an_error_in_a_condition(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("F", "LAMBDA(n,F(n+1))");
        ws.Cell("A1").Value = true;
        ws.Cell("C1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("C1").Value);
    }

    [Test]
    [Issue("501")]
    public void Argument_that_needs_the_full_stack_stops_the_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var formula = "IFERROR(LAMBDA(x,x)(" + string.Join("+", Enumerable.Repeat("1", 3000)) + "),5)";
        Assert.AreEqual(3000, ws.Evaluate(formula));

        XLCellValue result = Blank.Value;
        var thread = new Thread(() => result = ws.Evaluate(formula), 256 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual(XLError.NumberInvalid, result);
    }

    // The size of the result comes from all arguments if the first one is an array. The repository DnaCalc/DnaCalc has the recorded results
    // for IFERROR(5,{7;8}) and TYPE. The other results are not recorded.
    [TestCase("IFERROR(5,{7;8})", 1, "5")]
    [TestCase("IFNA(5,{7;8})", 1, "5")]
    [TestCase("IFERROR(LAMBDA(x,x),{7;8})", 1, "#CALC!")]
    [TestCase("IFNA(LAMBDA(x,x),{7;8})", 1, "#CALC!")]
    [TestCase("TYPE(IF({TRUE},1,2))", 1, "64")]
    [TestCase("TYPE(IFERROR({5},0))", 1, "64")]
    [TestCase("IF({1},5,{1;2;3})", 3, "5")]
    [TestCase("IFERROR({5},{1;2;3})", 3, "5")]
    [TestCase("CHOOSE({1},5,{1;2;3})", 3, "5")]
    [TestCase("LAMBDA(x,IFERROR({5},{1;2;3}))(1)", 3, "5")]
    [TestCase("LAMBDA(x,IFNA({5},{1;2;3}))(1)", 3, "5")]
    [TestCase("LAMBDA(x,CHOOSE({1},5,{1;2;3}))(1)", 3, "5")]
    [TestCase("IF(TAKE(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),1,-1),5,6)", 1, "5")]
    [TestCase("LAMBDA(n,IF(TAKE(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),1,-1),n,6))(5)", 1, "5")]
    [Issue("501")]
    public void Unused_argument_can_have_an_effect_on_the_size_of_the_result(string formula, int rows, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, ws.Cell("A1").Value.ToString(CultureInfo.InvariantCulture));
        Assert.AreEqual(rows, ws.CellsUsed().Count());
    }

    // Excel calculates a formula if its evaluation does not get to the circular reference. The repository DnaCalc/DnaCalc has this rule for
    // IF. The results of the other functions are not recorded.
    [TestCase("IF(FALSE,{0},5)")]
    [TestCase("IFERROR(5,{0})")]
    [TestCase("IFNA(5,{0})")]
    [TestCase("CHOOSE(2,{0},5)")]
    [Issue("501")]
    public void Circular_reference_in_an_argument_that_is_not_used_is_not_an_error(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula.Replace("{0}", "A1");
        ws.Cell("A2").FormulaA1 = formula.Replace("{0}", "A3");
        ws.Cell("A3").FormulaA1 = "A2+1";
        Assert.AreEqual(5, ws.Cell("A1").Value);
        Assert.AreEqual(5, ws.Cell("A2").Value);
        Assert.AreEqual(6, ws.Cell("A3").Value);
    }

    // The recorded results of Excel in the repository DnaCalc/DnaCalc and in a check workbook. The recorded depth is 5000. Excel stops the
    // complete formula, so no function gets the error.
    [TestCase("IFERROR(f(f,5000),7)")]
    [TestCase("ISERROR(f(f,5000))")]
    [TestCase("ERROR.TYPE(f(f,5000))")]
    [TestCase("SWITCH(1,1,5,f(f,5000))")]
    [TestCase("SUMPRODUCT(LET(e,f(f,5000),ABS(5)))")]
    // These results are not recorded.
    [TestCase("IFERROR(MAP({1;2},LAMBDA(x,f(f,5000))),7)")]
    [TestCase("LAMBDA(x,1)(f(f,5000))")]
    [Issue("501")]
    public void Recursion_that_is_too_deep_stops_the_formula(string formula)
    {
        const string recursion = "LET(f,LAMBDA(g,n,IF(n<=0,0,1+g(g,n-1))),{0})";
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = recursion.Replace("{0}", formula);
        ws.Cell("B1").SetDynamicFormulaA1(recursion.Replace("{0}", formula));
        ws.Cell("C1").FormulaA1 = "IFERROR(A1,8)";
        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("A1").Value);
        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("B1").Value);
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate(recursion.Replace("{0}", formula)));
        Assert.AreEqual(8, ws.Cell("C1").Value);
    }

    // Excel evaluates only the argument that the function uses.
    [TestCase("IF(TRUE,5,F(1))")]
    [TestCase("IF(0,F(1),5)")]
    [TestCase("IF(FALSE,F(1))+5")]
    [TestCase("IFERROR(5,F(1))")]
    [TestCase("IFNA(5,F(1))")]
    [TestCase("IFERROR(IFNA(#N/A,5),F(1))")]
    [TestCase("CHOOSE(2.9,F(1),5,F(2))")]
    [TestCase("IFERROR(CHOOSE(3,F(1),F(2)),5)")]
    [TestCase("IFERROR(CHOOSE(\"x\",F(1),F(2)),5)")]
    [TestCase("IFERROR(IFNA(#REF!,F(1)),5)")]
    [TestCase("IFERROR(IF(\"x\",F(1),F(2)),5)")]
    [TestCase("LET(g,IFERROR(LAMBDA(x,x+1),F(1)),g(4))")]
    [TestCase("LET(g,IFNA(LAMBDA(x,x+1),F(1)),g(4))")]
    [TestCase("IFERROR(IF(LAMBDA(x,x),F(1),2),5)")]
    [TestCase("LAMBDA(n,IFERROR(IF(LAMBDA(x,x),F(n),2),n))(5)")]
    [TestCase("IFERROR(CHOOSE(LAMBDA(x,x),F(1),2),5)")]
    [Issue("501")]
    public void Recursion_in_an_argument_that_is_not_used_has_no_effect(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("F", "LAMBDA(n,F(n+1))");
        ws.Cell("A1").FormulaA1 = formula;
        ws.Cell("B1").SetDynamicFormulaA1(formula);
        Assert.AreEqual(5, ws.Cell("A1").Value);
        Assert.AreEqual(5, ws.Cell("B1").Value);
    }

    [TestCase("LAMBDA(n,IF(n=0,0,n+F(n-1)))", 5050)]
    [TestCase("LAMBDA(n,CHOOSE(IF(n=0,1,2),0,n+F(n-1)))", 5050)]
    [TestCase("LAMBDA(n,IFERROR(0/(n=0),n+F(n-1)))", 5050)]
    [TestCase("LAMBDA(n,IF(n,n+F(n-1)))", 5050)]
    [TestCase("LAMBDA(n,IF({1}*n=0,0,n+F(n-1)))", 5050)]
    public void Recursion_stops_at_condition(string lambda, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("F", lambda);
        Assert.AreEqual(expected, ws.Evaluate("F(100)"));
        ws.Cell("A1").SetDynamicFormulaA1("F(100)");
        Assert.AreEqual(expected, ws.Cell("A1").Value);
    }

    [TestCase("LET(max,MAX(A1:A3),MAX(max,1))", 3.375)]
    [TestCase("_xlfn.LET(_xlpm.max,MAX(A1:A3),MAX(_xlpm.max,5))", 5)]
    [TestCase("LET(sum,LAMBDA(a,b,a-b),SUM(5,2))", 7)]
    [TestCase("LET(sum,LAMBDA(x,x*100),sum(2))", 2)]
    [TestCase("LET(f,LAMBDA(x,x*100),sum,f,sum(2))", 2)]
    [TestCase("_xlfn.LET(_xlpm.sum,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a-_xlpm.b),SUM(5,2)+_xlpm.sum(5,2))", 10)]
    public void Local_name_does_not_hide_a_function(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = AddNumbers(wb);
        ws.Cell("C1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("C1").Value);
        Assert.AreEqual(expected, ws.Evaluate(formula));
        Assert.AreEqual(expected, ws.EvaluateFormula(formula).Value);
        Assert.AreEqual(expected, ws.Evaluate("=" + formula));
        Assert.AreEqual(expected, ws.EvaluateFormula("=" + formula).Value);
    }

    [TestCase("LET(cubeset,1,CUBESET(cubeset))")]
    [TestCase("_xlfn.LET(_xlpm.cubeset,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2),CUBESET(4))")]
    [TestCase("CUBEVALUE(4)")]
    public void Function_without_calculation_is_not_a_call_of_a_name(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = AddNumbers(wb);
        wb.DefinedNames.Add("CubeValue", "LAMBDA(x,x*2)");
        ws.Cell("C1").FormulaA1 = formula;
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("C1").Value);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Evaluate(formula));
    }

    [Test]
    public void Name_of_other_sheet_uses_names_of_its_sheet([Values] bool hasWorkbookName)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var other = wb.AddWorksheet("Sheet2");
        other.Cell("A1").Value = 1;
        other.DefinedNames.Add("First", "Sheet2!$A$1");
        other.DefinedNames.Add("Factorial", "LAMBDA(n,IF(n<2,First,n*Factorial(n-1)))");
        other.DefinedNames.Add("Same", "First+1");
        if (hasWorkbookName)
        {
            wb.DefinedNames.Add("First", "100");
            wb.DefinedNames.Add("Factorial", "LAMBDA(n,-n)");
            ws.DefinedNames.Add("First", "Sheet2!Same");
            ws.DefinedNames.Add("Same", "First+1");
        }

        ws.Cell("A1").FormulaA1 = "Sheet2!Factorial(3)";
        ws.Cell("A2").FormulaA1 = "LET(f,Sheet2!Factorial,f(3))+Sheet2!Same";
        ws.Cell("A3").FormulaA1 = "IFERROR(Same,3)";
        Assert.AreEqual(6, ws.Cell("A1").Value);
        Assert.AreEqual(8, ws.Cell("A2").Value);
        Assert.AreEqual(3, ws.Cell("A3").Value);

        // The formula depends on the cell of the name in the other sheet.
        other.Cell("A1").Value = 2;
        Assert.AreEqual(12, ws.Cell("A1").Value);
        Assert.AreEqual(15, ws.Cell("A2").Value);
    }

    [Test]
    public void Lambda_of_defined_name_can_use_cell_of_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        wb.DefinedNames.Add("Zebra", "LAMBDA(n,MOD(ROW(),n))");
        wb.DefinedNames.Add("ThisColumn", "COLUMN()");
        ws.Cell("A3").FormulaA1 = "Zebra(2)";
        ws.Cell("C4").FormulaA1 = "Zebra(2)+ThisColumn";
        Assert.AreEqual(1, ws.Cell("A3").Value);
        Assert.AreEqual(3, ws.Cell("C4").Value);
    }

    [Test]
    public void Calls_of_lambda_share_the_memory_limit()
    {
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 100_000 });
        var ws = wb.AddWorksheet("Sheet1");
        wb.DefinedNames.Add("Grow", "LAMBDA(n,IF(n<1,0,SUM(SEQUENCE(100)*1)+Grow(n-1)))");
        ws.Cell("A1").FormulaA1 = "Grow(2)";
        Assert.AreEqual(10100, ws.Cell("A1").Value);

        ws.Cell("A2").FormulaA1 = "Grow(500)";
        Assert.Throws<LimitExceededException>(() => _ = ws.Cell("A2").Value);
    }

    [Test]
    public void Long_chain_of_names_does_not_overflow_the_stack()
    {
        const int count = 1000;
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        for (var i = 0; i < count; ++i)
            wb.DefinedNames.Add($"Alias_{i}", $"Alias_{i + 1}");

        wb.DefinedNames.Add($"Alias_{count}", "7");

        // The first evaluation has a large stack. It parses all names.
        XLCellValue result = Blank.Value;
        Assert.IsNull(SmallStack.RunWithLargeStack(() => result = ws.Evaluate("Alias_0")));
        var exception = SmallStack.Run(() => ws.Evaluate("Alias_0"));
        Assert.AreEqual(7, result);
        Assert.IsInstanceOf<ExpressionParseException>(exception);
    }

    [Test]
    public void Text_with_many_equals_signs_does_not_overflow_the_stack()
    {
        var formula = new string('=', 100_000);
        Assert.Catch<Exception>(() => XLWorkbook.EvaluateExpr(formula));
        Assert.AreEqual(formula + "D1#", FormulaTransformation.GetFileText(formula + "D1#"));
    }

    [TestCase("SUM(Round2(A1:A3))", 6.76)]
    [TestCase("Round2(A1:A3)", 1.13)]
    [TestCase("SUM(Condition(A1:A3))", 3)]
    [TestCase("SUM(Absolute)", 6.75)]
    [TestCase("Absolute", 1.125)]
    public void Defined_name_calculates_each_item_of_a_range(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = AddNumbers(wb);
        wb.DefinedNames.Add("Round2", "LAMBDA(x,ROUND(x,2))");
        wb.DefinedNames.Add("Condition", "LAMBDA(r,IF(r,1,0))");
        wb.DefinedNames.Add("Absolute", "ABS(Sheet1!$A$1:$A$3)");
        ws.Cell("C1").FormulaA1 = formula;
        Assert.AreEqual(expected, (double)ws.Cell("C1").Value, 1e-12);
    }

    [TestCase("N_(1)+1")]
    [TestCase("N_+1")]
    public void Name_that_uses_itself_does_not_stop_other_formulas(string nameFormula)
    {
        using var wb = new XLWorkbook();
        var ws = AddNumbers(wb);
        wb.DefinedNames.Add("N_", nameFormula);
        ws.Cell("C1").FormulaA1 = "N_";
        ws.Cell("C2").FormulaA1 = "A1*2";

        var failed = new List<IXLCell>();
        wb.RecalculateAllFormulas(failed);
        CollectionAssert.AreEqual(new[] { ws.Cell("C1") }, failed);
        Assert.AreEqual(2.25, ws.Cell("C2").Value);
    }

    private static IXLWorksheet AddNumbers(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new[] { 1.125, 2.25, 3.375 });
        return ws;
    }

    [Test]
    public void Condition_with_more_values_evaluates_both_arguments()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("LET(f,LAMBDA(x,IF(x>1,x*10,x-1)),f({1;2}))");
        Assert.AreEqual(0, ws.Cell("A1").Value);
        Assert.AreEqual(20, ws.Cell("A2").Value);
    }

    [TestCase("LET(x,A1,1)", "A1")]
    [TestCase("LET(x,A1:A3,SUM(x))", "A1:A3")]
    [TestCase("LET(first,A1:A3,last,B1,SUM(first:last))", "A1:A3,B1:B1,A1:B3")]
    [TestCase("LET(x,A1:A3,x)", "A1:A3")]
    [TestCase("LET(f,LAMBDA(x,x+C1),f(A1))", "A1,C1")]
    [TestCase("LET(f,LAMBDA(first,first:C1),SUM(f(A1)))", "A1,A1:C1")]
    [TestCase("LET(f,LAMBDA(x,C1),1)", "")]
    [TestCase("LET(f,LAMBDA(x,C1),f(1,2))", "")]
    [TestCase("LET(f,LAMBDA(g,x,g(x)),f(LAMBDA(first,SUM(first:C1)),A1))", "A1,A1:C1")]
    [TestCase("LET(f,LAMBDA(x,x),g,f,SUM(g(A1),B1))", "A1,B1")]
    [TestCase("LET(f,IF(D1,LAMBDA(x,C1),LAMBDA(x,B1)),f(A1))", "D1,A1,A1:XFD1048576")]
    [TestCase("LAMBDA(first,SUM(first:C1))(A1)", "A1,A1:C1")]
    [TestCase("LAMBDA(x,x)(A1:A3)", "A1:A3")]
    [TestCase("IF(D1,LAMBDA(x,C1),LAMBDA(x,B1))(A1)", "D1,A1,A1:XFD1048576")]
    [TestCase("INDEX(B1:B3,1)(A1)", "B1:B3,A1,A1:XFD1048576")]
    [TestCase("SUM(XLOOKUP(2,A1:A3,B1:B3):C5)", "A1:A3,B1:C5")]
    [TestCase("SUM(XLOOKUP(2,A1:A3,D1:E3) D2:D5)", "A1:A3,D2:D3")]
    [TestCase("missing(A1)", "A1")]
    [TestCase("Name(A1)", "A1,A1:XFD1048576,E1")]
    [TestCase("Recursive(A1,3)", "A1,D1")]
    [TestCase("Recursive(A1:A3,B1)", "A1:A3,B1,D1")]
    [TestCase("Growing(A1)", "A1,B1,A1:XFD1048576")]
    [TestCase("Reference(1)", "A1:XFD1048576,C1")]
    [TestCase("[1]!other(A1)", "A1")]
    public void Dependencies_have_areas_of_local_names(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1");
        wb.DefinedNames.Add("Name", "Sheet1!$E$1");
        wb.DefinedNames.Add("Recursive", "LAMBDA(r,n,IF(n=0,Sheet1!$D$1+0,SUM(r)+Recursive(r,n-1)))");
        wb.DefinedNames.Add("Growing", "LAMBDA(r,SUM(r)+Growing(Sheet1!$B$1))");
        wb.DefinedNames.Add("Reference", "LAMBDA(n,IF(n=0,Sheet1!$C$1,Reference(n-1)))");

        var areas = GetAreas(wb, formula);
        CollectionAssert.AreEquivalent(expected.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(x => Area.Parse(x)), areas);
    }

    [Test]
    public void Formula_with_very_many_calls_depends_on_all_cells()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1");

        // Each lambda has two calls of the lambda before it, so the number of calls doubles.
        var formula = "LET(f0,LAMBDA(x,x)," + string.Concat(Enumerable.Range(1, 30).Select(i => $"f_{i},LAMBDA(x,{Name(i - 1)}(x)+{Name(i - 1)}(x)),")) + "f_30(1))";
        CollectionAssert.AreEquivalent(new[] { Area.Full }, GetAreas(wb, formula.Replace("f0", "f_0")));

        static string Name(int i) => $"f_{i}";
    }

    [TestCase("LET(x,1,x+1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)")]
    [TestCase("LET( x , 1 , (x) + -x )", "_xlfn.LET( _xlpm.x , 1 , (_xlpm.x) + -_xlpm.x )")]
    [TestCase("LET(x,x,y,x,x+y+z)", "_xlfn.LET(_xlpm.x,x,_xlpm.y,_xlpm.x,_xlpm.x+_xlpm.y+z)")]
    [TestCase("LET(x,1,x)+x", "_xlfn.LET(_xlpm.x,1,_xlpm.x)+x")]
    [TestCase("LET(f,LAMBDA(x,y,x+y),f(1,2))", "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y),_xlpm.f(1,2))")]
    [TestCase("LET(x,1,\"x\"&Sheet1!x&x)", "_xlfn.LET(_xlpm.x,1,\"x\"&Sheet1!x&_xlpm.x)")]
    [TestCase("LET(x,1,Sheet1!f(x)+[1]!f(x)+[1]Sheet1!f(x)+LOG10(x))", "_xlfn.LET(_xlpm.x,1,Sheet1!f(_xlpm.x)+[1]!f(_xlpm.x)+[1]Sheet1!f(_xlpm.x)+LOG10(_xlpm.x))")]
    [TestCase("LET(x,A1,SUM(x#))", "_xlfn.LET(_xlpm.x,A1,SUM(_xlpm.x#))")]
    [TestCase("LET(x,1,ACOT(x))", "_xlfn.LET(_xlpm.x,1,_xlfn.ACOT(_xlpm.x))")]
    [TestCase("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)")]
    [TestCase("_xlfn.LET(_xlpm.x,1,x+1)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)")]
    [TestCase("LET(A1,1,A1)", "_xlfn.LET(A1,1,A1)")]
    [TestCase("LET(max,MAX(A1:A3),MAX(max,1))", "_xlfn.LET(_xlpm.max,MAX(A1:A3),MAX(_xlpm.max,1))")]
    [TestCase("LET(trend,1,TREND(trend))", "_xlfn.LET(_xlpm.trend,1,TREND(_xlpm.trend))")]
    [TestCase("LET(acot,1,ACOT(acot))", "_xlfn.LET(_xlpm.acot,1,_xlfn.ACOT(_xlpm.acot))")]
    [TestCase("LET(max,LAMBDA(x,x),MAX(1))", "_xlfn.LET(_xlpm.max,_xlfn.LAMBDA(_xlpm.x,_xlpm.x),MAX(1))")]
    [TestCase("LET(cell,A1,CELL(\"address\",cell))", "_xlfn.LET(_xlpm.cell,A1,CELL(\"address\",_xlpm.cell))")]
    [TestCase("LET(info,1,INFO(info))", "_xlfn.LET(_xlpm.info,1,INFO(_xlpm.info))")]
    [TestCase("LET(areas,A1,AREAS(areas))", "_xlfn.LET(_xlpm.areas,A1,AREAS(_xlpm.areas))")]
    [TestCase("LET(leftb,1,LEFTB(leftb))", "_xlfn.LET(_xlpm.leftb,1,LEFTB(_xlpm.leftb))")]
    [TestCase("LET(rtd,1,RTD(rtd)+GETPIVOTDATA(1,A1))", "_xlfn.LET(_xlpm.rtd,1,RTD(_xlpm.rtd)+GETPIVOTDATA(1,A1))")]
    [TestCase("LET(encodeurl,1,ENCODEURL(encodeurl))", "_xlfn.LET(_xlpm.encodeurl,1,_xlfn.ENCODEURL(_xlpm.encodeurl))")]
    [TestCase("LET(translate,1,TRANSLATE(translate))", "_xlfn.LET(_xlpm.translate,1,TRANSLATE(_xlpm.translate))")]
    [TestCase("LAMBDA(x,x+x)(LET(y,A1,y))", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+_xlpm.x)(_xlfn.LET(_xlpm.y,A1,_xlpm.y))")]
    [TestCase("LET(sum,LAMBDA(x,x)(2),sum(sum,3))", "_xlfn.LET(_xlpm.sum,_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(2),sum(_xlpm.sum,3))")]
    [TestCase("LET(g,f(1),g(2))", "_xlfn.LET(_xlpm.g,f(1),_xlpm.g(2))")]
    [TestCase("LET(x,'Sheet1'!A1,x)", "_xlfn.LET(_xlpm.x,Sheet1!A1,_xlpm.x)")]
    [TestCase("LET(x,", "LET(x,")]
    public void Set_of_formula_adds_prefixes(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("C5").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("C5").FormulaA1);
    }

    [TestCase("LAMBDA(x,x+1)", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)")]
    [TestCase("ACOT(5)", "_xlfn.ACOT(5)")]
    [TestCase("'Sheet1'!$A$1:$T$63", "'Sheet1'!$A$1:$T$63")]
    [TestCase("OFFSET('Sheet1'!$A$1,0,0,COUNTA('Sheet1'!$A:$A),1)", "OFFSET('Sheet1'!$A$1,0,0,COUNTA('Sheet1'!$A:$A),1)")]
    public void Set_of_defined_name_adds_prefixes(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("Sheet1");
        Assert.AreEqual(expected, wb.DefinedNames.Add("Name", formula).RefersTo);
    }

    [Test]
    public void Insert_and_rename_change_references_of_direct_call()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").Value = 4;
        ws.Cell("A1").Value = 3;
        ws.Cell("C1").FormulaA1 = "LAMBDA(x,y,x*y+Other!A1)(A1,Other!A1)";
        Assert.AreEqual(16, ws.Cell("C1").Value);

        ws.Row(1).InsertRowsAbove(1);
        other.Name = "New";

        Assert.AreEqual("_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x*_xlpm.y+New!A1)(A2,New!A1)", ws.Cell("C2").FormulaA1);
        ws.Cell("A2").Value = 5;
        Assert.AreEqual(24, ws.Cell("C2").Value);
    }

    [TestCase("SUM(XLOOKUP(1,A1:A3,B1:B3):XLOOKUP(2,A1:A3,B1:B3))", 30)]
    [TestCase("SUM(XLOOKUP(2,A1:A3,B1:B3):B3)", 50)]
    [TestCase("SUM(_xlfn.XLOOKUP(2,A1:A3,A1:B3) B1:B3)", 20)]
    [Issue("165")]
    public void Xlookup_can_be_operand_of_reference_operator(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { (1, 10), (2, 20), (3, 30) });
        ws.Cell("F1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F1").Value);
    }

    [TestCase("SUM(_xlfn.SINGLE(A1):A3)", 6, 104)]
    [TestCase("SUM(_xlfn.SINGLE(A1:A1):_xlfn.SINGLE(A3))", 6, 104)]
    public void Range_after_implicit_intersection_depends_on_all_its_cells(string formula, double before, double after)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("F1").FormulaA1 = formula;
        Assert.AreEqual(before, ws.Cell("F1").Value);

        ws.Cell("A2").Value = 100;

        Assert.AreEqual(after, ws.Cell("F1").Value);
    }

    [Test]
    public void Subtotal_ignores_cell_with_subtotal_in_direct_call()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2 });
        ws.Cell("A3").FormulaA1 = "LAMBDA(x,SUBTOTAL(9,x))(A1:A2)";
        ws.Cell("A4").FormulaA1 = "SUBTOTAL(9,A1:A3)";

        Assert.AreEqual(3, ws.Cell("A3").Value);
        Assert.AreEqual(3, ws.Cell("A4").Value);
    }

    [Test]
    public void Change_in_loaded_workbook_calculates_formulas_with_local_names()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = 3;
            ws.Cell("B1").FormulaA1 = "LET(x,A1,x+1)";
            ws.Cell("C1").FormulaA1 = "Twice(B1)";
            wb.DefinedNames.Add("Twice", "LAMBDA(x,x*2+Sheet1!$A$1)");
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet(1);
        sheet.Cell("A1").Value = 10;

        Assert.AreEqual(33, loaded.Evaluate("LET(x,Sheet1!C1,x+1)"));
        Assert.AreEqual(11, sheet.Cell("B1").Value);
        Assert.AreEqual(32, sheet.Cell("C1").Value);
    }

    [Test]
    public void Save_and_load_keep_formulas()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("A1").Value = 3;
            ws.Cell("B1").FormulaA1 = "LET(x,A1,x+1)";
            ws.Cell("B2").FormulaA1 = "Twice(A1)";
            ws.Cell("B3").FormulaA1 = "LAMBDA(x,x+1)(A1)";
            wb.DefinedNames.Add("Twice", "LAMBDA(x,x*2)");
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true, ValidatePackage = true });
        }

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet(1);
        Assert.AreEqual("_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)", sheet.Cell("B1").FormulaA1);
        Assert.AreEqual("_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)", loaded.DefinedName("Twice")!.RefersTo);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(A1)", sheet.Cell("B3").FormulaA1);
        Assert.AreEqual(4, sheet.Cell("B1").Value);
        Assert.AreEqual(4, sheet.Cell("B3").Value);
        Assert.AreEqual(6, sheet.Cell("B2").Value);
    }

    private static Area[] GetAreas(XLWorkbook wb, string formula)
    {
        var context = new DependenciesContext(new SheetArea("Sheet1", Area.Parse("G7")), wb);
        var areas = wb.CalcEngine.Parse(formula).AstRoot.Accept(context, new DependenciesVisitor());
        if (areas is not null)
            context.AddAreas(areas);

        return context.Dependencies.Areas.Select(x => x.Area).ToArray();
    }
}
