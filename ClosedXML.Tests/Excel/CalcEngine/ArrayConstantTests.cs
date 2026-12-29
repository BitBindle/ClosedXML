using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Array constants in normal formulas. Results with a comment "recorded" are the results of Excel in the repository
/// DnaCalc/DnaCalc.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class ArrayConstantTests
{
    [TestCase("SUM(LEN({\"a\",\"bb\"}))", "3")]
    [TestCase("SUM(COUNTIF(A1:A3,{10,20}))", "2")]
    [TestCase("SUM(SUMIF(A1:A3,{10,20}))", "30")]
    [TestCase("SUM(LARGE(A1:A3,{1,2}))", "50")]
    [TestCase("SUM(MATCH({10,20},A1:A3,0))", "3")]
    [TestCase("SUMPRODUCT(XLOOKUP({10,20},A1:A3,A1:A3))", "30")]
    [TestCase("SUMPRODUCT(XLOOKUP({10;20},A1:A3,A1:A3,{0,0}))", "30")] // The argument if_not_found has no effect on the size
    [TestCase("SUMPRODUCT(XLOOKUP({10;20},A1:A3,A1:A3,D1:E1))", "30")]
    [TestCase("SUMPRODUCT(XLOOKUP({10,99},A1:A3,A1:A3,{5,6}))", "#VALUE!")]
    [TestCase("SUMPRODUCT(XLOOKUP({99,10},A1:A3,A1:A3,{5,6}))", "#VALUE!")]
    [TestCase("SUM(XLOOKUP(99,A1:A3,A1:A3,{5,6},{0,-1}))", "35")] // In a normal formula, the first item uses the first value
    [TestCase("SUM(XLOOKUP(99,A1:A3,A1:A3,{5,6},{-1,0}))", "#VALUE!")]
    [TestCase("SUMPRODUCT(XLOOKUP({10,99},A1:A3,A1:A3,{5}))", "15")]
    [TestCase("SUM(SWITCH({1,2},1,5,2,6))", "11")]
    [TestCase("SUM(LEN(SORT(B1:B3)))", "6")]
    [TestCase("SUM(LEN(B1:B3&{\"\",\"x\"}))", "5")] // The range is still the cell of the same row
    [TestCase("SUM(IFERROR({1,2},0))", "3")]
    [TestCase("SUM(IF({1,0},3,2))", "5")]
    [TestCase("SUM(IF({1,0},A1:A3,2))", "66")]
    [TestCase("VLOOKUP(\"k2\",CHOOSE({1,2},B1:B3,A1:A3),2,FALSE)", "20")]
    [TestCase("VLOOKUP(\"k2\",IF({1,0},B1:B3,A1:A3),2,FALSE)", "20")]
    [TestCase("MEDIAN(CHOOSE({1},\"x\"),CHOOSE({1,2},\"x\",2),8)", "5")] // recorded
    [TestCase("MATCH(\"b\",CHOOSE({1,2},\"a\",\"b\"),1)", "2")]
    [Issue("384")]
    public void Function_gives_a_value_for_each_item_of_an_array_constant(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("LEN({\"a\",\"bb\"})", "1")]
    [TestCase("COUNTIF(A1:A3,{10,20,40})", "1")]
    [TestCase("CHOOSE({2,1},3,4)", "4")]
    [TestCase("XLOOKUP({1,2;3,4},{2,4,6,8},{20,40,60,80},{\"NF\",\"ignored\"})", "NF")] // recorded
    [Issue("384")]
    public void Cell_shows_only_the_first_item(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of four check workbooks for Excel for Windows. The first argument is the row of the formula. The workbook has
    // the formulas with the row 168 in different rows, but these rows are also not next to the ranges. Each cell of the column AA has its
    // row number multiplied by 10, and each cell of the column AB has its row number. The cells Z1:Z3 are blank.
    [TestCase(168, "CHOOSE({1;1},Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase(168, "CHOOSE({1;2},,1)&\"|\"", "0|")]
    [TestCase(168, "ISBLANK(CHOOSE({1;1},Z1:Z2))", "FALSE")]
    [TestCase(168, "TRIMRANGE(CHOOSE({1},Z1:Z2))", "0")]
    [TestCase(168, "TRIMRANGE(IF({1},Z1:Z2))", "0")]
    [TestCase(108, "IF({TRUE;TRUE},Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase(110, "ISBLANK(IF({TRUE;TRUE},Z1:Z2))", "FALSE")]
    [TestCase(112, "IF({TRUE;TRUE},Z1:Z2)", "#VALUE!")]
    [TestCase(114, "CHOOSE({1;1},Z1:Z2)", "#VALUE!")]
    [TestCase(116, "CHOOSE({1;1},AA:AA)", "1160")]
    [TestCase(118, "CHOOSE({1;1},AA:AA)&\"|\"", "1180|")]
    [TestCase(120, "IF({TRUE;TRUE},AA:AA)", "1200")]
    [TestCase(122, "IF({TRUE;TRUE},AA:AA)&\"|\"", "1220|")]
    [TestCase(124, "SUM(CHOOSE({1;2},AA:AA,7)*2)", "2480")]
    [TestCase(126, "SUM(LEN(CHOOSE({1;2},AA:AA,7)))", "4")]
    [TestCase(128, "SUM(IF({TRUE;FALSE},AA:AA,7)*2)", "2560")]
    [TestCase(130, "SUM(LEN(IF({TRUE;FALSE},AA:AA,7)))", "4")]
    [TestCase(132, "-CHOOSE({1,2},AA:AA,AB:AB)", "-1320")]
    [TestCase(134, "CHOOSE({2,1},Z1:Z2,5)&\"|\"", "5|")]
    [TestCase(136, "CHOOSE({1;1},5,Z1:Z2)&\"|\"", "5|")]
    [TestCase(138, "IF(TRUE,CHOOSE({1;1},Z1:Z2))&\"|\"", "0|")]
    [TestCase(140, "SUM(CHOOSE({1;1},AA1:AA2))", "30")]
    [TestCase(142, "SUM(IF({TRUE;TRUE},AA1:AA2))", "30")]
    [TestCase(144, "SUM(CHOOSE({1,2},AA1:AA2,AA2:AA3))", "80")]
    [TestCase(146, "SUMPRODUCT(CHOOSE({1,2},AA1:AA2,AA2:AA3)*1)", "80")]
    [TestCase(148, "LET(x,CHOOSE({1;1},Z1:Z2),x&\"|\")", "0|")]
    [TestCase(150, "LET(x,IF({TRUE;TRUE},Z1:Z2),x&\"|\")", "0|")]
    [TestCase(152, "IFERROR(CHOOSE({1;1},Z1:Z2),\"e\")", "e")]
    [TestCase(154, "LEN(CHOOSE({1;1},Z1:Z2))", "#VALUE!")]
    [TestCase(156, "SWITCH({1;1},1,Z1:Z2)&\"|\"", "0|")]
    [TestCase(158, "SWITCH({1;1},1,AA:AA)&\"|\"", "10|")]
    [TestCase(160, "IFS({TRUE;TRUE},AA:AA)&\"|\"", "10|")]
    [TestCase(162, "XLOOKUP({1;1},AB1:AB3,AA1:AA3,Z1:Z2)&\"|\"", "10|")]
    [TestCase(164, "CHOOSE(AA1:AA2/10,Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase(166, "CHOOSE({1;1},{7;8})&\"|\"", "7|")]
    [TestCase(6, "SUM(IF({1;0},5,7)*2)", "10")]
    [TestCase(8, "SUM(CHOOSE({1;2},5,7)*2)", "10")]
    [TestCase(10, "SUM(LEN(IF({1;0},5,77)))", "1")]
    [TestCase(12, "SUM(IF({1;0},AA1,7)*2)", "20")]
    [TestCase(14, "SUM(CHOOSE({1;2},AA1,7)*2)", "20")]
    [TestCase(16, "SUM(LEN(CHOOSE({1;2},AA1,7)))", "2")]
    [TestCase(18, "SUM(IF({1;0},{5;6},7)*2)", "10")]
    [TestCase(20, "SUM(IF({1;0},SUM(AA1:AA2),7)*2)", "60")]
    [TestCase(22, "SUM(IF({1;0},AA1:AA2*1,7)*2)", "#VALUE!")]
    [TestCase(24, "SUM(IF({1;0},INDEX(AA:AA,3),7)*2)", "60")]
    [TestCase(26, "SUM(IF({1;0},OFFSET(AA1,0,0,2),7)*2)", "#VALUE!")]
    [TestCase(28, "SUM(CHOOSE({2;1},AA:AA,7)*2)", "14")]
    [TestCase(30, "SUM(IF({FALSE;TRUE},AA:AA,7)*2)", "14")]
    [TestCase(32, "SUM(CHOOSE({1;2},{5;6},AA:AA)*2)", "10")]
    [TestCase(34, "IF({FALSE;TRUE},AA:AA)&\"|\"", "FALSE|")]
    [TestCase(36, "IF({FALSE;TRUE},AA:AA,)&\"|\"", "|")]
    [TestCase(38, "IFERROR(IF({#N/A;TRUE},AA:AA),\"e\")", "e")]
    [TestCase(40, "CHOOSE({1;1},CHOOSE({1;1},Z1:Z2))&\"|\"", "0|")]
    [TestCase(42, "CHOOSE({1;1},CHOOSE({1;1},AA:AA))&\"|\"", "10|")]
    [TestCase(44, "CHOOSE(1,CHOOSE({1;1},AA:AA))&\"|\"", "10|")]
    [TestCase(46, "IF(TRUE,IF({TRUE;TRUE},AA:AA))&\"|\"", "10|")]
    [TestCase(48, "(CHOOSE({1;1},AA:AA))&\"|\"", "480|")]
    [TestCase(50, "LET(x,1,CHOOSE({1;1},AA:AA))&\"|\"", "10|")]
    [TestCase(52, "LET(x,CHOOSE({1;1},AA1:AA2),x)", "10")]
    [TestCase(54, "LET(x,CHOOSE({1;1},AA1:AA2),SUM(x*1))", "10")]
    [TestCase(56, "LET(x,CHOOSE({1;1},AA1:AA2),SUM(IF(TRUE,x)*1))", "10")]
    [TestCase(58, "LAMBDA(x,x&\"|\")(CHOOSE({1;1},AA:AA))", "10|")]
    [TestCase(60, "LAMBDA(x,CHOOSE({1;1},AA:AA))(1)&\"|\"", "10|")]
    [TestCase(62, "LAMBDA(x,CHOOSE({1;1},AA:AA)&\"|\")(1)", "620|")]
    [TestCase(64, "SUM(TRANSPOSE(CHOOSE({1;1},AA1:AA2)))", "#VALUE!")]
    [TestCase(66, "SUM(TRANSPOSE(IF({TRUE;TRUE},AA:AA)))", "660")]
    [TestCase(68, "MATCH(CHOOSE({1;1},AA:AA),AA:AA,0)", "68")]
    [TestCase(70, "SUM(SWITCH({1;2},1,AA1:AA2,2,7)*2)", "34")]
    [TestCase(72, "SUM(IFS({TRUE;FALSE},AA1:AA2,TRUE,7)*2)", "34")]
    [TestCase(74, "SUM(XLOOKUP({1;2},AB1:AB3,AA1:AA3)*2)", "20")]
    [TestCase(76, "SUM(INDEX(AA:AA,{1;2})*2)", "20")]
    [TestCase(6, "LET(x,{1;2},SUM(x*1))", "1")]
    [TestCase(8, "SUM(LET(x,{1;2},x*1))", "1")]
    [TestCase(10, "SUM(LET(x,{1;2},x)*1)", "1")]
    [TestCase(12, "SUM(LET(x,1,{1;2})*1)", "1")]
    [TestCase(14, "LET(x,{1;2},SUM(LEN(x)))", "1")]
    [TestCase(16, "LET(x,{1;2},y,x*1,SUM(y))", "1")]
    [TestCase(18, "LET(x,{1;2},SUM(x+{10;20}))", "32")]
    [TestCase(20, "LET(x,{1;2},SUM(IF(x=1,5,7)))", "5")]
    [TestCase(22, "LET(x,{1;2},SUM(IF(TRUE,x)))", "3")]
    [TestCase(24, "LET(x,{1;2},SUMPRODUCT(x*1))", "3")]
    [TestCase(26, "LET(x,{10;20},SUM(COUNTIF(AA1:AA3,x)))", "1")]
    [TestCase(28, "LET(x,SEQUENCE(3),SUM(x*1))", "1")]
    [TestCase(30, "LET(x,AA1:AA2*1,SUM(x))", "#VALUE!")]
    [TestCase(32, "LET(x,AA:AA,SUM(x*1))", "320")]
    [TestCase(34, "LAMBDA(x,SUM(x*1))({1;2})", "1")]
    [TestCase(36, "LAMBDA(x,x*1)({1;2})", "1")]
    [TestCase(38, "SUM(LAMBDA(x,x)({1;2})*1)", "1")]
    [TestCase(40, "SUM(LAMBDA(x,x*1)({1;2}))", "1")]
    [TestCase(42, "SUM(Arr)", "3")]
    [TestCase(44, "SUM(Arr*1)", "1")]
    [TestCase(46, "SUM(LEN(Arr))", "1")]
    [TestCase(48, "SUM(COUNTIF(AA1:AA3,ArrTen))", "1")]
    [TestCase(50, "SUM(COUNTIF(AA1:AA3,{10;20}))", "2")]
    [TestCase(52, "SUM(ABS(Arr))", "1")]
    [TestCase(54, "SUMPRODUCT(Arr*1)", "3")]
    [TestCase(56, "SUM(Fn(1)*1)", "1")]
    [TestCase(58, "SUM(Calc*1)", "1")]
    [TestCase(62, "SUM(IF({1;0},5,7))", "12")]
    [TestCase(64, "SUM(-IF({1;0},5,7))", "-5")]
    [TestCase(66, "SUM(ABS(IF({1;0},5,7)))", "5")]
    [TestCase(68, "SUMPRODUCT(IF({1;0},5,7)*2)", "24")]
    [TestCase(70, "SUM(IF({1;0},IF({1;0},5,7),7))", "12")]
    [TestCase(72, "SUM(IF(IF({1;0},1,0),5,7))", "5")]
    [TestCase(74, "SUM(IF({1;0}*1,5,7))", "12")]
    [TestCase(76, "SUM(IFERROR(IF({1;0},5,7),0))", "5")]
    [TestCase(78, "SUM(ROUND(CHOOSE({1;2},1.26,2.26),{1;1}))", "2.6")]
    [TestCase(80, "SUM(XLOOKUP({1;2},AB1:AB3,AA1:AA3))", "10")]
    [TestCase(82, "SUM(XLOOKUP({1;2},{1;2;3},{5;6;7})*2)", "10")]
    [TestCase(84, "SUM(LEN(XLOOKUP({1;2},AB1:AB3,AA1:AA3)))", "2")]
    [TestCase(86, "SUM(VLOOKUP({1;2},AB1:AB3,1,FALSE)*2)", "2")]
    [TestCase(88, "SUM(IFS({TRUE;FALSE},5,TRUE,7)*2)", "24")]
    [TestCase(90, "SUM(SWITCH({1;2},1,5,2,7)*2)", "24")]
    [TestCase(92, "SUM(TAKE({1;2;3},2)*2)", "6")]
    [TestCase(94, "SUM(DROP({1;2;3},1)*2)", "10")]
    [TestCase(96, "SUM(TAKE(AA1:AA3,2)*2)", "60")]
    [TestCase(98, "SUM(TRIMRANGE(AA1:AA3)*2)", "#VALUE!")]
    [TestCase(100, "SUM(SORT({2;1})*2)", "6")]
    [TestCase(102, "SUM(FILTER({1;2},{1;1})*2)", "6")]
    [TestCase(104, "SUM(VSTACK(1,2)*2)", "6")]
    [TestCase(106, "SUM(EXPAND({1;2},3,,0)*2)", "6")]
    [TestCase(108, "SUM(SEQUENCE(3)*2)", "12")]
    [TestCase(110, "SUM(TRANSPOSE({1;2})*2)", "6")]
    [TestCase(112, "SUM(INDEX({1;2},0)*2)", "2")]
    [TestCase(114, "SUM(OFFSET(AA1,{0;1},0)*1)", "10")]
    [TestCase(116, "SUM(N(OFFSET(AA1,{0;1},0)))", "30")]
    [TestCase(118, "SUM(INDIRECT({\"AA1\";\"AA2\"})*1)", "10")]
    [TestCase(120, "SUM(MAP({1;2},LAMBDA(x,x))*2)", "6")]
    [TestCase(122, "SUM(GROUPBY({1;2},{3;4},SUM,0,0)*2)", "20")]
    [TestCase(124, "SUM(TEXTSPLIT(\"1,2\",\",\")*2)", "6")]
    [TestCase(128, "IF({TRUE;TRUE},Z:Z)&\"|\"", "|")]
    [TestCase(130, "ISBLANK(IF({TRUE;TRUE},Z:Z))", "TRUE")]
    [TestCase(132, "IF({TRUE;TRUE},Z1)&\"|\"", "0|")]
    [TestCase(134, "ISBLANK(IF({TRUE;TRUE},Z1))", "FALSE")]
    [TestCase(136, "IF({TRUE;TRUE},,Z1)&\"|\"", "0|")]
    [TestCase(138, "IF({TRUE;TRUE},,1)&\"|\"", "0|")]
    [TestCase(140, "IF({FALSE;TRUE},1,)&\"|\"", "0|")]
    [TestCase(142, "IF(TRUE,,1)&\"|\"", "|")]
    [TestCase(144, "CHOOSE({1;1},,AA1)&\"|\"", "0|")]
    [TestCase(146, "CHOOSE({1;1},VSTACK(Z1:Z2),AA1:AA2)&\"|\"", "|")]
    [TestCase(148, "XLOOKUP({1;1},AB1:AB3,Z1:Z3)&\"|\"", "|")]
    [TestCase(150, "XLOOKUP({9;1},AB1:AB3,AA1:AA3,)&\"|\"", "#N/A")]
    [Issue("500")]
    public void Operator_uses_the_first_result_of_a_name_and_of_a_function_that_can_return_a_reference(int row, string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("AA1").InsertData(Enumerable.Range(1, 168).Select(x => new[] { x * 10, x }));
        wb.DefinedNames.Add("Arr", "{1;2}");
        wb.DefinedNames.Add("ArrTen", "{10;20}");
        wb.DefinedNames.Add("Fn", "LAMBDA(x,{1;2})");
        wb.DefinedNames.Add("Calc", "{1;2}*1");
        ws.Cell(row, 4).FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell(row, 4).Value.ToString(CultureInfo.InvariantCulture));
    }

    // Check workbooks have the results of Excel. The formula is in the row 5.
    [TestCase("SUM(TAKE(A1:A3,2)*2)", "60")]
    [TestCase("SUM(DROP(A1:A3,1)*2)", "100")]
    [TestCase("SUM(-TAKE(A1:A3,2))", "-30")]
    [TestCase("SUM(LEN(TAKE(A1:A3,2)))", "4")]
    [TestCase("SUM(LEN(DROP(A1:A3,1)))", "4")]
    [TestCase("SUM(IFS(TRUE,A1:A3)*2)", "120")]
    [TestCase("SUM(SWITCH(1,1,A1:A3)*2)", "120")]
    [TestCase("SUM(XLOOKUP(2,{1,2},A1:B3)*2)", "12")]
    [Issue("509")]
    public void Range_that_a_function_returns_has_all_cells(string formula, string expected)
    {
        Assert.AreEqual(expected, CalculateInRowFive(formula));
    }

    // The results are not recorded. They have the rule of the recorded results. The formula is in the row 5.
    [TestCase("SUM(LEN(TAKE(A1:A6,-3)))", "6")]
    [TestCase("SUM(LEN(IFS(TRUE,A1:A3)))", "6")]
    [TestCase("SUM(LEN(SWITCH(1,1,A1:A3)))", "6")]
    [TestCase("SUM(LEN(XLOOKUP(2,{1,2},A1:B3)))", "3")]
    [TestCase("SUM(IF(TAKE(A1:A3,2)>10,1,3))", "4")]
    [TestCase("SUM(1+(TAKE(A1:A3,2)))", "32")]
    [TestCase("SUM(-TAKE(A1:A3,-2))", "-50")]
    [TestCase("SUM(LEN(TAKE(A1:A3,2)&\"x\"))", "6")]
    [TestCase("SUM(TAKE(A1:A6,3)*2)", "120")]
    [TestCase("SUM(TAKE(A1:A6,1)*2)", "20")]
    [TestCase("SUM(DROP(A1:A3,3)*2)", "#CALC!")]
    [Issue("509")]
    public void Other_ranges_that_a_function_returns_also_have_all_cells(string formula, string expected)
    {
        Assert.AreEqual(expected, CalculateInRowFive(formula));
    }

    // Check workbooks have the results of Excel. The formula is in the row 5. MROUND and EDATE refuse each range with more than one cell.
    [TestCase("SUM(IF(TRUE,TAKE(A1:A3,2))*2)", "#VALUE!")]
    [TestCase("LET(x,TAKE(A1:A3,2),SUM(x*1))", "#VALUE!")]
    [TestCase("SUM(CHOOSE(1,A1:A3)*2)", "#VALUE!")]
    [TestCase("TAKE(A1:A3,2)", "#VALUE!")]
    [TestCase("DROP(A1:A3,1)", "#VALUE!")]
    [TestCase("SUM(EDATE(TAKE(A1:A3,2),1))", "#VALUE!")]
    [TestCase("SUM(MROUND(TAKE(A1:A3,2),2))", "#VALUE!")]
    [TestCase("MATCH(2,B1:B3,TAKE(B1:B3,2))", "#REF!")]
    [Issue("509")]
    public void Range_does_not_have_all_cells_in_other_places(string formula, string expected)
    {
        Assert.AreEqual(expected, CalculateInRowFive(formula));
    }

    // The results are not recorded. The formula is in the row 5, so the implicit intersection gives the cell of this row.
    [TestCase("LET(x,TAKE(A1:A6,-3),SUM(x*2))", "100")]
    [TestCase("SUM(@TAKE(A1:A6,-3))", "50")]
    [TestCase("INDEX(A1:A6,TAKE(B1:B6,5))", "50")]
    [TestCase("VLOOKUP(TAKE(A1:A6,5),A1:B6,2,FALSE)", "5")]
    [TestCase("XLOOKUP(TAKE(A1:A6,5),A1:A6,B1:B6)", "5")]
    [TestCase("SUM(VLOOKUP(20,A1:F3,TAKE(B1:B6,5),FALSE))", "0")]
    [TestCase("SUM(VLOOKUP(20,A1:F3,TAKE(B1:B6,2),FALSE))", "#VALUE!")]
    [TestCase("DSUM(A1:B6,TAKE(B1:B3,2),A1:A2)", "#VALUE!")]
    [Issue("509")]
    public void Range_has_implicit_intersection_in_other_places(string formula, string expected)
    {
        Assert.AreEqual(expected, CalculateInRowFive(formula));
    }

    // An operator for references and a parameter that accepts a range get the range.
    [TestCase("SUM(TAKE(A1:A3,2):A3)", "60")]
    [TestCase("ROWS(TAKE(A1:A3,2))", "2")]
    [Issue("509")]
    public void Result_of_take_stays_a_range(string formula, string expected)
    {
        Assert.AreEqual(expected, CalculateInRowFive(formula));
    }

    private static string CalculateInRowFive(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(1, 6).Select(x => new[] { x * 10, x }));
        ws.Cell("F5").FormulaA1 = formula;
        return ws.Cell("F5").Value.ToString(CultureInfo.InvariantCulture);
    }

    // The formula is in the row 5, so A4:A6 has a cell in this row and Z1:Z2 has not. The cells Z1:Z2 are blank. These results are not
    // recorded.
    [TestCase("CHOOSE({2;1},A4:A6,7)&\"|\"", "7|")]
    [TestCase("IF({\"x\";TRUE},A4:A6)&\"|\"", "#VALUE!")]
    [TestCase("@CHOOSE({1;1},Z1:Z2)", "#VALUE!")]
    [TestCase("@CHOOSE({1;1},A4:A6)", "50")]
    [TestCase("LAMBDA(x,SUM(x))(CHOOSE({1;1},A1:A2))", "30")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),VSTACK(x))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),TAKE(x,2))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),INDEX(x,0))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SWITCH(1,2,3,x))", "40")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SUM(x))", "90")]
    [TestCase("LET(x,CHOOSE({1;1},A4:A5),SUM(TRANSPOSE(x)))", "40")]
    [TestCase("TAKE(CHOOSE({1;1},A4:A5),2)&\"|\"", "40|")]
    [TestCase("IFS(TRUE,CHOOSE({1;1},A4:A5))&\"|\"", "40|")]
    [TestCase("CHOOSE({1;1},Y4:Y6)&\"|\"", "|")]
    [TestCase("ERROR.TYPE(CHOOSE({1;1},LAMBDA(x,x),A1:A2))", "14")]
    [TestCase("SUM(CHOOSE(SEQUENCE(1,65),A:A))", "#NUM!")]
    [TestCase("LET(x,CHOOSE(SEQUENCE(1,65),A:A),ROWS(x))", "#NUM!")]
    [TestCase("CHOOSE(SEQUENCE(1,65),A:A)&\"|\"", "50|")]
    [TestCase("SUM(TRANSPOSE(IF({1;0},5,7)))", "5")]
    [TestCase("SUM(HLOOKUP({1;2},{1,2;3,4},2,FALSE))", "3")]
    [TestCase("SUM(VLOOKUP({1;2},{1,3;2,4},2,FALSE))", "3")]
    [TestCase("SUMPRODUCT(VLOOKUP({1;2},{1,3;2,4},2,FALSE))", "7")]
    [TestCase("SUMPRODUCT(XLOOKUP({1;2},{1;2;3},{5;6;7}))", "11")]
    [TestCase("SUM(XLOOKUP(1,{1;2},{5,6;7,8})*2)", "10")]
    [TestCase("LET(f,IF,SUM(f({1;0},5,7)*2))", "10")]
    [TestCase("LET(x,{1;2},SUM((x)*1))", "1")]
    [TestCase("LET(x,{1;2},SUM(-x))", "-1")]
    [TestCase("LET(x,{1;2},SUM(MAP({1;2},LAMBDA(y,SUM(x*y)))))", "9")]
    [TestCase("CHOOSE(1,Z1:Z2)&\"|\"", "#VALUE!")]
    [TestCase("SINGLE(IF({TRUE;TRUE},A4:A6))", "50")]
    [TestCase("_xlfn.SINGLE(CHOOSE({1;1},Z1:Z2))", "#VALUE!")]
    [TestCase("_xlfn.SINGLE(CHOOSE({1;1},A4:A6))", "50")]
    [TestCase("LET(x,{1;2},SUM(_xlfn.SINGLE(x)))", "1")]
    [TestCase("SINGLE(IF({1;0},5,7))", "5")]
    [TestCase("ISFORMULA(IF({TRUE;TRUE},A4:A6))", "FALSE")]
    [TestCase("SUM(XLOOKUP({99,10},A1:A3,A1:A3,{5,6}))", "11")]
    [TestCase("SUM(XLOOKUP({10,99},A1:A3,A1:A3,{5,6}))", "10")]
    // A blank first result is not an omitted argument.
    [TestCase("LET(x,VSTACK(Z1:Z2),EDATE(x,1))", "31")]
    [TestCase("LET(x,VSTACK(Z1:Z2),ADDRESS(3,2,x))", "#VALUE!")]
    [TestCase("EDATE(IF({FALSE;TRUE},A4:A6,),1)", "31")]
    [TestCase("EDATE(CHOOSE({1;1},VSTACK(Z1:Z2),A1:A2),1)", "31")]
    [TestCase("XLOOKUP(VSTACK(Z1:Z2),A1:A3,A1:A3,\"none\")", "none")]
    [TestCase("LET(x,VSTACK(Z1:Z2),SEQUENCE(x))", "#CALC!")]
    [Issue("500")]
    public void Array_parameter_uses_all_results_and_an_operator_uses_the_first_result(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("A4").Value = 40;
        ws.Cell("A5").Value = 50;
        ws.Cell("A6").Value = 60;
        ws.Cell("F5").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F5").Value.ToString(CultureInfo.InvariantCulture));
    }

    [Test]
    [Issue("500")]
    public void Choose_with_an_array_uses_all_items_of_a_range_in_a_dynamic_array_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);

        // Recorded in a check workbook for Excel for Windows
        ws.Cell("H5").SetDynamicFormulaA1("CHOOSE({1;1},Z1:Z2)&\"|\"");
        Assert.AreEqual("0|", ws.Cell("H5").Value);
        Assert.AreEqual("0|", ws.Cell("H6").Value);
        ws.Cell("F5").SetDynamicFormulaA1("CHOOSE({1;1},A2:A3)&\"|\"");
        Assert.AreEqual("20|", ws.Cell("F5").Value);
        Assert.AreEqual("30|", ws.Cell("F6").Value);
    }

    [TestCase("CHOOSE({1;1},A:A)&\"|\"", "2|")]
    [TestCase("LEN(CHOOSE({1;1},A:A))", "1")]
    [TestCase("SUM(IF({TRUE;FALSE},A:A,7)*2)", "4")]
    [TestCase("IF(FALSE,CHOOSE({1;1},A:A),1)", "1")]
    [TestCase("CHOOSE(2,IF({TRUE;TRUE},A:A),1)", "1")]
    [TestCase("CHOOSE({1;1},A:A)", "2")]
    [Issue("500")]
    public void Choose_with_an_array_does_not_read_the_items_that_the_result_does_not_use(string formula, string expected)
    {
        // An array for the items of the column needs more memory than the limit.
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 10_000 });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(1, 5000));
        ws.Cell("F2").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("F2").Value.ToString(CultureInfo.InvariantCulture));

        ws.Cell("F3").FormulaA1 = "SUM(CHOOSE({1;1},A:A))";
        Assert.Throws<LimitExceededException>(() => _ = ws.Cell("F3").Value);
    }

    [Test]
    [Issue("500")]
    public void Many_nested_calls_of_choose_need_little_stack()
    {
        // The lambdas make 8 000 calls of CHOOSE with the result of the call before. A stack overflow stops the process.
        var formula = $"LET(f,LAMBDA(a,{Repeat("CHOOSE({1;1},")}),g,LAMBDA(a,{Repeat("f(")}),{Repeat("g(").Replace("a)", "A4:A6)", StringComparison.Ordinal)}&\"|\")";
        XLCellValue result = Blank.Value;
        var thread = new Thread(() =>
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("A4").Value = 40;
            ws.Cell("F5").FormulaA1 = formula;
            result = ws.Cell("F5").Value;
        }, 1024 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual("40|", result);

        static string Repeat(string call) => string.Concat(Enumerable.Repeat(call, 20)) + "a" + new string(')', 20);
    }

    [Test]
    [Issue("500")]
    public void Nested_calls_of_choose_with_a_range_in_each_call_need_little_stack()
    {
        // The calculation of the outer array starts the calculation of the inner array.
        var formula = string.Concat(Enumerable.Repeat("CHOOSE({1;1},", 60)) + "A1:A2" + string.Concat(Enumerable.Repeat(",A1:A2)", 60));
        XLCellValue result = Blank.Value;
        var thread = new Thread(() =>
        {
            using var wb = new XLWorkbook();
            var ws = CreateSheet(wb);
            ws.Cell("F5").FormulaA1 = $"SUM({formula})";
            result = ws.Cell("F5").Value;
        }, 1024 * 1024);
        thread.Start();
        thread.Join();
        Assert.AreEqual(30, result);
    }

    [Test]
    [Issue("500")]
    public void Evaluation_without_intersection_of_the_result_gives_all_items_of_the_ranges()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        CollectionAssert.AreEqual(
            new XLCellValue[,] { { 10, "k1" }, { 20, "k2" }, { 30, "k3" } },
            ws.EvaluateFormula("CHOOSE({1,2},$A$1:$A$3,$B$1:$B$3)", "D20").Array);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("CHOOSE({1,2},$A$1:$A$3,$B$1:$B$3)", "D20"));
    }

    // Recorded with different cells
    [TestCase("SUM(OFFSET(A1,{0,1,2},0))", "10")]
    [TestCase("SUM(OFFSET(A1,{0;1},0,2))", "30")]
    [TestCase("SUM(OFFSET(A1,{0,1,2},0)*1)", "10")]
    [TestCase("COUNT(OFFSET(A1,{0,1,2},0))", "1")]
    [TestCase("ISREF(OFFSET(A1,{0;1},0))", "TRUE")]
    [TestCase("SUM(INDEX(A1:A3,{1,2}))", "10")]
    [TestCase("SUM(INDIRECT({\"A1\",\"A2\",\"A3\"}))", "10")]
    [TestCase("SUM(INDIRECT({\"A1:A2\",\"A2:A3\"}))", "30")]
    [Issue("384")]
    public void Function_that_returns_a_reference_uses_only_the_first_item(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Test]
    [Issue("384")]
    public void Range_in_an_argument_of_one_value_is_still_the_cell_of_the_same_row()
    {
        Assert.AreEqual("20", Calculate("SUM(ABS(A1:A3))"));
        Assert.AreEqual("40", Calculate("SUM(ABS(A1:A3)*{1,1})"));
    }

    [Test]
    [Issue("384")]
    public void EvaluateFormula_gives_all_items()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(new XLCellValue[,] { { 1, 2 } }, ws.EvaluateFormula("LEN({\"a\",\"bb\"})").Array);
        Assert.AreEqual(1, ws.Evaluate("LEN({\"a\",\"bb\"})"));
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("D2").FormulaA1 = formula;
        return ws.Cell("D2").Value.ToString(CultureInfo.InvariantCulture);
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { 10, 20, 30 });
        ws.Cell("B1").InsertData(new object[] { "k1", "k2", "k3" });
        return ws;
    }
}
