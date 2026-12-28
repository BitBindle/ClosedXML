using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class GroupedArrayFunctionTests
{
    // The expected values are recorded results of Excel.
    [TestCase("GROUPBY({\"A\";\"B\";\"A\"},{10;20;30},SUM,0,0)", "A|40;B|20")]
    [TestCase("GROUPBY({\"A\";\"B\";\"A\";\"C\"},{10;20;30;40},LAMBDA(v,SUM(v)),0,0)", "A|40;B|20;C|40")]
    [TestCase("GROUPBY({\"A\";\"B\";\"A\"},{10;20;30},SUM,0,0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"A\";\"B\"},{1;2},NOPE_THIS_IS_NOT_A_FUNCTION,0,0,0)", "#NAME?")]
    [TestCase("GROUPBY({\"A\";\"B\"},{1;2},SUM,5,0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"A\";\"B\";\"A\"},{1;2;3},SUM,0,0,0,{TRUE;FALSE;TRUE;TRUE})", "#VALUE!")]
    [TestCase("GROUPBY({\"A\";\"B\"},{1;2},SUM,0,0,0,{FALSE;FALSE})", "#VALUE!")]
    [TestCase("GROUPBY({\"A\",\"x\";\"A\",\"y\";\"B\",\"x\"},{10;20;30},SUM,0,2)", "A|x|10;A|y|20;A||30;B|x|30;B||30;Grand Total||60")]
    [TestCase("GROUPBY({\"a\";\"a\";\"b\"},{1;2;3},SUM)", "a|3;b|3;Total|6")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;2;3;4},SUM,0,0)", "a|6;b|1;c|3")]
    [TestCase("GROUPBY({3;1;2},{1;2;3},SUM,0,0)", "1|2;2|3;3|1")]
    [TestCase("GROUPBY({\"b\";2;TRUE;\"a\";1},{1;2;3;4;5},SUM,0,0)", "1|5;2|2;a|4;b|1;TRUE|3")]
    [TestCase("GROUPBY({\"b\";\"B\";\"a\";\"A\"},{1;2;3;4},SUM,0,0)", "a|7;b|3")]
    [TestCase("GROUPBY({\"b\",\"y\";\"a\",\"z\";\"a\",\"y\"},{1;2;3},SUM,0)", "a|y|3;a|z|2;b|y|1;Total||6")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;5;3;4},SUM,0,0,1)", "a|9;b|1;c|3")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;5;3;4},SUM,0,0,-1)", "c|3;b|1;a|9")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;5;3;4},SUM,0,0,2)", "b|1;c|3;a|9")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;5;3;4},SUM,0,0,-2)", "a|9;c|3;b|1")]
    [TestCase("GROUPBY({\"b\";\"a\";\"c\";\"a\"},{1;5;3;4},SUM,0,0,3)", "#VALUE!")]
    [TestCase("GROUPBY({\"x\",\"b\";\"y\",\"a\";\"x\",\"a\";\"y\",\"b\"},{1;2;3;4},SUM,0,0,{1,-3})", "#VALUE!")]
    [TestCase("GROUPBY({\"x\",\"b\";\"y\",\"a\";\"x\",\"a\";\"y\",\"b\"},{1;2;3;4},SUM,0,0,{-2})", "x|b|1;x|a|3;y|b|4;y|a|2")]
    [TestCase("GROUPBY({\"a\";\"b\";\"a\"},{1;2;3},PERCENTOF,0,1)", "a|0.6666666667;b|0.3333333333;Total|1")]
    [TestCase("GROUPBY({\"a\";\"b\";\"a\"},{1;2;3},LAMBDA(x,y,PERCENTOF(x,y)),0,1)", "a|0.6666666667;b|0.3333333333;Total|1")]
    [TestCase("GROUPBY({\"x\",\"b\";\"y\",\"a\";\"x\",\"a\";\"y\",\"b\"},{1;2;3;4},PERCENTOF,0,2)", "x|a|0.3;x|b|0.1;x||0.4;y|a|0.2;y|b|0.4;y||0.6;Grand Total||1")]
    [TestCase("GROUPBY({\"a\";\"b\";\"a\";\"c\"},{1;2;3;4},PERCENTOF,0,1,,{TRUE;TRUE;TRUE;FALSE})", "a|0.6666666667;b|0.3333333333;Total|1")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},SUM,0,0,,0)", "|X|Y;A|1|;B||2")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},LAMBDA(v,SUM(v)),0,0,,0)", "|X|Y;A|1|;B||2")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},SUM,0,0,0,0)", "#VALUE!")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},NOPE_NAME,0,0,0,0,0)", "#NAME?")]
    [TestCase("PIVOTBY({\"A\"},{\"X\"},{1},SUM,5,0,0,0,0)", "#VALUE!")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},SUM,0,0,0,0,0,{TRUE;FALSE;TRUE})", "#VALUE!")]
    [TestCase("PIVOTBY({\"A\";\"B\"},{\"X\";\"Y\"},{1;2},SUM,0,0,0,0,0,{FALSE;FALSE})", "#VALUE!")]
    [TestCase("PIVOTBY({\"A\",\"P\";\"B\",\"Q\";\"A\",\"P\"},{\"X\";\"Y\";\"X\"},{1;2;3},SUM,0)", "||X|Y|Total;A|P|4||4;B|Q||2|2;Total||4|2|6")]
    [TestCase("PIVOTBY({\"A\";\"B\";\"A\"},{\"X\",\"M\";\"Y\",\"N\";\"X\",\"M\"},{1;2;3},SUM,0)", "|X|Y|Total;|M|N|;A|4||4;B||2|2;Total|4|2|6")]
    [TestCase("PIVOTBY({\"A\";\"B\";\"A\"},{\"X\";\"Y\";\"X\"},{1,10;2,20;3,30},SUM,0)", "|X|X|Y|Y|Total|Total;A|4|40||||;B|||2|20||;Total|4|40|2|20||")]
    [TestCase("PIVOTBY({\"A\",\"P\";\"B\",\"Q\";\"A\",\"P\"},{\"X\",\"M\";\"Y\",\"N\";\"X\",\"M\"},{1,10;2,20;3,30},SUM,0)", "||X|X|Y|Y|Total|Total;||M|M|N|N||;A|P|4|40||||;B|Q|||2|20||;Total||4|40|2|20||")]
    [TestCase("PIVOTBY({\"R1\",\"R2\";\"A\",\"P\";\"B\",\"Q\";\"A\",\"P\"},{\"C\";\"X\";\"Y\";\"X\"},{\"V\";1;2;3},SUM,3)", "||C||;||X|Y|Total;R1|R2|V|V|V;A|P|4||4;B|Q||2|2;Total||4|2|6")]
    [TestCase("PIVOTBY({\"A\",\"x\";\"A\",\"y\";\"B\",\"x\"},{\"X\";\"Y\";\"X\"},{10;20;30},SUM,0,2)", "||X|Y|Total;A|x|10||10;A|y||20|20;A||10|20|30;B|x|30||30;B||30||30;Grand Total||40|20|60")]
    [TestCase("PIVOTBY({\"y\";\"x\";\"y\"},{\"q\";\"p\";\"p\"},{1;2;3},SUM,0,0,,0)", "|p|q;x|2|;y|3|1")]
    [TestCase("PIVOTBY({\"x\";\"y\";\"x\"},{\"p\";\"q\";\"q\"},{1;2;3},SUM,0)", "|p|q|Total;x|1|3|4;y||2|2;Total|1|5|6")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,1)", "|p|q|Total;a||9|9;b|1||1;c|3||3;Total|4|9|13")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,-1)", "|p|q|Total;c|3||3;b|1||1;a||9|9;Total|4|9|13")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,2)", "|p|q|Total;b|1||1;c|3||3;a||9|9;Total|4|9|13")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,-2)", "|p|q|Total;a||9|9;c|3||3;b|1||1;Total|4|9|13")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,3)", "#VALUE!")]
    [TestCase("PIVOTBY({\"x\",\"b\";\"y\",\"a\";\"x\",\"a\";\"y\",\"b\"},{\"p\";\"q\";\"p\";\"q\"},{1;2;3;4},SUM,0,1,{1,-2})", "||p|q|Total;x|b|1||1;x|a|3||3;y|b||4|4;y|a||2|2;Total||4|6|10")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,,1,-1)", "|q|p|Total;a|9||9;b||1|1;c||3|3;Total|9|4|13")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"c\";\"a\"},{\"p\";\"q\";\"p\";\"q\"},{1;5;3;4},SUM,0,1,,1,2)", "|p|q|Total;a||9|9;b|1||1;c|3||3;Total|4|9|13")]
    [TestCase("PIVOTBY({\"a\";\"b\";\"a\"},{\"p\";\"p\";\"q\"},{1;2;3},PERCENTOF)", "|p|q|Total;a|0.3333333333|1|0.6666666667;b|0.6666666667||0.3333333333;Total|1|1|1")]
    [TestCase("PIVOTBY({\"a\";\"b\";\"a\"},{\"p\";\"p\";\"q\"},{1;2;3},LAMBDA(x,y,PERCENTOF(x,y)))", "|p|q|Total;a|0.3333333333|1|0.6666666667;b|0.6666666667||0.3333333333;Total|1|1|1")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},PERCENTOF,0,2,,1,,,)", "||c|d|Total;x|p|0.125|0.7142857143|0.4;x|q||0.2857142857|0.1333333333;x||0.125|1|0.5333333333;y|p|0.375||0.2;y|q|0.5||0.2666666667;y||0.875||0.4666666667;Grand Total||1|1|1")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},PERCENTOF,0,2,,1,,,2)", "||c|d|Total;x|p|0.06666666667|0.3333333333|0.4;x|q||0.1333333333|0.1333333333;x||0.06666666667|0.4666666667|0.5333333333;y|p|0.2||0.2;y|q|0.2666666667||0.2666666667;y||0.4666666667||0.4666666667;Grand Total||0.5333333333|0.4666666667|1")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},PERCENTOF,0,2,,1,,,TRUE)", "||c|d|Total;x|p|0.1666666667|0.8333333333|1;x|q||1|1;x||0.125|0.875|1;y|p|1||1;y|q|1||1;y||1||1;Grand Total||0.5333333333|0.4666666667|1")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,0)", "||c|d|Total;x|p|3|2|5;x|q||2|5;x||3|2|5;y|p|3||5;y|q|3||5;y||3||5;Grand Total||3|2|5")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,1)", "||c|d|Total;x|p|2|2|2;x|q||1|1;x||3|3|3;y|p|1||1;y|q|1||1;y||2||2;Grand Total||5|5|5")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,2)", "||c|d|Total;x|p|5|5|5;x|q||5|5;x||5|5|5;y|p|5||5;y|q|5||5;y||5||5;Grand Total||5|5|5")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,3)", "||c|d|Total;x|p|2|2|2;x|q||1|1;x||3|3|3;y|p|1||1;y|q|1||1;y||2||2;Grand Total||5|5|5")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},LAMBDA(a,b,ROWS(b)),0,2,,1,,,4)", "||c|d|Total;x|p|1|2|3;x|q||2|3;x||3|2|5;y|p|2||2;y|q|2||2;y||3||5;Grand Total||3|2|5")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},SUM,0,2,,1,,,2)", "||c|d|Total;x|p|1|5|6;x|q||2|2;x||1|7|8;y|p|3||3;y|q|4||4;y||7||7;Grand Total||8|7|15")]
    [TestCase("PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;1},SUM,0,1,2,1,,,0)", "||c|d|Total;a|q||2|2;a|z||4|4;b|a|3||3;b|p|5||5;b|q|1||1;Total||9|6|15")]
    [TestCase("PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;1},SUM,0,1,,2,,,0)", "|a|a|a|b|b|b|b|Grand Total;|q|z||a|p|q||;c||||3|5|1|9|9;d|2|4|6|||||6;Total|2|4|6|3|5|1|9|15")]
    [TestCase("PIVOTBY({\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{\"c\";\"d\";\"c\";\"d\";\"c\"},{5;2;3;4;1},SUM,0,2,,1,,,1)", "||c|d|Total;a|q||2|2;a|z||4|4;a|||6|6;b|a|3||3;b|p|5||5;b|q|1||1;b||9||9;Grand Total||9|6|15")]
    [TestCase("PIVOTBY({\"c\";\"d\";\"c\";\"d\";\"c\"},{\"b\",\"p\";\"a\",\"q\";\"b\",\"a\";\"a\",\"z\";\"b\",\"q\"},{5;2;3;4;1},SUM,0,1,,1,2,,1)", "|a|a|b|b|b|Total;|q|z|a|p|q|;c|||3|5|1|9;d|2|4||||6;Total|2|4|3|5|1|15")]
    [TestCase("PIVOTBY({\"A\";\"B\";\"A\"},{\"x\";\"x\";\"y\"},{1;2;3},SUM,0,0,,0,,,1)", "|x|y;A|1|3;B|2|")]
    [TestCase("PIVOTBY({\"A\";\"B\";\"A\"},{\"x\";\"x\";\"y\"},{1;2;3},SUM,0,0,,0,,)", "|x|y;A|1|3;B|2|")]
    [TestCase("PIVOTBY({\"x\",\"p\";\"x\",\"q\";\"y\",\"p\";\"y\",\"q\";\"x\",\"p\"},{\"c\";\"d\";\"c\";\"c\";\"d\"},{1;2;3;4;5},SUM,0,2,3,1)", "||c|d|Total;y|p|3||3;y|q|4||4;y||7||7;x|q||2|2;x|p|1|5|6;x||1|7|8;Grand Total||8|7|15")]
    public void Result_is_same_as_in_Excel(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The expected values are recorded results of Excel.
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},SUM,0,1,,2),3,0)", "a|6|60|3|30||||||||||")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},SUM,0,1,,2),6,0)", "Total|6|60|3|30|||2|20|10|100||||")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},SUM,0,1,,-2),6,0)", "Total|||||6|60|3|30|||2|20|10|100")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},HSTACK(SUM,MAX),0,1,,2),4,0)", "a|6|50|3|30|9|50|||||||9|50")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},HSTACK(SUM,MAX),0,1,,2),7,0)", "Total|6|50|3|30|9|50|2|20|10|60|12|60|21|60")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\";\"b\";\"a\";\"c\"},{\"p\",\"x\";\"q\",\"x\";\"p\",\"y\";\"q\",\"y\";\"p\",\"x\";\"q\",\"y\"},{1,10;2,20;3,30;4,40;5,50;6,60},HSTACK(SUM,MAX),0,1,,-2),7,0)", "Total|21|60|9|50|6|50|3|30|12|60|2|20|10|60")]
    [Issue("382")]
    public void Totals_of_the_columns_depend_on_the_number_of_functions(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The cells: A1:D7 has the headers Year, Category, Sales and Rating, and six rows.
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM)", "Bikes|90;Clothing|120;Total|210")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,3)", "Category|Sales;Bikes|90;Clothing|120;Total|210")]
    [TestCase("GROUPBY(B2:B7,C2:D7,SUM,2)", "Row Field 1|Value 1|Value 2;Bikes|90|9;Clothing|120|12;Total|210|21")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,0,-2)", "Clothing|120;Bikes|90")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,2)", "2023|Bikes|40;2023|Clothing|20;2023||60;2024|Bikes|50;2024|Clothing|100;2024||150;Grand Total||210")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,-2)", "Grand Total||210;2023||60;2023|Bikes|40;2023|Clothing|20;2024||150;2024|Bikes|50;2024|Clothing|100")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,,,1)", "2023|Bikes|40;2023|Clothing|20;2024|Bikes|50;2024|Clothing|100")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,-3,,1)", "2024|Clothing|100;2024|Bikes|50;2023|Bikes|40;2023|Clothing|20")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,-3,,0)", "2024|Clothing|100;2024|Bikes|50;2023|Bikes|40;2023|Clothing|20")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,-2,,1)", "2023|Clothing|20;2024|Clothing|100;2023|Bikes|40;2024|Bikes|50")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,A1:A7=2024)", "Bikes|50;Clothing|100;Total|150")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,TEXTJOIN(\"+\",TRUE,x)),,0)", "Bikes|10+30+50;Clothing|20+40+60")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM)", "|Bikes|Clothing|Total;2023|40|20|60;2024|50|100|150;Total|90|120|210")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM,3)", "|Category||;|Bikes|Clothing|Total;Year|Sales|Sales|Sales;2023|40|20|60;2024|50|100|150;Total|90|120|210")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,PERCENTOF,,0,,0,,,0)", "|Bikes|Clothing;2023|0.4444444444|0.1666666667;2024|0.5555555556|0.8333333333")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,PERCENTOF,,0,,0,,,1)", "|Bikes|Clothing;2023|0.6666666667|0.3333333333;2024|0.3333333333|0.6666666667")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,PERCENTOF,,0,,0,,,2)", "|Bikes|Clothing;2023|0.1904761905|0.09523809524;2024|0.2380952381|0.4761904762")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,PERCENTOF,,0,,0,,,3)", "|Bikes|Clothing;2023|0.6666666667|0.3333333333;2024|0.3333333333|0.6666666667")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,PERCENTOF,,0,,0,,,4)", "|Bikes|Clothing;2023|0.4444444444|0.1666666667;2024|0.5555555556|0.8333333333")]
    // Several functions
    [TestCase("GROUPBY(B1:B7,C1:C7,HSTACK(SUM,LAMBDA(x,MAX(x))))", "|SUM|CUSTOM;Bikes|90|50;Clothing|120|60;Total|210|60")]
    [TestCase("GROUPBY(B1:B7,C1:C7,VSTACK(HSTACK(sum,max),{\"S\",\"M\"}))", "|S|M;Bikes|90|50;Clothing|120|60;Total|210|60")]
    [TestCase("GROUPBY(B1:B7,C1:C7,VSTACK(SUM,D1),3)", "|Rating;Category|Sales;Bikes|90;Clothing|120;Total|210")]
    [TestCase("GROUPBY(B1:B7,C1:D7,HSTACK(SUM,AVERAGE),,0)", "|SUM|AVERAGE;Bikes|90|3;Clothing|120|4")]
    [TestCase("GROUPBY(B1:B7,C1:D7,HSTACK(SUM,AVERAGE,MAX))", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,VSTACK(HSTACK(SUM,MAX),\"S\"))", "|S|#N/A;Bikes|90|50;Clothing|120|60;Total|210|60")]
    [TestCase("GROUPBY(B1:B7,C1:C7,VSTACK(HSTACK(SUM,MAX),A9:B9))", "|0|0;Bikes|90|50;Clothing|120|60;Total|210|60")]
    [TestCase("GROUPBY(B1:B7,C1:C7,VSTACK(SUM,1/0))", "#DIV/0!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,HSTACK(SUM,NotFunction))", "#NAME?")]
    [TestCase(
        "PIVOTBY(A1:A7,B1:B7,C1:C7,HSTACK(SUM,COUNT))",
        "|Bikes|Bikes|Clothing|Clothing|Total|Total;|SUM|COUNT|SUM|COUNT|SUM|COUNT;2023|40|2|20|1|60|3;2024|50|1|100|2|150|3;Total|90|3|120|3|210|6")]
    // The argument with the function
    [TestCase("GROUPBY(B1:B7,C1:C7,NotFunction,9)", "#NAME?")]
    [TestCase("GROUPBY(B1:B7,C1:C7,5)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,\"SUM\")", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,C1:C7)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,PI)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,DATE)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(1))", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,x),,0)", "Bikes|#VALUE!;Clothing|#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,LAMBDA(y,y)),,0)", "Bikes|#CALC!;Clothing|#CALC!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,A2),,0)", "Bikes|#VALUE!;Clothing|#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,A2:A3),,0)", "Bikes|#VALUE!;Clothing|#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,1/(SUM(x)-90)),,0)", "Bikes|#DIV/0!;Clothing|0.03333333333")]
    [TestCase("GROUPBY(B1:B7,C1:C7,LAMBDA(x,9E307*SUM(x)),,0)", "Bikes|#NUM!;Clothing|#NUM!")]
    [TestCase("LET(sum,LAMBDA(x,7),GROUPBY(B1:B7,C1:C7,sum,,0))", "Bikes|7;Clothing|7")]
    [TestCase("LET(f,_xleta.SUM,GROUPBY(B1:B7,C1:C7,f,,0))", "Bikes|90;Clothing|120")]
    [TestCase("LET(f,_xleta.SUM,f(1,2,3))", "6")]
    [TestCase("LET(f,_xleta.ABS,f(1,2))", "#VALUE!")]
    [TestCase("TYPE(_xleta.SUM)", "128")]
    [TestCase("_xleta.SUM", "#CALC!")]
    [TestCase("_xleta.NotFunction", "#NAME?")]
    // The first argument with an error gives the error
    [TestCase("GROUPBY(1/0,NA(),1)", "#DIV/0!")]
    [TestCase("GROUPBY(1/0,1,NA())", "#DIV/0!")]
    [TestCase("GROUPBY(1,1/0,NA())", "#DIV/0!")]
    [TestCase("GROUPBY(1/0,1,1)", "#DIV/0!")]
    [TestCase("GROUPBY(1/0,1,SUM)", "#DIV/0!")]
    [TestCase("PIVOTBY(1,1/0,1,SUM)", "#DIV/0!")]
    [TestCase("PIVOTBY(1/0,1,NA(),1)", "#DIV/0!")]
    // The other arguments
    [TestCase("GROUPBY(B1:B7,C1:C6,SUM)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,4)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,-1)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,NA())", "#N/A")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,2)", "#VALUE!")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,1.5)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,1/0)", "#DIV/0!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,3)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,0)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,\"x\")", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,1/0)", "#DIV/0!")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,{-1,1,2})", "#VALUE!")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,0,{-1,2})", "2024|Bikes|50;2024|Clothing|100;2023|Bikes|40;2023|Clothing|20")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,1/0)", "#DIV/0!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,B1:B7)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,A1:B7)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,A2:A7)", "Bikes|90;Clothing|120;Total|210")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,A2:A6)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,0,,VSTACK(TRUE,{0;0;0;0;1}))", "Bikes|10;Clothing|60")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,1.5)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,0,1.5)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,0,TRUE)", "#VALUE!")]
    // A blank cell below two texts. This result is not recorded.
    [TestCase("GROUPBY(A2:A9,VSTACK({\"u\";\"v\"},A10:A15),COUNTA,,0)", "2023|3;2024|3;0|2")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,A11:A17)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,0,,,2)", "#VALUE!")]
    [TestCase("GROUPBY(A1:B7,C1:C7,SUM,,2,,,1)", "#VALUE!")]
    [TestCase("GROUPBY(B1:B7,C1:C7,SUM,,,,,1/0)", "#DIV/0!")]
    [TestCase("GROUPBY(B1,C1,SUM,3)", "#VALUE!")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM,,,,,,,5)", "#VALUE!")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM,,,,,,,-1)", "#VALUE!")]
    [TestCase("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM,,,,2)", "#VALUE!")]
    // The size of a sheet is the limit
    [TestCase("GROUPBY(SEQUENCE(2,16384),{1;2},SUM)", "#NUM!")]
    [TestCase("PIVOTBY(SEQUENCE(16384),SEQUENCE(16384),SEQUENCE(16384),SUM)", "#NUM!")]
    [TestCase("ROWS(PIVOTBY(SEQUENCE(1048576),1,1,SUM))", "#VALUE!")]
    public void Function_gives_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Test]
    public void Keys_have_order_of_sort()
    {
        // Numbers, texts, logical values, errors, blank cells. Case does not divide a group.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new XLCellValue[] { true, "b", Blank.Value, 5, "B", XLError.NoValueAvailable, "a", -1, false }.Select(x => new[] { x }));
        ws.Cell("B1").InsertData(Enumerable.Range(1, 9).Select(x => new[] { x }));
        ws.Cell("D1").SetDynamicFormulaA1("GROUPBY(A1:A9,B1:B9,SUM,,0)");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("-1|8;5|4;a|7;b|7;FALSE|9;TRUE|1;#N/A|6;0|3", GetText(ws, "D1"));
    }

    [Test]
    public void Full_columns_are_fast()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        var output = wb.AddWorksheet();
        output.Cell("A1").SetDynamicFormulaA1("GROUPBY(Sheet1!B:B,Sheet1!C:C,LAMBDA(x,SUM(x)&\"/\"&ROWS(x)),3)");
        output.Cell("D1").SetDynamicFormulaA1("PIVOTBY(Sheet1!A:A,Sheet1!B:B,Sheet1!C:C,SUM,,,,,,Sheet1!C:C>30)");
        output.Cell("K1").SetDynamicFormulaA1("GROUPBY(Sheet1!A:XFD,Sheet1!A:A,SUM)");
        output.Cell("K3").SetDynamicFormulaA1("COLUMNS(GROUPBY(Sheet1!A:ALL,Sheet1!A:A,SUM))");
        var watch = Stopwatch.StartNew();
        wb.RecalculateAllFormulas();
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));

        // The filter includes the row of the headers, because a text is larger than a number.
        Assert.AreEqual("Category|Sales;Bikes|90/3;Clothing|120/3;0|0/1048569;Total|210/1048575", GetText(output, "A1"));
        Assert.AreEqual("|Bikes|Clothing|Total;2024|50|100|150;Total|50|100|150", GetText(output, "D1"));
        Assert.AreEqual(XLError.NumberInvalid, output.Cell("K1").Value);
        Assert.AreEqual(1001, output.Cell("K3").Value);
        Assert.AreEqual(XLDataType.Number, ws.Cell("C2").DataType);
    }

    [Test]
    public void Percent_of_total_calculates_each_total_once()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("SUM(TAKE(GROUPBY(SEQUENCE(50000),SEQUENCE(50000),PERCENTOF,0,0),,-1))");
        var watch = Stopwatch.StartNew();
        ws.RecalculateAllFormulas();
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
        Assert.That((double)ws.Cell("A1").Value, Is.EqualTo(1).Within(1e-9));
    }

    [TestCase("GROUPBY(SEQUENCE(40000),SEQUENCE(40000),LAMBDA(x,y,SUM(y)))")]
    [TestCase("GROUPBY(SEQUENCE(1000000),SEQUENCE(1000000),SUM)")]
    [TestCase("PIVOTBY(SEQUENCE(40000),0*SEQUENCE(40000),SEQUENCE(40000),LAMBDA(x,y,SUM(y)))")]
    public void Cancellation_stops_function(string formula)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        wb.AddWorksheet().Cell("A1").SetDynamicFormulaA1(formula);
        cts.CancelAfter(TimeSpan.FromMilliseconds(200));
        var watch = Stopwatch.StartNew();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Memory_of_groups_has_limit()
    {
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 5000 });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetFormulaA1("SUM(GROUPBY(B1:B2,C1:C2,SUM))");
        Assert.AreEqual(0, ws.Cell("A1").Value);
        ws.Cell("A2").SetFormulaA1("SUM(GROUPBY(B1:B2000,C1:C2000,SUM,,,,C1:C2000=0))");
        Assert.Throws<LimitExceededException>(() => _ = ws.Cell("A2").Value);
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,MAX),0,0,-2,0)", "||x|y;a|SUM|9|1;a|MAX|9|1;b|SUM|2|20;b|MAX|2|20;c|SUM|5|6;c|MAX|5|6")]
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,MAX),0,0,-2,1)", "||x|y|Total;b|SUM|2|20|22;b|MAX|2|20|20;c|SUM|5|6|11;c|MAX|5|6|6;a|SUM|9|1|10;a|MAX|9|1|9")]
    [TestCase("PIVOTBY({1;2},{3;4},,VSTACK(SUM,MAX),0,0,,0)", "|3|4;1||;2||")]
    [TestCase("GROUPBY({1;2},,VSTACK(SUM,MAX),3,0)", "1;2")]
    [TestCase("DROP(PIVOTBY({\"b\";\"a\";\"a\";\"b\"},{\"y\";\"x\";\"y\";\"x\"},{30;10;40;20},VSTACK(SUM,MAX),0,0,,0),1,2)", "10|40;10|40;20|30;20|30")]
    // The recorded results of two check workbooks for Excel for Windows
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,MAX),0,0)", "a|SUM|1;a|MAX|1;b|SUM|2;b|MAX|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(SUM,1),0,0)", "a|1|1;b|1|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,1),0,0)", "|1;a|1;b|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(1,SUM),0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"k\";\"p\";\"q\"},{\"v1\",\"v2\";1,30;2,5},VSTACK(SUM,MAX),3,0)", "k|||;p|SUM|v1|1;p|MAX|v2|30;q|SUM|v1|2;q|MAX|v2|5")]
    [TestCase("GROUPBY({\"p\";\"q\"},{1,30;2,5},VSTACK(SUM,MAX),2,0)", "Row Field 1|||;p|SUM|Value 1|1;p|MAX|Value 2|30;q|SUM|Value 1|2;q|MAX|Value 2|5")]
    [TestCase("GROUPBY({\"k\";\"p\";\"q\"},{\"v1\",\"v2\";1,30;2,5},VSTACK(SUM,MAX),1,0)", "p|SUM|1;p|MAX|30;q|SUM|2;q|MAX|5")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(LAMBDA(x,MAX(x)),SUM,LAMBDA(x,MIN(x))),0,0)", "|CUSTOM1|SUM|CUSTOM2;a|1|1|1;b|2|2|2")]
    [TestCase("PIVOTBY({\"Reg\";\"a\";\"b\"},{\"Col\",\"Col2\";\"u\",1;\"u\",2},{\"Amt\";5;6},VSTACK(SUM,MIN),3,0,,0)", "||Col, Col2|;||u|u;||1|2;Reg||Amt|Amt;a|SUM|5|;a|MIN|5|;b|SUM||6;b|MIN||6")]
    [TestCase("PIVOTBY({\"Reg\";\"a\";\"b\"},{\"Col\",\"Col2\";\"u\",1;\"u\",2},{\"Amt\",\"Qty\";5,1;6,2},VSTACK(SUM,MIN),3,0,,0)", "|||Col, Col2|;|||u|u;Reg|||1|2;a|SUM|Amt|5|;a|MIN|Qty|1|;b|SUM|Amt||6;b|MIN|Qty||2")]
    [TestCase("PIVOTBY({\"Reg\";\"a\";\"b\"},{\"Col\";\"u\";\"v\"},{\"Amt\",\"Qty\";5,1;6,2},HSTACK(SUM,MIN),3,0,,0)", "|Col|||;|u|u|v|v;|SUM|MIN|SUM|MIN;Reg|Amt|Qty|Amt|Qty;a|5|1||;b|||6|2")]
    [TestCase("PIVOTBY(,,{\"Val\",\"Qty\";10,1;20,2;30,3;40,4},VSTACK(SUM,MAX),3)", "SUM|Val|100;MAX|Qty|4")]
    [TestCase("PIVOTBY({\"Reg\";\"a\";\"b\"},,{\"Val\",\"Qty\";10,1;20,2},VSTACK(SUM,MAX),3,0)", "Reg|||;a|SUM|Val|10;a|MAX|Qty|1;b|SUM|Val|20;b|MAX|Qty|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,MAX))", "a|SUM|1;a|MAX|1;b|SUM|2;b|MAX|2;Total|SUM|3;Total|MAX|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,MAX),2,-1)", "Row Field 1||Value 1;Total|SUM|3;Total|MAX|2;a|SUM|1;a|MAX|1;b|SUM|2;b|MAX|2")]
    [TestCase("GROUPBY({\"a\",\"x\";\"a\",\"y\";\"b\",\"x\"},{1;2;4},VSTACK(SUM,MAX),0,2)", "a|x|SUM|1;a|x|MAX|1;a|y|SUM|2;a|y|MAX|2;a||SUM|3;a||MAX|2;b|x|SUM|4;b|x|MAX|4;b||SUM|4;b||MAX|4;Grand Total||SUM|7;Grand Total||MAX|4")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(VSTACK(SUM,MAX),{\"S\";\"M\"}),0,0)", "a|S|1;a|M|1;b|S|2;b|M|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(VSTACK(SUM,MAX),{\"S\",5;\"M\",6}),0,0,-2)", "b|S|2;b|M|2;a|S|1;a|M|1")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(VSTACK(SUM,MAX),\"S\"),0,0)", "a|S|1;a|#N/A|1;b|S|2;b|#N/A|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(LAMBDA(x,SUM(x)+1),SUM,LAMBDA(x,SUM(x)-1)),0,0)", "a|CUSTOM1|2;a|SUM|1;a|CUSTOM2|0;b|CUSTOM1|3;b|SUM|2;b|CUSTOM2|1")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(MIN,MIN)),0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,MAX),0,0,3)", "#VALUE!")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1,2;3,4},VSTACK(SUM,MAX,MIN),0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(SUM),0,0)", "a|1;b|2")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(1,SUM),0,0)", "#VALUE!")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1,3;2,4},VSTACK(HSTACK(SUM),\"S\"),0,0)", "|S|S;a|1|3;b|2|4")]
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,MAX),0,0,2)", "||x|y|Total;a|SUM|9|1|10;a|MAX|9|1|9;c|SUM|5|6|11;c|MAX|5|6|6;b|SUM|2|20|22;b|MAX|2|20|20")]
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,MAX),0,0,3)", "#VALUE!")]
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,MAX),0,1,,0,-3)", "||y|x;a|SUM|1|9;a|MAX|1|9;b|SUM|20|2;b|MAX|20|2;c|SUM|6|5;c|MAX|6|5;Total|SUM|27|16;Total|MAX|20|9")]
    [TestCase("PIVOTBY(@K,@H,@V,VSTACK(SUM,LAMBDA(x,-MAX(x))),0,1,,0,3)", "||y|x;a|SUM|1|9;a|CUSTOM|-1|-9;b|SUM|20|2;b|CUSTOM|-20|-2;c|SUM|6|5;c|CUSTOM|-6|-5;Total|SUM|27|16;Total|CUSTOM|-20|-9")]
    [TestCase("PIVOTBY(,,{\"Val\";1;2},VSTACK(SUM,MAX),3)", "|Val;SUM|3;MAX|2")]
    [TestCase("PIVOTBY(,{\"Col\";\"u\";\"v\"},{\"A\",\"B\";1,2;3,4},VSTACK(SUM,MAX),3,,,0)", "||Col|;||u|v;SUM|A|1|3;MAX|B|2|4")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},HSTACK(VSTACK(SUM,MAX),VSTACK(MIN,MIN)),0,0)", "#VALUE!")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),1,2)", "S")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(HSTACK(SUM,MAX),HSTACK(\"S\",MIN)),0,0),2,3)", "1")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,LAMBDA(x,SEQUENCE(2))),0,0),1,3)", "1")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,LAMBDA(x,SEQUENCE(2))),0,0),2,2)", "CUSTOM")]
    [TestCase("ERROR.TYPE(ARRAYTOTEXT(GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,LAMBDA(x,SEQUENCE(2))),0,0),1))", "14")]
    [TestCase("GROUPBY({\"a\"},{1,10,100},HSTACK(SUM,\"S\"),0,0)", "a|S|1;a|S|10;a|S|100")]
    [TestCase("GROUPBY({\"a\";\"b\";\"c\"},{1,10;2,20;3,30},HSTACK(SUM,\"S\"),0,0,-3)", "#VALUE!")]
    [TestCase("PIVOTBY(,,{1,10;2,20;3,30},HSTACK(SUM,\"S\"))", "S|6;S|60")]
    [TestCase("PIVOTBY(,{\"a\";\"b\";\"c\"},{1,10;2,20;3,30},HSTACK(SUM,\"S\"),0,,,0)", "|a|b|c;S|1|2|3;S|10|20|30")]
    // This result is not recorded.
    [TestCase("GROUPBY({\"a\";\"b\"},{1;2},VSTACK(SUM,LAMBDA(x,SEQUENCE(2))),0,0)", "a|SUM|1;a|CUSTOM|#VALUE!;b|SUM|2;b|CUSTOM|#VALUE!")]
    // Excel has different results for one function with a text next to it and several columns with values. It starts the results of each
    // line only one row below the start of the previous line. So the results of two lines overlap, and some are missing. This is an error,
    // so ClosedXML keeps all results. The headers of GROUPBY are the same as in Excel. The headers of PIVOTBY are not recorded.
    [TestCase("GROUPBY({\"a\";\"b\"},{1,3;2,4},HSTACK(SUM,\"S\"),0,0)", "a|S|1;a|S|3;b|S|2;b|S|4")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1,10;2,20},HSTACK(SUM,\"S\"),0)", "a|S|1;a|S|10;b|S|2;b|S|20;Total|S|3;Total|S|30")]
    [TestCase("GROUPBY({\"a\";\"b\"},{3,1;1,20},HSTACK(SUM,\"S\"),0,-1,2)", "Total|S|4;Total|S|21;b|S|1;b|S|20;a|S|3;a|S|1")]
    [TestCase("GROUPBY({\"a\";\"b\"},{1,10;2,20},HSTACK(SUM,\"S\"),2,0)", "Row Field 1||Value 1;a|S|1;a|S|10;b|S|2;b|S|20")]
    [TestCase("PIVOTBY({\"a\";\"b\"},{\"u\";\"v\"},{1,3;2,4},HSTACK(SUM,\"S\"),0,0)", "||u|v|Total;a|S|1||1;a|S|3||3;b|S||2|2;b|S||4|4")]
    [TestCase("PIVOTBY({\"a\";\"b\"},{\"u\";\"v\"},{1,3;2,4},HSTACK(SUM,\"S\"),2,0,,0)", "||Column Field 1|;||u|v;Row Field 1||Value 1|Value 1;a|S|1|;a|S|3|;b|S||2;b|S||4")]
    [TestCase("PIVOTBY({\"a\";\"b\";\"c\"},{\"u\";\"v\";\"u\"},{1,10;2,20;3,30},HSTACK(SUM,\"S\"),0)", "||u|v|Total;a|S|1||1;a|S|10||10;b|S||2|2;b|S||20|20;c|S|3||3;c|S|30||30;Total|S|4|2|6;Total|S|40|20|60")]
    [Issue("502")]
    public void Functions_below_each_other_have_a_row_for_each_group(string formula, string expected)
    {
        formula = formula
            .Replace("@K", "{\"a\";\"a\";\"b\";\"b\";\"c\";\"c\"}")
            .Replace("@H", "{\"x\";\"y\";\"x\";\"y\";\"x\";\"y\"}")
            .Replace("@V", "{9;1;2;20;5;6}");
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of two check workbooks for Excel for Windows
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"Col\",5;\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "|Col, 5|")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"Col\",TRUE;\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "|Col, TRUE|")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},HSTACK({\"Col\";\"u\";\"v\"},VSTACK(1/3,1,1)),{\"v\";1;2},SUM,3,0,,0),1,0)", "|Col, 0.333333333333333|")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"Col\",\"\";\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "|Col|")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"\",\"\";\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "||")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{#N/A,#DIV/0!;\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "|#N/A|")]
    [TestCase("TYPE(INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{5;\"u\";\"v\"},{\"v\";1;2},SUM,3,0,,0),1,2))", "2")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"Product\";\"Apples\";\"Pears\"},{\"v\";1;2},SUM,3,0,,-1),1,0)", "||Product|")]
    [TestCase("TAKE(PIVOTBY({\"r\";\"a\";\"b\"},{\"Cat\";\"u\";\"v\"},{\"v\";1;2},SUM,3,0,,0,-2),2)", "||Cat;|v|u")]
    [TestCase("TAKE(PIVOTBY({\"r\";\"a\";\"b\"},{\"Cat\";\"u\";\"v\"},{\"v\";1;2},SUM,3,1,,0,-2),2)", "||Cat;|v|u")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\";\"b\"},{\"\",\"Sub\";\"u\",1;\"u\",2},{\"v\";1;2},SUM,3,0,,0),1,0)", "|Sub|")]
    [TestCase("TAKE(PIVOTBY({\"r\";\"a\";\"b\"},{\"Cat\";\"u\";\"v\"},{\"v\";1;2},SUM,3,1,,0,-1),2)", "|Cat|;|v|u")]
    [TestCase("TAKE(PIVOTBY({\"a\";\"b\"},{\"u\",1;\"v\",2},{1;2},SUM,2,0,,0),1)", "|Column Field 1, Column Field 2|")]
    [TestCase("LEN(INDEX(PIVOTBY({\"r\";\"a\"},HSTACK(VSTACK(REPT(\"p\",32764),\"u\"),{\"q\";\"v\"}),{\"v\";1},SUM,3,0,,0),1,2))", "32767")]
    [TestCase("ERROR.TYPE(INDEX(PIVOTBY({\"r\";\"a\"},HSTACK(VSTACK(REPT(\"p\",32765),\"u\"),{\"q\";\"v\"}),{\"v\";1},SUM,3,0,,0),1,2))", "14")]
    [TestCase("ERROR.TYPE(INDEX(PIVOTBY({\"r\";\"a\"},HSTACK(VSTACK(REPT(\"p\",32766),\"u\"),{\"q\";\"v\"}),{\"v\";1},SUM,3,0,,0),1,2))", "14")]
    [TestCase("INDEX(PIVOTBY({\"r\";\"a\"},HSTACK(VSTACK(REPT(\"p\",32766),\"u\"),{\"q\";\"v\"}),{\"v\";1},SUM,3,0,,0),2,2)", "u")]
    [Issue("502")]
    public void Names_of_the_column_fields_are_one_text_above_the_first_group_in_the_order_of_the_keys(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    [Test]
    public void Result_changes_with_used_cells()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        wb.DefinedNames.Add("Weighted", "LAMBDA(x,SUM(x)*Sheet1!$H$2)");
        ws.Cell("H1").Value = 1;
        ws.Cell("H2").Value = 2;
        ws.Cell("H3").Value = "S";
        ws.Cell("H4").Value = 0;
        ws.Cell("J1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,LAMBDA(x,SUM(x)+H1),,H4)");
        ws.Cell("M1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,Weighted,,0)");
        ws.Cell("P1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,VSTACK(HSTACK(SUM),H3),,0)");
        ws.Cell("S1").SetDynamicFormulaA1("LET(f,LAMBDA(x,SUM(x)-H1),GROUPBY(B1:B7,C1:C7,f,,0))");
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Bikes|91;Clothing|121", GetText(ws, "J1"));
        Assert.AreEqual("Bikes|180;Clothing|240", GetText(ws, "M1"));
        Assert.AreEqual("|S;Bikes|90;Clothing|120", GetText(ws, "P1"));
        Assert.AreEqual("Bikes|89;Clothing|119", GetText(ws, "S1"));

        ws.Cell("H1").Value = 5;
        ws.Cell("H2").Value = 3;
        ws.Cell("H3").Value = "T";
        ws.Cell("B7").Value = "Helmets";
        Assert.IsTrue(ws.Cell("J1").NeedsRecalculation);
        Assert.IsTrue(ws.Cell("M1").NeedsRecalculation);
        Assert.IsTrue(ws.Cell("P1").NeedsRecalculation);
        Assert.IsTrue(ws.Cell("S1").NeedsRecalculation);
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Bikes|95;Clothing|65;Helmets|65", GetText(ws, "J1"));
        Assert.AreEqual("Bikes|270;Clothing|180;Helmets|180", GetText(ws, "M1"));
        Assert.AreEqual("|T;Bikes|90;Clothing|60;Helmets|60", GetText(ws, "P1"));
        Assert.AreEqual("Bikes|85;Clothing|55;Helmets|55", GetText(ws, "S1"));

        ws.Cell("H4").Value = 1;
        Assert.IsTrue(ws.Cell("J1").NeedsRecalculation);
    }

    [Test]
    [Issue("502")]
    public void Functions_below_each_other_change_with_the_cells_that_they_use()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("H1").Value = 1;
        ws.Cell("H2").Value = "S";
        ws.Cell("H3").Value = "T";
        ws.Cell("J1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,VSTACK(SUM,LAMBDA(x,SUM(x)+H1)),,0)");
        ws.Cell("N1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,HSTACK(VSTACK(SUM,MAX),H2:H3),,0)");
        ws.Cell("R1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,HSTACK(VSTACK(SUM,MAX),{\"A\";\"B\"}),,0)");
        wb.DefinedNames.Add("Labels", "Sheet1!$I$1:$I$2");
        ws.Cell("V1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,HSTACK(VSTACK(SUM,MAX),Labels),,0)");
        ws.Cell("Z1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,HSTACK(VSTACK(SUM,MAX),I1:I2&\"x\"),,0)");
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Bikes|SUM|90;Bikes|CUSTOM|91;Clothing|SUM|120;Clothing|CUSTOM|121", GetText(ws, "J1"));
        Assert.AreEqual("Bikes|S|90;Bikes|T|50;Clothing|S|120;Clothing|T|60", GetText(ws, "N1"));

        ws.Cell("H1").Value = 5;
        ws.Cell("H3").Value = "U";
        Assert.IsTrue(ws.Cell("J1").NeedsRecalculation);
        Assert.IsTrue(ws.Cell("N1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("R1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("V1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("Z1").NeedsRecalculation);
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Bikes|SUM|90;Bikes|CUSTOM|95;Clothing|SUM|120;Clothing|CUSTOM|125", GetText(ws, "J1"));
        Assert.AreEqual("Bikes|S|90;Bikes|U|50;Clothing|S|120;Clothing|U|60", GetText(ws, "N1"));

        ws.Cell("I1").Value = "W";
        Assert.IsTrue(ws.Cell("V1").NeedsRecalculation);
        Assert.IsTrue(ws.Cell("Z1").NeedsRecalculation);
    }

    [Test]
    public void Lambda_that_calls_itself_too_deep_is_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.DefinedNames.Add("Endless", "LAMBDA(x,Endless(x)+1)");
        ws.Cell("A1").SetDynamicFormulaA1("GROUPBY({\"a\";\"b\"},{1;2},Endless,0,0)");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("a|#NUM!;b|#NUM!", GetText(ws, "A1"));
    }

    // A function is an argument only with its prefix, but a local name and a defined name stay as they are
    [TestCase("GROUPBY(A1:A2,B1:B2,SUM)", "_xlfn.GROUPBY(A1:A2,B1:B2,_xleta.SUM)")]
    [TestCase("PIVOTBY(A1:A2,B1:B2,C1:C2, percentof )", "_xlfn.PIVOTBY(A1:A2,B1:B2,C1:C2, _xleta.percentof )")]
    [TestCase("GROUPBY(A1:A2,B1:B2,(STDEV.S))", "_xlfn.GROUPBY(A1:A2,B1:B2,(_xleta.STDEV.S))")]
    [TestCase("_xlfn.GROUPBY(A1:A2,B1:B2,_xleta.SUM)", "_xlfn.GROUPBY(A1:A2,B1:B2,_xleta.SUM)")]
    [TestCase("GROUPBY(Sum,Max,Total,Min)", "_xlfn.GROUPBY(Sum,Max,Total,Min)")]
    [TestCase("GROUPBY(A1:A2,B1:B2,Sheet1!SUM)", "_xlfn.GROUPBY(A1:A2,B1:B2,Sheet1!SUM)")]
    [TestCase("GROUPBY(A1:A2,B1:B2,LAMBDA(max,SUM(max)))", "_xlfn.GROUPBY(A1:A2,B1:B2,_xlfn.LAMBDA(_xlpm.max,SUM(_xlpm.max)))")]
    [TestCase("LET(sum,LAMBDA(x,1),GROUPBY(A1:A2,B1:B2,sum))", "_xlfn.LET(_xlpm.sum,_xlfn.LAMBDA(_xlpm.x,1),_xlfn.GROUPBY(A1:A2,B1:B2,_xlpm.sum))")]
    [TestCase(
        "GROUPBY(A1:A2,B1:B2,VSTACK(HSTACK(SUM,MAX),C1:D1))",
        "_xlfn.GROUPBY(A1:A2,B1:B2,_xlfn.VSTACK(_xlfn.HSTACK(_xleta.SUM,_xleta.MAX),C1:D1))")]
    [TestCase("GROUPBY(A1:A2,B1:B2,VSTACK(SUM,MAX))", "_xlfn.GROUPBY(A1:A2,B1:B2,_xlfn.VSTACK(_xleta.SUM,_xleta.MAX))")]
    [TestCase("GROUPBY(HSTACK(SUM,A1),B1,MAX)", "_xlfn.GROUPBY(_xlfn.HSTACK(SUM,A1),B1,_xleta.MAX)")]
    [TestCase("LET(x,Rate,x*2)", "_xlfn.LET(_xlpm.x,Rate,_xlpm.x*2)")]
    [TestCase("LET(x,IF(Count,Rate,Price),x+1)", "_xlfn.LET(_xlpm.x,IF(Count,Rate,Price),_xlpm.x+1)")]
    [TestCase("LET(f,IF(Count,SUM,Total),f(1))", "_xlfn.LET(_xlpm.f,IF(Count,_xleta.SUM,Total),_xlpm.f(1))")]
    [TestCase("LAMBDA(f,f+1)(Rate)", "_xlfn.LAMBDA(_xlpm.f,_xlpm.f+1)(Rate)")]
    [TestCase("LAMBDA(1)(Rate)", "_xlfn.LAMBDA(1)(Rate)")]
    [TestCase("LET(sum,1,f,sum,f(1))", "_xlfn.LET(_xlpm.sum,1,_xlpm.f,_xlpm.sum,_xlpm.f(1))")]
    public void Set_of_formula_adds_prefixes(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E1").FormulaA1 = formula;
        ws.Cell("F1").SetDynamicFormulaA1(formula);
        wb.DefinedNames.Add("Result", AddSheet(formula));
        Assert.AreEqual(expected, ws.Cell("E1").FormulaA1);
        Assert.AreEqual(expected, ws.Cell("F1").FormulaA1);
        Assert.AreEqual(AddSheet(expected), wb.DefinedNames.Single().RefersTo);

        // A defined name needs the sheet of a reference.
        static string AddSheet(string text) => Regex.Replace(text, "[A-D]1(:[A-D][12])?", "Sheet1!$0");
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows, sheet dch9u_functions. @K has the keys and the values.
    [TestCase("SUM(GROUPBY(@K,LAMBDA(x,x)))", "42")]
    [TestCase("COUNT(GROUPBY(@K,LAMBDA(x,x)))", "12")]
    [TestCase("COUNTA(GROUPBY(@K,LAMBDA(x,x)))", "16")]
    [TestCase("MAX(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("MIN(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("AVERAGE(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("PRODUCT(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("SUMSQ(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("MAXA(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("MINA(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("AVERAGEA(GROUPBY(@K,LAMBDA(x,x)))", "#N/A")]
    [TestCase("SUMPRODUCT(GROUPBY(@K,LAMBDA(x,x)))", "0")]
    [TestCase("ROWS(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2))", "3")]
    [TestCase("SUM(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2))", "10")]
    [TestCase("SUM(INDEX(GROUPBY(@K,LAMBDA(x,x)),4,2))", "21")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2)*10", "10")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2)=1", "TRUE")]
    [TestCase("COLUMNS(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2))", "1")]
    [TestCase("SUM(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2),10)", "20")]
    [TestCase("SUM(INDEX(GROUPBY(@K,LAMBDA(x,x)),0,2))", "42")]
    [TestCase("ROWS(INDEX(GROUPBY(@K,LAMBDA(x,x)),0,2))", "4")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,x))*2,1,2)", "2")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,x))*2,1,1)", "#VALUE!")]
    [TestCase("INDEX(ISNUMBER(GROUPBY(@K,LAMBDA(x,x))),1,2)", "TRUE")]
    [TestCase("INDEX(ISNUMBER(GROUPBY(@K,LAMBDA(x,x))),1,1)", "FALSE")]
    [TestCase("ARRAYTOTEXT(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2))", "1, 3, 6")]
    [TestCase("CONCAT(INDEX(GROUPBY(@K,LAMBDA(x,x)),1,2))", "136")]
    [TestCase("SUM(GROUPBY(@K,LAMBDA(x,{7,8}),0,0))", "45")]
    [TestCase("COUNT(GROUPBY(@K,LAMBDA(x,{7,8}),0,0))", "6")]
    [TestCase("COUNTA(GROUPBY(@K,LAMBDA(x,{7,8}),0,0))", "9")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,{7,8}),0,0),1,2)", "7")]
    [TestCase("COLUMNS(INDEX(GROUPBY(@K,LAMBDA(x,{7,8}),0,0),1,2))", "2")]
    [TestCase("INDEX(INDEX(GROUPBY(@K,LAMBDA(x,{7,8}),0,0),1,2),1,2)", "8")]
    [TestCase("INDEX(GROUPBY(@K,LAMBDA(x,{7}),0,0),1,2)", "7")]
    [TestCase("SUM(GROUPBY(@K,LAMBDA(x,{1,#N/A}),0,0))", "#N/A")]
    [TestCase("COUNT(GROUPBY(@K,LAMBDA(x,{1,#N/A}),0,0))", "3")]
    [TestCase("SUM(GROUPBY(@K,LAMBDA(x,{1,\"t\";TRUE,4}),0,0))", "15")]
    [TestCase("COUNTA(GROUPBY(@K,LAMBDA(x,{1,\"t\";TRUE,4}),0,0))", "15")]
    [TestCase("SUM(PIVOTBY({\"a\";\"b\";\"a\"},{\"p\";\"q\";\"q\"},{1;2;3},LAMBDA(x,{7,8}),0,0,,0))", "45")]
    [TestCase("INDEX(PIVOTBY({\"a\";\"b\";\"a\"},{\"p\";\"q\";\"q\"},{1;2;3},LAMBDA(x,{7,8}),0,0,,0),2,2)", "7")]
    [Issue("382")]
    public void Normal_formula_reads_the_array_of_a_group_as_in_Excel(string formula, string expected)
    {
        const string keysAndValues = "{\"East\";\"West\";\"East\";\"north\";\"West\";\"east\"},{1;2;3;4;5;6}";
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = formula.Replace("@K", keysAndValues);
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows.
    [TestCase("PIVOTBY(@K,@H,@V,SUM,0,0,-2,0)", "|x|y;a|9|1;b|2|20;c|5|6")]
    [TestCase("PIVOTBY(@K,@H,@V,SUM,0,0,-2,1)", "|x|y|Total;b|2|20|22;c|5|6|11;a|9|1|10")]
    [TestCase("PIVOTBY(@K,@H,@V,SUM,0,0,-2,-1)", "|Total|x|y;b|22|2|20;c|11|5|6;a|10|9|1")]
    [TestCase("PIVOTBY(@K,@H,@V,SUM,0,1,-2,0)", "|x|y;a|9|1;b|2|20;c|5|6;Total|16|27")]
    [TestCase("PIVOTBY(@K,@H,@V,SUM,0,0,-1,0)", "|x|y;c|5|6;b|2|20;a|9|1")]
    [TestCase("PIVOTBY(@H,@K,@V,SUM,0,0,,0,-2)", "|b|c|a;x|2|5|9;y|20|6|1")]
    [TestCase("PIVOTBY(@K,@H,@V,LAMBDA(x,x),0,0,-2,0)", "|x|y;a|#VALUE!|#VALUE!;b|#VALUE!|#VALUE!;c|#VALUE!|#VALUE!")]
    [TestCase("PIVOTBY(@K,@H,@V,LAMBDA(x,x),0,0,-2,1)", "|x|y|Total;a|#VALUE!|#VALUE!|#VALUE!;c|#VALUE!|#VALUE!|#VALUE!;b|#VALUE!|#VALUE!|#VALUE!")]
    // The regions with their values are not in the source, so the numbers are not recorded. The order of the columns is recorded.
    [TestCase("CHOOSEROWS(PIVOTBY({\"C\";\"B\";\"C\";\"A\"},{\"C\",\"Y\";\"B\",\"X\";\"C\",\"Z\";\"A\",\"X\"},{70;50;5;30},SUM,0,0,,1,-3),1,2)", "|A|B|C|C|Total;|X|X|Y|Z|")]
    [TestCase("CHOOSEROWS(PIVOTBY({\"C\";\"B\";\"C\";\"A\"},{\"C\",\"Y\";\"B\",\"X\";\"C\",\"Z\";\"A\",\"X\"},{70;50;5;30},SUM,0,0,,1,3),1,2)", "|A|B|C|C|Total;|X|X|Z|Y|")]
    [TestCase("CHOOSEROWS(PIVOTBY({\"C\";\"B\";\"C\";\"A\"},{\"C\",\"Y\";\"B\",\"X\";\"C\",\"Z\";\"A\",\"X\"},{70;50;5;30},SUM,0,0,,2,-3),1,2)", "|C|C|C|B|B|A|A|Grand Total;|Y|Z||X||X||")]
    [Issue("382")]
    public void Pivot_sorts_only_by_the_totals_of_the_result(string formula, string expected)
    {
        formula = formula
            .Replace("@K", "{\"a\";\"a\";\"b\";\"b\";\"c\";\"c\"}")
            .Replace("@H", "{\"x\";\"y\";\"x\";\"y\";\"x\";\"y\"}")
            .Replace("@V", "{9;1;2;20;5;6}");
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. @I is an array from the result of GROUPBY. Excel saves these
    // formulas as normal formulas.
    [TestCase("@I", "3")]
    [TestCase("@I*10", "30")]
    [TestCase("SUM(@I)", "16")]
    [TestCase("SUM(@I*10)", "30")]
    [TestCase("ABS(@I)", "3")]
    [TestCase("SUM(ABS(@I))", "3")]
    [TestCase("COUNT(ABS(@I))", "1")]
    [TestCase("SUM(N(@I))", "16")]
    [TestCase("SUM(TRANSPOSE(@I))", "3")]
    [TestCase("COLUMNS(@I)", "3")]
    [TestCase("MATCH(9,@I,0)", "2")]
    [TestCase("SUM(MAP(@I,LAMBDA(v,v)))", "16")]
    [TestCase("CONCAT(@I&\"-\")", "3-")]
    [TestCase("LET(b,@I,SUM(ROUND(b/2,0)))", "2")]
    [TestCase("LET(b,@I,IFNA(b,1))", "3")]
    [TestCase("LET(b,@I,COLUMNS(IFERROR(b,0)))", "1")]
    [TestCase("SUMPRODUCT(IFERROR(@I,0))", "3")]
    [TestCase("ROWS(IFERROR(@I,0))", "1")]
    [TestCase("ROWS(FILTER({1;2},{0;0},@I))", "1")]
    [TestCase("SUMPRODUCT(FILTER({1;2},{0;0},@I))", "3")]
    [TestCase("SUMPRODUCT(@I*2)", "32")]
    [TestCase("LET(q,1,TYPE(@I))", "1")]
    [TestCase("TYPE(INDEX(GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,DROP(GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(y,{7,8}),0,0),0,1)),0,0),1,2))", "64")]
    [TestCase("SUM(TYPE(@I))", "1")]
    [TestCase("LET(b,@I,SUMPRODUCT(TYPE(b)))", "64")]
    [TestCase("LET(b,@I,LET(c,1,SUMPRODUCT(TYPE(b))))", "64")]
    [TestCase("SUMPRODUCT(LET(b,@I,TYPE(b)))", "1")]
    [TestCase("SUMPRODUCT(LET(q,1,TYPE(@I)))", "1")]
    [TestCase("SUMPRODUCT(LET(b,@I,ABS(b)))", "3")]
    [TestCase("SUMPRODUCT(LET(q,1,ABS(@I)))", "3")]
    [TestCase("SUMPRODUCT(LET(q,1,N(@I)))", "16")]
    [TestCase("SUMPRODUCT(N(@I))", "16")]
    [TestCase("ROWS(N(@I))", "1")]
    [TestCase("LET(b,@I,LET(f,TYPE,f(b)))", "64")]
    [TestCase("LAMBDA(v,LET(q,v,TYPE(q)))(@I)", "64")]
    [TestCase("SUMPRODUCT(TRANSPOSE(@I))", "3")]

    [TestCase("INDEX(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),0,1)", "9")]
    [TestCase("COUNTA(INDEX(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),0,1)+0)", "1")]
    [TestCase("SUM(INDEX(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)+0,0,1))", "13")]

    // The recorded formulas have @ in Excel and more rows with the same structure. The file has a normal formula without @.
    [TestCase("COUNT(QUOTIENT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),2))", "2")]
    [TestCase("ISERROR(QUOTIENT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),2))", "FALSE")]
    [TestCase("QUOTIENT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),2)", "4")]
    [TestCase("EOMONTH(INDEX(GROUPBY({\"a\";\"a\"},{7;2},LAMBDA(x,x),0,0),1,2),0)", "31")]

    // This result is not recorded. The operators in LET have the rule of the functions.
    [TestCase("SUMPRODUCT(LET(q,1,@I*2))", "6")]
    [Issue("382")]
    public void Normal_formula_uses_the_first_value_of_the_array_of_a_group(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = formula.Replace("@I", ArrayOfGroup);
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. The operator with SEQUENCE is the reason that Excel saves the
    // formula as an array formula.
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,b)", "3|9|4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,SUM(b*10))", "160")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,b*10)", "30|90|40")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,ABS(b))", "3|9|4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,N(b))", "3|9|4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,TYPE(b))", "64")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,TRANSPOSE(b))", "3;9;4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,SUM(TRANSPOSE(b)))", "16")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,IFERROR(b,0))", "3|9|4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,MAX(b*2))", "18")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,LARGE(b,2))", "4")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,CONCAT(b&\"-\"))", "3-9-4-")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,INDEX(b,1,2))", "9")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,XMATCH(4,b))", "3")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,EDATE(b,1))", "34|40|35")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,CHOOSE(1,b))", "3|9|4")]
    [Issue("382")]
    public void Array_formula_uses_the_complete_array_of_a_group(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula.Replace("@I", ArrayOfGroup)));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. Excel saves these formulas as normal formulas.
    [TestCase("N(@I)", "#VALUE!")]
    [TestCase("T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2))", "#VALUE!")]
    [TestCase("ISTEXT(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "#VALUE!")]
    [TestCase("ISERR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "#VALUE!")]
    [TestCase("ROWS(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "2")]
    [TestCase("TYPE(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "64")]
    [TestCase("LET(b,@I,COUNT(N(b)+0))", "3")]
    [TestCase("N(INDEX(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),0,1))", "#VALUE!")]
    [TestCase("SUM(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))+{1,2})", "32")]
    [TestCase("IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "9")]
    [TestCase("IF(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))>5,\"y\",\"n\")", "y")]
    [TestCase("N(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))))", "#VALUE!")]
    [TestCase("SUM(IFERROR(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),0))", "9")]
    [TestCase("ISERROR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "#VALUE!")]
    [TestCase("ERROR.TYPE(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)))", "#VALUE!")]
    [TestCase("ISERROR(ISERROR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2))))", "#VALUE!")]
    [TestCase("ISERROR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2))&\"\")", "#VALUE!")]
    [TestCase("SUM(--ISERROR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2))))", "0")]
    [TestCase("IFERROR(T(INDEX(GROUPBY({\"p\";\"p\"},{\"u\";\"v\"},LAMBDA(x,x),0,0),1,2)),\"x\")", "u")]
    [TestCase("LAMBDA(x,COUNTA(x))(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "2")]
    [TestCase("SUM(LET(r,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),r))", "9")]
    [TestCase("TYPE(LET(r,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),r))", "1")]
    [TestCase("COUNTA(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))+0)", "1")]
    [TestCase("COUNTA(LET(v,INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),N(v))+0)", "1")]
    [TestCase("LET(v,INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),N(v))", "9")]
    [TestCase("LET(b,@I,z,A1:A2,N(b))", "3")]

    // The recorded results of a check workbook for Excel for Windows
    [TestCase("COUNTA(ABS(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))))", "1")]
    [TestCase("ROWS(ABS(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))))", "2")]
    [TestCase("ROWS(ABS(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "2")]
    [TestCase("INDEX(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))),0,1)", "9")]
    [TestCase("ROWS(IFERROR(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),0))", "2")]
    [TestCase("N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))+INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)*0", "#VALUE!")]
    [TestCase("LET(b,INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),n,N(b),n)", "9")]
    [TestCase("DROP(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),,1)", "3")]
    [TestCase("SORT(DROP(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),,1))", "3")]
    [Issue("382")]
    [Issue("495")]
    public void Cell_of_a_normal_formula_shows_an_error_for_the_items_of_an_array_of_a_group(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var cell = CreateSheet(wb).Cell("K20");
        cell.FormulaA1 = formula.Replace("@I", ArrayOfGroup);
        Assert.AreEqual(expected, cell.Value.ToString(CultureInfo.InvariantCulture));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. The functions of the former Analysis ToolPak have the error in an
    // array formula. The array formula of the other functions shows all items.
    [TestCase("ISEVEN(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))", "#VALUE!")]
    [TestCase("QUOTIENT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),1)", "#VALUE!")]
    [TestCase("COUNTA(QUOTIENT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),1))", "2")]
    [TestCase("EDATE(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),0)", "#VALUE!")]
    [TestCase("ERF(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))", "#VALUE!")]
    [TestCase("CONVERT(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),\"m\",\"m\")", "#VALUE!")]
    [TestCase("SUM(EDATE(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),{0,0}))", "26")]
    [TestCase("LET(b,@I,EDATE(b,1))", "34")]
    [TestCase("LET(b,@I,z,A1:A2,COUNT(QUOTIENT(b,2)))", "3")]
    [TestCase("LET(b,@I,z,SEQUENCE(2)+1,N(b))", "3|9|4")]
    [TestCase("N(INDEX(PIVOTBY({\"a\";\"b\";\"a\"},{\"p\";\"p\";\"p\"},{1;2;3},LAMBDA(x,x+0),0,0,,0),2,2))", "1;3")]
    [TestCase("SWITCH(1,1,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "9;4")]
    [TestCase("IFS(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "9;4")]
    [TestCase("LAMBDA(v,N(v))(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))", "9;4")]
    [TestCase("LAMBDA(x,x)(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))", "9;4")]
    [TestCase("LAMBDA(v,ISEVEN(v))(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))", "FALSE;TRUE")]
    [TestCase("LAMBDA(v,QUOTIENT(v,2))(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))", "4;2")]

    // The recorded results of a check workbook for Excel for Windows
    [TestCase("N(@I)", "3|9|4")]
    [TestCase("COUNTA(ABS(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))))", "2")]
    [TestCase("ROWS(ABS(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)))))", "2")]
    [TestCase("INDEX(IF(TRUE,N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))),0,1)", "9;4")]
    [TestCase("ROWS(IFERROR(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),0))", "2")]
    [TestCase("SUM(IFERROR(N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)),0))", "13")]
    [TestCase("N(INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2))+INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2)*0", "9;4")]
    [TestCase("LET(b,INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),n,N(b),n)", "9;4")]
    [TestCase("LET(b,INDEX(GROUPBY({\"a\";\"a\"},{9;4},LAMBDA(x,x),0,0),1,2),n,N(b),z,SEQUENCE(2)+1,n)", "9;4")]
    [TestCase("DROP(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),,1)", "#VALUE!;#VALUE!")]

    // These results are not recorded.
    [TestCase("N(INDEX(GROUPBY({\"a\";\"a\"},{1;3},LAMBDA(x,-x),0,0),1,2))", "-1;-3")]
    [TestCase("N(INDEX(GROUPBY({\"a\";\"a\"},{1;3},LAMBDA(x,ABS(x)),0,0),1,2))", "1;3")]
    [Issue("382")]
    [Issue("495")]
    public void Array_formula_shows_all_items_of_an_array_of_a_group_or_an_error(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula.Replace("@I", ArrayOfGroup)));
    }

    // The recorded results of a check workbook for Excel for Windows
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM,0,0)", "a|1;b|2")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM)", "a|1;b|2;Total|3")]
    [TestCase("PIVOTBY({\"b\";\"a\";\"b\"},,{1;2;3},SUM,0,1,-2)", "b|4;a|2;Total|6")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},HSTACK(SUM,MAX),0,0)", "|SUM|MAX;a|1|1;b|2|2")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1,3;2,4},SUM,0,0)", "a|1|3;b|2|4")]
    [TestCase("PIVOTBY(,{\"a\";\"b\"},{1;2},SUM)", "a|b|Total;1|2|3")]
    [TestCase("PIVOTBY(,{\"a\";\"b\"},{1;2},SUM,0,0)", "#VALUE!")]
    [TestCase("PIVOTBY(,,{1;2},SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY({1;2},,SUM,1,0)", "2")]
    [TestCase("GROUPBY({1;2},,SUM,0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,SUM)", "1;2;Total")]
    [TestCase("GROUPBY(,{1;2},SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY(,{1;2},SUM)", "3")]
    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows
    [TestCase("GROUPBY({1;2},,HSTACK(SUM,MAX),0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,HSTACK(SUM,MAX),3,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,VSTACK(SUM,MAX),0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,HSTACK(SUM,1),0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,5,0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},IF(TRUE,),SUM,0,0)", "1;2")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,-1)", "2;1")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,2)", "1;2")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,-2)", "1;2")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,3)", "#VALUE!")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,{1,2})", "#VALUE!")]
    [TestCase("GROUPBY({1;2},,SUM,0,0,,{TRUE;FALSE})", "1")]
    [TestCase("GROUPBY({1,3;1,2},,SUM,0,2)", "1|2;1|3;1|;Grand Total|")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM,0,0,,0)", "|3|4;1||;2||")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM)", "|3|4|Total;1|||;2|||;Total|||")]
    [TestCase("PIVOTBY({1;2},{3;4},,HSTACK(SUM,MAX),0,0,,0)", "|3|4;1||;2||")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM,0,0,2,1)", "|3|4|Total;1|||;2|||")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM,0,0,,0,-2)", "|3|4;1||;2||")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM,0,0,,0,-1)", "|4|3;1||;2||")]
    [TestCase("PIVOTBY(,{1;2},,SUM,0)", "1|2|Total")]
    [TestCase("PIVOTBY(,{1;2},,SUM,0,,,0)", "1|2")]
    [TestCase("PIVOTBY({1;2},,,SUM,3)", "1;2;Total")]
    [TestCase("PIVOTBY(,,5,SUM,0)", "5")]
    [TestCase("PIVOTBY(,,,SUM,0)", "#VALUE!")]
    [TestCase("PIVOTBY(1,,1,SUM,0,0,,1,,TRUE)", "#VALUE!")]
    // These results are not recorded.
    [TestCase("PIVOTBY(,,{1;2},SUM)", "3")]
    [TestCase("GROUPBY(,,SUM)", "#VALUE!")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM,0,0,,0)", "#VALUE!")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM,0,0,,2)", "#VALUE!")]
    [TestCase("GROUPBY(,{1,5;2,3},SUM,0,-1,-1)", "3|8")]
    [TestCase("GROUPBY(,{1;2},SUM,0,1,1,,1)", "3")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,,SUM,0,0)", "a;b")]
    [TestCase("PIVOTBY({1;2},{3;4},,SUM,2,0,,0)", "|Column Field 1|;|3|4;Row Field 1||;1||;2||")]
    [TestCase("PIVOTBY(,{\"a\";\"b\"},{1;2},SUM,0,,1)", "#VALUE!")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM,0,,,,1)", "#VALUE!")]
    [TestCase("PIVOTBY({\"a\";\"b\"},,{1;2},SUM,2,0)", "Row Field 1|Value 1;a|1;b|2")]
    [TestCase("GROUPBY({1;2;3},{1;2},SUM)", "#VALUE!")]
    [Issue("495")]
    public void Omitted_fields_or_values_have_no_columns_in_the_result(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of a check workbook for Excel for Windows. Its cells have different values.
    [TestCase("GROUPBY({\"a\";\"b\"},{10;40},LAMBDA(x,A5),0,0)", "a|#VALUE!;b|#VALUE!")]
    [TestCase("GROUPBY({\"a\";\"b\"},{10;40},LAMBDA(x,IF(SUM(x)=10,A5,SUM(x))),0,0)", "a|#VALUE!;b|40")]
    [TestCase("GROUPBY({\"a\";\"b\"},{10;40},LAMBDA(x,INDEX(A2:A5,2)),0,0)", "a|#VALUE!;b|#VALUE!")]
    [TestCase("SUM(GROUPBY({\"a\";\"b\"},{10;40},LAMBDA(x,C3),0,0))", "40")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\"},{10;40},LAMBDA(x,C3),0,0),1,2)", "20")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,HSTACK(x,1)),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|1;#VALUE!|2")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;4},LAMBDA(x,HSTACK(x,1)),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|3")]
    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,HSTACK(4,x)),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|1;#VALUE!|2")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,HSTACK(4,x)),0,0),0,1),{1;2},SUM,0,0,-1)", "#VALUE!|2;#VALUE!|1")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,{4,1},{4;1})),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|2;#VALUE!|1")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,{4,1,1},{4,1})),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|2;#VALUE!|1")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,{4,1},4)),0,0),0,1),{1;2},SUM,0,0)", "4|2;#VALUE!|1")]
    // These results are not recorded.
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,#VALUE!,A1:A2)),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|2;#VALUE!|1")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,A1:A3,A1:A2)),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|3")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,HSTACK(4,x)),0,0),0,1),{1;2},SUM,0,0,-1,,1)", "#VALUE!|2;#VALUE!|1")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\"},{4;5},LAMBDA(x,IF(SUM(x)=4,{#N/A,1},{#DIV/0!,1})),0,0),0,1),{1;2},SUM,0,0)", "#VALUE!|1;#VALUE!|2")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\";\"o\"},{4;5;6},LAMBDA(x,IF(SUM(x)=4,{\"A\",1},IF(SUM(x)=5,{\"a\",1},{\"a\",\"b\"}))),0,0),0,1),{1;2;4},SUM,0,0)", "#VALUE!|3;#VALUE!|4")]
    [TestCase("GROUPBY(DROP(GROUPBY({\"m\";\"n\";\"o\"},{4;5;6},LAMBDA(x,IF(SUM(x)=4,7,IF(SUM(x)=5,{7,1},{7;1}))),0,0),0,1),{1;2;4},SUM,0,0)", "7|1;#VALUE!|4;#VALUE!|2")]
    [Issue("495")]
    public void Reference_or_array_is_an_item_of_the_result_and_a_field(string formula, string expected)
    {
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows
    [TestCase("GROUPBY(@N,1,SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY(@N:@N,1,SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY(IF(TRUE,@N),1,SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY(#N/A,#DIV/0!,SUM,0,0)", "#N/A")]
    [TestCase("GROUPBY(@T:@N,{3;4},SUM,3,0)", "#VALUE!")]
    [TestCase("GROUPBY(@T:@N,{3;4},SUM,0,0)", "a|3;#N/A|4")]
    [TestCase("PIVOTBY(@N,2,1,SUM,0,0)", "#VALUE!")]
    [TestCase("PIVOTBY(2,@N,1,SUM,0,0)", "#VALUE!")]
    [TestCase("GROUPBY({1;2},{3;4},SUM,7,0,,@N)", "#N/A")]
    [TestCase("GROUPBY({1;2},{3;4;5},SUM,0,0,,@N)", "#N/A")]
    [TestCase("GROUPBY({1;2},{3;4},5,0,0,,@N)", "#N/A")]
    [TestCase("GROUPBY(,1,SUM,0,0,,@N)", "#N/A")]
    [TestCase("GROUPBY({1;2},{3;4},SUM,0,0,,@N,1/0)", "#N/A")]
    [TestCase("GROUPBY(1,1,,0,0,,@N)", "#N/A")]
    [TestCase("GROUPBY(1,1,5,1/0,0)", "#DIV/0!")]
    [TestCase("GROUPBY(1,1,SUM,0.5,#N/A)", "#N/A")]
    [TestCase("GROUPBY({1;2},{1;2},SUM,0,0,,{TRUE;#N/A},1/0)", "#DIV/0!")]
    [TestCase("GROUPBY((@T,@N),1,SUM,0,0,,@N)", "#N/A")]
    [TestCase("GROUPBY(1,(@T,@N),SUM,0,0,,@N)", "#VALUE!")]
    [TestCase("GROUPBY(LAMBDA(x,x),1,SUM,0,0)", "#CALC!|1")]
    [TestCase("GROUPBY(1,LAMBDA(x,x),SUM,0,0)", "1|#VALUE!")]
    [TestCase("GROUPBY({1;2},{3;4},SUM,0,0,{#DIV/0!,1})", "#VALUE!")]
    [TestCase("GROUPBY(1,1,SUM,0,0,VSTACK(@N))", "#VALUE!")]
    [TestCase("GROUPBY(1,1,SUM,0,0,@N,1/0)", "#N/A")]
    [TestCase("PIVOTBY({1;2},{3;4},{5;6},SUM,0,0,{1,#DIV/0!},0)", "#VALUE!")]
    [TestCase("PIVOTBY({1;2},{3;4},{5;6},SUM,0,0,9,0,,@N)", "#N/A")]
    [TestCase("PIVOTBY({1;2},{3;4},{5;6},SUM,0,0,,0,,{#N/A;TRUE})", "#VALUE!")]
    [TestCase("GROUPBY({\"g\";\"g\";\"f\";\"f\"},{11;22;33;44},SUM,0,0,,{TRUE})", "f|77;g|33")]
    [TestCase("GROUPBY({\"g\";\"g\";\"f\";\"f\"},{11;22;33;44},SUM,0,0,,{#N/A})", "#VALUE!")]
    [TestCase("GROUPBY({\"g\";\"g\";\"f\";\"f\"},{11;22;33;44},SUM,0,0,,{TRUE;#DIV/0!;TRUE;FALSE})", "#VALUE!")]
    [TestCase("GROUPBY({\"g\";\"g\";\"f\";\"f\"},{11;22;33;44},SUM,0,0,,HSTACK(TRUE,TRUE))", "#VALUE!")]
    [TestCase("GROUPBY({1;2;3;4},{\"h\";\"t\";3;5},SUM,,0,,@T)", "#VALUE!")]
    [TestCase("GROUPBY({1;2;3;4},{\"h\";\"t\";3;5},SUM,,0,{1,#DIV/0!})", "#VALUE!")]
    // These results are not recorded.
    [TestCase("GROUPBY(1,\"x\",COUNTA)", "#VALUE!")]
    [TestCase("GROUPBY({1;2;3},{\"h\";\"t\";3},COUNTA,,0)", "#VALUE!")]
    [TestCase("GROUPBY({1;2;3},{\"h\";\"t\";\"u\"},COUNTA,,0)", "1|1;2|1;3|1")]
    [TestCase("GROUPBY({1;2;3},{1;2;3},SUM,0,0,,{0})", "#VALUE!")]
    [Issue("495")]
    public void Arguments_have_the_errors_of_Excel(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "a";
        ws.Cell("A2").Value = XLError.NoValueAvailable;
        ws.Cell("K20").SetDynamicFormulaA1(formula.Replace("@T", "A1").Replace("@N", "A2"));
        ws.RecalculateAllFormulas();
        Assert.AreEqual(expected, GetText(ws, "K20"));
    }

    private const string ArrayOfGroup = "INDEX(GROUPBY({\"m\";\"n\"},{4;6},LAMBDA(x,{3,9,4}),0,0),1,2)";

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. Excel shows the complete table. Each test reads the order of its
    // keys.
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,HSTACK(25,1),SUM(x))),0,0,2),,1))", "dcba")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{25,1},SUM(x))),0,0,-2),,1))", "abcd")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{25,1},IF(SUM(x)=20,\"z\",IF(SUM(x)=30,TRUE,#N/A)))),0,0,2),,1))", "dcab")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{25,1},IF(SUM(x)=20,\"z\",IF(SUM(x)=30,TRUE,#N/A)))),0,0,-2),,1))", "bacd")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,1},IF(SUM(x)=20,{5;1},IF(SUM(x)=30,{5,1,1},{5})))),0,0,2),,1))", "bdac")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,1},IF(SUM(x)=20,{5;1},IF(SUM(x)=30,{5,1,1},{5})))),0,0,-2),,1))", "cadb")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,3},IF(SUM(x)=20,{5;2},IF(SUM(x)=30,{5,1,1},{4,9,9})))),0,0,2),,1))", "bdca")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{\"b\",3},IF(SUM(x)=20,{5,2},IF(SUM(x)=30,{TRUE,1},{#N/A,9})))),0,0,2),,1))", "dacb")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,1;0,1},IF(SUM(x)=20,{5;1},IF(SUM(x)=30,{5,1},{5;0;9})))),0,0,2),,1))", "bdca")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,A1:A2,SUM(x))),0,0,2),,1))", "dcba")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,A1:A2,SUM(x))),0,0,-2),,1))", "abcd")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{25,1},IF(SUM(x)=40,A1:A2,SUM(x)))),0,0,-2),,1))", "bacd")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,A1:A2,IF(SUM(x)=40,{25,1},SUM(x)))),0,0,-2),,1))", "abcd")]
    [TestCase("CONCAT(TAKE(GROUPBY(@S,LAMBDA(x,x),0,0,-2),,1))", "acb")]
    [TestCase("CONCAT(TAKE(GROUPBY(@S,LAMBDA(x,x),0,0,2),,1))", "bca")]
    [TestCase("CONCAT(TAKE(GROUPBY(@S,LAMBDA(x,x),0,0,-1),,1))", "cba")]
    // These results are not recorded.
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,6},IF(SUM(x)=20,{5;6},{5,6}))),0,0,2),,1))", "dabc")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,{5,6},IF(SUM(x)=20,A9:B9,IF(SUM(x)=30,A20:B21,#N/A)))),0,0,2),,1))", "acdb")]
    [TestCase("CONCAT(TAKE(GROUPBY(@H,LAMBDA(x,IF(SUM(x)=10,HSTACK(5,A20),IF(SUM(x)=20,{5,9},{5}))),0,0,-2),,1))", "adbc")]
    [Issue("382")]
    public void Arrays_of_the_groups_have_the_order_of_Excel(string formula, string expected)
    {
        formula = formula
            .Replace("@H", "{\"a\";\"b\";\"c\";\"d\"},{10;40;30;20}")
            .Replace("@S", "{\"a\";\"a\";\"b\";\"b\";\"c\";\"c\"},{9;1;2;20;5;6}");
        Assert.AreEqual(expected, Calculate(formula));
    }

    // The recorded results of DnaCalc/DnaCalc for Excel 16 for Windows. @X and @G are results of GROUPBY.
    [TestCase("@G", "a|#VALUE!;b|#VALUE!")]
    [TestCase("@G*2", "#VALUE!|#VALUE!;#VALUE!|#VALUE!")]
    [TestCase("ISNUMBER(@G)", "FALSE|TRUE;FALSE|TRUE")]
    [TestCase("SUM(@G)", "30")]
    [TestCase("COUNT(@X)", "3")]
    [TestCase("MAX(@X)", "#N/A")]
    [TestCase("N(GROUPBY({\"a\";\"a\";\"b\"},{5;2;3},LAMBDA(x,x),0,0))", "0|5;0|3")]
    [TestCase("T(GROUPBY({\"p\";\"p\";\"q\"},{\"u\";\"v\";\"w\"},LAMBDA(x,x),0,0))", "p|u;q|w")]
    [TestCase("ISEVEN(GROUPBY({\"a\";\"a\";\"b\"},{1;2;3},LAMBDA(x,x),0,0))", "#VALUE!|FALSE;#VALUE!|FALSE")]
    [TestCase("ISODD(GROUPBY({\"a\";\"a\";\"b\"},{1;2;3},LAMBDA(x,x),0,0))", "#VALUE!|TRUE;#VALUE!|TRUE")]
    [TestCase("PERCENTOF(GROUPBY({\"a\";\"a\";\"b\"},{5;2;3},LAMBDA(x,x),0,0),{1,2,7})", "1")]
    [TestCase("MIN(@X,VSTACK(1,1/0))", "#DIV/0!")]
    [TestCase("MIN(VSTACK(1,1/0),@X)", "#DIV/0!")]
    [TestCase("PRODUCT(1/0,@X)", "#DIV/0!")]
    [TestCase("MAX(@X,1/0)", "#DIV/0!")]
    [TestCase("VAR(@X,VSTACK(1,1/0))", "#DIV/0!")]
    [TestCase("AVERAGEA(@X,\"x\")", "#VALUE!")]
    [TestCase("KURT(@X)", "#N/A")]
    [TestCase("NPV(0.1,@X)", "#N/A")]
    [TestCase("Z.TEST(@X,1)", "#N/A")]
    [TestCase("STDEVP(@X)", "#N/A")]
    [TestCase("MODE(@X)", "#N/A")]
    [TestCase("LARGE(@X,1)", "#N/A")]
    [TestCase("SMALL(VSTACK(@X,HSTACK(1/0,1)),1)", "#DIV/0!")]
    [TestCase("FREQUENCY(@X,{1;2})", "#N/A")]
    [TestCase("FREQUENCY({1;2;3},VSTACK(-1,@X,5))", "0;3")]
    [TestCase("FREQUENCY({1;2;3},VSTACK(@X,2))", "0;3")]
    [TestCase("AGGREGATE(14,6,@X,1)", "#N/A")]
    [TestCase("AGGREGATE(16,6,@X,0.5)", "#N/A")]
    [TestCase("AGGREGATE(14,4,VSTACK(@X,HSTACK(1/0,1)),1)", "#DIV/0!")]
    [TestCase("COVAR(GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0),{1,2;3,4})", "#NUM!")]
    [TestCase("COVAR({1,2;3,4},GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0))", "#DIV/0!")]
    [TestCase("CORREL({1,2;3,4},GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0))", "#DIV/0!")]
    [TestCase("SLOPE({1,2;3,4},GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0))", "#DIV/0!")]
    [TestCase("STEYX({1,2;3,4},GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0))", "#DIV/0!")]
    [TestCase("FORECAST(2,{1,2;3,4},GROUPBY({\"a\";\"b\"},{1;2},LAMBDA(x,x),0,0))", "#DIV/0!")]
    [TestCase("T.TEST({1;2;4},GROUPBY({\"a\";\"a\";\"b\"},{1;2;3},LAMBDA(x,x),0,0),2,3)", "#NUM!")]
    [TestCase("AND(@X)", "#N/A")]
    [TestCase("OR(@X,{FALSE,#DIV/0!})", "#N/A")]
    [TestCase("OR({FALSE,#DIV/0!},@X)", "#DIV/0!")]
    [TestCase("OR(@X,1/0)", "#DIV/0!")]
    // Excel 16 for Windows also has an error for these formulas. The type of the error is not recorded.
    [TestCase("ARRAYTOTEXT(@G)", "#CALC!")]
    [TestCase("ARRAYTOTEXT(GROUPBY({1;1;2},{1;2;3},TRANSPOSE,0,0))", "#CALC!")]
    [TestCase("ARRAYTOTEXT(GROUPBY({1;1;2},{1;2;3},SORT,0,0))", "#CALC!")]
    // These results are not recorded. Excel saves some of these formulas as normal formulas.
    [TestCase("INDEX(@G,1,2)", "7|8")]
    [TestCase("INDEX(GROUPBY({1;1;2},{1;2;3},TRANSPOSE,0,0),1,2)", "1|2")]
    [TestCase("INDEX(GROUPBY({1;1;2},{1;2;3},LAMBDA(x,A1:B2),0,0),1,2)", "Year|Category;2023|Bikes")]
    [TestCase("SUM(GROUPBY({1;1;2},{1;2;3},LAMBDA(x,C2:C7),0,0))", "23")]
    [TestCase("SUM(GROUPBY({1;1;2},{1;2;3},LAMBDA(x,VSTACK(@G,HSTACK(0,1))),0,0))", "65")]
    [TestCase("SUM(INDEX(@G,1,2))", "15")]
    [TestCase("XOR(@X)", "#N/A")]
    [TestCase("MEDIAN(@G)", "#N/A")]
    [TestCase("PERCENTILE(@G,0.5)", "#N/A")]
    [TestCase("TRIMMEAN(@G,1/0)", "#DIV/0!")]
    [TestCase("MAX(@X,C1:C7)", "#N/A")]
    [TestCase("MAX(DROP(@G,,-1))", "0")]
    [TestCase("INDEX(TRANSPOSE(@G),2,1)", "7|8")]
    [TestCase("INDEX(VSTACK(9,@G),2,2)", "7|8")]
    [TestCase("TOCOL(@G,2)", "a;#VALUE!;b;#VALUE!")]
    [TestCase("VLOOKUP(\"b\",@G,2,FALSE)", "7|8")]
    [TestCase("XLOOKUP(\"b\",{\"a\";\"b\"},DROP(@G,,1))", "#VALUE!")]
    [TestCase("MAP(@G,LAMBDA(x,x))", "#CALC!")]
    [TestCase("MAP(DROP(@G,,1),LAMBDA(x,SUM(x)))", "15;15")]
    [TestCase("@INDEX(@G,1,2)", "7")]
    [TestCase("@DROP(@G,,1)", "7")]
    [TestCase("SINGLE(DROP(@G,,1))", "7")]
    [TestCase("INDEX(GROUPBY({\"a\";\"b\";\"a\"},{1;2;3},LAMBDA(x,{7,8}),0,1,-2),3,2)", "7|8")]
    [TestCase("INDEX(PIVOTBY({1;1;2},{\"x\";\"y\";\"y\"},{1;2;3},LAMBDA(x,HSTACK(SUM(x),9)),0,0,,0),2,3)", "2|9")]
    [TestCase("INDEX(LAMBDA(f,f(f,@G,150))(LAMBDA(f,a,n,IF(n=0,a,f(f,TRANSPOSE(a),n-1)))),1,2)", "7|8")]
    [TestCase("SUM(REDUCE(1,SEQUENCE(20000),LAMBDA(a,b,GROUPBY(1,1,LAMBDA(x,a),0,0))))", "20001")]
    [TestCase("SUM(REDUCE(1,SEQUENCE(28),LAMBDA(a,b,GROUPBY(\"\",1,LAMBDA(x,HSTACK(a,a)),0,0))))", "#NUM!")]
    [Issue("382")]
    public void Function_can_return_an_array_for_a_group(string formula, string expected)
    {
        formula = formula
            .Replace("@G", "GROUPBY({\"a\";\"b\";\"a\"},{1;2;3},LAMBDA(x,{7,8}),0,0)")
            .Replace("@X", "GROUPBY({\"a\";\"b\";\"a\"},{1;2;3},LAMBDA(x,x),0,0)");
        Assert.AreEqual(expected, Calculate(formula));
    }

    [TestCase("GROUPBY(A1:A7,C1:C7,SUM,,0)")]
    [TestCase("GROUPBY(A1:A7,C1:C7,SUM)", XLCalculationRecordKind.LocaleOperation)]
    [TestCase("GROUPBY(A2:A7,C2:C7,SUM,2,0)", XLCalculationRecordKind.LocaleOperation)]
    [TestCase("GROUPBY(A1:A7,C1:C7,VSTACK(SUM,MAX),,0)")]
    [TestCase("ROWS(GROUPBY(DROP(GROUPBY({1;2},{4;5},LAMBDA(x,{\"ı\",1}),0,0),0,1),{1;2},SUM,0,0))", XLCalculationRecordKind.LocaleOperation)]
    [TestCase("GROUPBY(A1:A7,C1:C7,HSTACK(SUM,1),,0)")]
    [TestCase("GROUPBY(A1:A7,,VSTACK(SUM,MAX),,0)")]
    [TestCase("PIVOTBY(A1:A7,A1:A7,,SUM,3,0,,0)", XLCalculationRecordKind.EngineDifference)]
    [TestCase("GROUPBY(A1:A7,C1:D7,HSTACK(SUM,1),,0)", XLCalculationRecordKind.EngineDifference)]
    [TestCase("PIVOTBY(A1:A7,A1:A7,C1:D7,HSTACK(SUM,1),,0,,0)", XLCalculationRecordKind.EngineDifference)]
    [TestCase("GROUPBY(A1:A7,C1:D7,VSTACK(SUM,1),,0)")]
    [TestCase("GROUPBY(A2,C2:D2,HSTACK(SUM,1),0,0)")]
    [TestCase("GROUPBY(A1:A7,C1:D7,HSTACK(PI,1),,0)")]
    [TestCase("GROUPBY(A1:A7,C1:C7,LAMBDA(x,{7,8}),,0)")]
    public void Possible_difference_to_Excel_has_record(string formula, params object[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("F1").SetDynamicFormulaA1(formula);
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);
        CollectionAssert.AreEqual(expected, records.Select(x => x.Kind));
    }

    [Test]
    public void Evaluate_uses_function_as_argument()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        Assert.AreEqual(420, ws.Evaluate("SUM(GROUPBY(B1:B7,C1:C7,SUM))"));
    }

    [Test]
    public void Function_as_argument_stays_after_change_of_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("F1").FormulaA1 = "SUM(GROUPBY(B1:B7,C1:C7,HSTACK(SUM,MAX),,0))";
        ws.Row(1).InsertRowsAbove(1);
        ws.Column(1).InsertColumnsBefore(1);
        Assert.AreEqual("SUM(_xlfn.GROUPBY(C2:C8,D2:D8,_xlfn.HSTACK(_xleta.SUM,_xleta.MAX),,0))", ws.Cell("G2").FormulaA1);
        Assert.AreEqual(320, ws.Cell("G2").Value);

        using var other = new XLWorkbook();
        var copy = ws.CopyTo(other, "Copy");
        copy.Cell("D3").Value = 110;
        Assert.AreEqual(480, copy.Cell("G2").Value);
        Assert.AreEqual(0, other.DefinedNames.Count());
    }

    [Test]
    public void Saved_formula_has_prefixes_and_loads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb);
            ws.Cell("F1").FormulaA1 = "SUM(GROUPBY(B1:B7,C1:C7,SUM,,0))";
            ws.Range("F2:F3").FormulaArrayA1 = "TAKE(GROUPBY(B1:B7,C1:C7,LAMBDA(x,MAX(x)),,0),,-1)";
            ws.Cell("H1").SetDynamicFormulaA1("GROUPBY(B1:B7,C1:C7,HSTACK(SUM,PERCENTOF))");
            ws.Cell("H9").SetDynamicFormulaA1("PIVOTBY(A1:A7,B1:B7,C1:C7,SUM)");
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true, ValidatePackage = true });
        }

        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true))
        using (var reader = new StreamReader(archive.GetEntry("xl/worksheets/sheet1.xml")!.Open()))
        {
            var xml = reader.ReadToEnd();
            StringAssert.Contains("SUM(_xlfn.GROUPBY(B1:B7,C1:C7,_xleta.SUM,,0))", xml);
            StringAssert.Contains("_xlfn.TAKE(_xlfn.GROUPBY(B1:B7,C1:C7,_xlfn.LAMBDA(_xlpm.x,MAX(_xlpm.x)),,0),,-1)", xml);
            StringAssert.Contains("_xlfn.GROUPBY(B1:B7,C1:C7,_xlfn.HSTACK(_xleta.SUM,_xleta.PERCENTOF))", xml);
            StringAssert.Contains("_xlfn.PIVOTBY(A1:A7,B1:B7,C1:C7,_xleta.SUM)", xml);
        }

        stream.Position = 0;
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            ws.Cell("C2").Value = 110;
            wb.RecalculateAllFormulas();
            Assert.AreEqual(310, ws.Cell("F1").Value);
            Assert.AreEqual(110, ws.Cell("F2").Value);
            Assert.AreEqual(60, ws.Cell("F3").Value);
            Assert.AreEqual("|SUM|PERCENTOF;Bikes|190|0.6129032258;Clothing|120|0.3870967742;Total|310|1", GetText(ws, "H1"));
            Assert.AreEqual("|Bikes|Clothing|Total;2023|140|20|160;2024|50|100|150;Total|190|120|310", GetText(ws, "H9"));
        }
    }

    private static string Calculate(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb);
        ws.Cell("K20").SetDynamicFormulaA1(formula);
        ws.RecalculateAllFormulas();
        return GetText(ws, "K20");
    }

    private static IXLWorksheet CreateSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new[]
        {
            new object[] { "Year", "Category", "Sales", "Rating" },
            new object[] { 2023, "Bikes", 10, 1 },
            new object[] { 2023, "Clothing", 20, 2 },
            new object[] { 2023, "Bikes", 30, 3 },
            new object[] { 2024, "Clothing", 40, 4 },
            new object[] { 2024, "Bikes", 50, 5 },
            new object[] { 2024, "Clothing", 60, 6 }
        });
        return ws;
    }

    /// <summary>
    /// Get the values of a spilled range. The separator of the columns is <c>|</c>, and the separator of the rows is <c>;</c>.
    /// </summary>
    private static string GetText(IXLWorksheet ws, string cell)
    {
        var first = ws.Cell(cell);
        var (height, width) = (1, 1);
        while (!first.CellBelow(height).Value.IsBlank)
            height++;

        while (Enumerable.Range(0, height).Any(row => !first.CellBelow(row).CellRight(width).Value.IsBlank))
            width++;

        var rows = Enumerable.Range(0, height).Select(row => string.Join("|", Enumerable.Range(0, width).Select(column => ToText(first.CellBelow(row).CellRight(column).Value))));
        return string.Join(";", rows);
    }

    private static string ToText(XLCellValue value)
    {
        return value.IsNumber ? value.GetNumber().ToString("G10", CultureInfo.InvariantCulture) : value.ToString(CultureInfo.InvariantCulture);
    }
}
