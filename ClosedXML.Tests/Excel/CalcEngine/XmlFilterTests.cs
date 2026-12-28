using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for <c>FILTERXML</c>. The results of Excel 365 for Windows are the source of the expected values, unless a
/// comment gives a different source.
/// </summary>
[TestFixture]
[Issue("20")]
[SetCulture("en-US")]
public class XmlFilterTests
{
    // Values
    [TestCase("<r><a>hello</a></r>", "//a", "hello")]
    [TestCase("<r><a>1</a><a>2</a><a>3</a></r>", "//a", "1;2;3")]
    [TestCase("<r><a>alpha</a><a>beta</a></r>", "//a", "alpha;beta")]
    [TestCase("<r><a>  spaced  </a></r>", "//a", "spaced")]
    [TestCase("<r><a>1<b>2</b>3</a></r>", "//a", "13")]
    [TestCase("<r><a>&#65;</a><a>&#x4E2D;</a><a>a &lt; b</a><a>AT&amp;T</a></r>", "//a", "A;中;a < b;AT&T")]
    [TestCase("<r><a><![CDATA[<x>literal</x>]]></a></r>", "//a", "<x>literal</x>")]
    [TestCase("<?xml version=\"1.0\" encoding=\"UTF-8\"?><r><a>v</a></r>", "//a", "v")]
    [TestCase("<r>top</r>", "/r", "top")]
    [TestCase("<r><b><c>deep</c></b></r>", "/r/b/c", "deep")]
    // Attributes
    [TestCase("<r><a id=\"x\"/><a id=\"y\"/></r>", "//a/@id", "x;y")]
    [TestCase("<r><a id=\"99\">value</a></r>", "//a/@id", "99")]
    [TestCase("<r a=\"can't\"/>", "//@a", "can't")]
    // Predicates
    [TestCase("<r><a id=\"1\">first</a><a id=\"2\">second</a></r>", "//a[@id='2']", "second")]
    [TestCase("<r><a>3</a><a>10</a><a>7</a></r>", "//a[. > 5]", "10;7")]
    [TestCase("<r><a>apple</a><a>banana</a><a>apricot</a></r>", "//a[contains(.,'ap')]", "apple;apricot")]
    [TestCase("<r><a>foo</a><a>bar</a></r>", "//a[starts-with(.,'b')]", "bar")]
    [TestCase("<r><a>x</a><a>y</a><a>z</a></r>", "(//a)[last()]", "z")]
    [TestCase("<r><a>x</a><a>y</a><a>z</a></r>", "//a[position()<=2]", "x;y")]
    // Namespaces
    [TestCase("<r xmlns:ns=\"http://example.com\"><ns:a>v</ns:a></r>", "//ns:a", "v")]
    [TestCase("<r xmlns:ns=\"http://example.com\"><ns:a>v</ns:a></r>", "//*[local-name()='a']", "v")]
    [TestCase("<r xmlns=\"http://example.com\"><a>v</a></r>", "//a", "v")]
    [TestCase("<r xmlns=\"http://example.com\"><a>v</a></r>", "//*[local-name()='a']", "v")]
    // Errors
    [TestCase("", "//a", "#VALUE!")]
    [TestCase("not xml at all", "//a", "#VALUE!")]
    [TestCase("<r><a></r>", "//a", "#VALUE!")]
    [TestCase("<r><a/></r>", "", "#VALUE!")]
    [TestCase("<r><a/></r>", "//a[", "#VALUE!")]
    [TestCase("<r><a/></r>", "///", "#VALUE!")]
    [TestCase("<r><a>1</a></r>", "//b", "#VALUE!")]
    [TestCase("<r><a/></r>", "//a", "#VALUE!")]
    [TestCase("<r><a/><a/></r>", "count(//a)", "#VALUE!")]
    [TestCase("<r><a>v</a></r>", "string(//a)", "#VALUE!")]
    [TestCase("<r/>", "true()", "#VALUE!")]
    [TestCase("<r><a>1</a></r>", "//a[matches(.,'1')]", "#VALUE!")]
    [TestCase("<r><!--note--><a>v</a></r>", "//comment()", "#VALUE!")]
    [TestCase("<r><?stylesheet href=\"x\"?><a>v</a></r>", "//processing-instruction()", "#VALUE!")]
    [TestCase("<r>top<a>mid</a>bot</r>", "/r/text()", "#VALUE!;#VALUE!")]
    public void Filter_gives_values_of_selected_nodes(string xml, string xpath, string expected)
    {
        Assert.AreEqual(expected, Filter(xml, xpath));
    }

    // Excel 16 for Windows has these results.
    [TestCase("<r><a>TRUE</a><a>001</a><a>50%</a><a>1.5E3</a></r>", "//a", "TRUE;1;0.5;1500")]
    [TestCase("<r xmlns:n='u'><n:a n:b='1'>v</n:a><a xmlns:n='w'><n:a>x</n:a></a></r>", "//n:a|//@n:b", "#VALUE!")]
    [TestCase("<r><a>x<b/>y<b/>z</a></r>", "//a", "xyz")]
    [TestCase("<r><a><b>x</b></a><a>y</a></r>", "//a", "#VALUE!;y")]
    [TestCase("<r><a>1</a><b>2</b></r>", "//b|//a", "1;2")]
    [TestCase("<r><a>2020-01-02</a><a>12:00</a></r>", "//a", "43832;0.5")]
    [TestCase("<r><a xml:lang='en'>1</a><a xml:lang='de'>2</a></r>", "//a[lang('de')]", "2")]
    [TestCase("<r><a>1</a></r>", "//n:a", "#VALUE!")]
    [TestCase("<r><n:a>1</n:a></r>", "//a", "#VALUE!")]
    [TestCase("<r><a>1</a></r>", "//a[$x]", "#VALUE!")]
    [TestCase("<r xmlns:n='u'>1<a>2</a></r>", "//*[namespace::n]", "1;2")]
    [TestCase("<r xmlns:n='u'>1<a>2</a></r>", "//*[namespace::m]", "#VALUE!")]
    [TestCase("<r xmlns:n='u'>1</r>", "//namespace::*", "http://www.w3.org/XML/1998/namespace;u")]
    [Issue("453")]
    public void Filter_gives_results_of_the_check_workbook(string xml, string xpath, string expected)
    {
        Assert.AreEqual(expected, Filter(xml, xpath));
    }

    [Test]
    public void Text_of_a_logical_value_is_a_logical_value()
    {
        // Excel 16 for Windows has the result for TRUE. The other results are not recorded.
        Assert.AreEqual(true, XLWorkbook.EvaluateExpr("FILTERXML(\"<r><a>TRUE</a></r>\",\"//a\")"));
        Assert.AreEqual(false, XLWorkbook.EvaluateExpr("FILTERXML(\"<r><a> false </a></r>\",\"//a\")"));
        Assert.AreEqual("TRUE1", XLWorkbook.EvaluateExpr("FILTERXML(\"<r><a>TRUE1</a></r>\",\"//a\")"));
    }

    // No recorded result has these cases.
    [TestCase("<r><a xmlns:n='u'/><b/></r>", "//namespace::*[name()='n' or parent::b]", "u;http://www.w3.org/XML/1998/namespace")]
    [TestCase("<r xmlns:n='u'><a xmlns:m='v'/></r>", "//a|//namespace::*", "http://www.w3.org/XML/1998/namespace;u;#VALUE!;http://www.w3.org/XML/1998/namespace;v;u")]
    [TestCase("<r xmlns:n='u'><n:a>v</n:a><a xmlns:n='u'><n:a>x</n:a></a></r>", "//n:a", "v;x")]
    [TestCase("<r xmlns:n='u' xmlns:m='s'><m:a>v</m:a><a xmlns:n='w'><n:a>x</n:a></a></r>", "//m:a", "v")]
    [TestCase("<r><a>1</a></r>", "//a[document('file:///etc/hostname')]", "#VALUE!")]
    [TestCase("<r xmlns:n='u'><n:a>1</n:a></r>", "//*[namespace-uri()='u']", "1")]
    [TestCase("<r><a id='1'>5</a></r>", "//@id/..", "5")]
    public void Filter_without_recorded_result(string xml, string xpath, string expected)
    {
        Assert.AreEqual(expected, Filter(xml, xpath));
    }

    // A document type can define entities that expand to a very large text or that read a file or a URL.
    [TestCase("<!DOCTYPE r [<!ENTITY e \"v\">]><r><a>&e;</a></r>")]
    [TestCase("<!DOCTYPE r [<!ENTITY e SYSTEM \"file:///etc/hostname\">]><r><a>&e;</a></r>")]
    [TestCase("<!DOCTYPE r SYSTEM \"http://localhost/r.dtd\"><r><a>v</a></r>")]
    public void Document_type_is_error(string xml)
    {
        Assert.AreEqual("#VALUE!", Filter(xml, "//a"));
    }

    // Microsoft names this rule in the reference of WorksheetFunction.FilterXML.
    [Test]
    [SetCulture("cs-CZ")]
    public void Number_uses_format_of_culture()
    {
        Assert.AreEqual("1.5;x", Filter("<r><a>1,5</a><a>x</a></r>", "//a"));
    }

    [TestCase("FILTERXML(1/0,\"//a\")", XLError.DivisionByZero)]
    [TestCase("FILTERXML(\"<r/>\",1/0)", XLError.DivisionByZero)]
    [TestCase("FILTERXML(NA(),1/0)", XLError.NoValueAvailable)]
    [TestCase("FILTERXML(42,\"//a\")", XLError.IncompatibleValue)]
    [TestCase("FILTERXML(TRUE,\"//a\")", XLError.IncompatibleValue)]
    [TestCase("FILTERXML(\"<r/>\",1)", XLError.IncompatibleValue)]
    [TestCase("FILTERXML(B1,\"//a\")", XLError.IncompatibleValue)]
    public void Argument_that_is_not_text_is_error(string formula, XLError expected)
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(expected, wb.AddWorksheet().Evaluate(formula));
    }

    [Test]
    public void Expression_with_too_many_operators_is_error()
    {
        var plus = string.Concat(Enumerable.Repeat("+1", 16000));
        Assert.AreEqual("#VALUE!", Filter("<r>1</r>", $"//r[1{plus}]"));
        Assert.AreEqual("#VALUE!", Filter("<r>1</r>", $"{new string('(', 16000)}//r{new string(')', 16000)}"));
    }

    [Test]
    public void Deep_document_has_result()
    {
        var xml = string.Concat(Enumerable.Repeat("<a>", 4600)) + "x" + string.Concat(Enumerable.Repeat("</a>", 4600));
        Assert.AreEqual("x", Filter(xml, "//a[not(a)]"));
    }

    // Without a limit, the evaluation stores several million nodes and needs several GB.
    [TestCase(1260, 3000, "(//namespace::*)[last()>0]", 1)]
    [TestCase(1260, 3000, "(//namespace::*)[last()>0]", 10)]
    [TestCase(1260, 3000, "//namespace::*", 1)]
    [TestCase(0, 8000, "(//*)[last()>0]", 900)]
    public void Expression_cannot_store_very_many_nodes(int prefixes, int elements, string xpath, int repeats)
    {
        var declarations = string.Concat(Enumerable.Range(0, prefixes).Select(i => $" xmlns:n{i:X}='u'"));
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = $"<r{declarations}>{string.Concat(Enumerable.Repeat("<a/>", elements))}</r>";
        var predicate = xpath.IndexOf('[');
        ws.Cell("A2").Value = predicate < 0 ? xpath : xpath + string.Concat(Enumerable.Repeat(xpath[predicate..], repeats - 1));
        ws.Cell("B1").FormulaA1 = "FILTERXML(A1,A2)";
        var before = GC.GetAllocatedBytesForCurrentThread();
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("B1").Value);
        Assert.Less(GC.GetAllocatedBytesForCurrentThread() - before, 10_000_000);
    }

    // The largest XML that a cell can have, with expressions from articles about FILTERXML.
    [TestCase("//s[last()]", "3899")]
    [TestCase("//s[last()-1]", "3898")]
    [TestCase("//s[position()>last()-3]", "3897;3898;3899")]
    [TestCase("//s[position() mod 2000=0]", "2999")]
    [TestCase("//s[.*1=.][last()]", "3899")]
    [TestCase("//s[not(preceding::*=.)][last()]", "3899")]
    [TestCase("//s[preceding-sibling::*[1]=1005]", "1006")]
    [TestCase("(//s[starts-with(.,'1')]|//s[contains(.,'99')])[last()]", "3899")]
    public void Usual_expression_can_use_largest_document(string xpath, string expected)
    {
        var xml = string.Concat(Enumerable.Range(1000, 2900).Select(static i => $"<s>{i}</s>"));
        Assert.AreEqual(expected, Filter($"<r>{xml}</r>", xpath));
    }

    // Without a limit, the text of the function concat needs approximately 1 GB.
    [Test]
    public void Expression_cannot_join_very_large_text()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = $"<r>{new string('x', 32000)}</r>";
        ws.Cell("A2").Value = $"//r[concat({string.Join(",", Enumerable.Repeat(".", 16000))})]";
        ws.Cell("B1").FormulaA1 = "FILTERXML(A1,A2)";
        var before = GC.GetAllocatedBytesForCurrentThread();
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("B1").Value);
        Assert.Less(GC.GetAllocatedBytesForCurrentThread() - before, 150_000_000);
    }

    // The time of this expression grows with the fourth power of the count of the nodes.
    [Test]
    public void Cancellation_stops_evaluation_of_expression()
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = $"<r>{string.Concat(Enumerable.Repeat("<s>1</s>", 4000))}</r>";
        ws.Cell("B1").FormulaA1 = "FILTERXML(A1,\"//*[count(//*[count(//*[count(//*)>1])>1])>1]\")";
        cts.CancelAfter(100);
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
    }

    [Test]
    public void Array_argument_gives_first_value_for_each_item()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "<r><a>1</a><a>2</a></r>";
        ws.Cell("A2").Value = "<r><a>3</a></r>";
        ws.Cell("C1").SetDynamicFormulaA1("FILTERXML(A1:A2,\"//a\")");
        ws.RecalculateAllFormulas();
        Assert.AreEqual("1;3", SpilledText.Get(ws, "C1"));
        Assert.AreEqual(6, ws.Evaluate("SUM(FILTERXML(A1,\"//a\"))+FILTERXML(A2,\"//a\")"));
    }

    [Test]
    public void Change_of_cell_changes_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "<r><a>1</a><b>2</b></r>";
        ws.Cell("A2").Value = "//a";
        ws.Cell("C1").FormulaA1 = "FILTERXML(A1,A2)";
        Assert.AreEqual(1, ws.Cell("C1").Value);
        ws.Cell("A2").Value = "//b";
        Assert.AreEqual(2, ws.Cell("C1").Value);
        ws.Cell("A1").Value = "<b>5</b>";
        Assert.AreEqual(5, ws.Cell("C1").Value);
    }

    [Test]
    public void Saved_formula_has_prefix_and_loads()
    {
        const string formula = "FILTERXML(\"<r><a>1</a><a>x</a></r>\",\"//a\")";
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = formula;
            ws.Cell("B1").SetDynamicFormulaA1(formula);
            Assert.AreEqual("_xlfn." + formula, ws.Cell("A1").FormulaA1);
            Assert.AreEqual("_xlfn." + formula, ws.Cell("B1").FormulaA1);
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet(1);
        Assert.AreEqual(1, sheet.Cell("A1").CachedValue);
        sheet.RecalculateAllFormulas();
        Assert.AreEqual(1, sheet.Cell("A1").Value);
        Assert.AreEqual("1;x", SpilledText.Get(sheet, "B1"));
    }

    private static string Filter(string xml, string xpath)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = xml;
        ws.Cell("A2").Value = xpath;
        ws.Cell("C2").SetDynamicFormulaA1("FILTERXML(A1,A2)");
        ws.RecalculateAllFormulas();
        return SpilledText.Get(ws, "C2");
    }
}
