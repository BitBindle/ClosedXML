using System.Collections.Generic;
using System.Globalization;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
internal class CriteriaTests
{
    [Test]
    [Issue("76")]
    public void Comparison_must_be_at_the_start_of_the_criteria()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 5;

        // A soft hyphen comes before the comparison, so the criteria has no comparison. The
        // criteria matches only the same text.
        Assert.AreEqual(0, ws.Evaluate("COUNTIF(A1,\"\u00AD<>5\")").GetNumber());
    }

    [Test]
    [SetCulture("cs-CZ")] // cs-CZ has ',' as a decimal separator (e.g. '1,2' is one point two).
    [TestCaseSource(nameof(CriteriaTestCases))]
    public void Selection_criteria_uses_type_and_comparator_to_match_values(ScalarValue selectionCriteria, XLCellValue value, bool expectedResult)
    {
        var criteria = Criteria.Create(selectionCriteria, CultureInfo.CurrentCulture, System.TimeProvider.System, use1904DateSystem: false);
        var matchResult = criteria.Match(ScalarValue.From(value, use1904DateSystem: false));
        Assert.AreEqual(expectedResult, matchResult);

        // TallyCriteria skips unused (=blank) cells as an optimization (e.g. SUMIF over whole column/sheet),
        // unless it's possible that blanks will match the criteria. Assert that when tested value matches and
        // is blank, teh TallyCriteria will include blank cells.
        if (matchResult && value.IsBlank)
            Assert.True(criteria.CanBlankValueMatch);
    }

    public static IEnumerable<object> CriteriaTestCases
    {
        get
        {
            // These test cases were checked with SUMIF function, Excel 2022, english language.

            // Real blank is interpreted as number 0. Criteria with a real blank value has to be
            // passed as an argument through cell reference or SUMIF(A1:A5, IF(TRUE,), B1:B5).
            yield return S(ScalarValue.Blank, 0);
            yield return S(ScalarValue.Blank, "0 0/2");
            yield return F(ScalarValue.Blank, Blank.Value);
            yield return F(ScalarValue.Blank, "");

            // Criteria of a empty string behaves matches only empty string or blank.
            yield return S("", Blank.Value);
            yield return S("", "");
            yield return F("", 0);
            yield return F(" ", "");
            yield return F(" ", 0);

            // Blank with equal op is interpreted as blank and type checked.
            yield return S("=", Blank.Value);
            yield return F("=", 0);
            yield return F("=", "0 0/2");
            yield return F("=", "");

            // Blank with not equal is interpreted as anything but blank value
            yield return F("<>", Blank.Value);
            yield return S("<>", 0);
            yield return S("<>", "0 0/2");
            yield return S("<>", "");

            // Any comparison with blank always return false, like NaN.
            foreach (var cmp in new[] { "<", "<=", ">=", ">" })
            {
                yield return F(cmp, Blank.Value);
                yield return F(cmp, 0);
                yield return F(cmp, "0 0/2");
                yield return F(cmp, "");
            }

            // Logical are compared by type and value
            foreach (var eq in new[] { "", "=" })
            {
                yield return S(eq + "TRUE", true);
                yield return S(eq + "true", true);
                yield return F(eq + "TRUE", "TRUE");
                yield return F(eq + "TRUE", 1);
                yield return S(eq + "FALSE", false);
                yield return S(eq + "false", false);
                yield return F(eq + "FALSE", "FALSE");
                yield return F(eq + "FALSE", 0);
                yield return F(eq + "FALSE", Blank.Value);
            }

            yield return S("<>TRUE", false);
            yield return S("<>TRUE", 1);
            yield return S("<>TRUE", "Text");
            yield return S("<>TRUE", XLError.DivisionByZero);
            yield return F("<>TRUE", true);

            yield return S(">FALSE", true);
            yield return F(">FALSE", false);
            yield return F(">TRUE", true);

            yield return S(">=FALSE", true);
            yield return S(">=FALSE", false);

            yield return S("<=FALSE", false);
            yield return F("<=FALSE", true);

            yield return S("<TRUE", false);
            yield return F("<TRUE", true);

            // Number converts text, if possible
            foreach (var eq in new[] { "", "=" })
            {
                yield return S(eq + "1", 1);
                yield return S(eq + ",5", 0.5);
                yield return S(eq + "36:00", "1 1/2");
                yield return F(eq + "1,5", "text");
                yield return F(eq + "1", true);
                yield return F(eq + "1", Blank.Value);
                yield return F(eq + "1", XLError.NullValue);
            }

            yield return S("<>1", 0.9);
            yield return F("<>1", 1);
            yield return F("<>,5", "0 1/2");
            yield return S("<>1", Blank.Value);
            yield return S("<>1", true);
            yield return S("<>1", false);
            yield return S("<>1", "text");
            yield return S("<>1", XLError.NullValue);

            yield return F("<1", 1);
            yield return S("<=1", 1);
            foreach (var lt in new[] { "<", "<=" })
            {
                yield return S(lt + "1", 0);
                yield return S(lt + "1", 0.9);
                yield return S(lt + "0,5", "0,4");
                yield return S(lt + "24:00", "0 1/2");
                yield return F(lt + "24:00", "0 3/2");
                yield return F(lt + "1", "text");
                yield return F(lt + "1", "");
                yield return F(lt + "1", false);
            }

            yield return F(">1", 1);
            yield return S(">=1", 1);
            foreach (var gt in new[] { ">", ">=" })
            {
                yield return S(gt + "1", 2);
                yield return S(gt + "1", 1.1);
                yield return S(gt + "0,5", "0,6");
                yield return S(gt + "24:00", "1 1/2");
                yield return F(gt + "24:00", "0 1/2");
                yield return F(gt + "1", "text");
                yield return F(gt + "1", "");
                yield return F(gt + "0", true);
            }

            // Text for equals is a wildcard
            foreach (var eq in new[] { "", "=" })
            {
                yield return S(eq + "abc", "abc");
                yield return F(eq + "ab", "abc");
                yield return S(eq + "AbC", "aBc");
                yield return S(eq + "?", "a");
                yield return S(eq + "?", "1");
                yield return F(eq + "?", "ab");
                yield return S(eq + "a?", "ab");

                // Fail for other types
                yield return F(eq + "?", 1);
            }

            // Not equal matches with the text and then inverts the result.
            yield return F("<>?", "a");
            yield return F("<>?", "b");
            yield return S("<>?", "ab");
            yield return S("<>?", 1);
            yield return S("<>?", true);
            yield return S("<>B", Blank.Value);

            // Text comparison are culture dependent and don't use wildcards
            // In Czech, order of letters is 'h', 'ch', 'i' (yes, there is a two grapheme letter).
            yield return F("<a", "a");
            yield return S("<=a", "a");
            foreach (var lt in new[] { "<", "<=" })
            {
                yield return S(lt + "z", "a");
                yield return F(lt + "b", "c");
                yield return S(lt + "?", "!");
                yield return F(lt + "?", "a");
                yield return S(lt + "ch", "h"); // 'h' <= 'ch' = true
                yield return F(lt + "ch", "i"); // 'i' <= 'ch' = false.
            }

            yield return F(">a", "a");
            yield return S(">=a", "a");
            foreach (var gt in new[] { ">", ">=" })
            {
                yield return S(gt + "a", "b");
                yield return F(gt + "?", "!");
                yield return S(gt + "?", "a");
                yield return S(gt + "ch", "i"); // 'i' > 'ch' = true.
                yield return F(gt + "ch", "h"); // 'h' > 'ch' = false
            }

            // Errors
            foreach (var eq in new[] { "", "=" })
            {
                yield return S(eq + "#DIV/0!", XLError.DivisionByZero);
                yield return F(eq + "#DIV/0!", "#DIV/0!");
                yield return F(eq + "#NULL!", 1);
            }

            yield return S(">#NULL!", XLError.DivisionByZero);
            yield return F(">#DIV/0!", XLError.NullValue);

            yield return S(">=#NULL!", XLError.DivisionByZero);
            yield return S(">=#NULL!", XLError.NullValue);
            yield return F(">=#DIV/0!", XLError.NullValue);

            yield return S("<=#DIV/0!", XLError.NullValue);
            yield return S("<=#NULL!", XLError.NullValue);
            yield return F("<=#NULL!", XLError.DivisionByZero);

            yield return S("<#DIV/0!", XLError.NullValue);
            yield return F("<#NULL!", XLError.DivisionByZero);

            yield break;

            static object[] S(ScalarValue s, XLCellValue v)
                => new object[] { s, v, true };

            static object[] F(ScalarValue s, XLCellValue v)
                => new object[] { s, v, false };
        }
    }

    [TestCase("COUNTIF(A1:A3,\"=\"&A1)", 1)]
    [TestCase("COUNTIF(A1:A3,A1&\"\")", 1)]
    [TestCase("COUNTIF(A1:A3,\"<>\"&A1)", 2)]
    [TestCase("COUNTIF(A1:A3,\">\"&A1)", 1)]
    [TestCase("COUNTIF(A1:A3,\">=\"&A1)", 2)]
    [TestCase("COUNTIF(A1:A3,\"<\"&A1)", 1)]
    [TestCase("COUNTIF(A1:A3,\"<=\"&A1)", 2)]
    [TestCase("COUNTIFS(A1:A3,\"=\"&A1)", 1)]
    [TestCase("SUMIF(A1:A3,\"=\"&A1,B1:B3)", 10)]
    [TestCase("SUMIFS(B1:B3,A1:A3,\"=\"&A1)", 10)]
    [TestCase("AVERAGEIF(A1:A3,\"=\"&A1,B1:B3)", 10)]
    [TestCase("AVERAGEIFS(B1:B3,A1:A3,\"=\"&A1)", 10)]
    [TestCase("DSUM(D1:E4,\"Value\",G1:G2)", 10)]
    [Issue("189")]
    public void Criterion_with_the_text_of_a_number_matches_the_number(string formula, double expected)
    {
        // The text of 1/3 has 15 digits, so it is less than the number in the cell.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1/3";
        ws.Cell("A2").Value = 0.33333333333332;
        ws.Cell("A3").Value = 0.33333333333334;
        ws.Cell("B1").InsertData(new[] { 10, 20, 40 });
        ws.Cell("D1").InsertData(new object[] { ("Key", "Value") });
        ws.Cell("D2").FormulaA1 = "A1";
        ws.Cell("D3").FormulaA1 = "A2";
        ws.Cell("D4").FormulaA1 = "A3";
        ws.Cell("E2").InsertData(new[] { 10, 20, 40 });
        ws.Cell("G1").Value = "Key";
        ws.Cell("G2").FormulaA1 = "\"=\"&A1";

        Assert.AreEqual(expected, (double)ws.Evaluate(formula));
    }

    [TestCase("<=apple", "Apple", true)]
    [TestCase(">apple", "Apple", false)]
    [TestCase("<Apple", "apple", false)]
    [TestCase(">=Apple", "apple", true)]
    [TestCase(">apple", "Banana", true)]
    [TestCase("<BANANA", "apple", true)]
    [Issue("189")]
    public void Order_of_texts_ignores_the_case(string criteria, string value, bool expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = value;
        Assert.AreEqual(expected ? 1 : 0, ws.Evaluate($"COUNTIF(A1,\"{criteria}\")"));
    }
}
