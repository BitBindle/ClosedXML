using System;
using System.Globalization;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the order and the equality of texts. The expected results are from Excel 16 for Windows with the language en-US.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
internal class TextOrderTests
{
    /// <summary>
    /// Texts in the order of the function <c>SORT</c>. The operator <c>=</c> gives <c>TRUE</c> for the texts of one group.
    /// The list does not have <c>½</c>, fullwidth letters and Japanese texts, because their order is different from Excel.
    /// </summary>
    private static readonly string[][] Groups =
    [
        ["'"], ["-"], ["\u2013"], ["\u2014"], ["!"], ["\""], ["#"], ["$"], ["%"], ["&"], ["("], [")"], ["*"], [","],
        ["."], ["/"], [":"], [";"], ["?"], ["@"], ["["], ["\\"], ["]"], ["^"], ["_"], ["`"], ["{"], ["|"], ["}"],
        ["~"], ["‘"], ["’"], ["“"], ["”"], ["£"], ["€"], ["+"], ["<"], ["="], [">"], ["×"], ["÷"], ["§"], ["©"],
        ["®"], ["°"], ["µ"], ["·"], ["…"], ["•"], ["0"], ["01"], ["1"], ["-1"], ["1,5"], ["1.5"], ["10"], ["11"],
        ["1-1"], ["1a"], ["2"], ["²"], ["3"], ["³"], ["4"], ["5"], ["6"], ["7"], ["8"], ["9"], ["A", "a"], ["a'"],
        ["a-"], ["'a"], ["-a"], ["--a"], ["ä"], ["å"], ["a b"], ["a\u00A0b"], ["a\u200Bb"], ["a!b"], ["a\"b"],
        ["a#b"], ["a$b"], ["a%b"], ["a&b"], ["a(b"], ["a)b"], ["a*b"], ["a,b"], ["a.b"], ["a/b"], ["a:b"], ["a;b"],
        ["a?b"], ["a@b"], ["a[b"], ["a\\b"], ["a]b"], ["a^b"], ["a_b"], ["a`b"], ["a{b"], ["a|b"], ["a}b"], ["a~b"],
        ["a’b"], ["a+b"], ["a<b"], ["a=b"], ["a>b"], ["a…b"], ["a0b"], ["a1"], ["a-1"], ["a10"], ["a2"], ["a9b"],
        ["aa"], ["aab"], ["aa-b"], ["a-ab"], ["Ab", "a\u00ADb", "aB", "ab", "AB"], ["ab'"], ["ab-"], ["a'b"],
        ["a'-b"], ["a-b"], ["a-b-"], ["a-'b"], ["a--b"], ["a\u2013b"], ["a\u2014b"], ["abc"], ["ab-c"], ["a-bc"],
        ["ac"], ["a-c"], ["ad"], ["ae", "æ"], ["af"], ["az"], ["b"], ["c"], ["č"], ["ch"], ["co op"],
        ["coop", "Coop"], ["co-op", "CO-OP"], ["coops"], ["co-ops"], ["cz"], ["d"], ["đ"], ["ð"], ["e"], ["É", "é"],
        ["ea"], ["éa"], ["eb"], ["f"], ["\uFB01", "fi"], ["fj"], ["g"], ["h"], ["I", "i"], ["j"], ["k"], ["l"],
        ["ł"], ["lz"], ["m"], ["n"], ["ñ"], ["nz"], ["o"], ["ö"], ["ø"], ["oe", "œ"], ["oz"], ["p"], ["q"], ["r"],
        ["s"], ["ß", "ss"], ["st"], ["Straße", "strasse", "Strasse"], ["sz"], ["t"], ["þ", "th"], ["™"], ["u"],
        ["ü"], ["ue"], ["v"], ["w"], ["x"], ["y"], ["z"], ["ž"], ["zz"], ["α"], ["β"], ["Ω"], ["ж"], ["я"],
    ];

    [Test]
    [Issue("253")]
    public void Sort_gives_the_order_of_Excel([Values("SORT", "SORTBY", "range", "descending")] string kind)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var texts = Groups.SelectMany(group => group).ToArray();
        var random = new Random(253);
        var shuffled = texts.OrderBy(_ => random.Next()).ToArray();
        for (var i = 0; i < shuffled.Length; ++i)
            ws.Cell(i + 1, 1).Value = ToCellText(shuffled[i]);

        var range = $"A1:A{texts.Length}";
        var column = 1;
        switch (kind)
        {
            case "SORT":
                ws.Cell("B1").SetDynamicFormulaA1($"SORT({range})");
                column = 2;
                break;
            case "SORTBY":
                ws.Cell("B1").SetDynamicFormulaA1($"SORTBY({range},{range})");
                column = 2;
                break;
            case "descending":
                ws.Range(range).Sort("1 DESC");
                System.Array.Reverse(texts);
                break;
            default:
                ws.Range(range).Sort();
                break;
        }

        wb.RecalculateAllFormulas();
        var sorted = Enumerable.Range(1, texts.Length).Select(row => ws.Cell(row, column).GetText()).ToArray();
        CollectionAssert.AreEqual(texts.Select(GetGroup), sorted.Select(GetGroup));

        static int GetGroup(string text) => System.Array.FindIndex(Groups, group => group.Contains(text));
    }

    [Test]
    [Issue("253")]
    public void Sort_with_case_compares_the_case_before_the_hyphens()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "co-op", "Coop", "a_b", "coop", "Co-op", "a!b", "coops" });

        ws.Range("A1:A7").Sort(1, XLSortOrder.Ascending, matchCase: true);

        Assert.AreEqual("a!b,a_b,coop,co-op,Coop,Co-op,coops", string.Join(",", ws.Cells("A1:A7").Select(cell => cell.Value)));
    }

    [TestCase("\u304B\u304D,\u304B\u304D!,\u30AB\u30A2")]
    [TestCase("ad,ad!,\uFF41c")]
    [TestCase("a,A,a!,A!,B")]
    [Issue("253")]
    public void Sort_with_case_does_not_depend_on_the_order_of_the_input(string expected)
    {
        var texts = expected.Split(',');
        for (var i = 0; i < texts.Length; ++i)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(texts.Skip(i).Concat(texts.Take(i)).ToArray());

            ws.Range(1, 1, texts.Length, 1).Sort(1, XLSortOrder.Ascending, matchCase: true);

            Assert.AreEqual(expected, string.Join(",", ws.CellsUsed().Select(cell => cell.Value)));
        }
    }

    [Test]
    [Issue("253")]
    public void Operators_and_exact_search_have_the_equality_of_Excel()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var row = 0;
        for (var group = 0; group < Groups.Length; ++group)
        {
            foreach (var text in Groups[group])
            {
                ++row;
                ws.Cell(row, 1).Value = ToCellText(text);
                ws.Cell(row, 2).Value = group;
            }
        }

        for (var i = 1; i <= row; ++i)
        {
            ws.Cell(i, 3).FormulaA1 = $"(A{i}=A{i + 1})=(B{i}=B{i + 1})";
            ws.Cell(i, 4).FormulaA1 = $"(A{i}<A{i + 1})=(B{i}<B{i + 1})";
            ws.Cell(i, 5).FormulaA1 = $"XMATCH(A{i},A$1:A${row})=MATCH(B{i},B$1:B${row},0)";
        }

        Assert.IsEmpty(ws.Range(1, 3, row - 1, 5).Cells().Where(cell => !cell.Value.Equals(true)).Select(cell => $"{cell.Address}: {ws.Cell(cell.Address.RowNumber, 1).Value}"));
        Assert.AreEqual(Groups.Length, ws.Evaluate($"ROWS(UNIQUE(A1:A{row}))"));
    }

    // E2:E5 has the texts ß, ss, co-op and coop.
    [TestCase("E2=E3", true)]
    [TestCase("E2<>E3", false)]
    [TestCase("MATCH(\"ss\",E2:E5,0)", 2)]
    [TestCase("MATCH(\"coop\",E2:E5,0)", 4)]
    [TestCase("XMATCH(\"ss\",E2:E5)", 1)]
    [TestCase("XMATCH(\"coop\",E2:E5)", 4)]
    [TestCase("XLOOKUP(\"ss\",E2:E5,F2:F5)", 10)]
    [TestCase("COUNTIF(E2:E5,\"ss\")", 2)]
    [TestCase("COUNTIF(E2:E5,\"\u00DF\")", 2)]
    [TestCase("COUNTIF(E2:E5,\">=coop\")", 4)]
    [TestCase("COUNTIF(E2:E5,\">coop\")", 3)]
    [TestCase("COUNTIF(E2:E5,\"<ss\")", 2)]
    [TestCase("COUNTIF(E2:E5,\"<=ss\")", 4)]
    [TestCase("ROWS(UNIQUE(E2:E5))", 3)]
    [TestCase("EXACT(E2,E3)", false)]
    [TestCase("ISERROR(SEARCH(\"ss\",\"Stra\u00DFe\"))", true)]
    [TestCase("ISERROR(SEARCH(\"\u00DF\",\"Strasse\"))", true)]
    [TestCase("SUBSTITUTE(\"Stra\u00DFe\",\"ss\",\"x\")", "Stra\u00DFe")]
    [TestCase("\"co-op\"=\"coop\"", false)]
    [TestCase("\"co-op\">\"coop\"", true)]
    [TestCase("\"co-oq\">\"coop\"", true)]
    [TestCase("\"co-oo\">\"coop\"", false)]
    [TestCase("\"a-ab\">\"aa-b\"", true)]
    [TestCase("\"a-b\">\"a'b\"", true)]
    [TestCase("\"-\"<\"'\"", false)]
    [TestCase("\"--\">\"-\"", true)]
    [TestCase("\"-1\">\"1\"", true)]
    [TestCase("\"\u0131\"=\"I\"", false)]
    [TestCase("\"\u00C5\"=\"A\u030A\"", true)]
    [TestCase("\"\u00BD\"=\"1/2\"", false)]
    [TestCase("\"\u00B2\"=\"2\"", false)]
    [TestCase("\"a\"=\"\uFF41\"", false)]
    [TestCase("\"\u30A2\"=\"\uFF71\"", false)]
    [TestCase("\"\u3042\"=\"\u30A2\"", false)]
    [TestCase("\"a\u00A0b\"=\"a b\"", false)]
    [TestCase("MATCH(\"co-op\",{\"apple\",\"coop\",\"co-op\",\"zebra\"},1)", 3)]
    [TestCase("LOOKUP(\"ss\",{\"s\",\"\u00DF\",\"st\"},{1,2,3})", 2)]
    [TestCase("LOOKUP(\"a-b\",{\"a\",\"ab\",\"b\"},{1,2,3})", 2)]
    [Issue("253")]
    public void Function_gives_the_result_of_Excel(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E2").InsertData(new[] { "\u00DF", "ss", "co-op", "coop" });
        ws.Cell("F2").InsertData(new[] { 10, 20, 30, 40 });

        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    [Test]
    [Issue("253")]
    public void Criterion_without_a_wildcard_has_the_equality_of_the_operator()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "stra\u00DFe", "Strasse", "strasse*", new string('s', 256) });

        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A1:A3,\"=STRASSE\")"));
        Assert.AreEqual(1, ws.Evaluate("COUNTIF(A1:A3,\"<>strasse\")"));
        Assert.AreEqual(1, ws.Evaluate("COUNTIF(A1:A3,\"strasse~*\")"));
        Assert.AreEqual(2, ws.Evaluate("COUNTIF(A1:A3,\"strasse*\")"));

        // Excel does not accept a criterion with more than 255 characters.
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTIF(A4,A4)"));
    }

    [Test]
    [Issue("253")]
    public void Database_function_finds_a_label_with_the_equality_of_the_operator()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "Stra\u00DFe", "a", "b" });
        ws.Cell("B1").InsertData(new[] { "STRASSE", "a" });

        Assert.AreEqual(1, ws.Evaluate("DCOUNTA(A1:A3,\"strasse\",B1:B2)"));
    }

    [Test]
    [Issue("253")]
    public void Custom_filter_has_the_order_of_the_operator()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { "header", "coo", "coop", "co-op", "co-oq" });

        ws.Range("A1:A5").SetAutoFilter().Column(1).GreaterThan("coop");

        Assert.AreEqual("A1,A4,A5", string.Join(",", ws.Cells("A1:A5").Where(cell => !cell.WorksheetRow().IsHidden).Select(cell => cell.Address)));
    }

    [Test]
    [Issue("253")]
    public void Comparer_gives_one_order_for_all_texts(
        [Values("en-US", "de-DE", "cs-CZ", "tr-TR", "da-DK", "sv-SE", "fi-FI", "fr-CA", "vi-VN", "pl-PL", "es-ES", "is-IS", "ja-JP", "hu-HU", "ro-RO", "lt-LT", "th-TH", "en-US-POSIX", "")] string culture, [Values] bool ignoreCase)
    {
        // The comparer does not have the order of all these texts, but the order must stay the same with each other text.
        string[] letters =
        [
            "\u22645", "\u2264 5", "x\u2264", "x!", "a\u2009b", "a\nb", "a\u0001", "a\u0001b", "\u00E9-a", "e\u0301-a", "\u00E9a-",
            "Ma\u00DF", "MASS", "\u1E9E", "", "\u0131", "\u0130", "\u00E5", "\u00C5", "A\u030A", "aa!", "AA-", "\u00C6!", "ccs", "cscs",
            "\u00E9 b", "e c", "E b", "\u00E9!b", "e!c", "a!", "B", "B!", "B-", "ad!", "AD", "Ad", "A-d",
        ];
        string[] digits =
        [
            "m2", "M2", "\u33A1", "m\u00B2", "m\u2082", "m\u00B2a", "m2b", "\u33A1b", "m-2", "m-\u00B2", "\u33A1-", "2\u00B2", "\u00B22", "22",
            "H1", "H\u2460", "H\u00B9", "\u2460", "\u00B9", "\u2116", "No", "\u338F", "kg", "\u00AA", "TM", "\u00BD",
        ];
        string[] japanese =
        [
            "\uFF41", "\uFF41c", "\uFF21c", "\uFF41!", "\u304B\u304D", "\u304B\u304D!", "\u30AB\u30A2", "\u30AB\u30AD", "\uFF76\uFF77",
            "\u30AB\u30FC", "\u304C", "\u304B\u3099", "\u6F22", "\u6F22-", "\u3005",
        ];

        // Thai ignores spaces. One Arabic character is the same as letters with spaces.
        string[] others =
        [
            "a b!", "a  b", "\u0E01 \u0E02", "\u0E01\u0E02", "\u01FD", "ae\u0301", "\u01FC!", "\u2260", "=\u0338", "=\u0338!", "\uFFFE", "x\uFFFE-", "\uFFFF", "\u0E01\u0E02!", "\u0E40\u0E01", "\u0E40\u0E01 !", " \u0640", " \u0AFC", " \u0E4A", " \u200D", "\uFDFA", "\uFDFA!", "\uFDFB",
            "\u0635\u0644\u0649 \u0628", "\u0635\u0644\u0649 \u0628!", "\u062C\u0644 \u062C", "\u062C\u0644 \u062C!",
            "\uAC00", "\u1100\u1161", "\uAC00-", "\u1100\u1161-", "\u09CB-", "\u09C7\u09BE-", "a\u200D-", "\u33A1-", "m2-", "\u2116-", "No-",
        ];
        string[] accents =
        [
            "\u00E1", "\u00E0", "\u00E4", "\u00E3", "a\u0304", "\u01E3", "\u00F8", "\u00F6", "\u00F8\u0301", "\u0111e", "d\u00E8", "\u0111\u00E9",
            "\u33A1\u00E9", "m2\u00E9", "m2\u00E8", "m\u00E92", "\u200E\u00E4", "\u200E\u00E1", "\u2060\u00E1", "a\u034F", "a\u034F\u0301", "\u01C6", "d\u017E",
            "d\u017A", "ccs\u00E9", "cscs\u00E9", "cscs\u00E8", "\uD835\uDC00\u00E9", "A\u00EA", "a\u00E9", "\uD83C\uDD30\u00E9", "\u02A3\u00E9", "dz\u00E9", "dz\u00EA", "dz\u00E8",
            "\u0111\u00EA", "\u00B4a", "a\u00B4", "\u212B", "a\u0341", "a\u0344", "a\u0308\u0301", "\u0130\u00E9", "i\u00EA", "i\u00E9", "\u015F", "\u0219", "s\u0327", "\u03AC", "\u03B1", "\uFFFE\u00E9", "\uD83C\u00E9",
            "\u0142", "\u013A", "l\u0335", "l\u0334", "l\u0334a", "l\u0336", "\uA7A3", "\uA7A3a", "k\u0336", "k\u0337a", "k\u00E1", "\u1E31", "\u0142a", "l\u00E1", "\u0111", "\u010F", "\u0127", "h\u00E1", "\u00F0", "\u00F0a", "d\u00E1",
            "A M\u03B1\u0390\u03BF\u03C2", "A M\u03AC\u03B9\u03BF\u03C2", "\u039C\u03B1\u0390\u03BF\u03C2", "\u00E9\u0451", "\u00E8\u0435", "\u0451\u00E9", "\u0435\u00E8", "\u0439", "\u0438",
            "\u1F70", "\u1F71", "\u1FB3", "\u03B1\u0345", "\u1FBC\u0301", "\u037A", " \u0345", "a \u0301", "a\u00B4\u0301", "\u03C2\u0301", "\u03C3\u0301", "\u33B2\u0301", "\u03BCs\u0301", "\u0438\u0483\u0301", "\u0438\u0301",
            "e\u0561\u0301", "\u00E9\u0561", "e\u0561", "e1\u0301", "\u00E91", "e\u2460\u0301", "e\u6F22\u0301", "\u00E9\u6F22", "e\u304B\u3099\u0301", "e\u304C\u0301", "e\uD83D\uDE00\u0301", "\u00E9\uD83D\uDE00", "e\u0640\u0301", "e\u200D\u0301",
            "\u33AE", "\u33AF", "rad\u2215s", "\u33AE\u0301", "\u2177", "viii\u0301", "i\u0307\u0301", "\u00ED", "i\u0307",
            "\u00F1", "\u0148", "\u00E1a\u0308", "\u00E4\u00E1", "a\u00E4", "a\u0001\u0301", "a\u0323\u0308", "\u0142\u00F3", "l\u00F2", "\u00FC", "\u0171",
        ];
        var texts = Groups.SelectMany(group => group).Concat(letters).Concat(accents).Concat(digits).Concat(japanese).Concat(others).ToArray();
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture), ignoreCase);
        System.Array.Sort(texts, comparer);
        var ranks = new int[texts.Length];
        for (var i = 1; i < texts.Length; ++i)
            ranks[i] = ranks[i - 1] + (comparer.Compare(texts[i - 1], texts[i]) == 0 ? 0 : 1);

        for (var i = 0; i < texts.Length; ++i)
        {
            for (var j = i; j < texts.Length; ++j)
            {
                var expected = Math.Sign(ranks[i] - ranks[j]);
                if (Math.Sign(comparer.Compare(texts[i], texts[j])) != expected ||
                    Math.Sign(comparer.Compare(texts[j], texts[i])) != -expected ||
                    comparer.Equals(texts[i], texts[j]) != (expected == 0) ||
                    (expected == 0 && comparer.GetHashCode(texts[i]) != comparer.GetHashCode(texts[j])))
                    Assert.Fail($"{texts[i]} {texts[j]} {expected}");
            }
        }
    }

    [TestCase("en-US", "\u00E6", "ae", 0)]
    [TestCase("en-US", "\u0152", "oe", 0)]
    [TestCase("en-US", "\u00DE", "th", 0)]
    [TestCase("da-DK", "\u00E6", "z", 1)]
    [TestCase("da-DK", "\u00C6", "\u00E6", 0)]
    [TestCase("is-IS", "\u00FE", "z", 1)]
    [TestCase("sv-SE", "a-\u00E4", "az", 1)]
    [TestCase("cs-CZ", "c-h", "h", 1)]
    [TestCase("hu-HU", "ccs", "cscs", 0)]
    [TestCase("th-TH", "a b", "ab", -1)]
    [TestCase("th-TH", "\u0E01 \u0E02", "\u0E01\u0E02", -1)]
    [TestCase("en-US", "\uAC00-", "\u1100\u1161-", 0)]
    [TestCase("en-US", "\uAC01-\uAC00", "\u1100\u1161\u11A8-\u1100\u1161", 0)]
    [TestCase("en-US", "\u09CB-", "\u09C7\u09BE-", 0)]
    [TestCase("en-US", "\u33A1-", "m2-", 0)]
    [TestCase("en-US", "a\u200D-", "a-", 0)]
    [TestCase("en-US", "\uD834\uDD5E-", "\uD834\uDD57\uD834\uDD65-", 0)]
    [TestCase("en-US", "\u01FD", "\u00E6\u0301", 0)]
    [TestCase("en-US", "\u01FD-", "ae\u0301-", 0)]
    [TestCase("en-US", "\u01FC", "\u00E6", 1)]
    [TestCase("en-US", "\u01FCb", "aec", -1)]
    [TestCase("da-DK", "\u01E3-", "\u00E6\u0304-", 0)]
    [TestCase("da-DK", "\u01FD", "z", 1)]
    [TestCase("en-US", "a\u2260b", "a=\u0338b", 0)]
    [TestCase("en-US", "a\u2260b", "a=b", 1)]
    [TestCase("en-US", "x\uFFFE-", "x\uFFFE", 1)]
    [TestCase("en-US", "2\u2082", "2\u00B2", -1)]
    [TestCase("en-US", "m2", "\u33A1", 0)]
    [TestCase("en-US", "\u33A1", "m\u00B2", -1)]
    [TestCase("en-US", "a-m\u00B2", "am\u00B2", 1)]
    [TestCase("en-US", "\uFB00\uFB01\uFB02", "fffifl", 0)]
    [TestCase("en-US", "\u00E9-a", "e\u0301-a", 0)]
    [Issue("253")]
    public void Letters_have_the_order_of_the_language(string culture, string left, string right, int expected)
    {
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture));

        Assert.AreEqual(expected, Math.Sign(comparer.Compare(left, right)));
        Assert.AreEqual(-expected, Math.Sign(comparer.Compare(right, left)));
        Assert.AreEqual(expected == 0, comparer.Equals(left, right));
        if (expected == 0)
            Assert.AreEqual(comparer.GetHashCode(left), comparer.GetHashCode(right));
    }

    [Test]
    [Issue("453")]
    public void Long_texts_have_the_order_of_the_first_different_accent()
    {
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo("en-US"));
        var letters = new string('\u00E9', 1000);
        Assert.That(comparer.Compare(letters + "\u00E1e", letters + "a\u00E9"), Is.GreaterThan(0));
        Assert.That(comparer.Compare(letters + "\u00E1", letters + "\u00E0"), Is.LessThan(0));
    }

    [Test]
    [Issue("253")]
    public void Same_characters_of_Unicode_are_the_same([Values("en-US", "da-DK", "th-TH", "hu-HU")] string culture, [Values("{0}", "a {0}-", "-{0}a")] string format)
    {
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture));
        for (var c = 0; c < char.MaxValue; ++c)
        {
            // Normalize throws for a surrogate and for a code that is not a character.
            var character = (char)c;
            if (char.IsSurrogate(character) || char.GetUnicodeCategory(character) == UnicodeCategory.OtherNotAssigned)
                continue;

            var decomposed = character.ToString().Normalize(NormalizationForm.FormD);
            if (decomposed == character.ToString())
                continue;

            var left = string.Format(format, character);
            var right = string.Format(format, decomposed);
            if (!comparer.Equals(left, right) || comparer.GetHashCode(left) != comparer.GetHashCode(right))
                Assert.Fail($"U+{c:X4}");
        }
    }

    [Test]
    [Issue("253")]
    public void Each_character_has_an_order([Values("en-US", "")] string culture)
    {
        // This includes the halves of the surrogate pairs and the codes that are not characters.
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture));
        for (var c = 0; c <= char.MaxValue; ++c)
        {
            var character = (char)c;
            if (character is '-')
                continue;

            var left = character + "a";
            var right = character + "A-";
            if (comparer.Compare(left, right) >= 0 || comparer.Compare(right, left) <= 0 || comparer.Equals(left, right))
                Assert.Fail($"U+{c:X4}");
        }
    }

    [Test]
    [Issue("253")]
    public void Texts_of_letters_and_digits_have_the_order_of_the_language([Values("en-US", "", "cs-CZ", "da-DK")] string culture)
    {
        const string characters = " 0129abcdhzABCDHZ";
        var compareInfo = CultureInfo.GetCultureInfo(culture).CompareInfo;
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture));
        var random = new Random(253);
        for (var i = 0; i < 2000; ++i)
        {
            var left = GetText();
            var right = GetText();
            Assert.AreEqual(Math.Sign(compareInfo.Compare(left, right, CompareOptions.IgnoreCase)), Math.Sign(comparer.Compare(left, right)), $"{left}|{right}");
        }

        string GetText() => new(Enumerable.Range(0, random.Next(5)).Select(_ => characters[random.Next(characters.Length)]).ToArray());
    }

    // Excel 16 for Windows has this order. The texts are before the sort in the opposite order.
    [TestCase("a á à â ä ă ā ã å ą æ b")]
    [TestCase("o ó ò ô ö ō õ ő ø œ p")]
    [TestCase("c ć ċ ĉ č ç d")]
    [TestCase("z ź ż ž")]
    [TestCase("s ś ŝ š ş ș t")]
    [TestCase("u ú ù û ü ŭ ū ũ ů ų ű")]
    [TestCase("e é è ė ê ë ě ĕ ē ę")]
    [TestCase("cote coté côte côté")]
    [TestCase("aa åa ab äb")]
    [TestCase("a ǎ å ą ả ȁ ȃ ạ ḁ b")]
    [TestCase("o ȯ ǒ ő ỏ ȍ ơ ọ p")]
    [TestCase("e ę ȩ ẻ ȅ ẹ ḙ ḛ")]
    [TestCase("u ǔ ủ ȗ ư ụ ṳ ṷ ṵ")]
    [TestCase("h ḣ ĥ ḧ ḩ ħ ḥ ḫ ẖ")]
    [TestCase("n ń ṅ ň ñ ņ ṇ ṋ ṉ")]
    [TestCase("t ṫ ť ţ ṭ ț ṱ ṯ ŧ")]
    [TestCase("a ấ ầ ắ ằ ẫ ẵ ẩ ẳ ậ ặ")]
    [TestCase("o ố ồ ỗ ổ ớ ờ ỡ ộ ở ợ")]
    [TestCase("y ý ỳ ŷ ÿ ỹ ỷ ỵ")]
    [TestCase("d ḋ ď ḑ đ ḍ ḓ ḏ ð")]
    // An accent as a character has the same order as in a letter.
    [TestCase("a a\u0301 a\u0300 \u00E2 a\u0308 a\u0304 \u00E5")]
    [TestCase("ca-\u00E4 ca-\u0101 c\u00E1a")]
    [TestCase("a1 \u00E41 \u00E51 \u00E12")]
    [TestCase("\u1E01 \u00E5\u0323 b")]
    [Issue("453")]
    public void Accents_have_the_order_of_Excel(string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(expected.Split(' ').Reverse());
        ws.Cell("C1").SetDynamicFormulaA1("TEXTJOIN(\" \",TRUE,SORT(A:A))");
        Assert.AreEqual(expected, ws.Cell("C1").Value.ToString().TrimEnd());
    }

    // The accents of these languages are letters or have a different order. The results are not recorded.
    [TestCase("sv-SE", "\u00E4", "\u00E5", 1)]
    [TestCase("sv-SE", "\u00E4", "z", 1)]
    [TestCase("fr-CA", "cot\u00E9", "c\u00F4te", 1)]
    [TestCase("fr-FR", "cot\u00E9", "c\u00F4te", -1)]
    [TestCase("de-DE", "\u00E4", "\u00E5", -1)]
    [TestCase("de-DE", "\u00E5", "\u00E4b", -1)]
    [TestCase("en-US", "e\u0301", "\u00E9", 0)]
    [TestCase("en-US", "\u00E9\u200D", "\u00E9", 0)]
    [TestCase("en-US", "a\u200D\u00E9\u0001", "a\u00EA", -1)]
    [TestCase("en-US", "\u1EA5", "\u00E2\u0301", 0)]
    [TestCase("en-US", "\u33A1\u00E9", "m2\u00E9", 0)]
    [TestCase("en-US", "\u33A1\u00E9", "m2\u00E8", -1)]
    [TestCase("en-US", "\u200E\u00E4", "\u00E1", 1)]
    [TestCase("en-US", "\u01C6", "d\u017A", 1)]
    [TestCase("ro-RO", "\u015F", "\u0219", 0)]
    [TestCase("tr-TR", "\u0130\u00E9", "i\u00E9", 0)]
    [TestCase("hu-HU", "ccs\u00E9", "cscs\u00E9", 0)]
    [TestCase("lt-LT", "i\u0307\u0301", "\u00ED", 0)]
    [TestCase("en-US", "\u33AE\u0301", "\u33AE", 1)]
    [TestCase("en-US", "\u2177\u0301", "\u2177", 1)]
    [TestCase("en-US", "rad\u2215s\u0301", "rad\u2215s\u0300", -1)]
    [TestCase("en-US", "\u0142", "\u013A", 1)]
    [TestCase("en-US", "\u0142", "l\u0335", 0)]
    [TestCase("en-US", "\u0142a", "l\u00E1", 1)]
    [TestCase("en-US", "l\u0334a", "l\u00E1", 1)]
    [TestCase("en-US", "A M\u03B1\u0390\u03BF\u03C2", "A M\u03AC\u03B9\u03BF\u03C2", -1)]
    [TestCase("en-US", "\u039C\u03B1\u0390\u03BF\u03C2", "\u039C\u03AC\u03B9\u03BF\u03C2", -1)]
    [TestCase("en-US", "\u00E9\u0451", "\u00E8\u0435", -1)]
    [TestCase("en-US", "\u0451\u00E9", "\u0435\u00E8", 1)]
    [TestCase("en-US", "\u1F70", "\u1F71", 1)]
    [TestCase("en-US", "e\u0561\u0301", "\u00E9\u0561", -1)]
    [TestCase("en-US", "e1\u0301", "\u00E91", -1)]
    [TestCase("en-US", "e\u6F22\u0301", "\u00E9\u6F22", -1)]
    [TestCase("en-US", "e\uD83D\uDE00\u0301", "\u00E9\uD83D\uDE00", -1)]
    [TestCase("en-US", "\uA7A3a", "k\u00E1", 1)]
    [TestCase("en-US", "\u0141odz", "L\u00F3dz", 1)]
    [TestCase("en-US", "\u0111", "\u010F", 1)]
    [TestCase("en-US", "\u0110a", "D\u00E1", 1)]
    [TestCase("en-US", "\u0127a", "h\u00E1", 1)]
    [TestCase("en-US", "\u00F0a", "d\u00E1", 1)]
    [Issue("453")]
    public void Accents_have_the_order_of_the_alphabet(string culture, string left, string right, int expected)
    {
        var comparer = XLTextComparer.Get(CultureInfo.GetCultureInfo(culture));
        Assert.AreEqual(expected, Math.Sign(comparer.Compare(left, right)));
        Assert.AreEqual(-expected, Math.Sign(comparer.Compare(right, left)));
    }

    [Test]
    [Issue("253")]
    public void Long_texts_have_the_same_rules()
    {
        var comparer = XLTextComparer.Get(CultureInfo.CurrentCulture);
        var sharp = string.Concat(Enumerable.Repeat("a\u00DF b", 1000));
        var letters = string.Concat(Enumerable.Repeat("ASS B", 1000));

        Assert.AreEqual(0, comparer.Compare(sharp, letters));
        Assert.IsTrue(comparer.Equals(sharp, letters));
        Assert.AreEqual(comparer.GetHashCode(sharp), comparer.GetHashCode(letters));
        Assert.Less(comparer.Compare(sharp, letters + "-"), 0);
    }

    /// <summary>
    /// A cell removes the first apostrophe of a text, because it is the quote prefix.
    /// </summary>
    private static string ToCellText(string text) => text.StartsWith('\'') ? "'" + text : text;
}
