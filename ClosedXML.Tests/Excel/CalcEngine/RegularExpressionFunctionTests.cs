using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for <c>REGEXTEST</c>, <c>REGEXEXTRACT</c> and <c>REGEXREPLACE</c>. The expected values are the examples of the
/// Microsoft documentation, recorded results of Excel and results of PCRE2, the engine of Excel.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class RegularExpressionFunctionTests
{
    // Examples of the documentation
    [TestCase("REGEXTEST(\"alfalfa\",{\"a\",\"[a-z]\",\"[A-Z]\",\"[aeiou]\",\"[0-9]\"})", "TRUE,TRUE,FALSE,TRUE,FALSE")]
    [TestCase("REGEXTEST({\"(378) 555-4195\";\"+1(878) 555-8622\"},\"^\\([0-9]{3}\\) [0-9]{3}-[0-9]{4}$\")", "TRUE;FALSE")]
    [TestCase("REGEXEXTRACT(\"DylanWilliams\",\"[A-Z][a-z]+\")", "Dylan")]
    [TestCase("REGEXEXTRACT(\"DylanWilliams\",\"[A-Z][a-z]+\",1)", "Dylan,Williams")]
    [TestCase("REGEXREPLACE(\"SoniaBrown\",\"([A-Z][a-z]+)([A-Z][a-z]+)\",\"$2, $1\")", "Brown, Sonia")]
    [TestCase("REGEXREPLACE(\"(378) 555-4195\",\"[0-9]+-\",\"***-\")", "(378) ***-4195")]
    // REGEXTEST
    [TestCase("REGEXTEST(\"ABC\",\"abc\")", "FALSE")]
    [TestCase("REGEXTEST(\"ABC\",\"abc\",1)", "TRUE")]
    [TestCase("REGEXTEST(\"ABC\",\"abc\",TRUE)", "TRUE")]
    [TestCase("REGEXTEST(\"ABC\",\"abc\",1.9)", "TRUE")]
    [TestCase("REGEXTEST(\"ABC\",\"abc\",Z1)", "FALSE")] // A blank cell is 0
    [TestCase("REGEXTEST(\"ABC\",\"abc\",2)", "#VALUE!")]
    [TestCase("REGEXTEST(\"ABC\",\"abc\",-1)", "#VALUE!")]
    [TestCase("REGEXTEST(\"abc\",\"\")", "TRUE")]
    [TestCase("REGEXTEST(TRUE,\"TRUE\")", "TRUE")]
    [TestCase("REGEXTEST(12.5,\"^12\\.5$\")", "TRUE")]
    [TestCase("REGEXTEST(\"abc\",\"[\")", "#VALUE!")]
    [TestCase("REGEXTEST(#N/A,\"[\",#REF!)", "#N/A")]
    [TestCase("REGEXTEST(\"a\",#NUM!,#REF!)", "#NUM!")]
    [TestCase("REGEXTEST(\"a\",\"a\",#REF!)", "#REF!")]
    // REGEXEXTRACT
    [TestCase("REGEXEXTRACT(\"foo123bar456\",\"[0-9]+\")", "123")]
    [TestCase("REGEXEXTRACT(\"foo123bar456\",\"[0-9]+\",1)", "123,456")]
    [TestCase("REGEXEXTRACT(\"john@example\",\"(\\w+)@(\\w+)\",2)", "john,example")]
    [TestCase("REGEXEXTRACT(\"b\",\"(a)?(b)\",2)", ",b")] // A group without a match is an empty text
    [TestCase("REGEXEXTRACT(\"abc\",\"b\",2)", "#VALUE!")]
    [TestCase("REGEXEXTRACT(\"abc\",\"x\",2)", "#VALUE!")]
    [TestCase("REGEXEXTRACT(\"abc\",\"(x)\",2)", "#N/A")]
    [TestCase("REGEXEXTRACT(\"abc\",\"x\")", "#N/A")]
    [TestCase("REGEXEXTRACT(\"abc\",\"x\",1)", "#N/A")]
    [TestCase("REGEXEXTRACT(\"abc\",\"B\",0,1)", "b")]
    [TestCase("REGEXEXTRACT(\"abc\",\"b\",3)", "#VALUE!")]
    [TestCase("REGEXEXTRACT(\"abc\",\"b\",-1)", "#VALUE!")]
    [TestCase("REGEXEXTRACT(\"abc\",\"b\",#REF!,#NUM!)", "#REF!")]
    [TestCase("REGEXEXTRACT(\"abc\",\"b\",0,2)", "#VALUE!")]
    [TestCase("COLUMNS(REGEXEXTRACT(\"abc\",\"\",1))", "4")]
    [TestCase("TYPE(REGEXEXTRACT(\"abc\",\"b\",0))", "2")]
    [TestCase("TYPE(REGEXEXTRACT(\"abc\",\"b\",1))", "64")]
    [TestCase("REGEXEXTRACT({\"a1\";\"b2\";\"c\"},\"[0-9]\")", "1;2;#N/A")]
    [TestCase("COLUMNS(REGEXEXTRACT(REPT(\"a\",16384),\"a\",1))", "16384")]
    [TestCase("REGEXEXTRACT(REPT(\"a\",16385),\"a\",1)", "#NUM!")]
    // REGEXREPLACE
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\")", "a#b#c#")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",0)", "a#b#c#")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",2)", "a1b#c3")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",-1)", "a1b2c#")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",-3)", "a#b2c3")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",4)", "a1b2c3")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",-4)", "a1b2c3")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",1E300)", "a1b2c3")]
    [TestCase("REGEXREPLACE(\"a1b2c3\",\"[0-9]\",\"#\",-1E300)", "a1b2c3")]
    [TestCase("REGEXREPLACE(\"aBc\",\"b\",\"x\",,1)", "axc")]
    [TestCase("REGEXREPLACE(\"abc\",\"\",\"-\")", "-a-b-c-")]
    [TestCase("REGEXREPLACE(\"abc\",\"x\",\"$9\")", "abc")] // Without a match, nobody reads the replacement
    [TestCase("REGEXREPLACE(\"abc\",\"b\",\"$9\")", "#VALUE!")]
    [TestCase("REGEXREPLACE(\"abc\",\"(\",\"x\")", "#VALUE!")]
    [TestCase("REGEXREPLACE(\"abc\",\"b\",#NUM!,#REF!)", "#NUM!")]
    [TestCase("LEN(REGEXREPLACE(REPT(\"a\",16383),\"a\",\"bb\"))", "32766")]
    [TestCase("REGEXREPLACE(REPT(\"a\",16384),\"a\",\"bb\")", "#VALUE!")]
    [TestCase("REGEXREPLACE(REPT(\"a\",32767),\"a\",\"bb\",1)", "#VALUE!")]
    public void Function_gives_result(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1(formula);

        _ = ws.Cell("A1").Value;
        var range = ws.Range(ws.Cell("A1").FormulaReference!);
        Assert.AreEqual(expected, string.Join(";", range.Rows().Select(row => string.Join(",", row.Cells().Select(x => x.GetString())))));
    }

    // .NET counts the groups with a name after the other groups
    [TestCase("(?<x>a)(b)(?P<y>c)", "abc", "<$1$2$3${x}${y}>", "<abcac>")]
    [TestCase("(?'x'a)(b)", "ab", "$2$1", "ba")]
    // References to groups
    [TestCase("(a)(b)\\1\\2", "abab", "x", "x")]
    [TestCase("(a)(b)\\g2\\g{1}\\g{-1}", "abbab", "x", "x")]
    [TestCase("(?<n>a)\\k<n>\\k'n'\\k{n}\\g{n}(?P=n)", "aaaaaa", "x", "x")]
    [TestCase("(?:\\2b|(a)(c))+", "accb", "x", "x")] // The reference is before its group
    [TestCase("(?:\\g{+1}|(a))+", "aa", "x", "x")]
    [TestCase("(a)?(?(1)b|c)", "abc", "x", "xx")]
    [TestCase("(?<n>a)?(?(<n>)b|c)", "abc", "x", "xx")]
    [TestCase("(?(?=a)ab|c)", "abc", "x", "xx")]
    // Characters
    [TestCase("\\x41\\x{42}\\103\\o{104}\\0105", "ABCD\b5", "x", "x")]
    [TestCase("\\a\\e\\f\\n\\r\\t\\cA", "\a\u001B\f\n\r\t\u0001", "x", "x")]
    [TestCase("\\Q.*\\E.", ".*ab", "x", "xb")]
    [TestCase("\\Q.*", ".*ab", "x", "xab")]
    [TestCase("a{,}|b{|}", "a{,}b{}", "x", "xxx")] // PCRE2 reads the braces as characters
    [TestCase("a{,2}b", "aaab", "x", "ax")]
    [TestCase("a{ 1 ,\t2 }b", "aaab", "x", "ax")]
    [TestCase("a\\x", "a\0", "x", "x")]
    // Classes
    [TestCase("[]a]+", "a]b", "x", "xb")]
    [TestCase("[^]a]+", "a]b", "x", "a]x")]
    [TestCase("[a[]+", "a[b", "x", "xb")]
    [TestCase("[\\w.-]+", "a.b-c d", "x", "x x")]
    [TestCase("[\\b\\]\\x41-C]+", "\b]AB", "x", "x")]
    [TestCase("[\\Qa-c\\E]+", "a-b", "x", "xb")]
    [TestCase("[\\Qa\\E-c]+", "a-b", "x", "xb")]
    [TestCase("[a\\E]", "a", "x", "x")]
    [TestCase("[[:alpha:]]+", "aé日1", "x", "x1")]
    [TestCase("[[:^alpha:][:digit:]]+", "a1-", "x", "ax")]
    [TestCase("[[:upper:]]", "aB", "x", "ax")]
    [TestCase("[[:punct:]]+", "$+.a£", "x", "xa£")]
    [TestCase("[[:]+", "[:a", "x", "xa")]
    [TestCase("[[:graph:]]+", "a\u061C\u180E\u2066b\u00AD", "x", "x\u061C\u180E\u2066x")] // The other characters change only the direction
    [TestCase("[[:print:]]+", "a\u061C\u180E \u2066b\u00AD", "x", "x\u061Cx\u2066x")]
    [TestCase("[[:^print:]]+", "a\u061C\u180E \u2066b\u00AD", "x", "ax\u180E xb\u00AD")]
    [TestCase("\\s\\S", "\u180E\u0085a", "x", "\u180Ex")]
    [TestCase("\\h+|\\v+", "a \t\nb\u00A0", "x", "axxbx")]
    [TestCase("\\H+", "a \n", "x", "x x")]
    [TestCase("\\V+", "a \n", "x", "x\n")]
    [TestCase("\\R", "a\r\nb\u2028", "x", "axbx")]
    [TestCase("\\N{2}", "ab\nc", "x", "x\nc")]
    [TestCase("\\d+\\D", "٣1a", "x", "x")] // A digit of each language
    [TestCase("\\w+", "e\u0301²‿ a", "x", "x x")]
    [TestCase("\\W+", "a-²", "x", "ax²")]
    [TestCase("\\pL\\p{Lu}\\p{ lu }\\p{^L}\\P{L}\\P{^L}\\p{L&}", "aBC1-eF", "x", "x")]
    [TestCase("\\p{Any}+", "a\nb", "x", "x")]
    [TestCase("[\\p{Lu}1]", "aB1", "x", "axx")]
    [TestCase("[^\\p{Lu}1]", "aB1", "x", "xB1")]
    // Repetition and position
    [TestCase("a++b|a", "aab", "x", "x")]
    [TestCase("a*+a|b", "aab", "x", "aax")]
    [TestCase("a{1,2}+a", "aaa", "x", "x")]
    [TestCase("a{2,}?", "aaaa", "x", "xx")]
    [TestCase("(?>a+)b", "aab", "x", "x")]
    [TestCase("ab\\K\\d", "ab1c2", "x", "abxc2")]
    [TestCase("(?<=a)b(?!c)", "abab c", "x", "axax c")]
    [TestCase("(?<!a)b", "abb", "x", "abx")]
    [TestCase("a*?", "ab", "<$0>", "<><a><>b<>")] // A match after an empty match at the same position
    [TestCase("$", "a\n", "x", "ax\nx")]
    [TestCase("\\Ga|\\A-|b\\z|\\bc\\b", "aa c ab", "x", "xx x ax")]
    // Options
    [TestCase("(?i)a(?-i)a", "Aa AA", "x", "x AA")]
    [TestCase("(?i:a)a", "Aa AA", "x", "x AA")]
    [TestCase("(?im)^A(?^)a", "Aa\naa\naA", "x", "x\nx\naA")]
    [TestCase("(?m)^", "a\nb\n", "x", "xa\nxb\n")] // No line starts after the last line break
    [TestCase("(?s).+", "a\nb", "x", "x")]
    [TestCase("(?x) a [ ] b # c\n c", "a bc", "x", "x")]
    [TestCase("(?x:a b)c d", "abc d", "x", "x")]
    [TestCase("a(?#c)+", "aa", "x", "x")]
    [TestCase("(?xx) [ a b ] [^ c] [ d - e ] ", "b.e", "x", "x")]
    [TestCase("(?xx)(?x)[ a]", "b a", "x", "bxx")]
    [TestCase("(?x)[ a]", "b a", "x", "bxx")]
    [TestCase("(?n)(a)(?<n>b)", "ab", "${n}", "b")]
    [TestCase("(?n)(a)(?-n)(b)", "ab", "$1", "b")]
    [TestCase("(?U)a+", "aaa", "x", "xxx")]
    [TestCase("(?U)a+?", "aaa", "x", "x")]
    [TestCase("(?U)a++", "aaa", "x", "x")]
    [TestCase("(?U-U)a+", "aaa", "x", "x")]
    // One character with two UTF-16 units
    [TestCase(".", "a😀", "x", "xx")]
    [TestCase("[😀-😂]", "😁😃", "x", "x😃")]
    [TestCase("[^a😀]", "a😀😁", "x", "a😀x")]
    [TestCase("[^\\D]|a", "1😀a", "x", "x😀x")]
    [TestCase("[a😀]+|[😁]", "a😀😁", "x", "xx")]
    [TestCase("[\\x{FFFF}-\\x{10400}\\x{1F600}-\\x{1FAFF}]", "😀🩰𐐀", "x", "xxx")]
    [TestCase("[\\D]\\D\\W\\N", "😀😁😂😃", "x", "x")]
    [TestCase("[\\p{Lu}\\D]", "😀", "x", "x")]
    [TestCase("[^\\p{Lu}]", "A😀", "x", "Ax")]
    [TestCase("😀{2}", "😀😀", "x", "x")]
    [TestCase("", "😀", "x", "x😀x")]
    [TestCase("[😀]|[^😀]", "a", "x", "x")]
    [TestCase("[😀]", "a", "x", "a")]
    [TestCase("\\p{C}", "a😀", "", "a😀")] // The half of a pair is not a character
    [TestCase("[\\x{100}-\\x{FFFF}]", "😀", "", "😀")]
    [TestCase("[^\\x{100}-\\x{FFFF}]", "😀日", "", "日")]
    [TestCase("\\p{Any}", "😀", "x", "x")]
    [TestCase("^[\\x{80}-\\x{10FFFF}]{2}$", "😀", "x", "😀")]
    [TestCase("^[\\x{80}-\\x{10FFFF}]$", "😀", "x", "x")]
    [TestCase("[\\s\\S]", "😀", "x", "x")]
    [TestCase("\\p{So}", "a😀", "x", "ax")] // The categories of characters after U+FFFF
    [TestCase("\\P{So}", "a😀", "x", "x😀")]
    [TestCase("[^\\p{So}]", "a😀", "x", "x😀")]
    [TestCase("\\w+", "𠮷野家😀", "x", "x😀")]
    [TestCase("\\pL+", "𠮷野家1", "x", "x1")]
    [TestCase("[[:alpha:]]+", "𠮷野家1", "x", "x1")]
    [TestCase("[[:^alpha:]]", "𠮷😀", "x", "𠮷x")]
    [TestCase("[[:^print:]]", "a😀\n", "x", "a😀x")]
    [TestCase("[^[:print:]]", "a😀\n", "x", "a😀x")]
    [TestCase("[^[:^print:]]", "a😀\n", "x", "xx\n")]
    [TestCase("\\d", "𝟘1", "x", "xx")]
    [TestCase("\\D", "𝟘😀", "x", "𝟘x")]
    [TestCase("[\\D]", "𝟘😀", "x", "𝟘x")]
    [TestCase("\\W", "𠮷😀", "x", "𠮷x")]
    [TestCase("\\S", "😀 ", "x", "x ")]
    [TestCase("\\s", "😀 ", "x", "😀x")]
    [TestCase("\\p{Lu}", "𐐀𐐨", "x", "x𐐨")]
    [TestCase("\\p{L&}\\P{L&}", "𐐨😀", "x", "x")]
    [TestCase("[\\p{Lu}\\x{1F600}]", "𐐀😀😁", "x", "xx😁")]
    [TestCase("[^\\p{Lu}\\x{1F600}]", "𐐀😀😁", "x", "𐐀😀x")]
    [TestCase("[\\Q😀-\\E]", "😀-😁", "x", "xx😁")]
    [TestCase("\\b", "𠮷😀𠮷", "-", "-𠮷-😀-𠮷-")]
    [TestCase("\\B", "𠮷𠮷😀", "-", "𠮷-𠮷😀-")]
    [TestCase("\\b", "a½", "-", "-a½-")] // PCRE2 counts each number as a part of a word
    [TestCase("\\b", "a‍b", "-", "-a-‍-b-")]
    [TestCase("(?<=\\pL)\\p{So}(?!\\pL)", "𠮷😀😁a", "x", "𠮷x😁a")]
    [TestCase("(?<=[^a])b", "😀bab", "x", "😀xab")]
    [TestCase("\\p{Xan}+\\P{Xan}", "a1-", "x", "x")]
    [TestCase("\\p{Xwd}\\p{Xsp}\\p{Xps}", "a  ", "x", "x")]
    [TestCase("[[:^punct:]]+", "a$£.", "x", "x$x.")]
    [TestCase("\\N{U+41}[\\N{U+1F600}]", "A😀", "x", "x")]
    public void Pattern_has_syntax_of_pcre2(string pattern, string text, string replacement, string expected)
    {
        Assert.AreEqual(expected, Replace(text, pattern, replacement));
    }

    [TestCase("\\p{Lu}", "aB", "ax")]
    [TestCase("[[:lower:]]", "aB", "xB")]
    [TestCase("[\\p{Ll}b]", "aBC", "xxC")]
    [TestCase("[^\\P{Lu}b]", "aBC", "aBx")]
    [TestCase("\\p{Lu}", "𐐀𐐨", "x𐐨")]
    [TestCase("[\\p{Ll}b]", "𐐀𐐨B", "𐐀xx")]
    [TestCase("[^\\p{Ll}b]", "𐐀𐐨B", "x𐐨B")]
    public void Category_of_letters_keeps_its_case(string pattern, string text, string expected)
    {
        Assert.AreEqual(expected, Replace(text, pattern, "x", ignoresCase: true));
    }

    // U+212A is the sign for kelvin. Its other case is k.
    [TestCase("[[:^ascii:]]", "Kiosk é\u212A", "Kiosk xx")]
    [TestCase("[[:ascii:]]", "Kk\u212A😀", "xx\u212A😀")]
    [TestCase("[^[:ascii:]]", "Kk\u212A😀", "Kkxx")]
    [TestCase("[[:^ascii:]k]", "Kio\u212A", "xiox")]
    [TestCase("[^[:xdigit:]]", "aAk\u212A", "aAxx")]
    [TestCase("\\V", "k\n\u212A", "x\nx")]
    public void Named_set_does_not_get_other_case_of_characters(string pattern, string text, string expected)
    {
        Assert.AreEqual(expected, Replace(text, pattern, "x", ignoresCase: true));
    }

    // A large range has many characters without another case.
    [TestCase("[\\x{80}-\\x{FFFF}]", "Kiwi k é", "xiwi x x")]
    [TestCase("[^\\x{80}-\\x{FFFF}]", "Kiwi k é", "KxxxxkxÉ", "É")]
    [TestCase("[\\x{2000}-\\x{2200}\\x{4E00}-\\x{9FFF}\\x{410}-\\x{42F}]", "kK\u212Aя漢aå", "xxxxxax")]
    [TestCase("[\\x{0}-\\x{60}\\x{4E00}-\\x{9FFF}]", "zZ1漢é", "xxxxé")]
    [TestCase("[\\x{1000}-\\x{1042F}\\w-]", "𐐨𐑏-\u212Ak", "xxxxx")]
    [TestCase("[\\x{1000}-\\x{1040F}]", "𐐨𐑏😀k", "x𐑏😀x")]
    public void Large_range_ignores_case(string pattern, string text, string expected, string last = "é")
    {
        Assert.AreEqual(expected, Replace(text.Replace("é", last), pattern, "x", ignoresCase: true));
    }

    [TestCase("𐐀+", "𐐀𐐨𐐁", "x𐐁")]
    [TestCase("[𐐀-𐐂]+", "𐐀𐐨𐐁𐐩𐐃", "x𐐃")]
    [TestCase("[^𐐀]", "𐐀𐐨𐐁", "𐐀𐐨x")]
    [TestCase("(?-i)𐐀", "𐐀𐐨", "x𐐨")]
    [TestCase("(?-i:𐐀)𐐀", "𐐀𐐨", "x")]
    [TestCase("(?^)𐐀", "𐐀𐐨", "x𐐨")]
    public void Pattern_ignores_case_of_letters_with_two_units(string pattern, string text, string expected)
    {
        Assert.AreEqual(expected, Replace(text, pattern, "x", ignoresCase: true));
    }

    [TestCase("a**")]
    [TestCase("a{2}{3}")]
    [TestCase("^*")]
    [TestCase("\\b+")]
    [TestCase("*a")]
    [TestCase("a|+")]
    [TestCase("a{3,2}")]
    [TestCase("a{65536}")]
    [TestCase("(a")]
    [TestCase("a)")]
    [TestCase("[a")]
    [TestCase("[a\\")]
    [TestCase("[\\Qa]")]
    [TestCase("[c-a]")]
    [TestCase("[\\d-z]")]
    [TestCase("[a-\\d]")]
    [TestCase("[[:abc:]]")]
    [TestCase("a\\")]
    [TestCase("\\y")]
    [TestCase("\\u0041")]
    [TestCase("\\1")]
    [TestCase("\\8")]
    [TestCase("\\k<n>")]
    [TestCase("\\k")]
    [TestCase("\\k{1}")]
    [TestCase("\\g{0}")]
    [TestCase("\\g{-1}")]
    [TestCase("\\g<1>(a)")]
    [TestCase("(?<1a>a)")]
    [TestCase("(?<>a)")]
    [TestCase("(?<a>a)(?<a>b)")]
    [TestCase("(?<a")]
    [TestCase("(?")]
    [TestCase("(?1)(a)")]
    [TestCase("(?R)")]
    [TestCase("(?|a|b)")]
    [TestCase("(?J)a")]
    [TestCase("(?(1)a|b)")]
    [TestCase("(?(R)a|b)")]
    [TestCase("(?(?:a)a|b)")]
    [TestCase("(?(DEFINE)a)")]
    [TestCase("(*SKIP)a")]
    [TestCase("\\X")]
    [TestCase("\\N{A}")]
    [TestCase("\\N{U+}")]
    [TestCase("[\\N]")]
    [TestCase("\\p")]
    [TestCase("\\p{Han}")]
    [TestCase("\\p{Lu")]
    [TestCase("\\x{D800}")]
    [TestCase("\\x{110000}")]
    [TestCase("\\x{}")]
    [TestCase("\\o{8}")]
    public void Pattern_without_equivalent_is_error(string pattern)
    {
        Assert.AreEqual("#VALUE!", Replace("a", pattern, "x"));
    }

    [Test]
    public void Pattern_with_too_many_nested_groups_is_error()
    {
        Assert.AreEqual("x", Replace("a", new string('(', 250) + "a" + new string(')', 250), "x"));
        Assert.AreEqual("#VALUE!", Replace("a", new string('(', 251) + "a" + new string(')', 251), "x"));
    }

    // The matches of the pattern (?<n>b)(C) in abCd
    [TestCase("$0$&${0}\\g<0>", "bCbCbCbC")]
    [TestCase("$1${1}$n${n}$<n>\\1\\g<1>\\g<n>", "bbbbbbbb")]
    [TestCase("[$`|$'|$_]", "[a|d|abCd]")]
    [TestCase("$$\\$\\\\\\-", "$$\\-")]
    [TestCase("\\Q$1\\E$1", "$1b")]
    [TestCase("\\Q$1", "$1")]
    [TestCase("\\a\\b\\e\\f\\n\\r\\t\\v", "\a\b\u001B\f\n\r\t\v")]
    [TestCase("\\x41\\x{1F600}\\x\\o{102}\\101\\01", "A😀\0BA\u0001")]
    [TestCase("\\U$0-\\L$0-\\Ex$0", "BC-bc-xbC")]
    [TestCase("\\u$1$1\\l$2$2", "BbcC")]
    [TestCase("\\u\\L$0$0", "Bcbc")]
    [TestCase("\\L\\u$0$0", "Bcbc")]
    [TestCase("\\l\\U$0", "bC")]
    [TestCase("\\Uß\u0131\u01C6-\\LΣΑΣ-Σa", "ßI\u01C4-σας-σa")]
    [TestCase("\\U𐐨a\\L𐐀A\\E\\u𐐨a\\l𐐀A", "𐐀A𐐨a𐐀a𐐨A")]
    [TestCase("\\400", "#VALUE!")] // 40 is not a group
    [TestCase("$3", "#VALUE!")]
    [TestCase("$x", "#VALUE!")]
    [TestCase("$<1>", "#VALUE!")]
    [TestCase("${1", "#VALUE!")]
    [TestCase("${1:+a:b}", "#VALUE!")]
    [TestCase("$", "#VALUE!")]
    [TestCase("$-", "#VALUE!")]
    [TestCase("\\", "#VALUE!")]
    [TestCase("\\0", "#VALUE!")]
    [TestCase("\\y", "#VALUE!")]
    [TestCase("\\x{D800}", "#VALUE!")]
    public void Replacement_has_syntax_of_pcre2(string replacement, string expected)
    {
        Assert.AreEqual(expected.StartsWith('#') ? expected : $"a{expected}d", Replace("abCd", "(?<n>b)(C)", replacement));
    }

    [TestCase("tr-TR")]
    [TestCase("de-DE")]
    public void Result_does_not_depend_on_language(string culture)
    {
        var previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        try
        {
            Assert.AreEqual("xx-ı", Replace("iI-ı", "i", "x", ignoresCase: true));
            Assert.AreEqual("I", Replace("i", "i", "\\U$0"));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    // The boundary of a word is the longest item of a translated pattern.
    [Test]
    public void Pattern_that_is_too_long_after_translation_is_error()
    {
        var pattern = string.Concat(Enumerable.Repeat("\\b", 10000));
        Assert.AreEqual("#VALUE!", Replace("😀", pattern, "x"));
        Assert.AreEqual("xax", Replace("a", pattern, "x"));
    }

    [TestCase("😀 cat")]
    [TestCase("½ cat")]
    [TestCase("a\u200Db cat")]
    [TestCase("𐐀𝟘𠮷🏽 cat")]
    public void Text_with_special_character_accepts_long_pattern(string text)
    {
        var words = string.Join('|', "dog cow pig hen fox bee ant bat rat owl elk cat".Split(' ').Select(static x => $"\\b{x}\\b"));
        Assert.AreEqual(text.Replace("cat", "x"), Replace(text, words, "x"));
        Assert.AreEqual(text.Replace("cat", "x"), Replace(text, string.Concat(Enumerable.Repeat("\\b", 1000)) + "cat", "x"));
        Assert.AreEqual(text.Replace("cat", "x"), Replace(text, string.Concat(Enumerable.Repeat("\\p{Lu}?", 500)) + "cat", "x"));
    }

    // A pattern for one text must not give a wrong result for the next text.
    [Test]
    public void Texts_with_different_characters_have_own_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var texts = new[] { "😀", "𐐀", "𐐨", "𝟘", "😀𐐀", "𐐀😀", "🏽", "𠮷", "😀𝟘𠮷", "½", "a", "\U0010FFFF", "𐀀", "😁", "𐐀𐐨", "😀" };
        ws.Cell("A1").InsertData(texts);
        Assert.AreEqual("-|w|w|w|-w|w-|-|w|-ww|w|w|-|w|-|ww|-", GetResults("REGEXREPLACE(REGEXREPLACE(A1:A16,\"\\w\",\"w\"),\"[^w]\",\"-\")"));
        Assert.AreEqual("x|𐐀|𐐨|𝟘|x𐐀|𐐀x|🏽|𠮷|x𝟘𠮷|½|a|\U0010FFFF|𐀀|😁|𐐀𐐨|x", GetResults("REGEXREPLACE(A1:A16,\"[😀𐀁-𐀂]\",\"x\")"));
        Assert.AreEqual("😀|x|x|𝟘|😀x|x😀|🏽|𠮷|😀𝟘𠮷|½|a|\U0010FFFF|𐀀|😁|xx|😀", GetResults("REGEXREPLACE(A1:A16,\"[𐐀-𐐁]\",\"x\",0,1)"));
        Assert.AreEqual("x|𐐀|𐐨|x|x𐐀|𐐀x|x|x|xxx|x|x|x|x|x|𐐀𐐨|x", GetResults("REGEXREPLACE(A1:A16,\"[^𐐨-𐐩]\",\"x\",0,1)"));

        string GetResults(string formula)
        {
            ws.Cell("B1").SetDynamicFormulaA1($"TEXTJOIN(\"|\",FALSE,{formula})");
            return ws.Cell("B1").Value.GetText();
        }
    }

    [Test]
    public void Text_with_many_different_characters_is_fast()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = string.Concat(Enumerable.Range(0x10000, 0x4000).Take(16000).Reverse().Select(char.ConvertFromUtf32));
        ws.Cell("A2").FormulaA1 = "REPT(\"[^\\w𐀀]\",100)";
        var watch = Stopwatch.StartNew();
        Assert.AreEqual(false, ws.Evaluate("REGEXTEST(A1,A2&\"a\")"));
        Assert.AreEqual(true, ws.Evaluate("REGEXTEST(A1,\"^\\W*\\b(\\w+\\b\\W*)+$\",1)"));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(30)));
    }

    // The translation of a pattern with a class depends on the characters of the text.
    [Test]
    public void Column_with_different_characters_is_fast()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(Enumerable.Range(0, 10000).Select(static x => $"{char.ConvertFromUtf32(0x1F300 + x % 250)}{char.ConvertFromUtf32(0x20000 + x)} cat {x}"));
        var watch = Stopwatch.StartNew();
        ws.Cell("B1").SetDynamicFormulaA1("SUM(--REGEXTEST(A1:A10000,\"^\\p{So}\\w\\s\\bcat\\b\"))");
        Assert.AreEqual(10000, ws.Cell("B1").Value);
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(30)));
    }

    // The allocated memory does not depend on the speed of the machine. The work for a class must not depend on the number of
    // its items and on the number of characters at the same time.
    [TestCase("\"[\"&REPT(\"\\S\",16000)&\"]\"", "😀", true)]
    [TestCase("\"[^\"&REPT(\"\\S\",16000)&\"]\"", "a", false)]
    [TestCase("\"[\"&REPT(\"[:^word:]\",3600)&\"]\"", "😀", true)]
    [TestCase("\"[\"&REPT(\"𐐀-\U0010FFFF\",6500)&\"]\"", "😀", true)]
    [TestCase("\"[\"&REPT(\"!-\uFFFD\",10000)&\"]\"", "a", true)]
    [TestCase("REPT(\"[😀-\U0010FFFD]\",4000)", "😀", false)]
    [TestCase("REPT(\"[^a]\",8000)", "😀", false)]
    [TestCase("REPT(\"\\w|\",7000)&\"\\w\"", "1", true)]
    [TestCase("REPT(\"\\W|\\d|\",2000)&\"\\w\"", "😀", true)]
    [TestCase("REPT(\"[[:^ascii:]]\",2700)", "😀", false)]
    public void Long_pattern_with_large_sets_needs_little_memory(string pattern, string text, bool expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = text;
        ws.Cell("A2").FormulaA1 = pattern;
        var watch = Stopwatch.StartNew();
        foreach (var ignoresCase in new[] { 0, 1 })
        {
            var start = GC.GetAllocatedBytesForCurrentThread();
            Assert.AreEqual(expected, ws.Evaluate($"REGEXTEST(A1,A2,{ignoresCase})"));
            Assert.That(GC.GetAllocatedBytesForCurrentThread() - start, Is.LessThan(100_000_000));
        }

        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(60)));
    }

    [Test]
    public void Kept_patterns_have_a_limit_for_the_total_length()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= 40; ++row)
        {
            // Each pattern of .NET has approximately 100,000 characters, because each text has a different emoji.
            ws.Cell(row, 1).Value = char.ConvertFromUtf32(0x1F600 + row);
            ws.Cell(row, 2).FormulaA1 = $"REGEXTEST(A{row},REPT(\"\\p{{L}}|\",2000)&\"[\"&A{row}&\"]\")";
            Assert.AreEqual(true, ws.Cell(row, 2).Value);
            Assert.That(PcrePattern.CachedLength, Is.LessThan(PcrePattern.MaxCachedLength + 1_000_000));
        }
    }

    [TestCase("\"a\",\"\\X\",\"x\"")] // The pattern
    [TestCase("\"a\",\"(a)\",\"${1:+x:y}\"")] // The replacement
    [TestCase("REPT(\"a\",100)&\"b\",\"^(a+)+$\",\"x\"")] // The time limit
    [TestCase("\"b\",\"(a)\",\"${1:+x:y}\"", false)] // Without a match, the result is the same as in Excel
    [TestCase("\"a\",\"(a)\",\"$1\"", false)]
    public void Search_that_can_be_different_in_excel_is_recorded(string arguments, bool isRecorded = true)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").FormulaA1 = $"REGEXREPLACE({arguments})";
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(new List<IXLCell>(), records);
        Assert.AreEqual(isRecorded, records.Exists(x => x.Kind == XLCalculationRecordKind.EngineDifference));
    }

    // The engine of .NET 10 throws an IndexOutOfRangeException for this pattern. The match of PCRE2 is one of the letters Ⅳ.
    [Test]
    public void Failure_of_search_is_error()
    {
        var result = Replace("é\u0301𝟘ⅣⅣb𐄇𑀀", "(?U:(\\B|b)+)*+(?<=(?xx: [ \\d ] ))\\pL?\\D", "x");
        Assert.That(result, Is.AnyOf("#VALUE!", "é\u0301𝟘xⅣb𐄇𑀀"));
    }

    [Test]
    public void Search_that_needs_too_much_time_is_error()
    {
        var watch = Stopwatch.StartNew();
        Assert.AreEqual("#VALUE!", Replace(new string('a', 100) + "b", "^(a+)+$", "x"));

        // Each match needs little time, but the text has many matches.
        Assert.AreEqual("#VALUE!", Replace(new string('a', 32000), "a(?!(a|c)*b)", "x"));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Cancellation_stops_search()
    {
        using var cts = new CancellationTokenSource(TimeSpan.FromMilliseconds(300));
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = new string('a', 32767);

        // With a value in the last row, the calculation needs a result for each row.
        ws.Cell("C100000").Value = 0;
        ws.Cell("B1").SetDynamicFormulaA1("SUM(--REGEXTEST(IF(C1:C100000=0,A1),\"a+?b\"))");
        var watch = Stopwatch.StartNew();
        Assert.Throws<OperationCanceledException>(() => wb.RecalculateAllFormulas(new List<IXLCell>()));
        Assert.That(watch.Elapsed, Is.LessThan(TimeSpan.FromSeconds(20)));
    }

    [Test]
    public void Many_patterns_from_cells_are_correct()
    {
        // More patterns than the cache keeps
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("SUM(--REGEXTEST(SEQUENCE(250),\"^\"&SEQUENCE(250)&\"$\"))");
        Assert.AreEqual(250, ws.Cell("A1").Value);
    }

    [Test]
    public void Result_changes_with_source()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "a1b22";
        ws.Cell("B1").Value = "[0-9]+";
        ws.Cell("C1").SetDynamicFormulaA1("REGEXEXTRACT(A1,B1,1)");
        ws.Cell("C2").FormulaA1 = "REGEXREPLACE(A1,B1,\"-\")";
        ws.Cell("C3").FormulaA1 = "REGEXTEST(A1:A2,B1)";
        Assert.AreEqual("22", ws.Cell("D1").Value);
        Assert.AreEqual("a-b-", ws.Cell("C2").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("C3").Value); // The implicit intersection has no cell

        ws.Cell("B1").Value = "[a-z]";
        Assert.AreEqual("b", ws.Cell("D1").Value);
        Assert.AreEqual("-1-22", ws.Cell("C2").Value);

        ws.Cell("A1").Value = "x";
        Assert.AreEqual("x", ws.Cell("C1").Value);
        Assert.IsTrue(ws.Cell("D1").IsEmpty());
    }

    [Test]
    public void Saved_formula_has_prefixes_and_loads()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").SetDynamicFormulaA1("REGEXEXTRACT(REGEXREPLACE(\"a1b2\",\"b\",\"c\"),\"[a-z]\",1)");
            ws.Cell("A2").FormulaA1 = "REGEXTEST(\"a\",\"a\")";
            Assert.AreEqual("_xlfn.REGEXEXTRACT(_xlfn.REGEXREPLACE(\"a1b2\",\"b\",\"c\"),\"[a-z]\",1)", ws.Cell("A1").FormulaA1);
            Assert.AreEqual("_xlfn.REGEXTEST(\"a\",\"a\")", ws.Cell("A2").FormulaA1);
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("c", loaded.Worksheet(1).Cell("B1").Value);
        Assert.AreEqual(true, loaded.Worksheet(1).Cell("A2").Value);
    }

    private static string Replace(string text, string pattern, string replacement, bool ignoresCase = false)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = text;
        ws.Cell("A2").Value = pattern;
        ws.Cell("A3").Value = replacement;
        return ws.Evaluate($"REGEXREPLACE(A1&\"\",A2&\"\",A3&\"\",0,{(ignoresCase ? 1 : 0)})").ToString();
    }
}
