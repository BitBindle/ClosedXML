using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A set of characters that PCRE2 has a name for, e.g. <c>\w</c>, <c>\p{Lu}</c> or <c>[:alpha:]</c>.
/// </summary>
/// <param name="Basic">
/// The items of a .NET class for the characters up to U+FFFF. It can contain surrogates. They are not characters, so the
/// translation of a pattern removes them.
/// </param>
/// <param name="Categories">
/// The categories of the characters above U+FFFF. The bit with the number of a <see cref="UnicodeCategory"/> is for this category.
/// </param>
internal readonly record struct PcreCharacterSet(string Basic, int Categories)
{
    private const int AllCategories = (1 << 30) - 1;
    private const string HorizontalSpaces = @"\t\u0020\u00A0\u1680\u180E\u2000-\u200A\u202F\u205F\u3000";
    private const string OtherThanHorizontalSpaces =
        @"\u0000-\u0008\u000A-\u001F\u0021-\u009F\u00A1-\u167F\u1681-\u180D\u180F-\u1FFF\u200B-\u202E\u2030-\u205E\u2060-\u2FFF\u3001-\uFFFF";
    private const string WordCharacters = @"\p{L}\p{N}\p{Mn}\p{Pc}";
    private const string OtherThanWordCharacters = @"\p{C}\p{Z}\p{S}\p{Mc}\p{Me}\p{Pd}\p{Ps}\p{Pe}\p{Pi}\p{Pf}\p{Po}";
    private const string OtherThanVerticalSpaces = @"\u0000-\u0009\u000E-\u0084\u0086-\u2027\u202A-\uFFFF";
    private const string Spaces = HorizontalSpaces + VerticalSpaces;
    private const string OtherThanSpaces =
        @"\u0000-\u0008\u000E-\u001F\u0021-\u0084\u0086-\u009F\u00A1-\u167F\u1681-\u180D\u180F-\u1FFF\u200B-\u2027\u202A-\u202E\u2030-\u205E\u2060-\u2FFF\u3001-\uFFFF";

    /// <summary>
    /// The format characters that change the direction of a text are not in <c>[:graph:]</c>.
    /// </summary>
    private const string VisibleFormatCharacters =
        @"\u00AD\u0600-\u0605\u06DD\u070F\u0890\u0891\u08E2\u200B-\u200F\u202A-\u202E\u2060-\u2064\u206A-\u206F\uFEFF\uFFF9-\uFFFB";

    internal const string VerticalSpaces = @"\n-\r\u0085\u2028\u2029";

    /// <summary>
    /// The names of the categories, in the order of <see cref="UnicodeCategory"/>.
    /// </summary>
    private static readonly string[] CategoryNames =
    [
        "Lu", "Ll", "Lt", "Lm", "Lo", "Mn", "Mc", "Me", "Nd", "Nl", "No", "Zs", "Zl", "Zp", "Cc", "Cf", "Cs", "Co", "Pc", "Pd",
        "Ps", "Pe", "Pi", "Pf", "Po", "Sm", "Sc", "Sk", "So", "Cn",
    ];

    /// <summary>
    /// The symbols after the characters of ASCII. <c>[:punct:]</c> does not have them.
    /// </summary>
    private static readonly Lazy<string> OtherSymbols = new(GetOtherSymbols);

    /// <summary>
    /// The classes of POSIX, e.g. <c>[[:alpha:]]</c>, with their complements. The complement of <c>punct</c> needs a
    /// calculation, so it is <c>null</c>.
    /// </summary>
    private static readonly Dictionary<string, (string Set, string? Complement, int Categories)> PosixClasses = new(StringComparer.Ordinal)
    {
        { "alnum", (@"\p{L}\p{N}", @"\p{C}\p{Z}\p{S}\p{P}\p{M}", GetCategories("L", "N")) },
        { "alpha", (@"\p{L}", @"\P{L}", GetCategories("L")) },
        { "ascii", (@"\u0000-\u007F", @"\u0080-\uFFFF", 0) },
        { "blank", (HorizontalSpaces, OtherThanHorizontalSpaces, 0) },
        { "cntrl", (@"\p{Cc}", @"\P{Cc}", GetCategories("Cc")) },
        { "digit", (@"\p{Nd}", @"\P{Nd}", GetCategories("Nd")) },
        {
            "graph",
            (@"\p{L}\p{M}\p{N}\p{P}\p{S}" + VisibleFormatCharacters, @"\p{Cc}\p{Cn}\p{Co}\p{Z}\u061C\u180E\u2066-\u2069",
                GetCategories("L", "M", "N", "P", "S", "Cf"))
        },
        { "lower", (@"\p{Ll}", @"\P{Ll}", GetCategories("Ll")) },
        {
            "print",
            (@"\p{L}\p{M}\p{N}\p{P}\p{S}\p{Zs}\u180E" + VisibleFormatCharacters, @"\p{Cc}\p{Cn}\p{Co}\p{Zl}\p{Zp}\u061C\u2066-\u2069",
                GetCategories("L", "M", "N", "P", "S", "Cf", "Zs"))
        },
        { "punct", (@"\p{P}$+<=>\^`|~", null, GetCategories("P")) },
        { "space", (Spaces, OtherThanSpaces, 0) },
        { "upper", (@"\p{Lu}", @"\P{Lu}", GetCategories("Lu")) },
        { "word", (WordCharacters, OtherThanWordCharacters, GetCategories("L", "N", "Mn", "Pc")) },
        { "xdigit", ("0-9A-Fa-f", @"\u0000-/:-@G-`g-\uFFFF", 0) },
    };

    /// <summary>
    /// Get the set of a class of POSIX.
    /// </summary>
    /// <returns><c>null</c> if the class does not exist.</returns>
    internal static PcreCharacterSet? GetPosixClass(string name, bool isComplement)
    {
        if (!PosixClasses.TryGetValue(name, out var posixClass))
            return null;

        if (!isComplement)
            return new PcreCharacterSet(posixClass.Set, posixClass.Categories);

        var complement = posixClass.Complement ?? @"\p{L}\p{M}\p{N}\p{Z}\p{C}" + OtherSymbols.Value;
        return new PcreCharacterSet(complement, AllCategories & ~posixClass.Categories);
    }

    /// <summary>
    /// Get the set of an escape with one letter, e.g. <c>\w</c>.
    /// </summary>
    /// <returns><c>null</c> if the letter is not for a set.</returns>
    internal static PcreCharacterSet? GetEscape(char letter)
    {
        return letter switch
        {
            'd' or 'D' => GetPosixClass("digit", letter == 'D'),
            's' or 'S' => GetPosixClass("space", letter == 'S'),
            'w' or 'W' => GetPosixClass("word", letter == 'W'),
            'h' or 'H' => GetPosixClass("blank", letter == 'H'),
            'v' => new PcreCharacterSet(VerticalSpaces, 0),
            'V' => new PcreCharacterSet(OtherThanVerticalSpaces, AllCategories),
            _ => null
        };
    }

    /// <summary>
    /// Get the set of a property, e.g. <c>Lu</c> of <c>\p{Lu}</c>.
    /// </summary>
    /// <returns><c>null</c> if the property is not supported.</returns>
    internal static PcreCharacterSet? GetProperty(string name, bool isComplement)
    {
        switch (name)
        {
            case "Xan":
                return GetPosixClass("alnum", isComplement);
            case "Xps" or "Xsp":
                return GetPosixClass("space", isComplement);
            case "Xwd":
                return GetPosixClass("word", isComplement);
        }

        var categories = name switch
        {
            "Any" => AllCategories,
            "L&" => GetCategories("Lu", "Ll", "Lt"),
            _ => GetCategories(name)
        };
        if (categories == 0)
            return null;

        if (isComplement)
            categories = AllCategories & ~categories;

        var basic = new StringBuilder();
        for (var i = 0; i < CategoryNames.Length; ++i)
        {
            if ((categories & (1 << i)) != 0)
                basic.Append(@"\p{").Append(CategoryNames[i]).Append('}');
        }

        return new PcreCharacterSet(basic.ToString(), categories);
    }

    /// <summary>
    /// Get the categories with these names. The name with one letter is for all categories that start with the letter.
    /// </summary>
    private static int GetCategories(params ReadOnlySpan<string> names)
    {
        var categories = 0;
        foreach (var name in names)
        {
            for (var i = 0; i < CategoryNames.Length; ++i)
            {
                if (name == CategoryNames[i] || (name.Length == 1 && name[0] == CategoryNames[i][0]))
                    categories |= 1 << i;
            }
        }

        return categories;
    }

    private static string GetOtherSymbols()
    {
        var symbols = GetCategories("S");
        var set = new StringBuilder();
        for (var c = 0x80; c <= char.MaxValue; ++c)
        {
            if (!IsSymbol(c))
                continue;

            var first = c;
            while (c < char.MaxValue && IsSymbol(c + 1))
                c++;

            set.Append($@"\u{first:X4}-\u{c:X4}");
        }

        return set.ToString();

        bool IsSymbol(int c) => (symbols & (1 << (int)char.GetUnicodeCategory((char)c))) != 0;
    }
}
