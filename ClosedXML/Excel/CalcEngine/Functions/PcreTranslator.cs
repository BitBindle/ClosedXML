using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Translates a pattern of PCRE2, the engine of Excel, to a pattern of <see cref="System.Text.RegularExpressions.Regex"/>.
/// The result has a number for each group, because .NET counts the groups with a name after the other groups.
/// </summary>
/// <remarks>
/// The syntax is in <see href="https://www.pcre.org/current/doc/html/pcre2pattern.html">pcre2pattern</see>. Excel sets
/// the options <c>PCRE2_UTF</c> and <c>PCRE2_UCP</c>, so <c>\d</c>, <c>\s</c> and <c>\w</c> match the characters of all
/// languages.
/// </remarks>
internal sealed class PcreTranslator
{
    private const int MaxQuantifier = 65535;

    /// <summary>
    /// The maximum depth of groups. PCRE2 has the same limit.
    /// </summary>
    private const int MaxDepth = 250;

    private const int LastUtf16Unit = 0xFFFF;
    private const string SurrogatePair = @"[\uD800-\uDBFF][\uDC00-\uDFFF]";
    private const string HorizontalSpaces = @"\t\u0020\u00A0\u1680\u180E\u2000-\u200A\u202F\u205F\u3000";
    private const string OtherThanHorizontalSpaces =
        @"\u0000-\u0008\u000A-\u001F\u0021-\u009F\u00A1-\u167F\u1681-\u180D\u180F-\u1FFF\u200B-\u202E\u2030-\u205E\u2060-\u2FFF\u3001-\uFFFF";
    private const string WordCharacters = @"\p{L}\p{N}\p{Mn}\p{Pc}";
    private const string OtherThanWordCharacters = @"\p{C}\p{Z}\p{S}\p{Mc}\p{Me}\p{Pd}\p{Ps}\p{Pe}\p{Pi}\p{Pf}\p{Po}";
    private const string VerticalSpaces = @"\n-\r\u0085\u2028\u2029";
    private const string OtherThanVerticalSpaces = @"\u0000-\u0009\u000E-\u0084\u0086-\u2027\u202A-\uFFFF";

    /// <summary>
    /// The classes of POSIX, e.g. <c>[[:alpha:]]</c>, and their complements. A <c>null</c> complement is not supported.
    /// </summary>
    private static readonly Dictionary<string, (string Set, string? Complement)> PosixClasses = new(StringComparer.Ordinal)
    {
        { "alnum", (@"\p{L}\p{N}", @"\p{C}\p{Z}\p{S}\p{P}\p{M}") },
        { "alpha", (@"\p{L}", @"\P{L}") },
        { "ascii", (@"\u0000-\u007F", @"\u0080-\uFFFF") },
        { "blank", (HorizontalSpaces, OtherThanHorizontalSpaces) },
        { "cntrl", (@"\p{Cc}", @"\P{Cc}") },
        { "digit", (@"\p{Nd}", @"\P{Nd}") },
        { "graph", (@"\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}", @"\p{Cc}\p{Cn}\p{Co}\p{Cs}\p{Z}") },
        { "lower", (@"\p{Ll}", @"\P{Ll}") },
        { "print", (@"\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}\p{Zs}", @"\p{Cc}\p{Cn}\p{Co}\p{Cs}\p{Zl}\p{Zp}") },
        { "punct", (@"\p{P}$+<=>\^`|~", null) },
        { "space", (@"\s", @"\S") },
        { "upper", (@"\p{Lu}", @"\P{Lu}") },
        { "word", (WordCharacters, OtherThanWordCharacters) },
        { "xdigit", ("0-9A-Fa-f", @"\u0000-/:-@G-`g-\uFFFF") },
    };

    private static readonly HashSet<string> Categories = new(StringComparer.OrdinalIgnoreCase)
    {
        "C", "Cc", "Cf", "Cn", "Co", "Cs", "L", "Ll", "Lm", "Lo", "Lt", "Lu", "M", "Mc", "Me", "Mn", "N", "Nd", "Nl", "No",
        "P", "Pc", "Pd", "Pe", "Pf", "Pi", "Po", "Ps", "S", "Sc", "Sk", "Sm", "So", "Z", "Zl", "Zp", "Zs",
    };

    private readonly string _pattern;

    /// <summary>
    /// Can the text have a character of two UTF-16 units, e.g. an emoji? PCRE2 reads it as one character.
    /// </summary>
    private readonly bool _hasSurrogatePairs;

    /// <summary>
    /// The number of all groups in the pattern. It is not known when the translator reads the pattern the first time.
    /// </summary>
    private readonly int? _totalGroups;

    private readonly Dictionary<string, int> _allNames;
    private readonly Dictionary<string, int> _names = new(StringComparer.Ordinal);
    private readonly StringBuilder _output = new();
    private readonly Stack<(int Start, bool IsExtended, bool IsMultiline)> _openGroups = new();
    private int _position;
    private int _groupCount;
    private bool _isExtended;
    private bool _isMultiline;
    private bool _keepsStart;

    /// <summary>
    /// The position in the output of the item that a quantifier can repeat, or -1.
    /// </summary>
    private int _itemStart = -1;

    private PcreTranslator(string pattern, bool hasSurrogatePairs, int? totalGroups, Dictionary<string, int> allNames)
    {
        _pattern = pattern;
        _hasSurrogatePairs = hasSurrogatePairs;
        _totalGroups = totalGroups;
        _allNames = allNames;
    }

    private bool IsEnd => _position >= _pattern.Length;

    /// <summary>
    /// Translate a pattern.
    /// </summary>
    /// <param name="pattern">The pattern of PCRE2.</param>
    /// <param name="hasSurrogatePairs">Can the text have a character of two UTF-16 units?</param>
    /// <exception cref="FormatException">The pattern is not correct.</exception>
    /// <exception cref="NotSupportedException">The pattern has an item without an equivalent in .NET.</exception>
    internal static Result Translate(string pattern, bool hasSurrogatePairs)
    {
        // A reference can be before its group. So the first translation finds the number and the names of the groups.
        var names = new Dictionary<string, int>(StringComparer.Ordinal);
        var first = new PcreTranslator(pattern, hasSurrogatePairs, null, names);
        first.Translate();
        var translator = new PcreTranslator(pattern, hasSurrogatePairs, first._groupCount, first._names);
        translator.Translate();
        return new Result(translator._output.ToString(), translator._groupCount, translator._names, translator._keepsStart);
    }

    private void Translate()
    {
        while (!IsEnd)
        {
            var c = _pattern[_position];
            if (_isExtended && SkipExtended(c))
                continue;

            switch (c)
            {
                case '\\':
                    ReadEscape();
                    break;
                case '[':
                    _position++;
                    AddItem(ReadClass());
                    break;
                case '(':
                    ReadGroupStart();
                    break;
                case ')':
                    if (!_openGroups.TryPop(out var group))
                        throw new FormatException("A parenthesis has no start.");

                    _position++;
                    _output.Append(')');
                    _isExtended = group.IsExtended;
                    _isMultiline = group.IsMultiline;
                    _itemStart = group.Start;
                    break;
                case '|':
                    _position++;
                    _output.Append('|');
                    _itemStart = -1;
                    break;
                case '.':
                    _position++;
                    AddItem(_hasSurrogatePairs ? $"(?>{SurrogatePair}|.)" : ".");
                    break;
                case '^':
                    // In a text of several lines, PCRE2 has no line after a line break at the end.
                    _position++;
                    AddPosition(_isMultiline ? @"(?:^(?!\z)|\A)" : "^");
                    break;
                case '$':
                    _position++;
                    AddPosition("$");
                    break;
                case '*' or '+' or '?':
                case '{' when IsQuantifier():
                    ReadQuantifier();
                    break;
                default:
                    AddCharacter(ReadCharacter());
                    break;
            }
        }

        if (_openGroups.Count > 0)
            throw new FormatException("A parenthesis has no end.");
    }

    /// <summary>
    /// The option <c>x</c> ignores spaces and comments. The output does not have them, so .NET does not need the option.
    /// </summary>
    private bool SkipExtended(char c)
    {
        if (c == '#')
        {
            var end = _pattern.IndexOf('\n', _position);
            _position = end < 0 ? _pattern.Length : end + 1;
            return true;
        }

        if (c is not (' ' or (>= '\t' and <= '\r') or '\u0085' or '\u200E' or '\u200F' or '\u2028' or '\u2029'))
            return false;

        _position++;
        return true;
    }

    private void AddItem(string item)
    {
        _itemStart = _output.Length;
        _output.Append(item);
    }

    /// <summary>
    /// Add an item that is only a position. A quantifier can't repeat it.
    /// </summary>
    private void AddPosition(string item)
    {
        _output.Append(item);
        _itemStart = -1;
    }

    private void AddCharacter(int codePoint)
    {
        // A quantifier repeats the two units of a surrogate pair.
        AddItem(codePoint <= LastUtf16Unit ? Escape(codePoint) : $"(?:{EscapePair(codePoint)})");
    }

    private static string Escape(int unit) => char.IsAsciiLetterOrDigit((char)unit) ? ((char)unit).ToString() : $@"\u{unit:X4}";

    private static string EscapePair(int codePoint)
    {
        var pair = char.ConvertFromUtf32(codePoint);
        return Escape(pair[0]) + Escape(pair[1]);
    }

    private int ReadCharacter()
    {
        var codePoint = char.IsSurrogatePair(_pattern, _position) ? char.ConvertToUtf32(_pattern, _position) : _pattern[_position];
        _position += codePoint > LastUtf16Unit ? 2 : 1;
        return codePoint;
    }

    private bool TryRead(string text)
    {
        if (string.CompareOrdinal(_pattern, _position, text, 0, text.Length) != 0)
            return false;

        _position += text.Length;
        return true;
    }

    private string ReadUntil(char end)
    {
        var endPosition = _pattern.IndexOf(end, _position);
        if (endPosition < 0)
            throw new FormatException($"The character {end} is missing.");

        var text = _pattern[_position..endPosition];
        _position = endPosition + 1;
        return text;
    }

    /// <summary>
    /// Is the brace the start of a quantifier, e.g. <c>{2}</c>, <c>{2,}</c> or <c>{2,5}</c>? If not, it is a character.
    /// </summary>
    private bool IsQuantifier()
    {
        if (IsEnd || _pattern[_position] != '{')
            return false;

        var i = _position + 1;
        var start = i;
        SkipDigits();
        if (i == start)
            return false;

        if (i < _pattern.Length && _pattern[i] == ',')
        {
            i++;
            SkipDigits();
        }

        return i < _pattern.Length && _pattern[i] == '}';

        void SkipDigits()
        {
            while (i < _pattern.Length && char.IsAsciiDigit(_pattern[i]))
                i++;
        }
    }

    private void ReadQuantifier()
    {
        if (_itemStart < 0)
            throw new FormatException("A quantifier has nothing to repeat.");

        var quantifier = _pattern[_position++];
        if (quantifier == '{')
        {
            var limits = ReadUntil('}').Split(',');
            var minimum = ParseLimit(limits[0]);
            if (limits.Length > 1 && limits[1].Length > 0 && ParseLimit(limits[1]) < minimum)
                throw new FormatException("The maximum of a quantifier is less than its minimum.");

            _output.Append('{').AppendJoin(',', limits).Append('}');
        }
        else
        {
            _output.Append(quantifier);
        }

        // .NET has no possessive quantifier, but the atomic group is the same.
        if (TryRead("+"))
            _output.Insert(_itemStart, "(?>").Append(')');
        else if (TryRead("?"))
            _output.Append('?');

        // A quantifier can't repeat an item with a quantifier.
        _itemStart = -1;

        static int ParseLimit(string text)
        {
            return int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var limit) && limit <= MaxQuantifier
                ? limit
                : throw new FormatException("The number of a quantifier is too large.");
        }
    }

    private void ReadGroupStart()
    {
        _position++;
        if (!IsEnd && _pattern[_position] == '*')
            throw new NotSupportedException("The control of backtracking is not supported.");

        if (!TryRead("?"))
        {
            OpenGroup($"(?<{++_groupCount}>");
            return;
        }

        if (TryRead("#"))
        {
            ReadUntil(')');
            return;
        }

        foreach (var start in (ReadOnlySpan<string>)[":", "=", "!", ">", "<=", "<!"])
        {
            if (TryRead(start))
            {
                OpenGroup("(?" + start);
                return;
            }
        }

        if (TryRead("P="))
        {
            AddReference(GetGroup(ReadUntil(')')));
            return;
        }

        if (TryRead("P<") || TryRead("<"))
            OpenNamedGroup(ReadUntil('>'));
        else if (TryRead("'"))
            OpenNamedGroup(ReadUntil('\''));
        else if (!IsEnd && _pattern[_position] == '(')
            ReadCondition();
        else
            ReadOptions();
    }

    private void OpenGroup(string start)
    {
        if (_openGroups.Count == MaxDepth)
            throw new FormatException("The pattern has too many nested groups.");

        _openGroups.Push((_output.Length, _isExtended, _isMultiline));
        _output.Append(start);
        _itemStart = -1;
    }

    private void OpenNamedGroup(string name)
    {
        if (!IsName(name) || !_names.TryAdd(name, ++_groupCount))
            throw new FormatException("The name of a group is not correct.");

        OpenGroup($"(?<{_groupCount}>");
    }

    internal static bool IsName(string text)
    {
        if (text.Length == 0 || char.IsAsciiDigit(text[0]))
            return false;

        foreach (var c in text)
        {
            if (!char.IsLetterOrDigit(c) && c != '_')
                return false;
        }

        return true;
    }

    /// <summary>
    /// Read the condition of <c>(?(condition)yes|no)</c>. It is a group or a look at the text before or after the position.
    /// </summary>
    private void ReadCondition()
    {
        if (string.CompareOrdinal(_pattern, _position, "(?", 0, 2) == 0)
        {
            // The parenthesis is the start of the next group.
            var isLook = _position + 2 < _pattern.Length && _pattern[_position + 2] is '=' or '!' or '<';
            if (!isLook)
                throw new FormatException("The condition is not correct.");

            OpenGroup("(?");
            return;
        }

        _position++;
        var condition = ReadUntil(')');
        if (condition is ['<', .., '>'] or ['\'', .., '\''])
            condition = condition[1..^1];
        else if (condition is "R" or "DEFINE" || condition.StartsWith("VERSION", StringComparison.Ordinal) || condition.StartsWith("R&", StringComparison.Ordinal))
            throw new NotSupportedException("The condition is not supported.");

        OpenGroup($"(?({GetGroup(condition)})");
    }

    /// <summary>
    /// Read options, e.g. <c>(?i)</c> or <c>(?i-s:text)</c>.
    /// </summary>
    private void ReadOptions()
    {
        var enabled = new StringBuilder();
        var disabled = new StringBuilder();
        var isEnabled = true;
        var isExtended = _isExtended;
        var isMultiline = _isMultiline;
        if (TryRead("^"))
        {
            // The circumflex is the start of a group with only the options after it.
            disabled.Append("ims");
            isExtended = isMultiline = false;
        }

        while (true)
        {
            if (IsEnd)
                throw new FormatException("A parenthesis has no end.");

            var option = _pattern[_position++];
            switch (option)
            {
                case 'i' or 'm' or 's':
                    (isEnabled ? enabled : disabled).Append(option);
                    isMultiline = option == 'm' ? isEnabled : isMultiline;
                    continue;
                case 'x' when IsEnd || _pattern[_position] != 'x':
                    isExtended = isEnabled;
                    continue;
                case '-' when isEnabled && (IsEnd || !char.IsAsciiDigit(_pattern[_position])):
                    isEnabled = false;
                    continue;
                case ')' or ':':
                    break;
                default:
                    // Other examples are a recursion and a group with a branch reset.
                    throw new NotSupportedException("The group is not supported.");
            }

            // The options after the hyphen are first, because an option after a circumflex has priority.
            var options = disabled.Length > 0 ? $"-{disabled}+{enabled}" : enabled.ToString();
            if (option == ':')
                OpenGroup($"(?{options}:");
            else if (options.Length > 0)
                _output.Append($"(?{options})");

            // The options without a group are valid up to the end of the group that contains them.
            _isExtended = isExtended;
            _isMultiline = isMultiline;
            _itemStart = -1;
            return;
        }
    }

    /// <summary>
    /// Get the number of the group for a name, a number or a relative number, e.g. <c>-1</c> for the previous group.
    /// </summary>
    private int GetGroup(string group)
    {
        int number;
        if (group.Length > 1 && group[0] is '-' or '+')
        {
            if (!int.TryParse(group.AsSpan(1), NumberStyles.None, CultureInfo.InvariantCulture, out number) || number == 0)
                throw new FormatException("The group is not correct.");

            number = group[0] == '-' ? _groupCount + 1 - number : _groupCount + number;
        }
        else if (!int.TryParse(group, NumberStyles.None, CultureInfo.InvariantCulture, out number))
        {
            // The first translation does not know the groups after this position.
            if (!_allNames.TryGetValue(group, out number) && _totalGroups is not null)
                throw new FormatException("The group does not exist.");

            return number;
        }

        if (number < 1 || number > _totalGroups)
            throw new FormatException("The group does not exist.");

        return number;
    }

    private void AddReference(int group) => AddItem($@"\k<{group}>");

    private void ReadEscape()
    {
        _position++;
        if (IsEnd)
            throw new FormatException("The pattern ends with a backslash.");

        if (TryReadSet(out var set, out var isComplement, out var dependsOnCase))
        {
            if (dependsOnCase)
                set = $"(?-i:[{set}])";
            else
                set = $"[{set}]";

            AddItem(_hasSurrogatePairs && isComplement ? $"(?>{SurrogatePair}|{set})" : set);
            return;
        }

        var c = _pattern[_position];
        if (char.IsAsciiDigit(c) && c != '0' && TryReadReference(out var group))
        {
            AddReference(group);
            return;
        }

        switch (c)
        {
            case 'Q':
                _position++;
                var end = _pattern.IndexOf(@"\E", _position, StringComparison.Ordinal);
                end = end < 0 ? _pattern.Length : end;
                while (_position < end)
                    AddCharacter(ReadCharacter());

                return;
            case 'E':
                _position++;
                return;
            case 'A' or 'Z' or 'z' or 'G' or 'b' or 'B':
                _position++;
                AddPosition($@"\{c}");
                return;
            case 'K':
                // The start of the match is the position of this group, which is after all other groups.
                _position++;
                _keepsStart = true;
                AddPosition($"(?<{(_totalGroups ?? 0) + 1}>)");
                return;
            case 'R':
                _position++;
                AddItem($@"(?>\r\n|[{VerticalSpaces}])");
                return;
            case 'N':
                _position++;
                if (!IsEnd && _pattern[_position] == '{' && !IsQuantifier())
                    throw new NotSupportedException("The name of a character is not supported.");

                AddItem(_hasSurrogatePairs ? $@"(?>{SurrogatePair}|[^\n])" : @"[^\n]");
                return;
            case 'k':
                _position++;
                AddReference(GetGroup(ReadName()));
                return;
            case 'g':
                _position++;
                AddReference(GetGroup(ReadGroupReference()));
                return;
            default:
                AddCharacter(ReadEscapedCharacter(isInClass: false));
                return;
        }
    }

    private string ReadName()
    {
        string name;
        if (TryRead("{"))
            name = ReadUntil('}');
        else if (TryRead("<"))
            name = ReadUntil('>');
        else if (TryRead("'"))
            name = ReadUntil('\'');
        else
            throw new FormatException("The name of a group is missing.");

        return IsName(name) ? name : throw new FormatException("The name of a group is not correct.");
    }

    private string ReadGroupReference()
    {
        if (TryRead("{"))
            return ReadUntil('}');

        if (!IsEnd && _pattern[_position] is '<' or '\'')
            throw new NotSupportedException("A call of a group is not supported.");

        var start = _position;
        if (!IsEnd && _pattern[_position] is '-' or '+')
            _position++;

        while (!IsEnd && char.IsAsciiDigit(_pattern[_position]))
            _position++;

        return _pattern[start.._position];
    }

    /// <summary>
    /// Read a reference to a group with a number. A number with more digits than the number of groups is an octal code.
    /// </summary>
    private bool TryReadReference(out int group)
    {
        var end = _position;
        while (end < _pattern.Length && char.IsAsciiDigit(_pattern[end]))
            end++;

        var isNumber = int.TryParse(_pattern.AsSpan(_position, end - _position), NumberStyles.None, CultureInfo.InvariantCulture, out group);
        if (!isNumber || (group > 9 && group > (_totalGroups ?? _groupCount)))
            return false;

        if (group > _totalGroups)
            throw new FormatException("The group does not exist.");

        _position = end;
        return true;
    }

    /// <summary>
    /// Read the letter of an escape that stands for more than one character, e.g. <c>\d</c> or <c>\p{Lu}</c>.
    /// </summary>
    /// <param name="set">The set for a class of .NET.</param>
    /// <param name="isComplement">Does the set have the characters that are not in the class of PCRE2?</param>
    /// <param name="dependsOnCase">Is the set for one case of letters? The option <c>i</c> does not change it.</param>
    private bool TryReadSet(out string set, out bool isComplement, out bool dependsOnCase)
    {
        dependsOnCase = false;
        var letter = _pattern[_position];
        isComplement = char.IsAsciiLetterUpper(letter);
        set = letter switch
        {
            'd' or 'D' or 's' or 'S' => $@"\{letter}",
            'w' => WordCharacters,
            'W' => OtherThanWordCharacters,
            'h' => HorizontalSpaces,
            'H' => OtherThanHorizontalSpaces,
            'v' => VerticalSpaces,
            'V' => OtherThanVerticalSpaces,
            _ => string.Empty
        };
        if (set.Length > 0)
        {
            _position++;
            return true;
        }

        if (letter is not ('p' or 'P'))
            return false;

        _position++;
        if (IsEnd)
            throw new FormatException("The name of a property is missing.");

        var name = TryRead("{") ? ReadUntil('}') : _pattern[_position++].ToString();
        if (name.StartsWith('^'))
        {
            name = name[1..];
            isComplement = !isComplement;
        }

        // PCRE2 ignores the case and the spaces of the name.
        name = name.Trim(' ');
        name = name.Length > 0 ? char.ToUpperInvariant(name[0]) + name[1..].ToLowerInvariant() : name;
        dependsOnCase = name is "Lu" or "Ll" or "Lt";
        if (name == "L&" && !isComplement)
            set = @"\p{Lu}\p{Ll}\p{Lt}";
        else if (name == "Any" && !isComplement)
            set = @"\s\S";
        else if (Categories.Contains(name))
            set = $@"\{(isComplement ? 'P' : 'p')}{{{name}}}";
        else
            throw new NotSupportedException("The property is not supported.");

        return true;
    }

    /// <summary>
    /// Read the character after a backslash.
    /// </summary>
    private int ReadEscapedCharacter(bool isInClass)
    {
        var c = _pattern[_position];
        if (!char.IsAsciiLetterOrDigit(c))
            return ReadCharacter();

        if (char.IsAsciiDigit(c))
            return ReadOctal(isInClass || c == '0');

        _position++;
        switch (c)
        {
            case 'a':
                return '\a';
            case 'b' when isInClass:
                return '\b';
            case 'e':
                return '\u001B';
            case 'f':
                return '\f';
            case 'n':
                return '\n';
            case 'r':
                return '\r';
            case 't':
                return '\t';
            case 'c' when !IsEnd && _pattern[_position] is >= ' ' and <= '~':
                return char.ToUpperInvariant(_pattern[_position++]) ^ 0x40;
            case 'x' when !TryRead("{"):
                var start = _position;
                while (_position < start + 2 && !IsEnd && char.IsAsciiHexDigit(_pattern[_position]))
                    _position++;

                return start == _position ? 0 : int.Parse(_pattern.AsSpan(start, _position - start), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            case 'x':
                return ParseCodePoint(ReadUntil('}'), 16);
            case 'o' when TryRead("{"):
                return ParseCodePoint(ReadUntil('}'), 8);
            default:
                throw new FormatException($"The escape of {c} is not correct.");
        }
    }

    private int ReadOctal(bool isOctal)
    {
        var start = _position;
        while (_position < start + 3 && !IsEnd && _pattern[_position] is >= '0' and <= '7')
            _position++;

        // A number that is not a group and not an octal code is an error, e.g. \9 without a group.
        if (_position == start || (!isOctal && _position == start + 1))
            throw new FormatException("The group does not exist.");

        return ParseCodePoint(_pattern[start.._position], 8);
    }

    /// <summary>
    /// Get the code of a character. The code of a surrogate is not a character.
    /// </summary>
    internal static int ParseCodePoint(string digits, int numberBase)
    {
        var codePoint = 0;
        foreach (var c in digits)
        {
            var digit = char.IsAsciiHexDigit(c) ? Convert.ToInt32(c.ToString(), 16) : numberBase;
            codePoint = codePoint * numberBase + digit;
            if (digit >= numberBase || codePoint > 0x10FFFF)
                throw new FormatException("The code of a character is not correct.");
        }

        return digits.Length > 0 && codePoint is < 0xD800 or > 0xDFFF
            ? codePoint
            : throw new FormatException("The code of a character is not correct.");
    }

    /// <summary>
    /// Read a class, e.g. <c>[^a-z\d]</c>. The position is after the opening bracket.
    /// </summary>
    private string ReadClass()
    {
        var isNegated = TryRead("^");
        var set = new StringBuilder();
        var caseSet = new StringBuilder();
        var pairs = new List<string>();
        var hasComplement = false;
        var isFirst = true;
        while (true)
        {
            if (IsEnd)
                throw new FormatException("A bracket has no end.");

            // A closing bracket at the start is a character.
            if (!isFirst && TryRead("]"))
                break;

            isFirst = false;
            var start = _position;
            var item = ReadClassItem(set, caseSet, ref hasComplement);
            var isRange = _position + 1 < _pattern.Length && _pattern[_position] == '-' && _pattern[_position + 1] != ']';
            if (item is not { } first)
            {
                // The quotes \Q and \E are not a class, so a hyphen after them is a character.
                if (isRange && string.CompareOrdinal(_pattern, _position - 2, @"\E", 0, 2) != 0)
                    throw new FormatException("A class can't be the start of a range.");

                continue;
            }

            var last = first;
            if (isRange)
            {
                _position++;
                last = ReadClassItem(set, caseSet, ref hasComplement) ?? throw new FormatException("A class can't be the end of a range.");
            }

            if (last < first)
                throw new FormatException("The start of a range is after its end.");

            if (first <= LastUtf16Unit)
            {
                set.Append(Escape(first));
                if (last > first)
                    set.Append('-').Append(Escape(Math.Min(last, LastUtf16Unit)));
            }

            if (last > LastUtf16Unit)
                AddPairs(pairs, Math.Max(first, LastUtf16Unit + 1), last);
        }

        // The option i changes a category in a class, so a part of the pattern without the option has the categories.
        if (caseSet.Length > 0)
        {
            var other = set.Length == 0 ? "(?!)" : $"[{set}]";
            pairs.Insert(0, $"(?-i:[{caseSet}])|{other}");
            var allItems = string.Join('|', pairs);
            var any = _hasSurrogatePairs ? $@"(?:{SurrogatePair}|[\s\S])" : @"[\s\S]";
            if (_hasSurrogatePairs && hasComplement)
                allItems = $"{SurrogatePair}|{allItems}";

            return isNegated ? $"(?:(?!{allItems}){any})" : $"(?>{allItems})";
        }

        if (!_hasSurrogatePairs)
        {
            // No text has the pairs. A class without a character never matches, or it always matches if it is negated.
            if (set.Length == 0)
                return isNegated ? @"[\s\S]" : "(?!)";

            return isNegated ? $"[^{set}]" : $"[{set}]";
        }

        var allPairs = string.Join('|', pairs);
        if (isNegated)
        {
            // A set with a complement, e.g. \D, contains the pairs, so the negated class does not.
            var otherPairs = pairs.Count > 0 ? $"(?!{allPairs}){SurrogatePair}" : SurrogatePair;
            return hasComplement ? $@"[^{set}\uD800-\uDFFF]" : $@"(?>{otherPairs}|[^{set}\uD800-\uDFFF])";
        }

        if (hasComplement)
            return $"(?>{SurrogatePair}|[{set}])";

        if (pairs.Count == 0)
            return $"[{set}]";

        return set.Length == 0 ? $"(?:{allPairs})" : $"(?:{allPairs}|[{set}])";
    }

    /// <summary>
    /// Read one item of a class. The result is <c>null</c> if the item is not one character.
    /// </summary>
    /// <param name="set">The items of the class that are not one character.</param>
    /// <param name="caseSet">The categories for one case of letters.</param>
    /// <param name="hasComplement">Does the class contain all surrogate pairs?</param>
    private int? ReadClassItem(StringBuilder set, StringBuilder caseSet, ref bool hasComplement)
    {
        if (IsPosixClass())
        {
            _position += 2;
            var isComplement = TryRead("^");
            var name = ReadUntil(':');
            if (!PosixClasses.TryGetValue(name, out var posixClass))
                throw new FormatException("The class of POSIX is not correct.");

            _position++;
            hasComplement |= isComplement;
            (name is "lower" or "upper" ? caseSet : set).Append(isComplement ? posixClass.Complement ?? throw new NotSupportedException("The class of POSIX is not supported.") : posixClass.Set);
            return null;
        }

        if (!TryRead(@"\"))
            return ReadCharacter();

        if (IsEnd)
            throw new FormatException("A bracket has no end.");

        if (TryRead("E"))
            return null;

        if (TryRead("Q"))
        {
            var end = _pattern.IndexOf(@"\E", _position, StringComparison.Ordinal);
            if (end < 0)
                throw new FormatException("A bracket has no end.");

            while (_position < end)
            {
                var codePoint = ReadCharacter();
                if (codePoint > LastUtf16Unit)
                    throw new NotSupportedException("A quoted surrogate pair in a class is not supported.");

                set.Append(Escape(codePoint));
            }

            _position += 2;
            return null;
        }

        if (!TryReadSet(out var escapedSet, out var isEscapedComplement, out var dependsOnCase))
            return ReadEscapedCharacter(isInClass: true);

        hasComplement |= isEscapedComplement;
        (dependsOnCase ? caseSet : set).Append(escapedSet);
        return null;
    }

    /// <summary>
    /// Is the position at a class of POSIX, e.g. <c>[:alpha:]</c>? If not, the bracket is a character.
    /// </summary>
    private bool IsPosixClass()
    {
        if (string.CompareOrdinal(_pattern, _position, "[:", 0, 2) != 0)
            return false;

        var end = _position + 2;
        while (end < _pattern.Length && (char.IsAsciiLetter(_pattern[end]) || _pattern[end] == '^'))
            end++;

        return string.CompareOrdinal(_pattern, end, ":]", 0, 2) == 0;
    }

    /// <summary>
    /// Add the surrogate pairs of a range of characters.
    /// </summary>
    private static void AddPairs(List<string> pairs, int first, int last)
    {
        var (firstPair, lastPair) = (char.ConvertFromUtf32(first), char.ConvertFromUtf32(last));
        if (firstPair[0] == lastPair[0])
        {
            pairs.Add($"{Escape(firstPair[0])}[{Escape(firstPair[1])}-{Escape(lastPair[1])}]");
            return;
        }

        pairs.Add($@"{Escape(firstPair[0])}[{Escape(firstPair[1])}-\uDFFF]");
        if (lastPair[0] - firstPair[0] > 1)
            pairs.Add($@"[{Escape(firstPair[0] + 1)}-{Escape(lastPair[0] - 1)}][\uDC00-\uDFFF]");

        pairs.Add($@"{Escape(lastPair[0])}[\uDC00-{Escape(lastPair[1])}]");
    }

    /// <param name="Pattern">The pattern of .NET.</param>
    /// <param name="GroupCount">The number of groups.</param>
    /// <param name="Names">The number of each group with a name.</param>
    /// <param name="KeepsStart">
    /// Does the pattern set the start of the match with <c>\K</c>? Then the start is the position of the group after the last group.
    /// </param>
    internal sealed record Result(string Pattern, int GroupCount, IReadOnlyDictionary<string, int> Names, bool KeepsStart);
}
