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
    private const string Surrogates = @"[\uD800-\uDFFF]";

    /// <summary>
    /// The largest length of a translated pattern. The set of a category is long, if it has characters above U+FFFF.
    /// </summary>
    private const int MaxLength = 500_000;

    private readonly string _pattern;

    /// <summary>
    /// Is the pattern correct for all texts? See <see cref="NeedsExactPattern"/>.
    /// </summary>
    private readonly bool _isExact;

    /// <summary>
    /// The number of all groups in the pattern. It is not known when the translator reads the pattern the first time.
    /// </summary>
    private readonly int? _totalGroups;

    private readonly Dictionary<string, int> _allNames;
    private readonly Dictionary<string, int> _names = new(StringComparer.Ordinal);
    private readonly StringBuilder _output = new();
    private readonly Stack<(int Start, PatternOptions Options)> _openGroups = new();
    private int _position;
    private int _groupCount;
    private PatternOptions _options;
    private bool _keepsStart;

    /// <summary>
    /// The position in the output of the item that a quantifier can repeat, or -1.
    /// </summary>
    private int _itemStart = -1;

    private PcreTranslator(string pattern, bool ignoresCase, bool isExact, int? totalGroups, Dictionary<string, int> allNames)
    {
        _pattern = pattern;
        _options = new PatternOptions { IgnoresCase = ignoresCase };
        _isExact = isExact;
        _totalGroups = totalGroups;
        _allNames = allNames;
    }

    private bool IsEnd => _position >= _pattern.Length;

    /// <summary>
    /// Translate a pattern.
    /// </summary>
    /// <param name="pattern">The pattern of PCRE2.</param>
    /// <param name="ignoresCase">Does the pattern ignore the case of the letters at the start?</param>
    /// <param name="isExact">Get the pattern for all texts? See <see cref="NeedsExactPattern"/>.</param>
    /// <exception cref="FormatException">The pattern is not correct.</exception>
    /// <exception cref="NotSupportedException">The pattern has an item without an equivalent in .NET.</exception>
    internal static Result Translate(string pattern, bool ignoresCase, bool isExact)
    {
        // A reference can be before its group. So the first translation finds the number and the names of the groups.
        var names = new Dictionary<string, int>(StringComparer.Ordinal);
        var first = new PcreTranslator(pattern, ignoresCase, isExact, null, names);
        first.Translate();
        var translator = new PcreTranslator(pattern, ignoresCase, isExact, first._groupCount, first._names);
        translator.Translate();
        return new Result(translator._output.ToString(), translator._groupCount, translator._names, translator._keepsStart);
    }

    /// <summary>
    /// Does the text need the exact pattern? These characters need it:
    /// <list type="bullet">
    ///   <item>A character above U+FFFF, e.g. an emoji. PCRE2 reads its two UTF-16 units as one character.</item>
    ///   <item>
    ///     A number that is not a digit, e.g. ½, and the joiners U+200C and U+200D. <c>\b</c> of .NET has a different result.
    ///   </item>
    /// </list>
    /// The exact pattern is slower, and most texts do not have these characters.
    /// </summary>
    internal static bool NeedsExactPattern(ReadOnlySpan<char> text)
    {
        var start = text.IndexOfAnyExceptInRange('\0', '\u007F');
        if (start < 0)
            return false;

        foreach (var c in text[start..])
        {
            if (char.IsSurrogate(c) || c is '\u200C' or '\u200D' ||
                char.GetUnicodeCategory(c) is UnicodeCategory.OtherNumber or UnicodeCategory.LetterNumber)
                return true;
        }

        return false;
    }

    private void Translate()
    {
        while (!IsEnd)
        {
            if (_output.Length > MaxLength)
                throw new NotSupportedException("The pattern is too long.");

            var c = _pattern[_position];
            if (_options.IsExtended && SkipExtended(c))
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
                    _options = group.Options;
                    _itemStart = group.Start;
                    break;
                case '|':
                    _position++;
                    _output.Append('|');
                    _itemStart = -1;
                    break;
                case '.':
                    _position++;
                    AddItem(_isExact ? $"(?>{SurrogatePair}|.)" : ".");
                    break;
                case '^':
                    // In a text of several lines, PCRE2 has no line after a line break at the end.
                    _position++;
                    AddPosition(_options.IsMultiline ? @"(?:^(?!\z)|\A)" : "^");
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
        if (codePoint <= LastUtf16Unit)
        {
            AddItem(Escape(codePoint));
            return;
        }

        var ranges = new SupplementaryRanges();
        ranges.AddRange(codePoint, codePoint, _options.IgnoresCase);
        AddItem($"(?:{ranges.GetPattern(isNegated: false)})");
    }

    private static string Escape(int unit) => char.IsAsciiLetterOrDigit((char)unit) ? ((char)unit).ToString() : $@"\u{unit:X4}";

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
        else if (TryRead("?") != _options.IsUngreedy)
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
            OpenGroup(_options.HasOnlyNamedGroups ? "(?:" : $"(?<{++_groupCount}>");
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

        _openGroups.Push((_output.Length, _options));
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
    /// Read options, e.g. <c>(?i)</c> or <c>(?i-s:text)</c>. .NET gets only the options <c>i</c>, <c>m</c> and <c>s</c>.
    /// </summary>
    private void ReadOptions()
    {
        var enabled = new StringBuilder();
        var disabled = new StringBuilder();
        var isEnabled = true;
        var newOptions = _options;
        if (TryRead("^"))
        {
            // The circumflex is the start of a group with only the options after it.
            disabled.Append("ims");
            newOptions = new PatternOptions { IsUngreedy = _options.IsUngreedy };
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
                    if (option == 'm')
                        newOptions = newOptions with { IsMultiline = isEnabled };
                    else if (option == 'i')
                        newOptions = newOptions with { IgnoresCase = isEnabled };

                    continue;
                case 'n':
                    newOptions = newOptions with { HasOnlyNamedGroups = isEnabled };
                    continue;
                case 'U':
                    newOptions = newOptions with { IsUngreedy = isEnabled };
                    continue;
                case 'x':
                    // The second letter is for the spaces in a class.
                    newOptions = newOptions with { IsExtended = isEnabled, HasExtendedClasses = TryRead("x") && isEnabled };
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
            _options = newOptions;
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

        if (TryReadSet(out var set, out var dependsOnCase))
        {
            AddItem(GetSetPattern(set, dependsOnCase));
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
            case 'b' or 'B' when _isExact:
                _position++;
                var word = GetSetPattern(PcreCharacterSet.GetEscape('w')!.Value, dependsOnCase: false);
                AddPosition(c == 'b' ? $"(?:(?<={word})(?!{word})|(?<!{word})(?={word}))" : $"(?:(?<={word})(?={word})|(?<!{word})(?!{word}))");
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
                AddItem($@"(?>\r\n|[{PcreCharacterSet.VerticalSpaces}])");
                return;
            case 'N' when !IsCharacterCode():
                _position++;
                if (!IsEnd && _pattern[_position] == '{' && !IsQuantifier())
                    throw new FormatException("The name of a character is not correct.");

                AddItem(_isExact ? $@"(?>{SurrogatePair}|[^\n])" : @"[^\n]");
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
    /// <param name="set">The characters.</param>
    /// <param name="dependsOnCase">Is the set for one case of letters? The option <c>i</c> does not change it.</param>
    private bool TryReadSet(out PcreCharacterSet set, out bool dependsOnCase)
    {
        dependsOnCase = false;
        set = default;
        var letter = _pattern[_position];
        if (PcreCharacterSet.GetEscape(letter) is { } escape)
        {
            _position++;
            set = escape;
            return true;
        }

        if (letter is not ('p' or 'P'))
            return false;

        _position++;
        if (IsEnd)
            throw new FormatException("The name of a property is missing.");

        var isComplement = letter == 'P';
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
        set = PcreCharacterSet.GetProperty(name, isComplement) ?? throw new NotSupportedException("The property is not supported.");
        return true;
    }

    private string GetSetPattern(PcreCharacterSet set, bool dependsOnCase)
    {
        var ranges = new SupplementaryRanges();
        if (_isExact)
            ranges.AddCategories(set.Categories);

        return dependsOnCase ? GetClassPattern(string.Empty, set.Basic, ranges, isNegated: false) : GetClassPattern(set.Basic, string.Empty, ranges, isNegated: false);
    }

    /// <summary>
    /// Get the pattern for one character of a class.
    /// </summary>
    /// <param name="set">The characters up to U+FFFF.</param>
    /// <param name="caseSet">
    /// The characters up to U+FFFF of the categories for one case of letters. The option <c>i</c> does not change them.
    /// </param>
    /// <param name="ranges">The characters above U+FFFF.</param>
    /// <param name="isNegated">Get the pattern for one character that is not in the class.</param>
    private string GetClassPattern(string set, string caseSet, SupplementaryRanges ranges, bool isNegated)
    {
        // A set can contain one half of a pair, e.g. \p{C} or [\x{100}-\x{FFFF}]. It must not match without the other half.
        var end = _isExact ? $"-{Surrogates}]" : "]";
        string? basic;
        if (caseSet.Length > 0)
        {
            var parts = set.Length > 0 ? $"(?-i:[{caseSet}{end})|[{set}{end}" : $"(?-i:[{caseSet}{end})";
            basic = isNegated ? $@"(?!{parts})[\s\S{end}" : parts;
        }
        else if (set.Length > 0)
        {
            basic = $"[{(isNegated ? "^" : string.Empty)}{set}{end}";
        }
        else
        {
            basic = isNegated ? $@"[\s\S{end}" : null;
        }

        var pairs = _isExact ? ranges.GetPattern(isNegated) : null;
        if (pairs is null)
            return basic is null ? "(?!)" : caseSet.Length > 0 ? $"(?>{basic})" : basic;

        return basic is null ? $"(?>{pairs})" : $"(?>{basic}|{pairs})";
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
            case 'N' when TryRead("{U+"):
                return ParseCodePoint(ReadUntil('}'), 16);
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

    /// <summary>
    /// Is the position at the code of a character, e.g. <c>N{U+41}</c>? If not, <c>\N</c> is each character except a line feed.
    /// </summary>
    private bool IsCharacterCode() => string.CompareOrdinal(_pattern, _position, "N{U+", 0, 4) == 0;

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
        SkipClassSpaces();
        var isNegated = TryRead("^");
        var items = new ClassItems(new StringBuilder(), new StringBuilder(), new SupplementaryRanges());
        var isFirst = true;
        while (true)
        {
            SkipClassSpaces();
            if (IsEnd)
                throw new FormatException("A bracket has no end.");

            // A closing bracket at the start is a character.
            if (!isFirst && TryRead("]"))
                break;

            isFirst = false;
            var item = ReadClassItem(items);

            // The quotes \Q and \E are not a class, so a hyphen after them is a character.
            var isAfterQuote = item is null && string.CompareOrdinal(_pattern, _position - 2, @"\E", 0, 2) == 0;
            SkipClassSpaces();
            var isRange = IsRange();
            if (item is not { } first)
            {
                if (isRange && !isAfterQuote)
                    throw new FormatException("A class can't be the start of a range.");

                continue;
            }

            var last = first;
            if (isRange)
            {
                _position++;
                SkipClassSpaces();
                last = ReadClassItem(items) ?? throw new FormatException("A class can't be the end of a range.");
            }

            if (last < first)
                throw new FormatException("The start of a range is after its end.");

            AddClassRange(items, first, last);
        }

        return GetClassPattern(items.Set.ToString(), items.CaseSet.ToString(), items.Ranges, isNegated);
    }

    /// <summary>
    /// The option <c>xx</c> ignores the spaces and tabs in a class.
    /// </summary>
    private void SkipClassSpaces()
    {
        while (_options.HasExtendedClasses && !IsEnd && _pattern[_position] is ' ' or '\t')
            _position++;
    }

    /// <summary>
    /// Is the position at a hyphen between two characters? A hyphen before the closing bracket is a character.
    /// </summary>
    private bool IsRange()
    {
        if (IsEnd || _pattern[_position] != '-')
            return false;

        var next = _position + 1;
        while (_options.HasExtendedClasses && next < _pattern.Length && _pattern[next] is ' ' or '\t')
            next++;

        return next < _pattern.Length && _pattern[next] != ']';
    }

    private void AddClassRange(ClassItems items, int first, int last)
    {
        if (first <= LastUtf16Unit)
        {
            items.Set.Append(Escape(first));
            if (last > first)
                items.Set.Append('-').Append(Escape(Math.Min(last, LastUtf16Unit)));
        }

        items.Ranges.AddRange(first, last, _options.IgnoresCase);
    }

    /// <summary>
    /// Read one item of a class. The result is <c>null</c> if the item is not one character. The method then adds it to the
    /// <paramref name="items"/>.
    /// </summary>
    private int? ReadClassItem(ClassItems items)
    {
        if (IsPosixClass())
        {
            _position += 2;
            var isComplement = TryRead("^");
            var name = ReadUntil(':');
            _position++;
            AddSet(PcreCharacterSet.GetPosixClass(name, isComplement) ?? throw new FormatException("The class of POSIX is not correct."), name is "lower" or "upper");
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
                AddClassRange(items, codePoint, codePoint);
            }

            _position += 2;
            return null;
        }

        if (!TryReadSet(out var set, out var dependsOnCase))
            return ReadEscapedCharacter(isInClass: true);

        AddSet(set, dependsOnCase);
        return null;

        void AddSet(PcreCharacterSet added, bool isCaseSet)
        {
            (isCaseSet ? items.CaseSet : items.Set).Append(added.Basic);
            if (_isExact)
                items.Ranges.AddCategories(added.Categories);
        }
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
    /// The options of a part of the pattern.
    /// </summary>
    /// <param name="IgnoresCase">The option <c>i</c>.</param>
    /// <param name="IsMultiline">The option <c>m</c>.</param>
    /// <param name="IsExtended">The option <c>x</c>. The pattern can have spaces and comments.</param>
    /// <param name="HasExtendedClasses">The option <c>xx</c>. A class can also have spaces.</param>
    /// <param name="IsUngreedy">The option <c>U</c>. A quantifier is lazy without a question mark.</param>
    /// <param name="HasOnlyNamedGroups">The option <c>n</c>. A group without a name has no number.</param>
    private readonly record struct PatternOptions(
        bool IgnoresCase, bool IsMultiline, bool IsExtended, bool HasExtendedClasses, bool IsUngreedy, bool HasOnlyNamedGroups);

    /// <summary>
    /// The items of a class. See the parameters of <see cref="GetClassPattern"/>.
    /// </summary>
    private readonly record struct ClassItems(StringBuilder Set, StringBuilder CaseSet, SupplementaryRanges Ranges);

    /// <param name="Pattern">The pattern of .NET.</param>
    /// <param name="GroupCount">The number of groups.</param>
    /// <param name="Names">The number of each group with a name.</param>
    /// <param name="KeepsStart">
    /// Does the pattern set the start of the match with <c>\K</c>? Then the start is the position of the group after the last group.
    /// </param>
    internal sealed record Result(string Pattern, int GroupCount, IReadOnlyDictionary<string, int> Names, bool KeepsStart);
}
