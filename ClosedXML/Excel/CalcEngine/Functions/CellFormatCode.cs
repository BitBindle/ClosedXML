using System;
using System.Collections.Generic;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The description of a number format by the function <c>CELL</c>, for example <c>C2-</c>.
/// </summary>
/// <remarks>
/// The rules are from [MS-OI29500] 2.1.896, from the table of formats in the documentation of <c>CELL</c>, and from results of Excel for
/// Windows. The results are in the capture <c>dcuar_cell</c> of the repository DnaCalc/DnaCalc.
/// </remarks>
internal sealed class CellFormatCode
{
    private const char Minute = 'N';
    private const char AmPm = 'A';
    private const char Digit = '0';
    private const char Scientific = 'E';
    private const char Text = '@';
    private const char General = 'G';
    private const int MaxDecimalPlaces = 15;

    private readonly Section _first;

    private CellFormatCode(Section first, bool hasNegativeColor)
    {
        _first = first;
        HasNegativeColor = hasNegativeColor;
    }

    /// <summary>
    /// Does the section for negative numbers have a color?
    /// </summary>
    internal bool HasNegativeColor { get; }

    /// <summary>
    /// Does the first section, the one for positive numbers, have an open parenthesis?
    /// </summary>
    internal bool HasParentheses => _first.HasParenthesis;

    /// <param name="format">The number format of the cell.</param>
    /// <param name="currencySymbol">The currency symbol of the region. Excel has the code of a currency only for this symbol.</param>
    internal static CellFormatCode Parse(string format, string currencySymbol)
    {
        // The section for negative numbers can only be the second one, so the other sections have no effect.
        var position = 0;
        var first = Section.Read(format, currencySymbol, ref position);
        var hasNegativeColor = position < format.Length && Section.Read(format, currencySymbol, ref position).HasColor;
        return new CellFormatCode(first, hasNegativeColor);
    }

    /// <summary>
    /// Get the result of <c>CELL("format")</c>. Only this result can depend on the culture.
    /// </summary>
    internal string GetCode() => _first.GetCode() + (HasParentheses ? "()" : string.Empty) + (HasNegativeColor ? "-" : string.Empty);

    private sealed class Section(string currencySymbol)
    {
        /// <summary>
        /// The symbols that show a part of the value. A run of the same letter is one symbol.
        /// </summary>
        private readonly StringBuilder _symbols = new();

        private bool _hasLiteral;
        private bool _hasCurrency;
        private bool _hasLocale;
        private bool _hasWeekday;
        private bool _hasElapsedTime;
        private bool _hasPercent;
        private bool _hasExponent;
        private bool _hasThousands;
        private bool _hasDecimalPoint;
        private bool _isFraction;
        private int _decimalPlaces;

        internal bool HasColor { get; private set; }

        internal bool HasParenthesis { get; private set; }

        private static IReadOnlySet<string> Colors { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow",
        };

        /// <summary>
        /// Read one section of a format. The new position is after the semicolon that ends the section.
        /// </summary>
        internal static Section Read(string format, string currencySymbol, ref int position)
        {
            var section = new Section(currencySymbol);
            while (position < format.Length)
            {
                var start = position++;
                var c = format[start];
                switch (c)
                {
                    case ';':
                        return section;
                    case '"':
                        position = GetEnd(format, position, '"');
                        section.AddCurrency(format.AsSpan(start, position - start).Trim('"'));
                        break;
                    case '[':
                        position = GetEnd(format, position, ']');
                        section.AddBrackets(format.AsSpan(start + 1, position - start - 1).TrimEnd(']'));
                        break;
                    case '\\':
                        // A file has a parenthesis or a currency symbol of the user often as an escaped character.
                        section.AddLiteral(format.AsSpan(position < format.Length ? position++ : start, 1));
                        break;
                    case '_' or '*':
                        position = Math.Min(position + 1, format.Length);
                        break;
                    default:
                        position = start + section.AddSymbol(format.AsSpan(start));
                        break;
                }
            }

            return section;
        }

        internal string GetCode()
        {
            var symbols = GetSymbolsWithMinutes();
            if (symbols.Length > 0 && symbols[0] is 'D' or 'M' or 'Y' or 'H' or Minute or 'S')
            {
                if (_hasWeekday || _hasElapsedTime)
                    return "G";

                // The order is important, because a shorter text is the start of a longer one.
                foreach (var (start, code, codeWithLocale) in new[]
                         {
                             ("DMY", "D1", "G"), ("DM", "D2", "G"), ("MY", "D3", "D1"), ("MDY", "D4", "D2"), ("MD", "D5", "D3"),
                             ("HNSA", "D6", "G"), ("HNA", "D7", "G"), ("HNS", "D8", "G"), ("HN", "D9", "G"),
                         })
                {
                    if (symbols.StartsWith(start, StringComparison.Ordinal))
                        return _hasLocale ? codeWithLocale : code;
                }

                return "G";
            }

            if (symbols.Contains(Text))
                return "G";

            if (_hasLiteral && symbols.Contains(Digit))
            {
                // The currency symbol of the region decides the code.
                CalculationRecorder.Current?.Locale();
                if (_hasCurrency)
                    return $"C{_decimalPlaces}";
            }

            if (_hasPercent)
                return $"P{_decimalPlaces}";

            if (_hasExponent)
                return $"S{_decimalPlaces}";

            if (_hasThousands)
                return $",{_decimalPlaces}";

            return symbols.Contains(Digit) && !_isFraction ? $"F{_decimalPlaces}" : "G";
        }

        /// <summary>
        /// The letter m is a minute after an hour or before a second, or else it is a month.
        /// </summary>
        private string GetSymbolsWithMinutes()
        {
            var symbols = _symbols.ToString().ToCharArray();
            for (var i = 0; i < symbols.Length; ++i)
            {
                var isAfterHour = i > 0 && symbols[i - 1] == 'H';
                var isBeforeSecond = i + 1 < symbols.Length && symbols[i + 1] == 'S';
                if (symbols[i] == 'M' && (isAfterHour || isBeforeSecond))
                    symbols[i] = Minute;
            }

            return new string(symbols);
        }

        /// <summary>
        /// Get the position after the next <paramref name="end"/>, or the end of the format.
        /// </summary>
        private static int GetEnd(string format, int position, char end)
        {
            var index = format.IndexOf(end, position);
            return index < 0 ? format.Length : index + 1;
        }

        private void AddBrackets(ReadOnlySpan<char> content)
        {
            if (content.Length > 0 && content[0] == '$')
            {
                // A currency symbol in brackets has no effect, for example [$CHF-807]. The locale after the hyphen changes the code of a date.
                _hasLocale |= content.Contains('-');
            }
            else if (content.Trim("hH").IsEmpty || content.Trim("mM").IsEmpty || content.Trim("sS").IsEmpty)
            {
                // Hours, minutes or seconds that can be more than a day, for example [h]:mm
                if (content.Length > 0)
                {
                    _hasElapsedTime = true;
                    AddRun(content[0] is 'm' or 'M' ? Minute : char.ToUpperInvariant(content[0]));
                }
            }
            else
            {
                // One of 56 colors, for example [Color 10], or the name of a color
                HasColor |= content.StartsWith("Color", StringComparison.OrdinalIgnoreCase) || Colors.Contains(content.ToString());
            }
        }

        private void AddLiteral(ReadOnlySpan<char> character)
        {
            AddCurrency(character);
            HasParenthesis |= character[0] == '(';
        }

        /// <summary>
        /// Excel has the code of a currency if one text in quotes, or one character, is the complete symbol.
        /// </summary>
        private void AddCurrency(ReadOnlySpan<char> literal)
        {
            _hasLiteral |= literal.ContainsAnyExcept(" ()+-:");

            // The symbol of .NET for ja-JP can be the wide yen, but the symbol of Windows is the normal one.
            _hasCurrency |= currencySymbol.Length > 0 && (literal.SequenceEqual(currencySymbol) || (currencySymbol == "\uFFE5" && literal.SequenceEqual("\u00A5")));
        }

        /// <summary>
        /// Add the symbol at the start of the text.
        /// </summary>
        /// <returns>The length of the symbol.</returns>
        private int AddSymbol(ReadOnlySpan<char> text)
        {
            foreach (var (keyword, symbol) in new[] { ("General", General), ("AM/PM", AmPm), ("A/P", AmPm) })
            {
                if (text.StartsWith(keyword, StringComparison.OrdinalIgnoreCase))
                {
                    _symbols.Append(symbol);
                    return keyword.Length;
                }
            }

            var isAfterDigit = _symbols.Length > 0 && _symbols[^1] == Digit;
            switch (text[0])
            {
                case '0' or '#' or '?':
                    // The digits of the exponent are not decimal places.
                    if (_hasDecimalPoint && !_hasExponent && _decimalPlaces < MaxDecimalPlaces)
                        _decimalPlaces++;

                    AddRun(Digit);
                    break;
                case '.':
                    _hasDecimalPoint = true;
                    break;
                case ',':
                    _hasThousands |= isAfterDigit && !_hasDecimalPoint && text.Length > 1 && text[1] is '0' or '#' or '?';
                    break;
                case '/':
                    _isFraction |= isAfterDigit;
                    break;
                case '%':
                    _hasPercent = true;
                    break;
                case 'E' or 'e' when text.Length > 1 && text[1] is '+' or '-':
                    _hasExponent = true;
                    AddRun(Scientific);
                    return 2;
                case 'E' or 'e':
                    // Without a sign, it is the year of an era.
                    AddRun('Y');
                    break;
                case Text:
                    AddRun(Text);
                    break;
                case 'D' or 'd':
                    // Three or more letters are the name of the day.
                    _hasWeekday |= text.Length > 2 && text[1] is 'D' or 'd' && text[2] is 'D' or 'd';
                    AddRun('D');
                    break;
                case 'M' or 'm' or 'Y' or 'y' or 'H' or 'h' or 'S' or 's' or 'G' or 'g' or 'R' or 'r':
                    AddRun(char.ToUpperInvariant(text[0]));
                    break;
                case var letter when char.IsLetter(letter):
                    // A letter is a text only in quotes or after a backslash.
                    break;
                default:
                    AddLiteral(text[..1]);
                    break;
            }

            return 1;
        }

        private void AddRun(char symbol)
        {
            if (_symbols.Length == 0 || _symbols[^1] != symbol)
                _symbols.Append(symbol);
        }
    }
}
