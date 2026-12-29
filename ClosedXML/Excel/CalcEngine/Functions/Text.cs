using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Numerics;
using System.Text;
using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Extensions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Text
    {
        /// <summary>
        /// Characters 0x80 to 0xFF of win-1252 encoding. Core doesn't include win-1252 encoding,
        /// so keep conversion table in this string.
        /// </summary>
        private const string Windows1252 =
            "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F" +
            "\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178" +
            "\u00A0\u00A1\u00A2\u00A3\u00A4\u00A5\u00A6\u00A7\u00A8\u00A9\u00AA\u00AB\u00AC\u00AD\u00AE\u00AF" +
            "\u00B0\u00B1\u00B2\u00B3\u00B4\u00B5\u00B6\u00B7\u00B8\u00B9\u00BA\u00BB\u00BC\u00BD\u00BE\u00BF" +
            "\u00C0\u00C1\u00C2\u00C3\u00C4\u00C5\u00C6\u00C7\u00C8\u00C9\u00CA\u00CB\u00CC\u00CD\u00CE\u00CF" +
            "\u00D0\u00D1\u00D2\u00D3\u00D4\u00D5\u00D6\u00D7\u00D8\u00D9\u00DA\u00DB\u00DC\u00DD\u00DE\u00DF" +
            "\u00E0\u00E1\u00E2\u00E3\u00E4\u00E5\u00E6\u00E7\u00E8\u00E9\u00EA\u00EB\u00EC\u00ED\u00EE\u00EF" +
            "\u00F0\u00F1\u00F2\u00F3\u00F4\u00F5\u00F6\u00F7\u00F8\u00F9\u00FA\u00FB\u00FC\u00FD\u00FE\u00FF";

        private static readonly Lazy<Dictionary<int, string>> Windows1252Char = new(static () =>
            Enumerable.Range(0, 0x80).Select(static i => (Char: (char)i, Code: i))
                .Concat(Windows1252.Select(static (c, i) => (Char: c, Code: i + 0x80)))
                .ToDictionary(x => x.Code, x => char.ToString(x.Char)));

        private static readonly Lazy<Dictionary<char, int>> Windows1252Code = new(static () =>
            Windows1252Char.Value.ToDictionary(x => x.Value[0], x => x.Key));

        /// <summary>
        /// The largest number of characters in a cell.
        /// </summary>
        internal const int MaxTextLength = 32767;

        private const FunctionFlags DelimiterFlags = FunctionFlags.Range | FunctionFlags.Future | FunctionFlags.KeepsSingleValue;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("ARRAYTOTEXT", 1, 2, ArrayToText, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.Future, AllowRange.Only, 0); // Returns the values of an array as one text
            ce.RegisterFunction("ASC", 1, 1, Adapt(Asc), FunctionFlags.Scalar); // Changes full-width (double-byte) English letters or katakana within a character string to half-width (single-byte) characters
            ce.RegisterFunction("BAHTTEXT", 1, 1, Adapt(static (double number) => ThaiBaht.ToText(number)), FunctionFlags.Scalar); // Converts a number to Thai text with the word baht
            ce.RegisterFunction("CHAR", 1, 1, Adapt(Char), FunctionFlags.Scalar); // Returns the character specified by the code number
            ce.RegisterFunction("CLEAN", 1, 1, Adapt(Clean), FunctionFlags.Scalar); //	Removes all nonprintable characters from text
            ce.RegisterFunction("CODE", 1, 1, Adapt(Code), FunctionFlags.Scalar); // Returns a numeric code for the first character in a text string
            ce.RegisterFunction("CONCAT", 1, 255, Concat, FunctionFlags.Future | FunctionFlags.Range, AllowRange.All); // Joins several text items into one text item
            ce.RegisterFunction("CONCATENATE", 1, 255, Adapt(Concatenate), FunctionFlags.Scalar); //	Joins several text items into one text item
            ce.RegisterFunction("DBCS", 1, 1, Adapt(Dbcs), FunctionFlags.Scalar); // Changes half-width (single-byte) English letters or katakana within a character string to full-width (double-byte) characters
            ce.RegisterFunction("DOLLAR", 1, 2, AdaptLastOptional(Dollar, 2), FunctionFlags.Scalar); // Converts a number to text, using the $ (dollar) currency format
            ce.RegisterFunction("ENCODEURL", 1, 1, Adapt(EncodeUrl), FunctionFlags.Scalar | FunctionFlags.Future); // Returns a text with the escapes of a URL
            ce.RegisterFunction("EXACT", 2, 2, Adapt(Exact), FunctionFlags.Scalar); // Checks to see if two text values are identical
            ce.RegisterFunction("FIND", 2, 3, AdaptLastOptional(Find), FunctionFlags.Scalar); //Finds one text value within another (case-sensitive)
            ce.RegisterFunction("FINDB", 2, 3, AdaptBytes(AdaptLastOptional(Find)), FunctionFlags.Scalar); // The same as FIND, because a character is one byte
            ce.RegisterFunction("FIXED", 1, 3, WithDefaults(AdaptLastTwoOptional(Fixed, 2, false), 1, 2, false), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Formats a number as text with a fixed number of decimals
            ce.RegisterFunction("JIS", 1, 1, Adapt(Dbcs), FunctionFlags.Scalar); // The name of DBCS in a Japanese Excel
            ce.RegisterFunction("LEFT", 1, 2, AdaptLastOptional(Left, 1), FunctionFlags.Scalar); // Returns the leftmost characters from a text value
            ce.RegisterFunction("LEFTB", 1, 2, AdaptBytes(AdaptLastOptional(Left, 1)), FunctionFlags.Scalar); // The same as LEFT, because a character is one byte
            ce.RegisterFunction("LEN", 1, 1, Adapt(Len), FunctionFlags.Scalar); //, Returns the number of characters in a text string
            ce.RegisterFunction("LENB", 1, 1, AdaptBytes(Adapt(Len)), FunctionFlags.Scalar); // The same as LEN, because a character is one byte
            ce.RegisterFunction("LOWER", 1, 1, Adapt(Lower), FunctionFlags.Scalar); //	Converts text to lowercase
            ce.RegisterFunction("MID", 3, 3, Adapt(Mid), FunctionFlags.Scalar); // Returns a specific number of characters from a text string starting at the position you specify
            ce.RegisterFunction("MIDB", 3, 3, AdaptBytes(Adapt(Mid)), FunctionFlags.Scalar); // The same as MID, because a character is one byte
            ce.RegisterFunction("NUMBERVALUE", 1, 3, AdaptNumberValue(NumberValue), FunctionFlags.Scalar | FunctionFlags.Future); // Converts a text argument to a number
            ce.RegisterFunction("PROPER", 1, 1, Adapt(Proper), FunctionFlags.Scalar); // Capitalizes the first letter in each word of a text value
            ce.RegisterFunction("REPLACE", 4, 4, Adapt(Replace), FunctionFlags.Scalar); // Replaces characters within text
            ce.RegisterFunction("REPLACEB", 4, 4, AdaptBytes(Adapt(Replace)), FunctionFlags.Scalar); // The same as REPLACE, because a character is one byte
            ce.RegisterFunction("REPT", 2, 2, Adapt(Rept), FunctionFlags.Scalar); // Repeats text a given number of times
            ce.RegisterFunction("RIGHT", 1, 2, AdaptLastOptional(Right, 1), FunctionFlags.Scalar); // Returns the rightmost characters from a text value
            ce.RegisterFunction("RIGHTB", 1, 2, AdaptBytes(AdaptLastOptional(Right, 1)), FunctionFlags.Scalar); // The same as RIGHT, because a character is one byte
            ce.RegisterFunction("SEARCH", 2, 3, AdaptLastOptional(Search), FunctionFlags.Scalar); // Finds one text value within another (not case-sensitive)
            ce.RegisterFunction("SEARCHB", 2, 3, AdaptBytes(AdaptLastOptional(Search)), FunctionFlags.Scalar); // The same as SEARCH, because a character is one byte
            ce.RegisterFunction("SUBSTITUTE", 3, 4, AdaptSubstitute(Substitute), FunctionFlags.Scalar); // Substitutes new text for old text in a text string
            ce.RegisterFunction("T", 1, 1, Adapt(T), FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Converts its arguments to text
            ce.RegisterFunction("TEXT", 2, 2, WithErrorOrder(Adapt(_Text), 0), FunctionFlags.Scalar); // Formats a number and converts it to text
            ce.RegisterFunction("TEXTAFTER", 2, 6, TextAfter, DelimiterFlags, AllowRange.Only, 1); // Returns the text after a delimiter
            ce.RegisterFunction("TEXTBEFORE", 2, 6, TextBefore, DelimiterFlags, AllowRange.Only, 1); // Returns the text before a delimiter
            ce.RegisterFunction("TEXTJOIN", 3, 255, WithDefaults(TextJoin, 1, true), DelimiterFlags, AllowRange.Except, 1); // Joins texts with a delimiter or a list of delimiters
            ce.RegisterFunction("TEXTSPLIT", 2, 6, TextSplit, DelimiterFlags | FunctionFlags.ReturnsArray, AllowRange.Only, 1, 2); // Splits a text into rows and columns at delimiters
            ce.RegisterFunction("TRIM", 1, 1, Adapt(Trim), FunctionFlags.Scalar); // Removes spaces from text
            ce.RegisterFunction("UNICHAR", 1, 1, Adapt(Unichar), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the character of a Unicode code point
            ce.RegisterFunction("UNICODE", 1, 1, Adapt(Unicode), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the Unicode code point of the first character of a text
            ce.RegisterFunction("UPPER", 1, 1, Adapt(Upper), FunctionFlags.Scalar); // Converts text to uppercase
            ce.RegisterFunction("USDOLLAR", 1, 2, AdaptLastOptional(Dollar, 2), FunctionFlags.Scalar); // The same as DOLLAR
            ce.RegisterFunction("VALUE", 1, 1, Adapt(Value), FunctionFlags.Scalar); // Converts a text argument to a number
            ce.RegisterFunction("VALUETOTEXT", 1, 2, ValueToText, FunctionFlags.Scalar | FunctionFlags.Future); // Returns a value as a text

            ce.RefuseSheetRanges(XLError.IncompatibleValue, "T");
            ce.RefuseSheetRanges(XLError.CellReference, "ARRAYTOTEXT", "TEXTAFTER", "TEXTBEFORE", "TEXTSPLIT");
        }

        /// <summary>
        /// Adapt a function that counts characters to a function that counts bytes. A character is one byte, as in Excel if its
        /// default language does not use a double-byte character set. In Japanese, Chinese or Korean, Excel counts some characters
        /// as two bytes, so the function records this difference.
        /// </summary>
        private static CalcEngineFunction AdaptBytes(CalcEngineFunction function)
        {
            return (ctx, args) =>
            {
                if (CalculationRecorder.Current is { } recorder)
                {
                    foreach (var arg in args)
                    {
                        if (ToScalarValue(arg, ctx).TryPickT0(out var value, out _) && value.TryPickText(out var text, out _) && !Ascii.IsValid(text))
                            recorder.EngineDifference();
                    }
                }

                return function(ctx, args);
            };
        }

        private static AnyValue ArrayToText(CalcContext ctx, Span<AnyValue> args)
        {
            if (!DynamicArrays.TryGetArrayWithoutError(args[0], ctx, out var array, out var error))
                return error;

            // An array of references has no text. Excel only checks that the format is a number.
            if (array.ContainsReference(ctx))
                return DynamicArrays.TryGetNumber(args, 1, 0, ctx, out _, out error) ? XLError.Calculation : error;

            if (!TryGetTextFormat(ctx, args, out var isStrict, out error))
                return error;

            // One cell without a value or with an error is not an array.
            if (array is { Width: 1, Height: 1 })
            {
                if (array[0, 0].TryPickError(out error))
                    return error;

                if (array[0, 0].IsBlank)
                    return XLError.IncompatibleValue;
            }
            else
            {
                // In Excel, the separators of the two formats depend on the language.
                CalculationRecorder.Current?.Locale();
            }

            // The strict format is an array in a formula, e.g. {1,"a";2,"b"}. A list has the separator of the arguments.
            var separator = isStrict ? LocalFormulaText.GetColumnSeparator(ctx.Culture).ToString() : LocalFormulaText.GetListSeparator(ctx.Culture) + " ";
            var rowSeparator = isStrict ? ";" : separator;
            var result = new StringBuilder(isStrict ? "{" : string.Empty);
            for (var row = 0; row < array.Height; ++row)
            {
                for (var column = 0; column < array.Width; ++column)
                {
                    ctx.ThrowIfCancelled();
                    if (column > 0)
                        result.Append(separator);
                    else if (row > 0)
                        result.Append(rowSeparator);

                    // The text of a function is its name.
                    var value = array.HasReferences && array.GetItem(row, column).TryPickArray(out var item) && item is FunctionLambda function
                        ? function.Label
                        : array[row, column];
                    result.Append(ToText(ctx, value, isStrict));
                    if (result.Length > XLHelper.CellTextLimit)
                        return XLError.IncompatibleValue;
                }
            }

            if (isStrict)
                result.Append('}');

            return result.Length <= XLHelper.CellTextLimit ? result.ToString() : XLError.IncompatibleValue;
        }

        private static AnyValue ValueToText(CalcContext ctx, Span<AnyValue> args)
        {
            // An error of the format has priority over an error of the value.
            if (!TryGetTextFormat(ctx, args, out var isStrict, out var error) ||
                !ToScalarValue(args[0], ctx).TryPickT0(out var value, out error) ||
                value.TryPickError(out error))
                return error;

            var text = ToText(ctx, value, isStrict);
            return text.Length <= XLHelper.CellTextLimit ? text : XLError.IncompatibleValue;
        }

        /// <summary>
        /// Get the format of <c>ARRAYTOTEXT</c> and <c>VALUETOTEXT</c>: 0 is concise and 1 is strict.
        /// </summary>
        private static bool TryGetTextFormat(CalcContext ctx, Span<AnyValue> args, out bool isStrict, out XLError error)
        {
            isStrict = false;
            if (!DynamicArrays.TryGetNumber(args, 1, 0, ctx, out var format, out error))
                return false;

            format = Math.Truncate(format);
            isStrict = format == 1;
            error = XLError.IncompatibleValue;
            return format is 0 or 1;
        }

        /// <summary>
        /// Get the text of a value. The strict format is the text in a formula, so a text has quotes.
        /// </summary>
        private static string ToText(CalcContext ctx, ScalarValue value, bool isStrict)
        {
            if (value.TryPickError(out var error))
                return error.ToDisplayString();

            if (isStrict && value.TryPickText(out var text, out _))
                return $"\"{text.Replace("\"", "\"\"")}\"";

            // Only an error has no text.
            _ = value.ToText(ctx.Culture).TryPickT0(out var result, out _);
            return result!;
        }

        /// <summary>
        /// Do <c>ASC</c> and <c>DBCS</c> change the text? In Excel, they need a display language with full-width characters.
        /// Recorded results with the English display language have no change in the regions en-CH and ja-JP.
        /// </summary>
        private static bool ConvertsWidth()
        {
            CalculationRecorder.Current?.Locale();
            return CultureInfo.CurrentUICulture.TwoLetterISOLanguageName is "ja" or "ko" or "zh";
        }

        internal static ScalarValue Asc(CalcContext ctx, string text) => ConvertsWidth() ? ToHalfWidth(ctx, text) : text;

        /// <summary>
        /// Convert the full-width characters to half-width characters, for each display language.
        /// </summary>
        internal static ScalarValue ToHalfWidth(CalcContext ctx, string text)
        {
            // The function converts full-width characters from the Unicode block "Halfwidth and Fullwidth Forms" to half-width
            // variants.

            // Because fullwidth code points are in base multilingual plane, I just skip over surrogates.
            var sb = new StringBuilder(text.Length);
            foreach (int c in text)
            {
                ctx.ThrowIfCancelled();
                sb.Append((char)ToHalfForm(c));

                // The half-width form of a voiced katakana has two characters.
                if (GetSoundMark(c) is { } mark)
                    sb.Append(mark);
            }

            return sb.Length <= MaxTextLength ? sb.ToString() : XLError.IncompatibleValue;

            static char? GetSoundMark(int c)
            {
                const char voiced = '\uFF9E';
                const char semiVoiced = '\uFF9F';
                return c switch
                {
                    >= 0x30AB and <= 0x30C2 when c % 2 == 0 => voiced,
                    >= 0x30C4 and <= 0x30C9 when c % 2 == 1 => voiced,
                    >= 0x30CF and <= 0x30DD when c % 3 == 1 => voiced,
                    >= 0x30CF and <= 0x30DD when c % 3 == 2 => semiVoiced,
                    _ => null
                };
            }

            // Per ODS specification https://docs.oasis-open.org/office/v1.2/os/OpenDocument-v1.2-os-part2.html#ASC
            static int ToHalfForm(int c)
            {
                return c switch
                {
                    >= 0x30A1 and <= 0x30AA when c % 2 == 0 => (c - 0x30A2) / 2 + 0xFF71, // katakana a-o
                    >= 0x30A1 and <= 0x30AA when c % 2 == 1 => (c - 0x30A1) / 2 + 0xFF67, // katakana small a-o
                    >= 0x30AB and <= 0x30C2 when c % 2 == 1 => (c - 0x30AB) / 2 + 0xFF76, // katakana ka-chi
                    >= 0x30AB and <= 0x30C2 when c % 2 == 0 => (c - 0x30AC) / 2 + 0xFF76, // katakana ga-dhi
                    0x30C3 => 0xFF6F, // katakana small tsu
                    >= 0x30C4 and <= 0x30C9 when c % 2 == 0 => (c - 0x30C4) / 2 + 0xFF82, // katakana tsu-to
                    >= 0x30C4 and <= 0x30C9 when c % 2 == 1 => (c - 0x30C5) / 2 + 0xFF82, // katakana du-do
                    >= 0x30CA and <= 0x30CE => c - 0x30CA + 0xFF85, // katakana na-no
                    >= 0x30CF and <= 0x30DD when c % 3 == 0 => (c - 0x30CF) / 3 + 0xFF8A, // katakana ha-ho
                    >= 0x30CF and <= 0x30DD when c % 3 == 1 => (c - 0x30D0) / 3 + 0xFF8A, // katakana ba-bo
                    >= 0x30CF and <= 0x30DD when c % 3 == 2 => (c - 0x30d1) / 3 + 0xff8a, // katakana pa-po
                    >= 0x30DE and <= 0x30E2 => c - 0x30DE + 0xFF8F, // katakana ma-mo
                    >= 0x30E3 and <= 0x30E8 when c % 2 == 0 => (c - 0x30E4) / 2 + 0xFF94, // katakana ya-yo
                    >= 0x30E3 and <= 0x30E8 when c % 2 == 1 => (c - 0x30E3) / 2 + 0xFF6C, // katakana small ya - yo
                    >= 0x30E9 and <= 0x30ED => c - 0x30e9 + 0xff97, // katakana ra-ro
                    0x30EF => 0xFF9C, // katakana wa
                    0x30F2 => 0xFF66, // katakana wo
                    0x30F3 => 0xFF9D, // katakana n
                    >= 0xFF01 and <= 0xFF5E => c - 0xFF01 + 0x0021, // ASCII characters
                    0x2015 => 0xFF70, // HORIZONTAL BAR => HALFWIDTH KATAKANA-HIRAGANA PROLONGED SOUND MARK
                    0x2018 => 0x0060, // LEFT SINGLE QUOTATION MARK => GRAVE ACCENT
                    0x2019 => 0x0027, // RIGHT SINGLE QUOTATION MARK => APOSTROPHE
                    0x201D => 0x0022, // RIGHT DOUBLE QUOTATION MARK => QUOTATION MARK
                    0x3000 => 0x0020, // IDEOGRAPHIC SPACE => SPACE
                    0x3001 => 0xFF64, // IDEOGRAPHIC COMMA
                    0x3002 => 0xFF61, // IDEOGRAPHIC FULL STOP
                    0x300C => 0xFF62, // LEFT CORNER BRACKET
                    0x300D => 0xFF63, // RIGHT CORNER BRACKET
                    0x309B => 0xFF9E, // KATAKANA-HIRAGANA VOICED SOUND MARK
                    0x309C => 0xFF9F, // KATAKANA-HIRAGANA SEMI-VOICED SOUND MARK
                    0x30FB => 0xFF65, // KATAKANA MIDDLE DOT
                    0x30FC => 0xFF70, // KATAKANA-HIRAGANA PROLONGED SOUND MARK
                    0xFFE5 => 0x005C, // FULLWIDTH YEN SIGN => REVERSE SOLIDUS "\"
                    _ => c
                };
            }
        }

        /// <summary>
        /// The opposite of <see cref="Asc"/>.
        /// </summary>
        internal static ScalarValue Dbcs(CalcContext ctx, string text) => ConvertsWidth() ? ToFullWidth(ctx, text) : text;

        /// <summary>
        /// Convert the half-width characters to full-width characters, for each display language.
        /// </summary>
        internal static string ToFullWidth(CalcContext ctx, string text)
        {
            // The characters from U+FF61 to U+FF9F
            const string katakana = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";
            var sb = new StringBuilder(text.Length);
            foreach (var c in text)
            {
                ctx.ThrowIfCancelled();

                // The full-width katakana with a sound mark is after the katakana without it.
                var previous = sb.Length > 0 ? sb[^1] : '\0';
                var isJoined = c switch
                {
                    '\uFF9E' => IsVoiceless(previous),
                    '\uFF9F' => previous is 'ハ' or 'ヒ' or 'フ' or 'ヘ' or 'ホ',
                    _ => false
                };
                if (isJoined)
                {
                    sb[^1] = (char)(previous + (c == '\uFF9E' ? 1 : 2));
                    continue;
                }

                sb.Append(c switch
                {
                    ' ' => '\u3000',
                    '"' => '”',
                    '\'' => '’',
                    '`' => '‘',
                    '\\' => '￥',
                    >= '!' and <= '~' => (char)(c - '!' + '！'),
                    >= '\uFF61' and <= '\uFF9F' => katakana[c - '\uFF61'],
                    _ => c
                });
            }

            return sb.ToString();

            static bool IsVoiceless(char c)
            {
                return c is >= 'カ' and <= 'チ' && c % 2 == 1 || c is 'ツ' or 'テ' or 'ト' or 'ハ' or 'ヒ' or 'フ' or 'ヘ' or 'ホ';
            }
        }

        private static ScalarValue Char(double number)
        {
            number = Math.Truncate(number);
            if (number is < 1 or > 255)
                return XLError.IncompatibleValue;

            // Spec says to interpret numbers as values encoded in iso-8859-1. The actual
            // encoding depends on authoring language, e.g. JP uses JIS X 0201. Fun fact,
            // JP has values 253-255 from iso-8859-1, not JIS. EN/CZ/RU uses win-1252.
            // Anyway, there is no way to get a map of all encodings, so let's use one.
            // Win-1252 is probably the best default choice, because this function is
            // pre-unicode and Excel was mostly sold in US/EU.
            var value = checked((int)number);

            return Windows1252Char.Value[value];
        }

        private static ScalarValue Clean(CalcContext ctx, string text)
        {
            // Although standard says it removes only 0..1F, real one removes other characters as
            // well. Based on `LEN(CLEAN(UNICHAR(A1))) = 0`, it removes 1-1F and 0x80-0x9F. ODF
            // says to remove Cc and Cn, but Excel doesn't seem to remove Cn.
            var result = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                ctx.ThrowIfCancelled();
                int codePoint = c;
                if (codePoint is >= 0 and <= 0x1F)
                    continue;

                if (codePoint is >= 0x80 and <= 0x9F)
                    continue;

                result.Append(c);
            }

            return result.ToString();
        }

        private static ScalarValue Code(CalcContext ctx, string text)
        {
            // CODE should be an inverse function to CHAR
            if (text.Length == 0)
                return XLError.IncompatibleValue;

            if (!Windows1252Code.Value.TryGetValue(text[0], out var code))
                return Windows1252Code.Value['?'];

            return code;
        }

        private static AnyValue Concat(CalcContext ctx, Span<AnyValue> args)
        {
            // An error value comes before the error of a cell and before the error of a long text.
            if (TryPickErrorValue(args, out var error))
                return error;

            var sb = new StringBuilder();
            foreach (var arg in args)
            {
                if (arg.IsUnion)
                    return XLError.IncompatibleValue;

                foreach (var scalar in ctx.GetNonBlankValues(arg))
                {
                    ctx.ThrowIfCancelled();
                    if (!scalar.ToText(ctx.Culture).TryPickT0(out var text, out error))
                        return error;

                    sb.Append(text);
                    if (sb.Length > XLHelper.CellTextLimit)
                        return XLError.Calculation;
                }
            }

            return sb.ToString();
        }

        /// <summary>
        /// Join two texts as the operator <c>&amp;</c> does. The result has the first characters if it is too long for a cell.
        /// </summary>
        internal static string JoinToLimit(string left, string right)
        {
            return left.Length + right.Length <= XLHelper.CellTextLimit
                ? left + right
                : string.Concat(left, GetFirstCharacters(right, XLHelper.CellTextLimit - left.Length));
        }

        /// <summary>
        /// Get the first characters of a text. The result has no half of a character above U+FFFF.
        /// </summary>
        private static ReadOnlySpan<char> GetFirstCharacters(string text, int maxLength)
        {
            if (text.Length <= maxLength)
                return text;

            if (maxLength > 0 && char.IsHighSurrogate(text[maxLength - 1]))
                maxLength--;

            return text.AsSpan(0, Math.Max(maxLength, 0));
        }

        private static ScalarValue Concatenate(CalcContext ctx, List<string> texts)
        {
            // Each text has the length of a cell or less, and there are 255 texts or less.
            var totalLength = texts.Sum(static x => x.Length);
            var sb = new StringBuilder(Math.Min(totalLength, XLHelper.CellTextLimit));
            foreach (var text in texts)
            {
                ctx.ThrowIfCancelled();
                var characters = GetFirstCharacters(text, XLHelper.CellTextLimit - sb.Length);
                sb.Append(characters);

                // As the operator &, the function drops the characters after the limit of a cell.
                if (characters.Length < text.Length)
                    break;
            }

            return sb.ToString();
        }

        private static AnyValue Find(CalcContext ctx, String findText, String withinText, OneOf<double, Blank> startNum)
        {
            var startIndex = startNum.TryPickT0(out var startNumber, out _) ? (int)XLMath.ToLowerWholeNumber(startNumber) - 1 : 0;
            if (startIndex < 0 || startIndex > withinText.Length)
                return XLError.IncompatibleValue;

            var text = withinText.AsSpan(startIndex);
            var index = text.IndexOf(findText.AsSpan());
            return index == -1
                ? XLError.IncompatibleValue
                : index + startIndex + 1;
        }

        private static ScalarValue Fixed(CalcContext ctx, double number, double numDecimals, bool suppressComma)
        {
            numDecimals = XLMath.ToWholeNumber(numDecimals);

            // Excel allows up to 127 decimal digits. The .NET Core 8+ allows it, but older Core and
            // Fx are more limited. To keep code sane, use 99, so N99 formatting string works everywhere.
            if (numDecimals > 99)
                return XLError.IncompatibleValue;

            // The separators of a number depend on the locale.
            CalculationRecorder.Current?.Locale();

            var culture = ctx.NumberTextCulture;
            if (suppressComma)
            {
                culture = (CultureInfo)culture.Clone();
                culture.NumberFormat.NumberGroupSeparator = string.Empty;
            }

            var rounded = XLMath.Round(number, numDecimals);
            if (double.IsInfinity(rounded))
                return XLError.IncompatibleValue;

            // Number rounded to tens, hundreds... should be displayed without any decimal places
            return LimitLength(ToTextAt15Digits(rounded, 'N', (int)Math.Max(numDecimals, 0), culture.NumberFormat));
        }

        /// <summary>
        /// The text of a number with a format has at most 255 characters.
        /// </summary>
        private static ScalarValue LimitLength(string numberText)
        {
            return numberText.Length <= ScalarValue.MaxNumberTextLength ? numberText : XLError.IncompatibleValue;
        }

        /// <summary>
        /// Format a number with the first 15 digits. The other digits are zeros. .NET writes all digits of the binary
        /// fraction, e.g. <c>999999999999999949387135297074018866963645011013410073083904</c> for <c>1E60</c>.
        /// </summary>
        private static string ToTextAt15Digits(double number, char format, int decimals, NumberFormatInfo numberFormat)
        {
            const double maxDecimal = 1e15;
            const double minDecimal = 1e-13; // A decimal has 28 decimal places.
            var formatText = format + decimals.ToString(CultureInfo.InvariantCulture);
            var size = Math.Abs(number);
            if (size is >= minDecimal and < maxDecimal)
                return ((decimal)number).ToString(formatText, numberFormat);

            if (size == 0 || !double.IsFinite(number))
                return number.ToString(formatText, numberFormat);

            // The text is e.g. 1.23456789012345E-020.
            var digits = number.ToString("E14", CultureInfo.InvariantCulture);
            if (size >= maxDecimal)
                return BigInteger.Parse(digits, NumberStyles.Float, CultureInfo.InvariantCulture).ToString(formatText, numberFormat);

            var firstPlace = -int.Parse(digits.AsSpan(digits.IndexOf('E') + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            digits = digits[..digits.IndexOf('E')].TrimStart('-').Remove(1, 1);
            var text = number.ToString(formatText, numberFormat).ToCharArray();
            var separator = format == 'C' ? numberFormat.CurrencyDecimalSeparator : numberFormat.NumberDecimalSeparator;

            // The symbol of a currency can also have a point, but not between two digits.
            var start = text.AsSpan().IndexOf(separator);
            while (start == 0 || !char.IsAsciiDigit(text[start - 1]))
                start += 1 + text.AsSpan(start + 1).IndexOf(separator);

            start += separator.Length - 1;
            for (var place = 1; place <= decimals; ++place)
            {
                var index = place - firstPlace;
                text[start + place] = index >= 0 && index < digits.Length ? digits[index] : '0';
            }

            return new string(text);
        }

        private static ScalarValue Left(CalcContext ctx, string text, double numChars)
        {
            if (numChars < 0)
                return XLError.IncompatibleValue;

            numChars = XLMath.ToLowerWholeNumber(numChars);
            if (numChars >= text.Length)
                return text;

            // StringInfo.LengthInTextElements returns a length in graphemes, regardless of
            // how is grapheme stored (e.g. denormalized family emoji is 7 code points long,
            // with 4 emoji and 3 zero width joiners).
            // Generally we should return number of codepoints, at least that's how Excel and
            // LibreOffice do it (at least for LEFT).
            var i = 0;
            while (numChars > 0 && i < text.Length)
            {
                ctx.ThrowIfCancelled();

                // Most C# text API will happily ignore invalid surrogate pairs, so do we
                i += char.IsSurrogatePair(text, i) ? 2 : 1;
                numChars--;
            }

            return text[..i];
        }

        private static ScalarValue Len(CalcContext ctx, string text)
        {
            // Excel counts code units, not codepoints, e.g. it returns 2 for emoji in astral
            // plane. LibreOffice returns 1 and most other functions (e.g. LEFT) use codepoints,
            // not code units. Sanity says count codepoints, but compatibility says code units.
            return text.Length;
        }

        private static ScalarValue Lower(CalcContext ctx, string text)
        {
            // The lower case of the letter i depends on the language, e.g. in Turkish.
            CalculationRecorder.Current?.LocaleIfLetterI(text);

            // Spec says "by doing a character-by-character conversion"
            // so don't do the whole string at once.
            var sb = new StringBuilder(text.Length);
            for (var i = 0; i < text.Length; ++i)
            {
                ctx.ThrowIfCancelled();
                var c = text[i];
                char lowercase;
                if (i == text.Length - 1 && c == 'Σ')
                {
                    // Spec: when Σ (U+03A3) is found in a word-final position, it is converted
                    // to ς (U+03C2) instead of σ (U+03C3).
                    lowercase = 'ς';
                }
                else
                {
                    lowercase = char.ToLower(c, ctx.Culture);
                }

                sb.Append(lowercase);
            }

            return sb.ToString();
        }

        private static ScalarValue Mid(CalcContext ctx, string text, double startPos, double numChars)
        {
            // Unlike LEFT, MID uses code units and even cuts off half of surrogates,
            // e.g. LEN(MID("😊😊",1,3)) = 3. Also, spec has parameters at wrong places.
            if (startPos is < 1 or >= int.MaxValue + 2d || numChars is < 0 or >= int.MaxValue + 1d)
                return XLError.IncompatibleValue;

            if (startPos >= text.Length + 1d)
                return string.Empty;

            var start = (int)startPos - 1;
            var length = (int)numChars;

            // The sum of the start and the length can be too large for an integer.
            if (length >= text.Length - start)
                return text[start..];

            return text.Substring(start, length);
        }

        private static ScalarValue Proper(CalcContext ctx, string text)
        {
            if (text.Length == 0)
                return string.Empty;

            // The upper and the lower case of the letter i depend on the language, e.g. in Turkish.
            CalculationRecorder.Current?.LocaleIfLetterI(text);

            var culture = ctx.Culture;
            var sb = new StringBuilder(text.Length);
            var prevWasLetter = false;
            foreach (var c in text)
            {
                ctx.ThrowIfCancelled();
                var casedChar = prevWasLetter
                    ? char.ToLower(c, culture)
                    : char.ToUpper(c, culture);
                sb.Append(casedChar);
                prevWasLetter = char.IsLetter(c);
            }

            return sb.ToString();
        }

        private static ScalarValue Replace(CalcContext ctx, string oldText, double startPos, double numChars, string replacement)
        {
            startPos = XLMath.ToLowerWholeNumber(startPos);
            numChars = XLMath.ToLowerWholeNumber(numChars);
            if (startPos is < 1 or >= XLHelper.CellTextLimit + 1)
                return XLError.IncompatibleValue;

            if (numChars is < 0 or >= XLHelper.CellTextLimit + 1)
                return XLError.IncompatibleValue;

            var prefixLength = checked((int)startPos) - 1;
            if (prefixLength > oldText.Length)
                prefixLength = oldText.Length;

            var deletedLength = checked((int)numChars);
            if (prefixLength + deletedLength > oldText.Length)
                deletedLength = oldText.Length - prefixLength;

            var resultLength = (long)oldText.Length - deletedLength + replacement.Length;
            if (resultLength > XLHelper.CellTextLimit)
                return XLError.IncompatibleValue;

            // Excel does everything is in code units, produces invalid surrogate pairs and everything.
            var sb = new StringBuilder((int)resultLength);
            var text = oldText.AsSpan();
            sb.Append(text[..prefixLength]);
            sb.Append(replacement);
            sb.Append(text[(prefixLength + deletedLength)..]);

            return sb.ToString();
        }

        private static ScalarValue Rept(CalcContext ctx, string text, double replicationCount)
        {
            if (replicationCount is < 0 or >= int.MaxValue + 1d)
                return XLError.IncompatibleValue;

            // If text is empty, loop could run too many times
            if (text.Length == 0)
                return string.Empty;

            var count = checked((int)replicationCount);
            var resultLength = (long)text.Length * count;
            if (resultLength > XLHelper.CellTextLimit)
                return XLError.IncompatibleValue;

            var sb = new StringBuilder((int)resultLength);
            for (var i = 0; i < count; ++i)
            {
                ctx.ThrowIfCancelled();
                sb.Append(text);
            }

            return sb.ToString();
        }

        private static ScalarValue Right(CalcContext ctx, string text, double numChars)
        {
            // Unlike MID, RIGHT uses codepoint semantic
            if (numChars < 0)
                return XLError.IncompatibleValue;

            numChars = XLMath.ToLowerWholeNumber(numChars);
            if (numChars >= text.Length)
                return text;

            var i = text.Length;
            while (numChars > 0 && i > 0)
            {
                ctx.ThrowIfCancelled();
                i -= i > 1 && char.IsSurrogatePair(text[i - 2], text[i - 1]) ? 2 : 1;
                numChars--;
            }

            return text[i..];
        }

        private static AnyValue Search(CalcContext ctx, String findText, String withinText, OneOf<double, Blank> startNum)
        {
            if (withinText.Length == 0)
                return XLError.IncompatibleValue;

            var startIndex = startNum.TryPickT0(out var startNumber, out _) ? (int)XLMath.ToLowerWholeNumber(startNumber) : 1;
            startIndex -= 1;
            if (startIndex < 0 || startIndex >= withinText.Length)
                return XLError.IncompatibleValue;

            var wildcard = new Wildcard(findText);
            ReadOnlySpan<char> text = withinText.AsSpan().Slice(startIndex);
            var firstIdx = wildcard.Search(text, ctx.Culture);
            if (firstIdx < 0)
                return XLError.IncompatibleValue;

            return firstIdx + startIndex + 1;
        }

        private static ScalarValue Substitute(CalcContext ctx, string text, string oldText, string newText, double? occurrenceOrMissing)
        {
            if (occurrenceOrMissing is not null)
                occurrenceOrMissing = XLMath.ToWholeNumber(occurrenceOrMissing.Value);

            // Replace is case sensitive
            if (occurrenceOrMissing is < 1 or >= 2147483647)
                return XLError.IncompatibleValue;

            if (text.Length == 0 || oldText.Length == 0)
                return text;

            if (occurrenceOrMissing is null)
            {
                if (SubstituteLength(text, oldText, newText) > XLHelper.CellTextLimit)
                    return XLError.IncompatibleValue;

                return text.Replace(oldText, newText);
            }

            // There must be at least one loop (>=1), so `pos` will be set to an index or returned as not found
            var pos = -1;
            var occurrence = (int)occurrenceOrMissing.Value;
            for (var i = 0; i < occurrence; ++i)
            {
                pos = text.IndexOf(oldText, pos + 1, StringComparison.Ordinal);
                if (pos < 0)
                    return text;
            }

            var textSpan = text.AsSpan();
            var resultLength = (long)text.Length - oldText.Length + newText.Length;
            if (resultLength > XLHelper.CellTextLimit)
                return XLError.IncompatibleValue;

            var sb = new StringBuilder((int)resultLength);
            sb.Append(textSpan[..pos]);
            sb.Append(newText);
            sb.Append(textSpan[(pos + oldText.Length)..]);
            return sb.ToString();
        }

        // Calculate length of result of SUBSTITUTE with all occurrences replaced
        private static long SubstituteLength(string input, string oldValue, string newValue)
        {
            if (oldValue.Length == 0)
                return input.Length;

            int index;
            var count = 0;
            var span = input.AsSpan();
            while ((index = span.IndexOf(oldValue.AsSpan(), StringComparison.Ordinal)) != -1)
            {
                count++;
                span = span[(index + oldValue.Length)..];
            }

            return input.Length + count * ((long)newValue.Length - oldValue.Length);
        }

        private static AnyValue T(CalcContext ctx, AnyValue value)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
            {
                if (scalar.TryPickError(out var scalarError))
                    return scalarError;

                return scalar.IsText ? scalar.GetText() : string.Empty;
            }

            if (collection.TryPickT0(out var array, out var reference))
                return GroupItemResults.Create(ctx, array, array.Apply(static item => item.IsError || item.IsText ? item : string.Empty, ctx), ctx.HasGroupItemResultsOfValues);

            var area = reference.Areas[0];
            var cellValue = ctx.GetCellValue(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber);
            if (cellValue.TryPickError(out var cellError))
                return cellError;

            return cellValue.IsText ? cellValue.GetText() : string.Empty;
        }

        private static ScalarValue _Text(CalcContext ctx, ScalarValue value, string format)
        {
            // Non-convertible values are turned to string
            if (!value.ToNumber(ctx).TryPickT0(out var number, out _) || value.IsLogical)
            {
                // The format of a text is the last section of the format, e.g. ">@<". A logical value has no format, but the format
                // must be valid.
                if ((value.IsText || value.IsLogical) && format.Length > 0)
                {
                    // The names of colors, the meaning of some letters and the separators depend on the language, e.g. in "[Rot]@".
                    // For example, a space in a fraction is not valid in French.
                    if (format.Any(static c => char.IsLetter(c) || c is '.' or ',' or ' ' or '\'' or '\u2019' or '\u202F' or '\uFF0C' or '\uFF0E'))
                        CalculationRecorder.Current?.Locale();

                    var textFormat = TextFormat.TryCreate(format, ctx.Culture);
                    if (textFormat is null || value.IsText)
                        return FormatValue(textFormat, value.IsText ? value.GetText() : string.Empty);
                }

                return value
                    .ToText(ctx.Culture)
                    .Match<ScalarValue>(static x => x, static x => x);
            }

            // The text of a number depends on the locale, also for a format without a number part.
            CalculationRecorder.Current?.Locale();

            // An empty format shows only the sign of a number.
            if (format.Length == 0)
                return number < 0 ? "-" : string.Empty;

            var numberFormat = TextFormat.TryCreate(format, ctx.Culture);

            // The library refuses a number that has no date. An elapsed time without other parts accepts each number, e.g. [h].
            var result = FormatValue(numberFormat, number);
            return result.TryPickText(out var numberText, out _) ? LimitLength(numberText) : result;

            ScalarValue FormatValue(TextFormat? numberFormat, object formattedValue)
            {
                var text = numberFormat?.Format(formattedValue, ctx.NumberTextCulture, ctx.Use1904DateSystem);
                return text is null ? XLError.IncompatibleValue : text;
            }
        }

        private static AnyValue TextAfter(CalcContext ctx, Span<AnyValue> args) => GetTextAtDelimiter(ctx, args, isBefore: false);

        private static AnyValue TextBefore(CalcContext ctx, Span<AnyValue> args) => GetTextAtDelimiter(ctx, args, isBefore: true);

        private static AnyValue GetTextAtDelimiter(CalcContext ctx, Span<AnyValue> args, bool isBefore)
        {
            if (!SignatureAdapter.ToText(args[0], ctx).TryPickT0(out var text, out var error))
                return error;

            // Excel reads all arguments, and then it checks the numbers. The error in a list of delimiters is after the
            // errors of the other arguments.
            if (args[1].TryPickSingleError(ctx, out error) ||
                !DynamicArrays.TryGetNumber(args, 2, 1, ctx, out var instance, out error) ||
                !DynamicArrays.TryGetNumber(args, 3, 0, ctx, out _, out error) ||
                !DynamicArrays.TryGetNumber(args, 4, 0, ctx, out _, out error))
                return error;

            var hasMode = TryGetSwitch(ctx, args, 3, out var ignoresCase, out var modeError);
            if (!TextDelimiters.TryCreate(ctx, args[1], ignoresCase, out var delimiters, out error))
                return error;

            if (!hasMode)
                return modeError;

            if (!TryGetSwitch(ctx, args, 4, out var matchesEnd, out error))
                return error;

            instance = XLMath.ToLowerWholeNumber(instance);
            if (instance == 0)
                return XLError.IncompatibleValue;

            var isReversed = instance < 0;
            var count = Math.Abs(instance);

            // An empty delimiter is at the position where the search starts. In a text of one character, it is at the end.
            if (delimiters.HasEmpty)
                return isBefore == (isReversed || text.Length == 1) ? text : string.Empty;

            // Excel compares the instance with the number of positions that the shortest delimiter can have.
            var hasInstance = args.Length > 2 && !args[2].IsBlank;
            if (hasInstance && count > text.Length - delimiters.MinLength + 1)
                return XLError.IncompatibleValue;

            foreach (var (start, end) in isReversed ? delimiters.FindFromEnd(ctx, text) : delimiters.Find(ctx, text))
            {
                if (--count == 0)
                    return isBefore ? text[..start] : text[end..];
            }

            // The position after the last delimiter is the end of the text in the direction of the search.
            if (matchesEnd && count == 1)
                return isBefore == isReversed ? string.Empty : text;

            if (args.Length < 6 || args[5].IsBlank)
                return XLError.NoValueAvailable;

            // A blank cell is an empty text.
            return ToScalarValue(args[5], ctx).TryPickT0(out var notFound, out error) ? (notFound.IsBlank ? string.Empty : notFound.ToAnyValue()) : error;
        }

        private static AnyValue TextSplit(CalcContext ctx, Span<AnyValue> args)
        {
            if (!SignatureAdapter.ToText(args[0], ctx).TryPickT0(out var text, out var error))
                return error;

            var hasMode = TryGetSwitch(ctx, args, 4, out var ignoresCase, out var modeError);
            TextDelimiters? columnDelimiters = null;
            TextDelimiters? rowDelimiters = null;
            if (!args[1].IsBlank && !TextDelimiters.TryCreate(ctx, args[1], ignoresCase, out columnDelimiters, out error))
                return error;

            if (args.Length > 2 && !args[2].IsBlank && !TextDelimiters.TryCreate(ctx, args[2], ignoresCase, out rowDelimiters, out error))
                return error;

            if (!DynamicArrays.TryGetLogical(args, 3, ctx, out var ignoresEmpty, out error))
                return error;

            if (!hasMode)
                return modeError;

            if (text.Length == 0 || (columnDelimiters is null && rowDelimiters is null) ||
                columnDelimiters is { HasEmpty: true } || rowDelimiters is { HasEmpty: true })
                return XLError.IncompatibleValue;

            var rows = new List<ScalarValue[]>();
            var width = 0;
            foreach (var rowText in Split(text, rowDelimiters))
            {
                var row = Split(rowText, columnDelimiters).Select(static x => (ScalarValue)x).ToArray();
                if (row.Length == 0)
                    continue;

                rows.Add(row);
                width = Math.Max(width, row.Length);
            }

            if (rows.Count == 0)
                return XLError.Calculation;

            if (!ArrayShape.IsValidSize(rows.Count, width))
                return XLError.NumberInvalid;

            // The padding can be an error. It is not a result if no row needs it.
            ScalarValue padding = XLError.NoValueAvailable;
            if (args.Length > 5 && !args[5].IsBlank)
                padding = ToScalarValue(args[5], ctx).TryPickT0(out var value, out error) ? (value.IsBlank ? string.Empty : value) : error;

            return new RowsArray(rows, width, padding);

            IEnumerable<string> Split(string value, TextDelimiters? delimiters)
            {
                var start = 0;
                foreach (var (delimiterStart, delimiterEnd) in delimiters?.Find(ctx, value) ?? [])
                {
                    if (!ignoresEmpty || delimiterStart > start)
                        yield return value[start..delimiterStart];

                    start = delimiterEnd;
                }

                if (!ignoresEmpty || start < value.Length)
                    yield return value[start..];
            }
        }

        /// <summary>
        /// Get an optional argument that is 0 or 1.
        /// </summary>
        private static bool TryGetSwitch(CalcContext ctx, Span<AnyValue> args, int index, out bool isOn, out XLError error)
        {
            isOn = false;
            if (!DynamicArrays.TryGetNumber(args, index, 0, ctx, out var number, out error))
                return false;

            number = XLMath.ToWholeNumber(number);
            isOn = number == 1;
            error = XLError.IncompatibleValue;
            return number is 0 or 1;
        }

        /// <summary>
        /// Join the texts. An error value has the order: the delimiter, the switch for empty texts, the texts. The errors of cells
        /// in the delimiter and in the texts come after them.
        /// </summary>
        private static AnyValue TextJoin(CalcContext ctx, Span<AnyValue> args)
        {
            if (args[0].TryPickError(out var error))
                return error;

            if (!SignatureAdapter.CoerceToLogical(args[1], ctx).TryPickT0(out var ignoresEmpty, out error) || TryPickErrorValue(args[2..], out error) || !JoinDelimiters.TryCreate(ctx, args[0], out var delimiters, out error))
                return error;

            var result = new StringBuilder();
            var count = 0L;
            foreach (var arg in args[2..])
            {
                // Excel checks the size before it reads the argument.
                if (arg.IsUnion)
                    return HasSpaceForDelimiter() ? XLError.IncompatibleValue : XLError.Calculation;

                var nextPosition = 0L;
                foreach (var (position, value) in ctx.GetNonBlankItems(arg))
                {
                    ctx.ThrowIfCancelled();
                    if (!TryAddBlanks(position - nextPosition))
                        return XLError.Calculation;

                    nextPosition = position + 1;

                    // Excel checks the size before it reads the text, and also for a text that it ignores.
                    var delimiter = count == 0 ? string.Empty : delimiters[count - 1];
                    if (result.Length + delimiter.Length > XLHelper.CellTextLimit)
                        return XLError.Calculation;

                    if (!value.ToText(ctx.Culture).TryPickT0(out var text, out error))
                        return error;

                    if (result.Length + delimiter.Length + text.Length > XLHelper.CellTextLimit)
                        return XLError.Calculation;

                    if (ignoresEmpty && text.Length == 0)
                        continue;

                    result.Append(delimiter).Append(text);
                    count++;
                }

                if (!TryAddBlanks(CalcContext.GetItemCount(arg) - nextPosition))
                    return XLError.Calculation;
            }

            return result.ToString();

            bool HasSpaceForDelimiter() => count == 0 || result.Length + delimiters[count - 1].Length <= XLHelper.CellTextLimit;

            // Add blank items. The range can be a full sheet, so the loop reads only the delimiters with a text.
            bool TryAddBlanks(long number)
            {
                if (number == 0)
                    return true;

                // Excel also checks the size for a blank item that it ignores.
                if (ignoresEmpty)
                    return HasSpaceForDelimiter();

                // There is no delimiter before the first item.
                var end = count + number;
                for (var i = delimiters.GetNextIndex(Math.Max(count - 1, 0)); i < end - 1; i = delimiters.GetNextIndex(i + 1))
                {
                    ctx.ThrowIfCancelled();
                    var delimiter = delimiters[i];
                    if (result.Length + delimiter.Length > XLHelper.CellTextLimit)
                        return false;

                    result.Append(delimiter);
                }

                count = end;
                return true;
            }
        }

        private static bool TryPickErrorValue(ReadOnlySpan<AnyValue> args, out XLError error)
        {
            foreach (var arg in args)
            {
                if (arg.TryPickError(out error))
                    return true;
            }

            error = default;
            return false;
        }

        private static ScalarValue Trim(CalcContext ctx, string text)
        {
            const char space = ' ';
            var span = text.AsSpan().Trim(space);
            var sb = new StringBuilder(span.Length);
            for (var i = 0; i < span.Length; ++i)
            {
                ctx.ThrowIfCancelled();
                sb.Append(span[i]);
                if (span[i] == space)
                {
                    while (i < span.Length - 1 && span[i + 1] == space)
                    {
                        ctx.ThrowIfCancelled();
                        i++;
                    }
                }
            }

            return sb.ToString();
        }

        private static ScalarValue Unichar(double number)
        {
            number = Math.Truncate(number);
            if (number is < 1 or > 0x10FFFF)
                return XLError.IncompatibleValue;

            // Half of a surrogate pair is not a character.
            return Rune.TryCreate((int)number, out var rune) ? rune.ToString() : XLError.NoValueAvailable;
        }

        private static ScalarValue Unicode(CalcContext ctx, string text)
        {
            // The first character can have two UTF-16 code units. The text is not valid without one of them.
            return text.Length > 0 && Rune.TryGetRuneAt(text, 0, out var rune) ? rune.Value : XLError.IncompatibleValue;
        }

        private static ScalarValue Upper(CalcContext ctx, string text)
        {
            // The upper case of the letter i depends on the language, e.g. in Turkish.
            CalculationRecorder.Current?.LocaleIfLetterI(text);
            return text.ToUpper(ctx.Culture);
        }

        private static AnyValue Value(CalcContext ctx, ScalarValue arg)
        {
            // Specification is vague/misleading:
            // * function accepts significantly more diverse range of inputs e.g. result of "($100)" is -100
            //   despite braces not being part of any default number format.
            // * Different cultures work weird, e.g. 7:30 PM is detected as 19:30 in cs locale despite "PM" designator being "odp."
            // * Formats 14 and 22 differ depending on the locale (that is why in dialogue are with a '*' sign)
            if (arg.IsBlank)
                return 0;

            if (arg.TryPickNumber(out var number))
                return number;

            if (!arg.TryPickText(out var text, out var error))
                return error;

            return TextToValue(ctx, text).Match<AnyValue>(static x => x, static x => x);
        }

        private static OneOf<double, XLError> TextToValue(CalcContext ctx, string text)
        {
            if (text.Length > ScalarValue.MaxNumberTextLength)
                return XLError.IncompatibleValue;

            // VALUE accepts each text that a formula reads as a number, for example "2011/02/23" or "1 1/2".
            // The parse below stays for the other texts.
            if (ScalarValue.TextToNumber(text, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem).TryPickT0(out var coercedNumber, out _))
                return coercedNumber;

            return TryParseLongDate(text, ctx.Culture, ctx.Use1904DateSystem, out var serialDate)
                ? serialDate
                : XLError.IncompatibleValue;
        }

        /// <summary>
        /// Parse the texts of a date or a time that a formula does not read as a number, for example "January 2022".
        /// </summary>
        internal static bool TryParseLongDate(string text, CultureInfo culture, bool use1904DateSystem, out double serialDate)
        {
            serialDate = default;
            if (text.Length > ScalarValue.MaxNumberTextLength || !LocalNumberText.HasDateSpaces(text, culture))
                return false;

            // No idea how Date/Time parsing works, good enough for initial approach
            culture = culture.WithColonInTime(text);
            var cultureFormat = culture.DateTimeFormat;
            var dateFormats = new[]
            {
                cultureFormat.ShortDatePattern,
                cultureFormat.YearMonthPattern,
                // Format 14. The month is first only in a culture that writes it first.
                cultureFormat.ShortDatePattern.StartsWith('M') ? "MM-dd-yy" : cultureFormat.ShortDatePattern,
                @"d-MMMM-yy", // format 15
                // Format 16 'd-mmmm' has no year. TextToNumber above reads it with the year of the clock.
                @"d-MMM-yyyy"
            };
            const DateTimeStyles dateTimeStyle = DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault;
            if (DateTime.TryParseExact(text, dateFormats, culture, dateTimeStyle, out var date))
                return ScalarValue.TryGetSerialDate(DateTextParser.LimitTwoDigitYear(date, text), use1904DateSystem, out serialDate);

            var timeFormats = new[]
            {
                cultureFormat.ShortTimePattern,
                cultureFormat.LongTimePattern,
                @"H:mm", // format 20
                @"H:mm:ss" // format 21
            };
            var time = default(DateTime);
            var hasTime = !DateTimeParser.HasTextAfterLastDigit(text) &&
                          DateTime.TryParseExact(text, timeFormats, culture, dateTimeStyle, out time);
            serialDate = time.TimeOfDay.ToSerialDateTime();
            return hasTime;
        }

        private static ScalarValue NumberValue(CalcContext ctx, string text, string decimalSeparator, string groupSeparator)
        {
            if (decimalSeparator.Length == 0)
                return XLError.IncompatibleValue;

            if (groupSeparator.Length == 0)
                return XLError.IncompatibleValue;

            var decimalSep = decimalSeparator[0];
            var groupSep = groupSeparator[0];
            if (decimalSep == groupSep)
                return XLError.IncompatibleValue;

            if (text.Length == 0)
                return 0;

            // Protect against taking up too much stack in stackalloc
            if (text.Length > ScalarValue.MaxNumberTextLength)
                return XLError.IncompatibleValue;

            // VALUE reads the text without the spaces and the group separators, e.g. also a time or a date.
            var cultureDecimalSeparator = ctx.Culture.NumberFormat.NumberDecimalSeparator[0];
            Span<char> textSpan = stackalloc char[text.Length];
            var newLength = 0;
            var decimalSeen = false;
            foreach (var c in text)
            {
                ctx.ThrowIfCancelled();
                if (c is ' ' or '\t' or '\n' or '\r')
                {
                    // Excel ignores these characters, also if one of them is a separator.
                }
                else if (c == decimalSep)
                {
                    textSpan[newLength++] = cultureDecimalSeparator;
                    decimalSeen = true;
                }
                else if (c == groupSep && !decimalSeen)
                {
                    // Do nothing. Skip all group separators before first encounter of decimal one
                }
                else if (char.IsWhiteSpace(c) || char.IsControl(c))
                {
                    // Excel does not ignore the other spaces, e.g. a no-break space.
                    return XLError.IncompatibleValue;
                }
                else if (char.GetUnicodeCategory(c) == UnicodeCategory.Format && !ctx.Culture.NumberFormat.NegativeSign.Contains(c))
                {
                    // The minus sign of some cultures has a mark for the direction, e.g. in Hebrew.
                    CalculationRecorder.Current?.Locale();
                    return XLError.IncompatibleValue;
                }
                else
                {
                    textSpan[newLength++] = c;
                }
            }

            textSpan = textSpan[..newLength];

            // Count percent signs at the end
            var percentCount = 0;
            while (textSpan.Length > 0 && textSpan[^1] == '%')
            {
                textSpan = textSpan[..^1];
                percentCount++;
            }

            if (textSpan.IsEmpty)
                return 0;

            var numberText = textSpan.ToString();
            if (!TextToValue(ctx, numberText).TryPickT0(out var number, out var error))
                return error;

            for (var i = 0; i < percentCount; ++i)
                number /= 100.0;

            // A zero already has the correct limit.
            return percentCount == 0 || number == 0
                ? number
                : ScalarValue.LimitNumber(number, numberText).Match<ScalarValue>(static x => x, static x => x);
        }

        private static ScalarValue Dollar(CalcContext ctx, double number, double decimals)
        {
            // Excel has limit of 127 decimal places, but C# has limit of 99.
            decimals = XLMath.ToWholeNumber(decimals);
            if (decimals > 99)
                return XLError.IncompatibleValue;

            // The currency symbol and the separators depend on the locale.
            CalculationRecorder.Current?.Locale();

            // Round as ROUND and FIXED do. The format of .NET uses the binary fraction, e.g. 2.67 for 2.675.
            var rounded = XLMath.Round(number, decimals);
            if (double.IsInfinity(rounded))
                return XLError.IncompatibleValue;

            // A negative number that has no other digits than zeros keeps its sign, e.g. ($0.00). For negative places, ROUND
            // gives such a number only if the position of the last digit does not fit into 32 bits.
            if (number < 0 && (rounded == 0 ? decimals >= 0 : decimals < 0 && rounded > -1))
                rounded = -0d;

            // Excel for Windows has the half-width symbol of the yen, but .NET has the full-width symbol for Japanese.
            var format = ctx.NumberTextCulture.NumberFormat;
            if (format.CurrencySymbol == "\uFFE5")
            {
                format = (NumberFormatInfo)format.Clone();
                format.CurrencySymbol = "\u00A5";
            }

            // The format of .NET for the language en-US has a minus sign, but Excel has parentheses.
            if (ctx.Culture.Name == "en-US" && format.CurrencyNegativePattern == 1)
            {
                format = (NumberFormatInfo)format.Clone();
                format.CurrencyNegativePattern = 0;
            }

            return LimitLength(ToTextAt15Digits(rounded, 'C', (int)Math.Max(decimals, 0), format));
        }

        private static ScalarValue EncodeUrl(CalcContext ctx, string text)
        {
            // Excel also escapes the tilde, but the method of .NET does not.
            var url = Uri.EscapeDataString(text).Replace("~", "%7E");
            return url.Length <= XLHelper.CellTextLimit ? url : XLError.IncompatibleValue;
        }

        private static ScalarValue Exact(string lhs, string rhs)
        {
            return lhs == rhs;
        }
    }
}
