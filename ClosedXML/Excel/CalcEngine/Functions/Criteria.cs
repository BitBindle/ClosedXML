using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A representation of selection criteria used in IFs functions <c>{SUM,AVERAGE,COUNT}{IF,IFS}</c>,
/// <c>{MAX,MIN}IFS</c> and database functions (<c>D{AVERAGE,COUNT,COUNTA,...}</c>).
/// </summary>
internal class Criteria
{
    private const int MaxTextLength = 255;

    // Values are ordered by length of a prefix. The longer ones are before sorter ones.
    private static readonly List<(string Prefix, Comparison Comparison)> AllComparisons = new()
    {
        ("<>", Comparison.NotEqual),
        (">=", Comparison.GreaterOrEqualTo),
        ("<=", Comparison.LessOrEqualTo),
        ("=", Comparison.Equal),
        (">", Comparison.GreaterThan),
        ("<", Comparison.LessThan),
    };

    /// <summary>
    /// The names of the logical and the error values in English and in German. Excel reads such a criterion as a
    /// logical or an error value only in the language of the name.
    /// </summary>
    private static readonly HashSet<string> LocaleNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "TRUE", "FALSE", "WAHR", "FALSCH",
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!",
        "#WERT!", "#BEZUG!", "#ZAHL!", "#NV",
    };

    private readonly Comparison _comparison;
    private readonly ScalarValue _value;
    private readonly CultureInfo _culture;
    private readonly TimeProvider _timeProvider;
    private readonly bool _use1904DateSystem;

    private Criteria(Comparison comparison, ScalarValue value, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
    {
        _comparison = comparison;
        _value = value;
        _culture = culture;
        _timeProvider = timeProvider;
        _use1904DateSystem = use1904DateSystem;
    }

    /// <summary>
    /// Can a blank value match the criteria?
    /// </summary>
    internal bool CanBlankValueMatch
    {
        get
        {
            // Criteria accepts only values equal to blank (it's either blank or empty text).
            // Therefore blank values must be included, because blank is equal to blank.
            if (_comparison is Comparison.Equal or Comparison.None && _value.IsBlank)
                return true;

            // Criteria accepts only values that are not a concrete value. Blank values
            // are not concrete values and therefore must be included.
            if (_comparison == Comparison.NotEqual && !_value.IsBlank)
                return true;

            return false;
        }
    }

    /// <summary>
    /// Is the criterion or the lookup value a text that a function such as <c>COUNTIF</c> or <c>MATCH</c> refuses? The operator
    /// is a part of the text. The limit also applies to a text without a wildcard.
    /// </summary>
    internal static bool IsTooLong(ScalarValue criterion) => criterion.IsText && criterion.GetText().Length > MaxTextLength;

    internal static Criteria Create(ScalarValue criteria, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
    {
        if (criteria.IsText)
        {
            // Criteria as a text is the most common type. Text can be either comparison
            // with a value (e.g. ">7,5") or just value ("7,5"). Comparison must start
            // at the very first char, otherwise it's not interpreted as a comparison.
            var criteriaText = criteria.GetText();
            var (prefix, comparison) = GetComparison(criteriaText);
            var operandText = criteriaText[prefix.Length..];
            var hasForeignEuro = HasForeignEuro(operandText, culture);
            if (CalculationRecorder.Current is { } recorder)
            {
                // Only a database function accepts a longer text, and the result of Excel can be different.
                if (criteriaText.Length > MaxTextLength)
                    recorder.EngineDifference();

                if (LocaleNames.Contains(operandText.Trim()))
                    recorder.Locale();

                // The number can be equal in a culture that writes the euro on this side.
                if (hasForeignEuro)
                    recorder.LocaleIfDigit(operandText);
            }

            var operand = hasForeignEuro ? operandText : ScalarValue.Parse(operandText, culture, timeProvider, use1904DateSystem);
            return new Criteria(comparison, operand, culture, timeProvider, use1904DateSystem);
        }

        // If criteria is real blank (either through cell reference or IF(TRUE,))
        // it is interpreted as number 0.
        if (criteria.IsBlank)
            return new Criteria(Comparison.Equal, 0, culture, timeProvider, use1904DateSystem);

        return new Criteria(Comparison.None, criteria, culture, timeProvider, use1904DateSystem);

        static bool HasForeignEuro(string text, CultureInfo culture)
        {
            // VALUE reads the euro in each culture and on each side of the number, but a criterion does not read "€5" in the recorded
            // cultures. None of them writes the euro there, so the euro of the culture on its usual side is still a part of a number.
            if (!text.Contains('\u20AC'))
                return false;

            var format = culture.NumberFormat;
            var isFirst = text.AsSpan().TrimStart(" -+(").StartsWith("\u20AC");
            var isFirstInCulture = format.CurrencyPositivePattern is 0 or 2;
            return format.CurrencySymbol != "\u20AC" || isFirst != isFirstInCulture;
        }

        static (string Prefix, Comparison Comparison) GetComparison(string criteriaText)
        {
            foreach (var (prefix, prefixComparison) in AllComparisons)
            {
                if (criteriaText.StartsWith(prefix, StringComparison.Ordinal))
                    return (prefix, prefixComparison);
            }

            return (string.Empty, Comparison.None);
        }
    }

    /// <summary>
    /// Create a criteria for a cell of a criteria range of a database function. A text without a comparison
    /// matches each text that starts with it, e.g. <c>Dav</c> matches <c>Davis</c>. So an empty text matches each text, but
    /// not a blank cell or a number.
    /// </summary>
    internal static Criteria CreateForDatabase(ScalarValue criteria, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
    {
        if (criteria.IsText && criteria.GetText().Length == 0)
            return new Criteria(Comparison.Equal, "*", culture, timeProvider, use1904DateSystem);

        var result = Create(criteria, culture, timeProvider, use1904DateSystem);
        if (result._comparison != Comparison.None || !result._value.IsText)
            return result;

        // A pattern ignores a ~ at the end that has no character to escape. Remove it, because it would escape the
        // added wildcard.
        var text = result._value.GetText();
        var escapeCount = text.Length - text.AsSpan().TrimEnd('~').Length;
        if (escapeCount % 2 == 1)
        {
            CalculationRecorder.Current?.EngineDifference();
            text = text[..^1];
        }

        return new Criteria(Comparison.Equal, text + "*", culture, timeProvider, use1904DateSystem);
    }

    internal bool Match(ScalarValue value)
    {
        return _value switch
        {
            { IsBlank: true } => CompareBlank(value),
            { IsLogical: true } => CompareLogical(value, _value.GetLogical()),
            { IsNumber: true } => CompareNumber(value, _value.GetNumber()),
            { IsText: true } => CompareText(value, _value.GetText()),
            { IsError: true } => CompareError(value, _value.GetError()),
            _ => throw new UnreachableException(),
        };
    }

    private bool CompareBlank(ScalarValue value)
    {
        // This path can one be achieved when criteria was empty string (e.g. "")
        // or some comparison and empty string (e.g. "="). If the value was real
        // blank, it is interpreted as "=0"

        // Passed criteria is "". That is true only for empty string or blank
        if (_comparison == Comparison.None)
            return value.IsBlank || (value.IsText && value.GetText().Length == 0);

        // Passed criteria is "=". That is true only for blank
        if (_comparison == Comparison.Equal)
            return value.IsBlank;

        // Passed criteria is "<>". That is true only when argument is not blank.
        if (_comparison == Comparison.NotEqual)
            return !value.IsBlank;

        // Only sortable comparisons are left (>, <, >=, <=). That never makes
        // sense for blanks or other types is thus always false.
        return false;
    }

    private bool CompareLogical(ScalarValue value, bool actual)
    {
        if (!value.IsLogical)
            return _comparison == Comparison.NotEqual;

        return Compare(value.GetLogical().CompareTo(actual));
    }

    private bool CompareNumber(ScalarValue value, double actual)
    {
        double number;
        if (value.IsNumber)
        {
            number = value.GetNumber();
        }
        else if (value.IsText && ScalarValue.TextToNumber(value.GetText(), _culture, _timeProvider, _use1904DateSystem).TryPickT0(out var parsedNumber, out _))
        {
            number = parsedNumber;
        }
        else
        {
            return _comparison == Comparison.NotEqual;
        }

        // The text of a criterion has only 15 digits, e.g. "="&A1 with 1/3 in the cell A1. The operators = and > also
        // compare two numbers at 15 digits.
        return Compare(XLMath.CompareWithCriterion(number, actual));
    }

    private bool CompareText(ScalarValue value, string actual)
    {
        // A text criterion can be the name of a logical or an error value in another language, but the pattern * is not. The order
        // of two texts depends on the language. EqualsText records the equality of two texts.
        if (CalculationRecorder.Current is { } recorder &&
            (((value.IsLogical || value.IsError) && actual != "*") || (value.IsText && _comparison is not (Comparison.Equal or Comparison.None or Comparison.NotEqual))))
            recorder.Locale();

        if (!value.IsText)
            return _comparison == Comparison.NotEqual;

        return _comparison switch
        {
            Comparison.Equal or Comparison.None => EqualsText(value.GetText(), actual),
            Comparison.NotEqual => !EqualsText(value.GetText(), actual),
            Comparison.LessThan => CompareOrder(value.GetText(), actual) < 0,
            Comparison.LessOrEqualTo => CompareOrder(value.GetText(), actual) <= 0,
            Comparison.GreaterThan => CompareOrder(value.GetText(), actual) > 0,
            Comparison.GreaterOrEqualTo => CompareOrder(value.GetText(), actual) >= 0,
            _ => throw new UnreachableException()
        };
    }

    private bool EqualsText(string text, string actual)
    {
        // Without a wildcard, a ~ is a usual character.
        var hasWildcard = actual.AsSpan().ContainsAny('*', '?');
        if ((hasWildcard || !actual.Contains('~')) && new Wildcard(actual).Matches(text))
            return true;

        // A criterion without a wildcard also matches the texts that the operator = matches, for example ß and ss. A
        // longer criterion never matches.
        if (hasWildcard || actual.Length > MaxTextLength)
            return false;

        CalculationRecorder.Current?.LocaleOfEquality(text, actual);
        return XLTextComparer.Equals(text, actual, _culture);
    }

    private int CompareOrder(string text, string actual)
    {
        // The order of two texts ignores the case, as the operators < and > do.
        return XLTextComparer.Compare(text, actual, _culture);
    }

    private bool CompareError(ScalarValue value, XLError actual)
    {
        if (!value.IsError)
            return _comparison == Comparison.NotEqual;

        return Compare(value.GetError().CompareTo(actual));
    }

    private bool Compare(int cmp)
    {
        return _comparison switch
        {
            Comparison.Equal or Comparison.None => cmp == 0,
            Comparison.NotEqual => cmp != 0,
            Comparison.LessThan => cmp < 0,
            Comparison.LessOrEqualTo => cmp <= 0,
            Comparison.GreaterThan => cmp > 0,
            Comparison.GreaterOrEqualTo => cmp >= 0,
            _ => throw new UnreachableException()
        };
    }

    private enum Comparison
    {
        /// <summary>
        /// There has to be a None comparison, because criteria empty string ("")
        /// matches blank and empty string. That is not same as "=" or actual
        /// blank value. Thus it can't be reduced to equal with some operand
        /// and has to have a special case.
        /// </summary>
        None,
        Equal,
        NotEqual,
        LessThan,
        LessOrEqualTo,
        GreaterThan,
        GreaterOrEqualTo,
    }
}

