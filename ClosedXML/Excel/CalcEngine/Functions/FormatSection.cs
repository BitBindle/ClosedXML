using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The rules for one section of a number format. Excel reads the complete format before it uses one section. So a format with a
/// section that is not valid gives an error for each value. The rules and the names are from the MIT-licensed DnaCalc/DnaCalc.
/// </summary>
internal struct FormatSection
{
    private const int MaxItems = 32;
    private const int MaxDecimalPlaces = 127;
    private const int MaxSecondDigits = 3;

    private Kind _kind;
    private Bracket _brackets;
    private int _items;
    private Item _lastItem;
    private int _decimalPlaces;
    private int _slashes;
    private bool _hasToken;
    private bool _hasDigit;
    private bool _hasDecimalPoint;
    private bool _hasExponent;
    private bool _hasFraction;
    private bool _hasOtherSlash;
    private bool _hasNumberPart;
    private bool _needsDigit;
    private bool _isAfterSecondPoint;
    private bool _hasDateLetter;
    private bool _hasTimeLetter;
    private bool _hasCalendar;
    private bool _isInCalendar;

    /// <summary>
    /// The parts of a section have one kind. A section with parts of two kinds is not valid.
    /// </summary>
    private enum Kind
    {
        None,
        Number,
        Date,
        Text,
    }

    /// <summary>
    /// Several digits or several characters without a meaning are one item.
    /// </summary>
    private enum Item
    {
        Other,
        Digits,
        Literal,
    }

    [Flags]
    private enum Bracket
    {
        None = 0,
        Color = 1,
        Condition = 2,
        ElapsedTime = 4,
        Language = 8,
        DigitKind = 16,
    }

    /// <summary>
    /// Has the section a part of a date or of a time?
    /// </summary>
    internal readonly bool IsDate => _kind == Kind.Date;

    /// <summary>
    /// Has the section parts of a date, but no part that the library for number formats knows? It does not know the marks of
    /// <see cref="LocalFormatCode.DatePart"/>.
    /// </summary>
    internal readonly bool HasOnlyMarksOfDate => IsDate && !_hasDateLetter && !_brackets.HasFlag(Bracket.ElapsedTime);

    /// <summary>
    /// Has the section an hour, a second or an elapsed time?
    /// </summary>
    internal readonly bool HasTime => _hasTimeLetter || _brackets.HasFlag(Bracket.ElapsedTime);

    /// <summary>
    /// Has the section the text of the value?
    /// </summary>
    internal readonly bool IsText => _kind == Kind.Text;

    /// <summary>
    /// Does the section show no part of the value?
    /// </summary>
    internal readonly bool IsLiteral => _kind != Kind.Date && _kind != Kind.Text && !_hasNumberPart && _slashes == 0;

    internal readonly bool HasOneSlash => _slashes == 1;

    /// <summary>
    /// Has the section the language of Japan, e.g. <c>[$-411]</c>?
    /// </summary>
    internal bool IsJapanese { get; set; }

    /// <summary>
    /// Is the complete section valid?
    /// </summary>
    /// <param name="index">The index of the section in the format.</param>
    /// <param name="isLast">Is it the last section?</param>
    internal readonly bool IsValid(int index, bool isLast)
    {
        const int maxConditions = 2;
        const int textIndex = 3;
        if (_needsDigit || _items > MaxItems || _decimalPlaces > MaxDecimalPlaces || index > textIndex)
            return false;

        if (_brackets.HasFlag(Bracket.Condition) && (index >= maxConditions || _kind == Kind.Text))
            return false;

        // The library can't write a fraction with a decimal point or with a text beside the slash.
        if (_kind == Kind.Number && (_hasOtherSlash || (_hasFraction && _hasDecimalPoint)))
            return false;

        // Only the last section can have the text of the value. The fourth section has no number and no date.
        return _kind == Kind.Text ? isLast : index < textIndex || _kind == Kind.None;
    }

    /// <summary>
    /// Add a part that is not in brackets and not a slash.
    /// </summary>
    /// <param name="token">The part. A digit, a sign or a letter can be there several times.</param>
    /// <param name="next">The character after the part, or <c>'\0'</c> at the end of the format.</param>
    /// <param name="isDate">Is the part a letter of a date in the language of the format?</param>
    /// <returns><c>false</c> if the part is not valid.</returns>
    internal bool TryAdd(ReadOnlySpan<char> token, char next, bool isDate)
    {
        var isFirst = !_hasToken;
        var isAfterSecondPoint = _isAfterSecondPoint;
        _hasToken = true;
        _isAfterSecondPoint = false;
        if (_isInCalendar)
        {
            // The digit of B1 or B2. A different calendar can come after it.
            _isInCalendar = false;
            _hasToken = false;
            return token.Length == 1;
        }

        if (isFirst && token is "b" or "B" && next is '1' or '2')
        {
            _hasCalendar = true;
            _isInCalendar = true;
            return true;
        }

        if (isDate)
        {
            // The era of a year is only a part of a date in Japanese.
            _hasDateLetter |= token[0] is < '\u0080' and not ('g' or 'G');
            _hasTimeLetter |= token[0] is 'h' or 'H' or 's' or 'S';
            AddItems(1, Item.Other);
            return TrySetKind(Kind.Date);
        }

        switch (token[0])
        {
            case '0' when _kind == Kind.Date && isAfterSecondPoint:
                AddItems(1, Item.Digits);
                return token.Length <= MaxSecondDigits;

            case '0' or '#' or '?' or (>= '1' and <= '9'):
                AddItems(1, token[0] is >= '1' and <= '9' ? Item.Literal : Item.Digits);
                _hasDigit = true;
                _needsDigit = false;
                _hasNumberPart |= token[0] is '0' or '#' or '?';
                if (_hasDecimalPoint && token[0] is '0' or '#' or '?')
                    _decimalPlaces += token.Length;

                return !_hasCalendar && TrySetKind(Kind.Number);

            case '.' when _kind == Kind.Date || _hasCalendar:
                _isAfterSecondPoint = _kind == Kind.Date;
                AddItems(1, _isAfterSecondPoint ? Item.Digits : Item.Literal);
                return true;

            case '.':
                AddItems(1, Item.Digits);
                _hasDecimalPoint = true;
                _hasNumberPart = true;
                return TrySetKind(Kind.Number);

            case '%':
                AddItems(token.Length, Item.Other);
                return TrySetKind(Kind.Number);

            case '@':
                AddItems(token.Length, Item.Other);
                return _kind is Kind.None or Kind.Text && TrySetKind(Kind.Text);

            // An exponent is between two digits. The other letters E are not valid.
            case 'E':
                AddItems(1, Item.Other);
                var isValid = token.Length > 1 && token[1] is '+' or '-' && _hasDigit && !_hasExponent && _kind == Kind.Number;
                _hasExponent = true;
                _needsDigit = true;
                return isValid;

            case ',' when _lastItem == Item.Digits:
                return true;
        }

        if (TextFormat.IsGeneral(token))
        {
            _hasNumberPart = true;
            AddItems(1, Item.Other);
            return true;
        }

        AddItems(1, Item.Literal);
        return true;
    }

    /// <summary>
    /// Add a slash. It is a separator in a date and the sign of a fraction in a number.
    /// </summary>
    /// <param name="before">The section before the slash.</param>
    /// <param name="after">The format after the slash.</param>
    /// <returns><c>false</c> if the slash is not valid.</returns>
    internal bool TryAddSlash(ReadOnlySpan<char> before, ReadOnlySpan<char> after)
    {
        _hasToken = true;
        _slashes++;
        if (_kind == Kind.Date || _hasCalendar)
        {
            AddItems(1, Item.Literal);
            return true;
        }

        AddItems(1, Item.Other);
        _needsDigit = true;
        if (IsPlaceholder(before.TrimEnd(' '), ^1) && IsPlaceholder(after.TrimStart(' '), 0))
            _hasFraction = true;
        else
            _hasOtherSlash = true;

        return _kind == Kind.Number && (_hasDigit || _hasDecimalPoint);

        static bool IsPlaceholder(ReadOnlySpan<char> text, Index index) => !text.IsEmpty && text[index] is '#' or '?' or (>= '0' and <= '9');
    }

    /// <summary>
    /// Add a text in brackets. A section has only one text of each type.
    /// </summary>
    /// <param name="text">The text without the brackets.</param>
    /// <returns><c>false</c> if the text is not valid.</returns>
    internal bool TryAddBracket(ReadOnlySpan<char> text)
    {
        var bracket = text[0] switch
        {
            '$' => Bracket.Language,
            '<' or '>' or '=' => Bracket.Condition,
            _ when TextFormat.IsElapsedTime(text) => Bracket.ElapsedTime,
            _ when TextFormatNames.HasNumber(text, "DBNum", int.MaxValue) => Bracket.DigitKind,
            _ => Bracket.Color,
        };
        var isValid = !_brackets.HasFlag(bracket);
        _brackets |= bracket;
        if (bracket != Bracket.ElapsedTime)
            return isValid;

        AddItems(1, Item.Other);
        return isValid && TrySetKind(Kind.Date);
    }

    private bool TrySetKind(Kind kind)
    {
        var isValid = _kind == Kind.None || _kind == kind;
        _kind = kind;
        return isValid;
    }

    private void AddItems(int count, Item item)
    {
        if (item == Item.Other || item != _lastItem || _items == 0)
            _items += count;

        _lastItem = item;
    }
}
