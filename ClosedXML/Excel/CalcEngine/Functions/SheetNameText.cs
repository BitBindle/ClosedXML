using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The rules for the name of a sheet in the text of a reference, e.g. in the result of <c>ADDRESS</c>. They are the rules for
/// a defined name, so a name that is also a reference or a logical value needs apostrophes.
/// </summary>
internal static class SheetNameText
{
    /// <summary>
    /// Can the character be in a name without apostrophes?
    /// </summary>
    /// <remarks>
    /// Excel has its own table of characters. For characters above U+00FF, this method uses the Unicode category. It refuses
    /// some symbols that Excel accepts.
    /// </remarks>
    internal static bool IsNameCharacter(char c, bool isFirst)
    {
        if (char.IsAscii(c))
            return char.IsAsciiLetter(c) || c is '_' or '\\' || (!isFirst && (char.IsAsciiDigit(c) || c is '.' or '?'));

        if (c <= '\u00FF')
            return c is '\u00A1' or '\u00A4' or '\u00A7' or '\u00A8' or '\u00AA' or '\u00AD' or (>= '\u00AF' and not '\u00BB');

        var category = char.GetUnicodeCategory(c);
        if (isFirst)
            return char.IsLetter(c) || char.IsHighSurrogate(c) || category == UnicodeCategory.LetterNumber;

        return !char.IsPunctuation(c) && category != UnicodeCategory.OtherNotAssigned;
    }

    /// <summary>
    /// Does the name need apostrophes? It can have the name of a workbook in brackets, e.g. <c>[Book1]Sheet1</c>.
    /// </summary>
    internal static bool NeedsApostrophes(ReadOnlySpan<char> name)
    {
        if (name.IsEmpty)
            return false;

        if (name[0] != '[')
            return !IsName(name) || IsReferenceOrLogical(name);

        var end = name.IndexOf(']');
        if (end < 2)
            return true;

        foreach (var c in name[1..end])
        {
            if (!IsNameCharacter(c, false))
                return true;
        }

        return !IsName(name[(end + 1)..]);
    }

    private static bool IsName(ReadOnlySpan<char> name)
    {
        for (var i = 0; i < name.Length; i++)
        {
            if (!IsNameCharacter(name[i], i == 0))
                return false;
        }

        return true;
    }

    private static bool IsReferenceOrLogical(ReadOnlySpan<char> name)
    {
        if (IsCell(name) || bool.TryParse(name, out _))
            return true;

        // One or more periods between two cells are also a range.
        var period = name.IndexOf('.');
        if (period > 0 && IsCell(name[..period]))
        {
            var rest = name[period..].TrimStart('.');
            var end = rest.IndexOf('.');
            var tail = end < 0 ? default : rest[end..];
            if (IsCell(end < 0 ? rest : rest[..end]) && !HasCellR1C1(tail))
                return true;
        }

        return StartsWithAxis(name);
    }

    /// <summary>
    /// Is the text a reference to one cell in the A1 style, e.g. <c>XFD1048576</c>?
    /// </summary>
    internal static bool IsCell(ReadOnlySpan<char> text)
    {
        var letterCount = 0;
        var column = 0;
        while (letterCount < text.Length && char.IsAsciiLetter(text[letterCount]) && letterCount < 4)
            column = column * 26 + char.ToUpperInvariant(text[letterCount++]) - 'A' + 1;

        return letterCount is > 0 and < 4 && column <= XLHelper.MaxColumnNumber &&
               IsAxisNumber(text[letterCount..], XLHelper.MaxRowNumber);
    }

    /// <summary>
    /// Does the text start with a row or a column in the R1C1 style? The text after the number has no effect, e.g. in
    /// <c>R1_</c>. Only a period after the number makes it a part of a name.
    /// </summary>
    private static bool StartsWithAxis(ReadOnlySpan<char> name)
    {
        var isRow = name[0] is 'R' or 'r';
        if (!isRow && name[0] is not ('C' or 'c'))
            return false;

        var start = isRow && name.Length > 1 && name[1] is 'C' or 'c' ? 2 : 1;
        if (start == name.Length)
            return true;

        var end = start;
        while (end < name.Length && char.IsAsciiDigit(name[end]))
            end++;

        var tail = name[end..];
        return IsAxisNumber(name[start..end], isRow && start == 1 ? XLHelper.MaxRowNumber : XLHelper.MaxColumnNumber) &&
               (!tail.StartsWith(".") || HasCellR1C1(tail));
    }

    private static bool HasCellR1C1(ReadOnlySpan<char> tail) => tail.StartsWith(".R1C1", StringComparison.OrdinalIgnoreCase);

    private static bool IsAxisNumber(ReadOnlySpan<char> digits, int max)
    {
        return int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= max;
    }
}
