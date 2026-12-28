using System;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The function <c>PHONETIC</c>. It gets the reading (furigana) of a text.
/// </summary>
internal static class Phonetics
{
    private const int KatakanaToHiragana = 'ア' - 'あ';

    internal static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("PHONETIC", 1, 1, Phonetic, FunctionFlags.Range, AllowRange.All); // Extracts the phonetic (furigana) characters from a text string

        ce.RefuseSheetRanges(XLError.IncompatibleValue, "PHONETIC");
    }

    private static AnyValue Phonetic(CalcContext ctx, Span<AnyValue> args)
    {
        if (args[0].TryPickError(out var error))
            return error;

        if (!args[0].TryPickReference(out var reference, out _))
            return XLError.IncompatibleValue;

        // Excel accepts only one range, and it has the function only in the East Asian languages.
        if (reference.Areas.Count > 1 || !IsEastAsian(ctx.Culture))
            return XLError.NoValueAvailable;

        var area = reference.Areas[0];
        var sheet = area.Worksheet ?? ctx.Worksheet;
        var cells = sheet.Internals.CellsCollection;
        var result = new StringBuilder();
        var enumerator = ctx.GetUsedCells(sheet, Area.FromRangeAddress(area));
        while (enumerator.MoveNext())
        {
            ctx.ThrowIfCancelled();
            var point = enumerator.Current;

            // Excel gets nothing for a cell without a text, also if the cell has an error.
            if (!ctx.GetCellValue(sheet, point.Row, point.Column).TryPickText(out var text, out _))
                continue;

            // The result of a formula has no phonetics, but the cell can still have the rich text of an earlier value.
            // The value of a data table for the cell has no phonetics.
            var hasOwnText = cells.FormulaSlice.Get(point) is null && ctx.WhatIf?.TryGetValue(sheet, point, out _) is not true;
            var richText = hasOwnText ? cells.ValueSlice.GetRichText(point) : null;
            var isShort = true;
            if (richText is not null)
                isShort = TryAppendReading(ctx, result, richText);
            else
                result.Append(text);

            if (!isShort || result.Length > Text.MaxTextLength)
                return XLError.IncompatibleValue;
        }

        return result.ToString();
    }

    private static bool IsEastAsian(CultureInfo culture) => culture.TwoLetterISOLanguageName is "ja" or "ko" or "zh";

    /// <summary>
    /// Append the text with the phonetics in place of their characters. A character without phonetics stays.
    /// </summary>
    /// <returns><c>false</c> if the phonetics are longer than the text of a cell.</returns>
    private static bool TryAppendReading(CalcContext ctx, StringBuilder result, XLImmutableRichText richText)
    {
        var type = richText.PhoneticsProperties?.Type ?? XLPhoneticType.FullWidthKatakana;
        var start = 0;
        foreach (var run in richText.PhoneticRuns)
        {
            result.Append(richText.Text, start, run.StartIndex - start);
            if (!Convert(ctx, run.Text, type).TryPickText(out var reading, out _))
                return false;

            result.Append(reading);
            start = run.EndIndex;
        }

        result.Append(richText.Text, start, richText.Text.Length - start);
        return true;
    }

    /// <summary>
    /// Excel keeps the phonetics as the user or the input method wrote them. The type is the setting of the user for the display
    /// and for the function.
    /// </summary>
    private static ScalarValue Convert(CalcContext ctx, string text, XLPhoneticType type)
    {
        if (type == XLPhoneticType.NoConversion)
            return text;

        var katakana = ToFullWidthKatakana(ctx, text);
        return type switch
        {
            XLPhoneticType.HalfWidthKatakana => Text.ToHalfWidth(ctx, katakana),
            XLPhoneticType.Hiragana => string.Create(katakana.Length, katakana, static (chars, source) =>
            {
                for (var i = 0; i < chars.Length; ++i)
                    chars[i] = source[i] is >= 'ァ' and <= 'ヶ' or 'ヽ' or 'ヾ' ? (char)(source[i] - KatakanaToHiragana) : source[i];
            }),
            _ => katakana
        };
    }

    private static string ToFullWidthKatakana(CalcContext ctx, string text)
    {
        var result = new StringBuilder(text.Length);
        var i = 0;
        while (i < text.Length)
        {
            var start = i;
            while (i < text.Length && text[i] is >= '\uFF61' and <= '\uFF9F')
                ++i;

            if (i > start)
            {
                // A half-width katakana and its sound mark are one full-width character.
                result.Append(Text.ToFullWidth(ctx, text[start..i]));
                continue;
            }

            var c = text[i++];
            result.Append(c is >= 'ぁ' and <= 'ゖ' or 'ゝ' or 'ゞ' ? (char)(c + KatakanaToHiragana) : c);
        }

        return result.ToString();
    }
}
