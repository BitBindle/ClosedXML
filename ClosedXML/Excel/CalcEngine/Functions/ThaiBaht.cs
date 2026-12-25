using System;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The text of an amount of money in the Thai language.
/// </summary>
internal static class ThaiBaht
{
    /// <summary>
    /// The number of digits before the word for a million. The words for a larger number are the same words again.
    /// </summary>
    private const int BlockLength = 6;

    private static readonly string[] Digits = ["", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];

    /// <summary>
    /// The words for 1, 10, 100, 1000, 10000 and 100000.
    /// </summary>
    private static readonly string[] Units = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

    internal static string ToText(double number)
    {
        // The text has only the 15 digits that Excel shows. 1 baht is 100 satang. A number from 1E15 has no satang, and a
        // round to 2 decimal places can change its digits.
        const double limit = 1e15;
        var rounded = Math.Abs(number) < limit ? Math.Abs(XLMath.Round(number, 2)) : Math.Abs(number);
        var digits = rounded < limit
            ? XLMath.ToDecimalAt15Digits(rounded).ToString("0.00", CultureInfo.InvariantCulture)
            : GetWholeNumber(rounded) + ".00";
        var baht = digits.AsSpan(0, digits.Length - 3).TrimStart('0');
        var satang = digits.AsSpan(digits.Length - 2);

        var text = new StringBuilder();
        if (rounded == 0)
            text.Append("ศูนย์บาทถ้วน");
        else if (number < 0)
            text.Append("ลบ");

        for (var i = 0; i < baht.Length; ++i)
        {
            var unit = (baht.Length - i - 1) % BlockLength;
            AppendDigit(text, baht[i] - '0', unit, i > 0);
            if (unit == 0 && i < baht.Length - 1)
                text.Append("ล้าน");
        }

        if (!baht.IsEmpty)
            text.Append("บาท");

        if (satang is not "00")
        {
            AppendDigit(text, satang[0] - '0', 1, false);
            AppendDigit(text, satang[1] - '0', 0, satang[0] != '0');
            text.Append("สตางค์");
        }
        else if (!baht.IsEmpty)
        {
            text.Append("ถ้วน");
        }

        return text.ToString();
    }

    private static void AppendDigit(StringBuilder text, int digit, int unit, bool hasLargerDigit)
    {
        if (digit == 0)
            return;

        // The number 1 has no word before 10, and a different word as the last digit of a larger number. The number 2 has a
        // different word before 10.
        text.Append((digit, unit) switch
        {
            (1, 0) when hasLargerDigit => "เอ็ด",
            (1, 1) => "",
            (2, 1) => "ยี่",
            _ => Digits[digit],
        });
        text.Append(Units[unit]);
    }

    /// <summary>
    /// Get the digits of a large number without an exponent. The digits after the first 15 digits are zeros.
    /// </summary>
    private static string GetWholeNumber(double number)
    {
        var scientific = number.ToString("E14", CultureInfo.InvariantCulture);
        var exponentIndex = scientific.IndexOf('E');
        var exponent = int.Parse(scientific.AsSpan(exponentIndex + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        return scientific[..exponentIndex].Replace(".", "").PadRight(exponent + 1, '0');
    }
}
