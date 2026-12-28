using System;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The names in a number format of <c>TEXT</c>. Excel reads the names of its own language. The English names of the colors are
/// always valid here, because a formula in a file has the English names of the functions.
/// </summary>
/// <param name="General">The name of the format without a rule, or null if it is not known.</param>
/// <param name="ColorPrefix">The text before the number of a color, e.g. <c>[Color5]</c>.</param>
/// <param name="Colors">The names of the eight colors. Japanese has two names for cyan.</param>
internal sealed record TextFormatNames(string? General, string ColorPrefix, string[] Colors)
{
    internal static readonly TextFormatNames English = new("General", "Color", ["Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow"]);

    /// <summary>
    /// The names by the language. Traditional Chinese has its own names.
    /// </summary>
    private static readonly FrozenDictionary<string, TextFormatNames> Languages = new Dictionary<string, TextFormatNames>
    {
        ["de"] = new("Standard", "Farbe", ["Schwarz", "Blau", "Zyan", "Grün", "Magenta", "Rot", "Weiß", "Gelb"]) { RefusesEnglishGeneral = true },
        ["cs"] = English with { General = "Všeobecný" },
        ["da"] = English with { General = "Standard" },
        ["fi"] = English with { General = "Yleinen" },
        ["hu"] = English with { General = "Normál" },
        ["nb"] = English with { General = "Standard" },
        ["nn"] = English with { General = "Standard" },
        ["pl"] = English with { General = "Standardowy" },
        ["sv"] = English with { General = "Standard" },
        ["tr"] = English with { General = "Genel", RefusesEnglishGeneral = true },
        ["es"] = new("Estándar", "Color", ["Negro", "Azul", "Cian", "Verde", "Magenta", "Rojo", "Blanco", "Amarillo"]),
        ["fr"] = new("Standard", "Couleur", ["Noir", "Bleu", "Cyan", "Vert", "Magenta", "Rouge", "Blanc", "Jaune"]) { RefusesEnglishGeneral = true },
        ["it"] = new("Standard", "Colore", ["Nero", "Blu", "Celeste", "Verde", "Fucsia", "Rosso", "Bianco", "Giallo"]),
        ["nl"] = new("Standaard", "Kleur", ["Zwart", "Blauw", "Cyaan", "Groen", "Magenta", "Rood", "Wit", "Geel"]),
        ["pt"] = new("Geral", "Cor", ["Preto", "Azul", "Ciano", "Verde", "Magenta", "Vermelho", "Branco", "Amarelo"]),
        ["ru"] = new("Основной", "Цвет", ["Черный", "Синий", "Голубой", "Зеленый", "Фиолетовый", "Красный", "Белый", "Желтый"]),
        ["th"] = new(null, "สี", ["ดำ", "น้ำเงิน", "ฟ้า", "เขียว", "ม่วงมาเจนต้า", "แดง", "ขาว", "เหลือง"]),
        ["ko"] = new("G/표준", "색", ["검정", "파랑", "녹청", "녹색", "자홍", "빨강", "흰색", "노랑"]),
        ["ja"] = new("G/標準", "色", ["黒", "青", "水", "緑", "紫", "赤", "白", "黄", "水色"]) { RefusesEnglishGeneral = true },
        ["zh"] = new("G/通用格式", "颜色", ["黑色", "蓝色", "蓝绿色", "绿色", "洋红", "红色", "白色", "黄色"]),
        ["zh-Hant"] = new("G/通用格式", "色彩", ["黑色", "藍色", "青色", "綠色", "洋紅", "紅色", "白色", "黃色"]),
    }.ToFrozenDictionary();

    /// <summary>
    /// Does Excel refuse the English name <c>General</c> in this language? Only the languages with a recorded result refuse it.
    /// </summary>
    internal bool RefusesEnglishGeneral { get; init; }

    internal static TextFormatNames Get(CultureInfo culture) => Languages.GetValueOrDefault(GetLanguage(culture), English);

    /// <summary>
    /// Is the text a color, e.g. <c>Red</c> or <c>Color5</c>? A color can have spaces after its name.
    /// </summary>
    internal bool IsColor(ReadOnlySpan<char> text)
    {
        var name = text.TrimEnd(' ');
        foreach (var color in Colors)
        {
            if (name.Equals(color, StringComparison.OrdinalIgnoreCase))
                return true;
        }

        const int maxColor = 56;
        return HasNumber(text, ColorPrefix, maxColor);
    }

    /// <summary>
    /// Is the text a prefix and a number from 1 to <paramref name="max"/>?
    /// </summary>
    internal static bool HasNumber(ReadOnlySpan<char> text, string prefix, int max)
    {
        return text.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
               int.TryParse(text[prefix.Length..], NumberStyles.AllowLeadingWhite, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= max;
    }

    private static string GetLanguage(CultureInfo culture)
    {
        var language = culture.TwoLetterISOLanguageName;
        var isTraditional = language == "zh" && (culture.Name.StartsWith("zh-Hant", StringComparison.OrdinalIgnoreCase) || culture.Name is "zh-TW" or "zh-HK" or "zh-MO");
        return isTraditional ? "zh-Hant" : language;
    }
}
