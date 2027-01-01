using System;
using System.Text;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Splits a character into its parts as <see cref="NormalizationForm.FormKD"/> does, e.g. <c>㎡</c> into <c>m2</c>.
/// </summary>
/// <remarks>
/// .NET in the browser throws for <see cref="NormalizationForm.FormKD"/>, but it supports <see cref="NormalizationForm.FormD"/>.
/// For this reason, a table has the characters that the two forms split into different parts. The data are from Unicode 16, which is
/// the version of .NET 10.
/// </remarks>
internal static class CharacterParts
{
    /// <summary>The largest number of UTF-16 code units of the parts of one character.</summary>
    internal const int MaxLength = 18;

    private const char Separator = '|';

    /// <summary>
    /// Write the parts of one character.
    /// </summary>
    /// <param name="rune">The character. It must not be U+FFFE, because .NET refuses to normalize it.</param>
    /// <param name="parts">The buffer for the parts. Its length must be at least <see cref="MaxLength"/>.</param>
    /// <returns>The number of UTF-16 code units of the parts.</returns>
    internal static int Write(Rune rune, Span<char> parts)
    {
        if (TryWriteFromTable(rune.Value, parts, out var length))
            return length;

        Span<char> character = stackalloc char[2];
        character = character[..rune.EncodeToUtf16(character)];
        if (!character.TryNormalize(parts, out length, NormalizationForm.FormD))
            throw new ArgumentException("The buffer is too short.", nameof(parts));

        return length;
    }

    private static bool TryWriteFromTable(int character, Span<char> parts, out int length)
    {
        length = 0;
        var low = 0;
        var high = Table.Length - 1;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            ref readonly var entry = ref Table[middle];
            if (character < entry.First)
            {
                high = middle - 1;
            }
            else if (character > entry.Last)
            {
                low = middle + 1;
            }
            else
            {
                length = entry.Write(character - entry.First, parts);
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// The parts of consecutive characters.
    /// </summary>
    private readonly struct Entry
    {
        private readonly string _parts;
        private readonly bool _isSequence;

        /// <summary>Each character has its own parts. A separator is between the parts of two characters.</summary>
        internal Entry(int first, string parts)
        {
            First = first;
            Last = first + parts.AsSpan().Count(Separator);
            _parts = parts;
        }

        /// <summary>Each character has one part. The parts are also consecutive characters, and <paramref name="firstPart"/> is the first.</summary>
        internal Entry(int first, int last, char firstPart)
        {
            First = first;
            Last = last;
            _parts = firstPart.ToString();
            _isSequence = true;
        }

        internal int First { get; }

        internal int Last { get; }

        internal int Write(int index, Span<char> parts)
        {
            if (_isSequence)
            {
                parts[0] = (char)(_parts[0] + index);
                return 1;
            }

            var text = _parts.AsSpan();
            for (; index > 0; --index)
                text = text[(text.IndexOf(Separator) + 1)..];

            var end = text.IndexOf(Separator);
            if (end >= 0)
                text = text[..end];

            text.CopyTo(parts);
            return text.Length;
        }
    }

    // The characters are in ascending order, because the search needs it.
    private static readonly Entry[] Table =
    [
        new(0x00A0, " "),
        new(0x00A8, " \u0308"),
        new(0x00AA, "a"),
        new(0x00AF, " \u0304"),
        new(0x00B2, "2|3| \u0301|\u03BC"),
        new(0x00B8, " \u0327|1|o"),
        new(0x00BC, "1\u20444|1\u20442|3\u20444"),
        new(0x0132, "IJ|ij"),
        new(0x013F, "L\u00B7|l\u00B7"),
        new(0x0149, "\u02BCn"),
        new(0x017F, "s"),
        new(0x01C4, "DZ\u030C|Dz\u030C|dz\u030C|LJ|Lj|lj|NJ|Nj|nj"),
        new(0x01F1, "DZ|Dz|dz"),
        new(0x02B0, "h|\u0266|j|r|\u0279|\u027B|\u0281|w|y"),
        new(0x02D8, " \u0306| \u0307| \u030A| \u0328| \u0303| \u030B"),
        new(0x02E0, "\u0263|l|s|x|\u0295"),
        new(0x037A, " \u0345"),
        new(0x0384, " \u0301| \u0308\u0301"),
        new(0x03D0, "\u03B2|\u03B8|\u03A5|\u03A5\u0301|\u03A5\u0308|\u03C6|\u03C0"),
        new(0x03F0, "\u03BA|\u03C1|\u03C2"),
        new(0x03F4, "\u0398|\u03B5"),
        new(0x03F9, "\u03A3"),
        new(0x0587, "\u0565\u0582"),
        new(0x0675, "\u0627\u0674|\u0648\u0674|\u06C7\u0674|\u064A\u0674"),
        new(0x0E33, "\u0E4D\u0E32"),
        new(0x0EB3, "\u0ECD\u0EB2"),
        new(0x0EDC, "\u0EAB\u0E99|\u0EAB\u0EA1"),
        new(0x0F0C, "\u0F0B"),
        new(0x0F77, "\u0FB2\u0F71\u0F80"),
        new(0x0F79, "\u0FB3\u0F71\u0F80"),
        new(0x10FC, "\u10DC"),
        new(0x1D2C, "A|\u00C6|B"),
        new(0x1D30, "D|E|\u018E"),
        new(0x1D33, 0x1D3A, 'G'),
        new(0x1D3C, "O|\u0222|P|R|T|U|W|a|\u0250|\u0251|\u1D02|b|d|e|\u0259|\u025B|\u025C|g"),
        new(0x1D4F, "k|m|\u014B|o|\u0254|\u1D16|\u1D17|p|t|u|\u1D1D|\u026F|v|\u1D25|\u03B2|\u03B3|\u03B4|\u03C6|\u03C7|i|r|u|v|\u03B2|\u03B3|\u03C1|\u03C6|\u03C7"),
        new(0x1D78, "\u043D"),
        new(0x1D9B, "\u0252|c|\u0255|\u00F0|\u025C|f|\u025F|\u0261|\u0265|\u0268|\u0269|\u026A|\u1D7B|\u029D|\u026D|\u1D85|\u029F|\u0271|\u0270"),
        new(0x1DAE, 0x1DB1, '\u0272'),
        new(0x1DB2, "\u0278|\u0282|\u0283|\u01AB|\u0289|\u028A|\u1D1C|\u028B|\u028C|z|\u0290|\u0291|\u0292|\u03B8"),
        new(0x1E9A, "a\u02BE|s\u0307"),
        new(0x1FBD, " \u0313"),
        new(0x1FBF, " \u0313| \u0342| \u0308\u0342"),
        new(0x1FCD, " \u0313\u0300| \u0313\u0301| \u0313\u0342"),
        new(0x1FDD, " \u0314\u0300| \u0314\u0301| \u0314\u0342"),
        new(0x1FED, " \u0308\u0300| \u0308\u0301"),
        new(0x1FFD, " \u0301| \u0314"),
        new(0x2000, " | | | | | | | | | | "),
        new(0x2011, "\u2010"),
        new(0x2017, " \u0333"),
        new(0x2024, ".|..|..."),
        new(0x202F, " "),
        new(0x2033, "\u2032\u2032|\u2032\u2032\u2032"),
        new(0x2036, "\u2035\u2035|\u2035\u2035\u2035"),
        new(0x203C, "!!"),
        new(0x203E, " \u0305"),
        new(0x2047, "??|?!|!?"),
        new(0x2057, "\u2032\u2032\u2032\u2032"),
        new(0x205F, " "),
        new(0x2070, "0|i"),
        new(0x2074, 0x2079, '4'),
        new(0x207A, "+|\u2212|=|(|)|n"),
        new(0x2080, 0x2089, '0'),
        new(0x208A, "+|\u2212|=|(|)"),
        new(0x2090, "a|e|o|x|\u0259|h"),
        new(0x2096, 0x2099, 'k'),
        new(0x209A, "p|s|t"),
        new(0x20A8, "Rs"),
        new(0x2100, "a/c|a/s|C|\u00B0C"),
        new(0x2105, "c/o|c/u|\u0190"),
        new(0x2109, "\u00B0F|g|H|H|H|h|\u0127|I|I|L|l"),
        new(0x2115, "N|No"),
        new(0x2119, "P|Q|R|R|R"),
        new(0x2120, "SM|TEL|TM"),
        new(0x2124, "Z"),
        new(0x2128, "Z"),
        new(0x212C, "B|C"),
        new(0x212F, "e|E|F"),
        new(0x2133, "M|o"),
        new(0x2135, 0x2138, '\u05D0'),
        new(0x2139, "i"),
        new(0x213B, "FAX|\u03C0|\u03B3|\u0393|\u03A0|\u2211"),
        new(0x2145, "D|d|e|i|j"),
        new(0x2150,
            "1\u20447|1\u20449|1\u204410|1\u20443|2\u20443|1\u20445|2\u20445|3\u20445|4\u20445|1\u20446|5\u20446|1\u20448|3\u20448|5\u20448|7\u20448|" +
            "1\u2044|I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|L|C|D|M"),
        new(0x2170, "i|ii|iii|iv|v|vi|vii|viii|ix|x|xi|xii|l|c|d|m"),
        new(0x2189, "0\u20443"),
        new(0x222C, "\u222B\u222B|\u222B\u222B\u222B"),
        new(0x222F, "\u222E\u222E|\u222E\u222E\u222E"),
        new(0x2460, 0x2468, '1'),
        new(0x2469, "10|11|12|13|14|15|16|17|18|19|20|(1)|(2)|(3)|(4)|(5)|(6)|(7)|(8)|(9)|(10)|(11)|(12)|(13)|(14)|(15)|(16)|(17)|(18)|(19)|(20)|1."),
        new(0x2489, "2.|3.|4.|5.|6.|7.|8.|9.|10.|11.|12.|13.|14.|15.|16.|17.|18.|19.|20.|(a)|(b)|(c)|(d)|(e)|(f)|(g)|(h)|(i)|(j)|(k)|(l)|(m)"),
        new(0x24A9, "(n)|(o)|(p)|(q)|(r)|(s)|(t)|(u)|(v)|(w)|(x)|(y)|(z)"),
        new(0x24B6, 0x24CF, 'A'),
        new(0x24D0, 0x24E9, 'a'),
        new(0x24EA, "0"),
        new(0x2A0C, "\u222B\u222B\u222B\u222B"),
        new(0x2A74, "::=|==|==="),
        new(0x2C7C, "j|V"),
        new(0x2D6F, "\u2D61"),
        new(0x2E9F, "\u6BCD"),
        new(0x2EF3, "\u9F9F"),
        new(0x2F00,
            "\u4E00|\u4E28|\u4E36|\u4E3F|\u4E59|\u4E85|\u4E8C|\u4EA0|\u4EBA|\u513F|\u5165|\u516B|\u5182|\u5196|\u51AB|\u51E0|\u51F5|\u5200|\u529B|\u52F9|" +
            "\u5315|\u531A|\u5338|\u5341|\u535C|\u5369|\u5382|\u53B6|\u53C8|\u53E3|\u56D7|\u571F"),
        new(0x2F20,
            "\u58EB|\u5902|\u590A|\u5915|\u5927|\u5973|\u5B50|\u5B80|\u5BF8|\u5C0F|\u5C22|\u5C38|\u5C6E|\u5C71|\u5DDB|\u5DE5|\u5DF1|\u5DFE|\u5E72|\u5E7A|" +
            "\u5E7F|\u5EF4|\u5EFE|\u5F0B|\u5F13|\u5F50|\u5F61|\u5F73|\u5FC3|\u6208|\u6236|\u624B"),
        new(0x2F40,
            "\u652F|\u6534|\u6587|\u6597|\u65A4|\u65B9|\u65E0|\u65E5|\u66F0|\u6708|\u6728|\u6B20|\u6B62|\u6B79|\u6BB3|\u6BCB|\u6BD4|\u6BDB|\u6C0F|\u6C14|" +
            "\u6C34|\u706B|\u722A|\u7236|\u723B|\u723F|\u7247|\u7259|\u725B|\u72AC|\u7384|\u7389"),
        new(0x2F60,
            "\u74DC|\u74E6|\u7518|\u751F|\u7528|\u7530|\u758B|\u7592|\u7676|\u767D|\u76AE|\u76BF|\u76EE|\u77DB|\u77E2|\u77F3|\u793A|\u79B8|\u79BE|\u7A74|" +
            "\u7ACB|\u7AF9|\u7C73|\u7CF8|\u7F36|\u7F51|\u7F8A|\u7FBD|\u8001|\u800C|\u8012|\u8033"),
        new(0x2F80,
            "\u807F|\u8089|\u81E3|\u81EA|\u81F3|\u81FC|\u820C|\u821B|\u821F|\u826E|\u8272|\u8278|\u864D|\u866B|\u8840|\u884C|\u8863|\u897E|\u898B|\u89D2|" +
            "\u8A00|\u8C37|\u8C46|\u8C55|\u8C78|\u8C9D|\u8D64|\u8D70|\u8DB3|\u8EAB|\u8ECA|\u8F9B"),
        new(0x2FA0,
            "\u8FB0|\u8FB5|\u9091|\u9149|\u91C6|\u91CC|\u91D1|\u9577|\u9580|\u961C|\u96B6|\u96B9|\u96E8|\u9751|\u975E|\u9762|\u9769|\u97CB|\u97ED|\u97F3|" +
            "\u9801|\u98A8|\u98DB|\u98DF|\u9996|\u9999|\u99AC|\u9AA8|\u9AD8|\u9ADF|\u9B25|\u9B2F"),
        new(0x2FC0,
            "\u9B32|\u9B3C|\u9B5A|\u9CE5|\u9E75|\u9E7F|\u9EA5|\u9EBB|\u9EC3|\u9ECD|\u9ED1|\u9EF9|\u9EFD|\u9F0E|\u9F13|\u9F20|\u9F3B|\u9F4A|\u9F52|\u9F8D|" +
            "\u9F9C|\u9FA0"),
        new(0x3000, " "),
        new(0x3036, "\u3012"),
        new(0x3038, "\u5341|\u5344|\u5345"),
        new(0x309B, " \u3099| \u309A"),
        new(0x309F, "\u3088\u308A"),
        new(0x30FF, "\u30B3\u30C8"),
        new(0x3131, "\u1100|\u1101|\u11AA|\u1102|\u11AC|\u11AD|\u1103|\u1104|\u1105"),
        new(0x313A, 0x313F, '\u11B0'),
        new(0x3140, "\u111A|\u1106|\u1107|\u1108|\u1121"),
        new(0x3145, 0x314E, '\u1109'),
        new(0x314F, 0x3163, '\u1161'),
        new(0x3164, "\u1160|\u1114|\u1115|\u11C7|\u11C8|\u11CC|\u11CE|\u11D3|\u11D7|\u11D9|\u111C|\u11DD|\u11DF|\u111D|\u111E|\u1120|\u1122|\u1123|\u1127|\u1129"),
        new(0x3178, 0x317C, '\u112B'),
        new(0x317D, "\u1132|\u1136|\u1140|\u1147|\u114C|\u11F1|\u11F2|\u1157|\u1158|\u1159|\u1184|\u1185|\u1188|\u1191|\u1192|\u1194|\u119E|\u11A1"),
        new(0x3192, "\u4E00|\u4E8C|\u4E09|\u56DB|\u4E0A|\u4E2D|\u4E0B|\u7532|\u4E59|\u4E19|\u4E01|\u5929|\u5730|\u4EBA"),
        new(0x3200,
            "(\u1100)|(\u1102)|(\u1103)|(\u1105)|(\u1106)|(\u1107)|(\u1109)|(\u110B)|(\u110C)|(\u110E)|(\u110F)|(\u1110)|(\u1111)|(\u1112)|" +
            "(\u1100\u1161)|(\u1102\u1161)|(\u1103\u1161)|(\u1105\u1161)|(\u1106\u1161)|(\u1107\u1161)|(\u1109\u1161)|(\u110B\u1161)|(\u110C\u1161)|" +
            "(\u110E\u1161)|(\u110F\u1161)|(\u1110\u1161)|(\u1111\u1161)|(\u1112\u1161)|(\u110C\u116E)|(\u110B\u1169\u110C\u1165\u11AB)|" +
            "(\u110B\u1169\u1112\u116E)"),
        new(0x3220,
            "(\u4E00)|(\u4E8C)|(\u4E09)|(\u56DB)|(\u4E94)|(\u516D)|(\u4E03)|(\u516B)|(\u4E5D)|(\u5341)|(\u6708)|(\u706B)|(\u6C34)|(\u6728)|(\u91D1)|" +
            "(\u571F)|(\u65E5)|(\u682A)|(\u6709)|(\u793E)|(\u540D)|(\u7279)|(\u8CA1)|(\u795D)|(\u52B4)|(\u4EE3)|(\u547C)|(\u5B66)|(\u76E3)|(\u4F01)|" +
            "(\u8CC7)|(\u5354)"),
        new(0x3240, "(\u796D)|(\u4F11)|(\u81EA)|(\u81F3)|\u554F|\u5E7C|\u6587|\u7B8F"),
        new(0x3250, "PTE|21|22|23|24|25|26|27|28|29|30|31|32|33|34|35|\u1100|\u1102|\u1103|\u1105|\u1106|\u1107|\u1109|\u110B|\u110C"),
        new(0x3269, 0x326D, '\u110E'),
        new(0x326E,
            "\u1100\u1161|\u1102\u1161|\u1103\u1161|\u1105\u1161|\u1106\u1161|\u1107\u1161|\u1109\u1161|\u110B\u1161|\u110C\u1161|\u110E\u1161|" +
            "\u110F\u1161|\u1110\u1161|\u1111\u1161|\u1112\u1161|\u110E\u1161\u11B7\u1100\u1169|\u110C\u116E\u110B\u1174|\u110B\u116E"),
        new(0x3280,
            "\u4E00|\u4E8C|\u4E09|\u56DB|\u4E94|\u516D|\u4E03|\u516B|\u4E5D|\u5341|\u6708|\u706B|\u6C34|\u6728|\u91D1|\u571F|\u65E5|\u682A|\u6709|\u793E|" +
            "\u540D|\u7279|\u8CA1|\u795D|\u52B4|\u79D8|\u7537|\u5973|\u9069|\u512A|\u5370|\u6CE8"),
        new(0x32A0,
            "\u9805|\u4F11|\u5199|\u6B63|\u4E0A|\u4E2D|\u4E0B|\u5DE6|\u53F3|\u533B|\u5B97|\u5B66|\u76E3|\u4F01|\u8CC7|\u5354|\u591C|36|37|38|39|40|41|42|" +
            "43|44|45|46|47|48|49|50"),
        new(0x32C0,
            "1\u6708|2\u6708|3\u6708|4\u6708|5\u6708|6\u6708|7\u6708|8\u6708|9\u6708|10\u6708|11\u6708|12\u6708|Hg|erg|eV|LTD|\u30A2|\u30A4|\u30A6|" +
            "\u30A8|\u30AA|\u30AB|\u30AD|\u30AF|\u30B1|\u30B3|\u30B5|\u30B7|\u30B9|\u30BB|\u30BD|\u30BF"),
        new(0x32E0, "\u30C1|\u30C4|\u30C6|\u30C8"),
        new(0x32E4, 0x32E9, '\u30CA'),
        new(0x32EA, "\u30D2|\u30D5|\u30D8|\u30DB"),
        new(0x32EE, 0x32F2, '\u30DE'),
        new(0x32F3, "\u30E4|\u30E6"),
        new(0x32F5, 0x32FA, '\u30E8'),
        new(0x32FB, 0x32FE, '\u30EF'),
        new(0x32FF,
            "\u4EE4\u548C|\u30A2\u30CF\u309A\u30FC\u30C8|\u30A2\u30EB\u30D5\u30A1|\u30A2\u30F3\u30D8\u309A\u30A2|\u30A2\u30FC\u30EB|" +
            "\u30A4\u30CB\u30F3\u30AF\u3099|\u30A4\u30F3\u30C1|\u30A6\u30A9\u30F3|\u30A8\u30B9\u30AF\u30FC\u30C8\u3099|\u30A8\u30FC\u30AB\u30FC|" +
            "\u30AA\u30F3\u30B9|\u30AA\u30FC\u30E0|\u30AB\u30A4\u30EA|\u30AB\u30E9\u30C3\u30C8|\u30AB\u30ED\u30EA\u30FC|\u30AB\u3099\u30ED\u30F3|" +
            "\u30AB\u3099\u30F3\u30DE|\u30AD\u3099\u30AB\u3099|\u30AD\u3099\u30CB\u30FC|\u30AD\u30E5\u30EA\u30FC|\u30AD\u3099\u30EB\u30BF\u3099\u30FC|" +
            "\u30AD\u30ED|\u30AD\u30ED\u30AF\u3099\u30E9\u30E0|\u30AD\u30ED\u30E1\u30FC\u30C8\u30EB|\u30AD\u30ED\u30EF\u30C3\u30C8|" +
            "\u30AF\u3099\u30E9\u30E0|\u30AF\u3099\u30E9\u30E0\u30C8\u30F3|\u30AF\u30EB\u30BB\u3099\u30A4\u30ED|\u30AF\u30ED\u30FC\u30CD|" +
            "\u30B1\u30FC\u30B9|\u30B3\u30EB\u30CA|\u30B3\u30FC\u30DB\u309A"),
        new(0x331F,
            "\u30B5\u30A4\u30AF\u30EB|\u30B5\u30F3\u30C1\u30FC\u30E0|\u30B7\u30EA\u30F3\u30AF\u3099|\u30BB\u30F3\u30C1|\u30BB\u30F3\u30C8|" +
            "\u30BF\u3099\u30FC\u30B9|\u30C6\u3099\u30B7|\u30C8\u3099\u30EB|\u30C8\u30F3|\u30CA\u30CE|\u30CE\u30C3\u30C8|\u30CF\u30A4\u30C4|" +
            "\u30CF\u309A\u30FC\u30BB\u30F3\u30C8|\u30CF\u309A\u30FC\u30C4|\u30CF\u3099\u30FC\u30EC\u30EB|\u30D2\u309A\u30A2\u30B9\u30C8\u30EB|" +
            "\u30D2\u309A\u30AF\u30EB|\u30D2\u309A\u30B3|\u30D2\u3099\u30EB|\u30D5\u30A1\u30E9\u30C3\u30C8\u3099|\u30D5\u30A3\u30FC\u30C8|" +
            "\u30D5\u3099\u30C3\u30B7\u30A7\u30EB|\u30D5\u30E9\u30F3|\u30D8\u30AF\u30BF\u30FC\u30EB|\u30D8\u309A\u30BD|\u30D8\u309A\u30CB\u30D2|" +
            "\u30D8\u30EB\u30C4|\u30D8\u309A\u30F3\u30B9|\u30D8\u309A\u30FC\u30B7\u3099|\u30D8\u3099\u30FC\u30BF|\u30DB\u309A\u30A4\u30F3\u30C8|" +
            "\u30DB\u3099\u30EB\u30C8"),
        new(0x333F,
            "\u30DB\u30F3|\u30DB\u309A\u30F3\u30C8\u3099|\u30DB\u30FC\u30EB|\u30DB\u30FC\u30F3|\u30DE\u30A4\u30AF\u30ED|\u30DE\u30A4\u30EB|" +
            "\u30DE\u30C3\u30CF|\u30DE\u30EB\u30AF|\u30DE\u30F3\u30B7\u30E7\u30F3|\u30DF\u30AF\u30ED\u30F3|\u30DF\u30EA|" +
            "\u30DF\u30EA\u30CF\u3099\u30FC\u30EB|\u30E1\u30AB\u3099|\u30E1\u30AB\u3099\u30C8\u30F3|\u30E1\u30FC\u30C8\u30EB|\u30E4\u30FC\u30C8\u3099|" +
            "\u30E4\u30FC\u30EB|\u30E6\u30A2\u30F3|\u30EA\u30C3\u30C8\u30EB|\u30EA\u30E9|\u30EB\u30D2\u309A\u30FC|\u30EB\u30FC\u30D5\u3099\u30EB|" +
            "\u30EC\u30E0|\u30EC\u30F3\u30C8\u30B1\u3099\u30F3|\u30EF\u30C3\u30C8|0\u70B9|1\u70B9|2\u70B9|3\u70B9|4\u70B9|5\u70B9|6\u70B9"),
        new(0x335F,
            "7\u70B9|8\u70B9|9\u70B9|10\u70B9|11\u70B9|12\u70B9|13\u70B9|14\u70B9|15\u70B9|16\u70B9|17\u70B9|18\u70B9|19\u70B9|20\u70B9|21\u70B9|" +
            "22\u70B9|23\u70B9|24\u70B9|hPa|da|AU|bar|oV|pc|dm|dm2|dm3|IU|\u5E73\u6210|\u662D\u548C|\u5927\u6B63|\u660E\u6CBB"),
        new(0x337F,
            "\u682A\u5F0F\u4F1A\u793E|pA|nA|\u03BCA|mA|kA|KB|MB|GB|cal|kcal|pF|nF|\u03BCF|\u03BCg|mg|kg|Hz|kHz|MHz|GHz|THz|\u03BCl|ml|dl|kl|fm|nm|" +
            "\u03BCm|mm|cm|km"),
        new(0x339F,
            "mm2|cm2|m2|km2|mm3|cm3|m3|km3|m\u2215s|m\u2215s2|Pa|kPa|MPa|GPa|rad|rad\u2215s|rad\u2215s2|ps|ns|\u03BCs|ms|pV|nV|\u03BCV|mV|kV|MV|pW|nW|" +
            "\u03BCW|mW|kW"),
        new(0x33BF, "MW|k\u03A9|M\u03A9|a.m.|Bq|cc|cd|C\u2215kg|Co.|dB|Gy|ha|HP|in|KK|KM|kt|lm|ln|log|lx|mb|mil|mol|PH|p.m.|PPM|PR|sr|Sv|Wb|V\u2215m"),
        new(0x33DF,
            "A\u2215m|1\u65E5|2\u65E5|3\u65E5|4\u65E5|5\u65E5|6\u65E5|7\u65E5|8\u65E5|9\u65E5|10\u65E5|11\u65E5|12\u65E5|13\u65E5|14\u65E5|15\u65E5|" +
            "16\u65E5|17\u65E5|18\u65E5|19\u65E5|20\u65E5|21\u65E5|22\u65E5|23\u65E5|24\u65E5|25\u65E5|26\u65E5|27\u65E5|28\u65E5|29\u65E5|30\u65E5|" +
            "31\u65E5"),
        new(0x33FF, "gal"),
        new(0xA69C, "\u044A|\u044C"),
        new(0xA770, "\uA76F"),
        new(0xA7F2, "C|F|Q"),
        new(0xA7F8, "\u0126|\u0153"),
        new(0xAB5C, "\uA727|\uAB37|\u026B|\uAB52"),
        new(0xAB69, "\u028D"),
        new(0xFB00, "ff|fi|fl|ffi|ffl|st|st"),
        new(0xFB13, "\u0574\u0576|\u0574\u0565|\u0574\u056B|\u057E\u0576|\u0574\u056D"),
        new(0xFB20, "\u05E2|\u05D0|\u05D3|\u05D4|\u05DB|\u05DC|\u05DD|\u05E8|\u05EA|+"),
        new(0xFB4F,
            "\u05D0\u05DC|\u0671|\u0671|\u067B|\u067B|\u067B|\u067B|\u067E|\u067E|\u067E|\u067E|\u0680|\u0680|\u0680|\u0680|\u067A|\u067A|\u067A|\u067A|" +
            "\u067F|\u067F|\u067F|\u067F|\u0679|\u0679|\u0679|\u0679|\u06A4|\u06A4|\u06A4|\u06A4|\u06A6"),
        new(0xFB6F,
            "\u06A6|\u06A6|\u06A6|\u0684|\u0684|\u0684|\u0684|\u0683|\u0683|\u0683|\u0683|\u0686|\u0686|\u0686|\u0686|\u0687|\u0687|\u0687|\u0687|\u068D|" +
            "\u068D|\u068C|\u068C|\u068E|\u068E|\u0688|\u0688|\u0698|\u0698|\u0691|\u0691|\u06A9"),
        new(0xFB8F,
            "\u06A9|\u06A9|\u06A9|\u06AF|\u06AF|\u06AF|\u06AF|\u06B3|\u06B3|\u06B3|\u06B3|\u06B1|\u06B1|\u06B1|\u06B1|\u06BA|\u06BA|\u06BB|\u06BB|\u06BB|" +
            "\u06BB|\u06D5\u0654|\u06D5\u0654|\u06C1|\u06C1|\u06C1|\u06C1|\u06BE|\u06BE|\u06BE|\u06BE|\u06D2"),
        new(0xFBAF, "\u06D2|\u06D2\u0654|\u06D2\u0654"),
        new(0xFBD3,
            "\u06AD|\u06AD|\u06AD|\u06AD|\u06C7|\u06C7|\u06C6|\u06C6|\u06C8|\u06C8|\u06C7\u0674|\u06CB|\u06CB|\u06C5|\u06C5|\u06C9|\u06C9|\u06D0|\u06D0|" +
            "\u06D0|\u06D0|\u0649|\u0649|\u064A\u0654\u0627|\u064A\u0654\u0627|\u064A\u0654\u06D5|\u064A\u0654\u06D5|\u064A\u0654\u0648|" +
            "\u064A\u0654\u0648|\u064A\u0654\u06C7|\u064A\u0654\u06C7|\u064A\u0654\u06C6"),
        new(0xFBF3,
            "\u064A\u0654\u06C6|\u064A\u0654\u06C8|\u064A\u0654\u06C8|\u064A\u0654\u06D0|\u064A\u0654\u06D0|\u064A\u0654\u06D0|\u064A\u0654\u0649|" +
            "\u064A\u0654\u0649|\u064A\u0654\u0649|\u06CC|\u06CC|\u06CC|\u06CC|\u064A\u0654\u062C|\u064A\u0654\u062D|\u064A\u0654\u0645|" +
            "\u064A\u0654\u0649|\u064A\u0654\u064A|\u0628\u062C|\u0628\u062D|\u0628\u062E|\u0628\u0645|\u0628\u0649|\u0628\u064A|\u062A\u062C|" +
            "\u062A\u062D|\u062A\u062E|\u062A\u0645|\u062A\u0649|\u062A\u064A|\u062B\u062C|\u062B\u0645"),
        new(0xFC13,
            "\u062B\u0649|\u062B\u064A|\u062C\u062D|\u062C\u0645|\u062D\u062C|\u062D\u0645|\u062E\u062C|\u062E\u062D|\u062E\u0645|\u0633\u062C|" +
            "\u0633\u062D|\u0633\u062E|\u0633\u0645|\u0635\u062D|\u0635\u0645|\u0636\u062C|\u0636\u062D|\u0636\u062E|\u0636\u0645|\u0637\u062D|" +
            "\u0637\u0645|\u0638\u0645|\u0639\u062C|\u0639\u0645|\u063A\u062C|\u063A\u0645|\u0641\u062C|\u0641\u062D|\u0641\u062E|\u0641\u0645|" +
            "\u0641\u0649|\u0641\u064A"),
        new(0xFC33,
            "\u0642\u062D|\u0642\u0645|\u0642\u0649|\u0642\u064A|\u0643\u0627|\u0643\u062C|\u0643\u062D|\u0643\u062E|\u0643\u0644|\u0643\u0645|" +
            "\u0643\u0649|\u0643\u064A|\u0644\u062C|\u0644\u062D|\u0644\u062E|\u0644\u0645|\u0644\u0649|\u0644\u064A|\u0645\u062C|\u0645\u062D|" +
            "\u0645\u062E|\u0645\u0645|\u0645\u0649|\u0645\u064A|\u0646\u062C|\u0646\u062D|\u0646\u062E|\u0646\u0645|\u0646\u0649|\u0646\u064A|" +
            "\u0647\u062C|\u0647\u0645"),
        new(0xFC53,
            "\u0647\u0649|\u0647\u064A|\u064A\u062C|\u064A\u062D|\u064A\u062E|\u064A\u0645|\u064A\u0649|\u064A\u064A|\u0630\u0670|\u0631\u0670|" +
            "\u0649\u0670| \u064C\u0651| \u064D\u0651| \u064E\u0651| \u064F\u0651| \u0650\u0651| \u0651\u0670|\u064A\u0654\u0631|\u064A\u0654\u0632|" +
            "\u064A\u0654\u0645|\u064A\u0654\u0646|\u064A\u0654\u0649|\u064A\u0654\u064A|\u0628\u0631|\u0628\u0632|\u0628\u0645|\u0628\u0646|" +
            "\u0628\u0649|\u0628\u064A|\u062A\u0631|\u062A\u0632|\u062A\u0645"),
        new(0xFC73,
            "\u062A\u0646|\u062A\u0649|\u062A\u064A|\u062B\u0631|\u062B\u0632|\u062B\u0645|\u062B\u0646|\u062B\u0649|\u062B\u064A|\u0641\u0649|" +
            "\u0641\u064A|\u0642\u0649|\u0642\u064A|\u0643\u0627|\u0643\u0644|\u0643\u0645|\u0643\u0649|\u0643\u064A|\u0644\u0645|\u0644\u0649|" +
            "\u0644\u064A|\u0645\u0627|\u0645\u0645|\u0646\u0631|\u0646\u0632|\u0646\u0645|\u0646\u0646|\u0646\u0649|\u0646\u064A|\u0649\u0670|" +
            "\u064A\u0631|\u064A\u0632"),
        new(0xFC93,
            "\u064A\u0645|\u064A\u0646|\u064A\u0649|\u064A\u064A|\u064A\u0654\u062C|\u064A\u0654\u062D|\u064A\u0654\u062E|\u064A\u0654\u0645|" +
            "\u064A\u0654\u0647|\u0628\u062C|\u0628\u062D|\u0628\u062E|\u0628\u0645|\u0628\u0647|\u062A\u062C|\u062A\u062D|\u062A\u062E|\u062A\u0645|" +
            "\u062A\u0647|\u062B\u0645|\u062C\u062D|\u062C\u0645|\u062D\u062C|\u062D\u0645|\u062E\u062C|\u062E\u0645|\u0633\u062C|\u0633\u062D|" +
            "\u0633\u062E|\u0633\u0645|\u0635\u062D|\u0635\u062E"),
        new(0xFCB3,
            "\u0635\u0645|\u0636\u062C|\u0636\u062D|\u0636\u062E|\u0636\u0645|\u0637\u062D|\u0638\u0645|\u0639\u062C|\u0639\u0645|\u063A\u062C|" +
            "\u063A\u0645|\u0641\u062C|\u0641\u062D|\u0641\u062E|\u0641\u0645|\u0642\u062D|\u0642\u0645|\u0643\u062C|\u0643\u062D|\u0643\u062E|" +
            "\u0643\u0644|\u0643\u0645|\u0644\u062C|\u0644\u062D|\u0644\u062E|\u0644\u0645|\u0644\u0647|\u0645\u062C|\u0645\u062D|\u0645\u062E|" +
            "\u0645\u0645|\u0646\u062C"),
        new(0xFCD3,
            "\u0646\u062D|\u0646\u062E|\u0646\u0645|\u0646\u0647|\u0647\u062C|\u0647\u0645|\u0647\u0670|\u064A\u062C|\u064A\u062D|\u064A\u062E|" +
            "\u064A\u0645|\u064A\u0647|\u064A\u0654\u0645|\u064A\u0654\u0647|\u0628\u0645|\u0628\u0647|\u062A\u0645|\u062A\u0647|\u062B\u0645|" +
            "\u062B\u0647|\u0633\u0645|\u0633\u0647|\u0634\u0645|\u0634\u0647|\u0643\u0644|\u0643\u0645|\u0644\u0645|\u0646\u0645|\u0646\u0647|" +
            "\u064A\u0645|\u064A\u0647|\u0640\u064E\u0651"),
        new(0xFCF3,
            "\u0640\u064F\u0651|\u0640\u0650\u0651|\u0637\u0649|\u0637\u064A|\u0639\u0649|\u0639\u064A|\u063A\u0649|\u063A\u064A|\u0633\u0649|" +
            "\u0633\u064A|\u0634\u0649|\u0634\u064A|\u062D\u0649|\u062D\u064A|\u062C\u0649|\u062C\u064A|\u062E\u0649|\u062E\u064A|\u0635\u0649|" +
            "\u0635\u064A|\u0636\u0649|\u0636\u064A|\u0634\u062C|\u0634\u062D|\u0634\u062E|\u0634\u0645|\u0634\u0631|\u0633\u0631|\u0635\u0631|" +
            "\u0636\u0631|\u0637\u0649|\u0637\u064A"),
        new(0xFD13,
            "\u0639\u0649|\u0639\u064A|\u063A\u0649|\u063A\u064A|\u0633\u0649|\u0633\u064A|\u0634\u0649|\u0634\u064A|\u062D\u0649|\u062D\u064A|" +
            "\u062C\u0649|\u062C\u064A|\u062E\u0649|\u062E\u064A|\u0635\u0649|\u0635\u064A|\u0636\u0649|\u0636\u064A|\u0634\u062C|\u0634\u062D|" +
            "\u0634\u062E|\u0634\u0645|\u0634\u0631|\u0633\u0631|\u0635\u0631|\u0636\u0631|\u0634\u062C|\u0634\u062D|\u0634\u062E|\u0634\u0645|" +
            "\u0633\u0647|\u0634\u0647"),
        new(0xFD33, "\u0637\u0645|\u0633\u062C|\u0633\u062D|\u0633\u062E|\u0634\u062C|\u0634\u062D|\u0634\u062E|\u0637\u0645|\u0638\u0645|\u0627\u064B|\u0627\u064B"),
        new(0xFD50,
            "\u062A\u062C\u0645|\u062A\u062D\u062C|\u062A\u062D\u062C|\u062A\u062D\u0645|\u062A\u062E\u0645|\u062A\u0645\u062C|\u062A\u0645\u062D|" +
            "\u062A\u0645\u062E|\u062C\u0645\u062D|\u062C\u0645\u062D|\u062D\u0645\u064A|\u062D\u0645\u0649|\u0633\u062D\u062C|\u0633\u062C\u062D|" +
            "\u0633\u062C\u0649|\u0633\u0645\u062D|\u0633\u0645\u062D|\u0633\u0645\u062C|\u0633\u0645\u0645|\u0633\u0645\u0645|\u0635\u062D\u062D|" +
            "\u0635\u062D\u062D|\u0635\u0645\u0645|\u0634\u062D\u0645|\u0634\u062D\u0645|\u0634\u062C\u064A|\u0634\u0645\u062E|\u0634\u0645\u062E|" +
            "\u0634\u0645\u0645|\u0634\u0645\u0645|\u0636\u062D\u0649|\u0636\u062E\u0645"),
        new(0xFD70,
            "\u0636\u062E\u0645|\u0637\u0645\u062D|\u0637\u0645\u062D|\u0637\u0645\u0645|\u0637\u0645\u064A|\u0639\u062C\u0645|\u0639\u0645\u0645|" +
            "\u0639\u0645\u0645|\u0639\u0645\u0649|\u063A\u0645\u0645|\u063A\u0645\u064A|\u063A\u0645\u0649|\u0641\u062E\u0645|\u0641\u062E\u0645|" +
            "\u0642\u0645\u062D|\u0642\u0645\u0645|\u0644\u062D\u0645|\u0644\u062D\u064A|\u0644\u062D\u0649|\u0644\u062C\u062C|\u0644\u062C\u062C|" +
            "\u0644\u062E\u0645|\u0644\u062E\u0645|\u0644\u0645\u062D|\u0644\u0645\u062D|\u0645\u062D\u062C|\u0645\u062D\u0645|\u0645\u062D\u064A|" +
            "\u0645\u062C\u062D|\u0645\u062C\u0645|\u0645\u062E\u062C|\u0645\u062E\u0645"),
        new(0xFD92,
            "\u0645\u062C\u062E|\u0647\u0645\u062C|\u0647\u0645\u0645|\u0646\u062D\u0645|\u0646\u062D\u0649|\u0646\u062C\u0645|\u0646\u062C\u0645|" +
            "\u0646\u062C\u0649|\u0646\u0645\u064A|\u0646\u0645\u0649|\u064A\u0645\u0645|\u064A\u0645\u0645|\u0628\u062E\u064A|\u062A\u062C\u064A|" +
            "\u062A\u062C\u0649|\u062A\u062E\u064A|\u062A\u062E\u0649|\u062A\u0645\u064A|\u062A\u0645\u0649|\u062C\u0645\u064A|\u062C\u062D\u0649|" +
            "\u062C\u0645\u0649|\u0633\u062E\u0649|\u0635\u062D\u064A|\u0634\u062D\u064A|\u0636\u062D\u064A|\u0644\u062C\u064A|\u0644\u0645\u064A|" +
            "\u064A\u062D\u064A|\u064A\u062C\u064A|\u064A\u0645\u064A|\u0645\u0645\u064A"),
        new(0xFDB2,
            "\u0642\u0645\u064A|\u0646\u062D\u064A|\u0642\u0645\u062D|\u0644\u062D\u0645|\u0639\u0645\u064A|\u0643\u0645\u064A|\u0646\u062C\u062D|" +
            "\u0645\u062E\u064A|\u0644\u062C\u0645|\u0643\u0645\u0645|\u0644\u062C\u0645|\u0646\u062C\u062D|\u062C\u062D\u064A|\u062D\u062C\u064A|" +
            "\u0645\u062C\u064A|\u0641\u0645\u064A|\u0628\u062D\u064A|\u0643\u0645\u0645|\u0639\u062C\u0645|\u0635\u0645\u0645|\u0633\u062E\u064A|" +
            "\u0646\u062C\u064A"),
        new(0xFDF0,
            "\u0635\u0644\u06D2|\u0642\u0644\u06D2|\u0627\u0644\u0644\u0647|\u0627\u0643\u0628\u0631|\u0645\u062D\u0645\u062F|\u0635\u0644\u0639\u0645|" +
            "\u0631\u0633\u0648\u0644|\u0639\u0644\u064A\u0647|\u0648\u0633\u0644\u0645|\u0635\u0644\u0649|" +
            "\u0635\u0644\u0649 \u0627\u0644\u0644\u0647 \u0639\u0644\u064A\u0647 \u0648\u0633\u0644\u0645|\u062C\u0644 \u062C\u0644\u0627\u0644\u0647|" +
            "\u0631\u06CC\u0627\u0644"),
        new(0xFE10, ",|\u3001|\u3002|:|;|!|?|\u3016|\u3017|..."),
        new(0xFE30, "..|\u2014|\u2013|_|_|(|)|{|}|\u3014|\u3015|\u3010|\u3011|\u300A|\u300B|\u3008|\u3009"),
        new(0xFE41, 0xFE44, '\u300C'),
        new(0xFE47, "[|]| \u0305| \u0305| \u0305| \u0305|_|_|_|,|\u3001|."),
        new(0xFE54, ";|:|?|!|\u2014|(|)|{|}|\u3014|\u3015|#|&|*|+|-|<|>|="),
        new(0xFE68, "\\|$|%|@"),
        new(0xFE70, " \u064B|\u0640\u064B| \u064C"),
        new(0xFE74, " \u064D"),
        new(0xFE76,
            " \u064E|\u0640\u064E| \u064F|\u0640\u064F| \u0650|\u0640\u0650| \u0651|\u0640\u0651| \u0652|\u0640\u0652|\u0621|\u0627\u0653|\u0627\u0653|" +
            "\u0627\u0654|\u0627\u0654|\u0648\u0654|\u0648\u0654|\u0627\u0655|\u0627\u0655|\u064A\u0654|\u064A\u0654|\u064A\u0654|\u064A\u0654|\u0627|" +
            "\u0627|\u0628|\u0628|\u0628|\u0628|\u0629|\u0629|\u062A"),
        new(0xFE96,
            "\u062A|\u062A|\u062A|\u062B|\u062B|\u062B|\u062B|\u062C|\u062C|\u062C|\u062C|\u062D|\u062D|\u062D|\u062D|\u062E|\u062E|\u062E|\u062E|\u062F|" +
            "\u062F|\u0630|\u0630|\u0631|\u0631|\u0632|\u0632|\u0633|\u0633|\u0633|\u0633|\u0634"),
        new(0xFEB6,
            "\u0634|\u0634|\u0634|\u0635|\u0635|\u0635|\u0635|\u0636|\u0636|\u0636|\u0636|\u0637|\u0637|\u0637|\u0637|\u0638|\u0638|\u0638|\u0638|\u0639|" +
            "\u0639|\u0639|\u0639|\u063A|\u063A|\u063A|\u063A|\u0641|\u0641|\u0641|\u0641|\u0642"),
        new(0xFED6,
            "\u0642|\u0642|\u0642|\u0643|\u0643|\u0643|\u0643|\u0644|\u0644|\u0644|\u0644|\u0645|\u0645|\u0645|\u0645|\u0646|\u0646|\u0646|\u0646|\u0647|" +
            "\u0647|\u0647|\u0647|\u0648|\u0648|\u0649|\u0649|\u064A|\u064A|\u064A|\u064A|\u0644\u0627\u0653"),
        new(0xFEF6, "\u0644\u0627\u0653|\u0644\u0627\u0654|\u0644\u0627\u0654|\u0644\u0627\u0655|\u0644\u0627\u0655|\u0644\u0627|\u0644\u0627"),
        new(0xFF01, 0xFF5E, '!'),
        new(0xFF5F,
            "\u2985|\u2986|\u3002|\u300C|\u300D|\u3001|\u30FB|\u30F2|\u30A1|\u30A3|\u30A5|\u30A7|\u30A9|\u30E3|\u30E5|\u30E7|\u30C3|\u30FC|\u30A2|\u30A4|" +
            "\u30A6|\u30A8|\u30AA|\u30AB|\u30AD|\u30AF|\u30B1|\u30B3|\u30B5|\u30B7|\u30B9|\u30BB"),
        new(0xFF7F, "\u30BD|\u30BF|\u30C1|\u30C4|\u30C6|\u30C8"),
        new(0xFF85, 0xFF8A, '\u30CA'),
        new(0xFF8B, "\u30D2|\u30D5|\u30D8|\u30DB"),
        new(0xFF8F, 0xFF93, '\u30DE'),
        new(0xFF94, "\u30E4|\u30E6"),
        new(0xFF96, 0xFF9B, '\u30E8'),
        new(0xFF9C, "\u30EF|\u30F3|\u3099|\u309A|\u1160|\u1100|\u1101|\u11AA|\u1102|\u11AC|\u11AD|\u1103|\u1104|\u1105"),
        new(0xFFAA, 0xFFAF, '\u11B0'),
        new(0xFFB0, "\u111A|\u1106|\u1107|\u1108|\u1121"),
        new(0xFFB5, 0xFFBE, '\u1109'),
        new(0xFFC2, 0xFFC7, '\u1161'),
        new(0xFFCA, 0xFFCF, '\u1167'),
        new(0xFFD2, 0xFFD7, '\u116D'),
        new(0xFFDA, "\u1173|\u1174|\u1175"),
        new(0xFFE0, "\u00A2|\u00A3|\u00AC| \u0304|\u00A6|\u00A5|\u20A9"),
        new(0xFFE8, "\u2502"),
        new(0xFFE9, 0xFFEC, '\u2190'),
        new(0xFFED, "\u25A0|\u25CB"),
        new(0x10781, "\u02D0|\u02D1|\u00E6|\u0299|\u0253"),
        new(0x10787,
            "\u02A3|\uAB66|\u02A5|\u02A4|\u0256|\u0257|\u1D91|\u0258|\u025E|\u02A9|\u0264|\u0262|\u0260|\u029B|\u0127|\u029C|\u0267|\u0284|\u02AA|\u02AB|" +
            "\u026C|\U0001DF04|\uA78E|\u026E|\U0001DF05|\u028E|\U0001DF06|\u00F8|\u0276|\u0277|q|\u027A"),
        new(0x107A7, "\U0001DF08|\u027D|\u027E|\u0280|\u02A8|\u02A6|\uAB67|\u02A7|\u0288|\u2C71"),
        new(0x107B2, "\u028F|\u02A1|\u02A2|\u0298|\u01C0|\u01C1|\u01C2|\U0001DF0A|\U0001DF1E"),
        new(0x1CCD6, 0x1CCEF, 'A'),
        new(0x1CCF0, 0x1CCF9, '0'),
        new(0x1D400, 0x1D419, 'A'),
        new(0x1D41A, 0x1D433, 'a'),
        new(0x1D434, 0x1D44D, 'A'),
        new(0x1D44E, 0x1D454, 'a'),
        new(0x1D456, 0x1D467, 'i'),
        new(0x1D468, 0x1D481, 'A'),
        new(0x1D482, 0x1D49B, 'a'),
        new(0x1D49C, "A"),
        new(0x1D49E, "C|D"),
        new(0x1D4A2, "G"),
        new(0x1D4A5, "J|K"),
        new(0x1D4A9, 0x1D4AC, 'N'),
        new(0x1D4AE, 0x1D4B5, 'S'),
        new(0x1D4B6, 0x1D4B9, 'a'),
        new(0x1D4BB, "f"),
        new(0x1D4BD, 0x1D4C3, 'h'),
        new(0x1D4C5, 0x1D4CF, 'p'),
        new(0x1D4D0, 0x1D4E9, 'A'),
        new(0x1D4EA, 0x1D503, 'a'),
        new(0x1D504, "A|B"),
        new(0x1D507, 0x1D50A, 'D'),
        new(0x1D50D, 0x1D514, 'J'),
        new(0x1D516, 0x1D51C, 'S'),
        new(0x1D51E, 0x1D537, 'a'),
        new(0x1D538, "A|B"),
        new(0x1D53B, 0x1D53E, 'D'),
        new(0x1D540, 0x1D544, 'I'),
        new(0x1D546, "O"),
        new(0x1D54A, 0x1D550, 'S'),
        new(0x1D552, 0x1D56B, 'a'),
        new(0x1D56C, 0x1D585, 'A'),
        new(0x1D586, 0x1D59F, 'a'),
        new(0x1D5A0, 0x1D5B9, 'A'),
        new(0x1D5BA, 0x1D5D3, 'a'),
        new(0x1D5D4, 0x1D5ED, 'A'),
        new(0x1D5EE, 0x1D607, 'a'),
        new(0x1D608, 0x1D621, 'A'),
        new(0x1D622, 0x1D63B, 'a'),
        new(0x1D63C, 0x1D655, 'A'),
        new(0x1D656, 0x1D66F, 'a'),
        new(0x1D670, 0x1D689, 'A'),
        new(0x1D68A, 0x1D6A3, 'a'),
        new(0x1D6A4, "\u0131|\u0237"),
        new(0x1D6A8, 0x1D6B8, '\u0391'),
        new(0x1D6B9, "\u0398"),
        new(0x1D6BA, 0x1D6C0, '\u03A3'),
        new(0x1D6C1, "\u2207"),
        new(0x1D6C2, 0x1D6DA, '\u03B1'),
        new(0x1D6DB, "\u2202|\u03B5|\u03B8|\u03BA|\u03C6|\u03C1|\u03C0"),
        new(0x1D6E2, 0x1D6F2, '\u0391'),
        new(0x1D6F3, "\u0398"),
        new(0x1D6F4, 0x1D6FA, '\u03A3'),
        new(0x1D6FB, "\u2207"),
        new(0x1D6FC, 0x1D714, '\u03B1'),
        new(0x1D715, "\u2202|\u03B5|\u03B8|\u03BA|\u03C6|\u03C1|\u03C0"),
        new(0x1D71C, 0x1D72C, '\u0391'),
        new(0x1D72D, "\u0398"),
        new(0x1D72E, 0x1D734, '\u03A3'),
        new(0x1D735, "\u2207"),
        new(0x1D736, 0x1D74E, '\u03B1'),
        new(0x1D74F, "\u2202|\u03B5|\u03B8|\u03BA|\u03C6|\u03C1|\u03C0"),
        new(0x1D756, 0x1D766, '\u0391'),
        new(0x1D767, "\u0398"),
        new(0x1D768, 0x1D76E, '\u03A3'),
        new(0x1D76F, "\u2207"),
        new(0x1D770, 0x1D788, '\u03B1'),
        new(0x1D789, "\u2202|\u03B5|\u03B8|\u03BA|\u03C6|\u03C1|\u03C0"),
        new(0x1D790, 0x1D7A0, '\u0391'),
        new(0x1D7A1, "\u0398"),
        new(0x1D7A2, 0x1D7A8, '\u03A3'),
        new(0x1D7A9, "\u2207"),
        new(0x1D7AA, 0x1D7C2, '\u03B1'),
        new(0x1D7C3, "\u2202|\u03B5|\u03B8|\u03BA|\u03C6|\u03C1|\u03C0|\u03DC|\u03DD"),
        new(0x1D7CE, 0x1D7D7, '0'),
        new(0x1D7D8, 0x1D7E1, '0'),
        new(0x1D7E2, 0x1D7EB, '0'),
        new(0x1D7EC, 0x1D7F5, '0'),
        new(0x1D7F6, 0x1D7FF, '0'),
        new(0x1E030, 0x1E038, '\u0430'),
        new(0x1E039, "\u043A|\u043B|\u043C"),
        new(0x1E03C, 0x1E046, '\u043E'),
        new(0x1E047, "\u044B|\u044D|\u044E|\uA689|\u04D9|\u0456|\u0458|\u04E9|\u04AF|\u04CF"),
        new(0x1E051, 0x1E059, '\u0430'),
        new(0x1E05A, "\u043A|\u043B|\u043E|\u043F|\u0441"),
        new(0x1E05F, 0x1E064, '\u0443'),
        new(0x1E065, "\u044A|\u044B|\u0491|\u0456|\u0455|\u045F|\u04AB|\uA651|\u04B1"),
        new(0x1EE00, "\u0627|\u0628|\u062C|\u062F"),
        new(0x1EE05, "\u0648|\u0632|\u062D|\u0637|\u064A"),
        new(0x1EE0A, 0x1EE0D, '\u0643'),
        new(0x1EE0E, "\u0633|\u0639|\u0641|\u0635|\u0642|\u0631|\u0634|\u062A|\u062B|\u062E|\u0630|\u0636|\u0638|\u063A|\u066E|\u06BA|\u06A1|\u066F"),
        new(0x1EE21, "\u0628|\u062C"),
        new(0x1EE24, "\u0647"),
        new(0x1EE27, "\u062D"),
        new(0x1EE29, "\u064A"),
        new(0x1EE2A, 0x1EE2D, '\u0643'),
        new(0x1EE2E, "\u0633|\u0639|\u0641|\u0635|\u0642"),
        new(0x1EE34, "\u0634|\u062A|\u062B|\u062E"),
        new(0x1EE39, "\u0636"),
        new(0x1EE3B, "\u063A"),
        new(0x1EE42, "\u062C"),
        new(0x1EE47, "\u062D"),
        new(0x1EE49, "\u064A"),
        new(0x1EE4B, "\u0644"),
        new(0x1EE4D, "\u0646|\u0633|\u0639"),
        new(0x1EE51, "\u0635|\u0642"),
        new(0x1EE54, "\u0634"),
        new(0x1EE57, "\u062E"),
        new(0x1EE59, "\u0636"),
        new(0x1EE5B, "\u063A"),
        new(0x1EE5D, "\u06BA"),
        new(0x1EE5F, "\u066F"),
        new(0x1EE61, "\u0628|\u062C"),
        new(0x1EE64, "\u0647"),
        new(0x1EE67, "\u062D|\u0637|\u064A|\u0643"),
        new(0x1EE6C, "\u0645|\u0646|\u0633|\u0639|\u0641|\u0635|\u0642"),
        new(0x1EE74, "\u0634|\u062A|\u062B|\u062E"),
        new(0x1EE79, "\u0636|\u0638|\u063A|\u066E"),
        new(0x1EE7E, "\u06A1"),
        new(0x1EE80, "\u0627|\u0628|\u062C|\u062F|\u0647|\u0648|\u0632|\u062D|\u0637|\u064A"),
        new(0x1EE8B, "\u0644|\u0645|\u0646|\u0633|\u0639|\u0641|\u0635|\u0642|\u0631|\u0634|\u062A|\u062B|\u062E|\u0630|\u0636|\u0638|\u063A"),
        new(0x1EEA1, "\u0628|\u062C|\u062F"),
        new(0x1EEA5, "\u0648|\u0632|\u062D|\u0637|\u064A"),
        new(0x1EEAB, "\u0644|\u0645|\u0646|\u0633|\u0639|\u0641|\u0635|\u0642|\u0631|\u0634|\u062A|\u062B|\u062E|\u0630|\u0636|\u0638|\u063A"),
        new(0x1F100, "0.|0,|1,|2,|3,|4,|5,|6,|7,|8,|9,"),
        new(0x1F110, "(A)|(B)|(C)|(D)|(E)|(F)|(G)|(H)|(I)|(J)|(K)|(L)|(M)|(N)|(O)|(P)|(Q)|(R)|(S)|(T)|(U)|(V)|(W)|(X)|(Y)|(Z)|\u3014S\u3015|C|R|CD|WZ"),
        new(0x1F130, 0x1F149, 'A'),
        new(0x1F14A, "HV|MV|SD|SS|PPV|WC"),
        new(0x1F16A, "MC|MD|MR"),
        new(0x1F190, "DJ"),
        new(0x1F200, "\u307B\u304B|\u30B3\u30B3|\u30B5"),
        new(0x1F210,
            "\u624B|\u5B57|\u53CC|\u30C6\u3099|\u4E8C|\u591A|\u89E3|\u5929|\u4EA4|\u6620|\u7121|\u6599|\u524D|\u5F8C|\u518D|\u65B0|\u521D|\u7D42|\u751F|" +
            "\u8CA9|\u58F0|\u5439|\u6F14|\u6295|\u6355|\u4E00|\u4E09|\u904A|\u5DE6|\u4E2D|\u53F3|\u6307"),
        new(0x1F230, "\u8D70|\u6253|\u7981|\u7A7A|\u5408|\u6E80|\u6709|\u6708|\u7533|\u5272|\u55B6|\u914D"),
        new(0x1F240,
            "\u3014\u672C\u3015|\u3014\u4E09\u3015|\u3014\u4E8C\u3015|\u3014\u5B89\u3015|\u3014\u70B9\u3015|\u3014\u6253\u3015|\u3014\u76D7\u3015|" +
            "\u3014\u52DD\u3015|\u3014\u6557\u3015"),
        new(0x1F250, "\u5F97|\u53EF"),
        new(0x1FBF0, 0x1FBF9, '0'),
    ];
}
