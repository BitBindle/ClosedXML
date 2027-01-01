using System;
using System.Globalization;
using System.Text;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
internal class CharacterPartsTests
{
    [Test]
    [Issue("526")]
    public void Parts_of_each_character_are_the_same_as_the_compatibility_decomposition()
    {
        Span<char> parts = stackalloc char[CharacterParts.MaxLength];
        for (var value = 0; value <= 0x10FFFF; ++value)
        {
            // Normalize throws for a surrogate and for a code that is not a character.
            if (!Rune.TryCreate(value, out var rune) || Rune.GetUnicodeCategory(rune) == UnicodeCategory.OtherNotAssigned)
                continue;

            var character = rune.ToString();
            var expected = character.Normalize(NormalizationForm.FormKD);

            if (expected == character)
            {
                // These characters are new in Unicode 14 and 15. An older language library does not know them.
                if (value is >= 0xA7F2 and <= 0xA7F4 or >= 0x10781 and <= 0x107BA or >= 0x1E030 and <= 0x1E06D)
                    continue;

                // The outlined letters and digits are new in Unicode 16. ICU 74 of the CI does not know them, so the test calculates their parts.
                if (value is >= 0x1CCD6 and <= 0x1CCF9)
                    expected = GetOutlinedCharacter(value);
            }

            var actual = parts[..CharacterParts.Write(rune, parts)];
            if (!actual.SequenceEqual(expected))
                Assert.Fail($"U+{value:X4}");
        }

        static string GetOutlinedCharacter(int value) => ((char)(value < 0x1CCF0 ? 'A' + value - 0x1CCD6 : '0' + value - 0x1CCF0)).ToString();
    }

    [Test]
    [Issue("526")]
    public void Too_short_buffer_throws()
    {
        Assert.Throws<ArgumentException>(static () => CharacterParts.Write(new Rune('\u00E9'), new char[1]));
    }
}
