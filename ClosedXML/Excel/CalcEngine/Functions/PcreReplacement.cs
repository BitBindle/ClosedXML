using System;
using System.Buffers;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The replacement text of <c>REGEXREPLACE</c>. The syntax is the extended substitution of
/// <see href="https://www.pcre.org/current/doc/html/pcre2api.html">pcre2_substitute</see>.
/// </summary>
internal sealed class PcreReplacement
{
    private readonly List<Item> _items = [];

    private PcreReplacement()
    {
    }

    private enum ItemKind
    {
        Text,
        Group,
        TextBefore,
        TextAfter,
        WholeText,
        Upper,
        Lower,
        EndCase,
        NextUpper,
        NextLower
    }

    /// <summary>
    /// Read a replacement text.
    /// </summary>
    /// <returns>The replacement, or <c>null</c> if the text is not correct.</returns>
    internal static PcreReplacement? Parse(string text, PcrePattern pattern)
    {
        var replacement = new PcreReplacement();
        try
        {
            replacement.Read(text, pattern);
            return replacement;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>
    /// Add the replacement of a match to the result.
    /// </summary>
    /// <returns><c>false</c> if the result is longer than the text of a cell.</returns>
    internal bool TryAppend(StringBuilder result, string text, PcreMatch match)
    {
        var letterCase = new LetterCase();
        foreach (var item in _items)
        {
            switch (item.Kind)
            {
                case ItemKind.Text:
                    letterCase.Append(result, item.Text);
                    break;
                case ItemKind.Group when item.Group == 0:
                    letterCase.Append(result, text.AsSpan(match.Start, match.End - match.Start));
                    break;
                case ItemKind.Group:
                    // A group that has no match is an empty text.
                    letterCase.Append(result, match.Match.Groups[item.Group].ValueSpan);
                    break;
                case ItemKind.TextBefore:
                    letterCase.Append(result, text.AsSpan(0, match.Start));
                    break;
                case ItemKind.TextAfter:
                    letterCase.Append(result, text.AsSpan(match.End));
                    break;
                case ItemKind.WholeText:
                    letterCase.Append(result, text);
                    break;
                default:
                    letterCase.Set(item.Kind);
                    break;
            }

            if (result.Length > XLHelper.CellTextLimit)
                return false;
        }

        return true;
    }

    private void Read(string text, PcrePattern pattern)
    {
        var characters = new StringBuilder();
        var position = 0;
        while (position < text.Length)
        {
            var c = text[position++];
            if (c == '$')
            {
                if (position < text.Length && text[position] == '$')
                {
                    position++;
                    characters.Append('$');
                    continue;
                }

                AddItem(ReadDollar(text, pattern, ref position));
            }
            else if (c == '\\')
            {
                if (ReadEscape(text, pattern, ref position, characters) is { } item)
                    AddItem(item);
            }
            else
            {
                characters.Append(c);
            }
        }

        AddCharacters();

        void AddItem(Item item)
        {
            AddCharacters();
            _items.Add(item);
        }

        void AddCharacters()
        {
            if (characters.Length > 0)
                _items.Add(new Item(ItemKind.Text, characters.ToString()));

            characters.Clear();
        }
    }

    /// <summary>
    /// Read the text after a dollar sign, e.g. <c>$1</c>, <c>${name}</c> or <c>$&amp;</c>.
    /// </summary>
    private static Item ReadDollar(string text, PcrePattern pattern, ref int position)
    {
        if (position == text.Length)
            throw new FormatException("The text ends with a dollar sign.");

        switch (text[position])
        {
            case '&':
                position++;
                return new Item(ItemKind.Group);
            case '`':
                position++;
                return new Item(ItemKind.TextBefore);
            case '\'':
                position++;
                return new Item(ItemKind.TextAfter);
            case '_':
                position++;
                return new Item(ItemKind.WholeText);
            case '{':
                return GetGroup(ReadUntil(text, '}', ref position), pattern);
            case '<':
                return GetNamedGroup(ReadUntil(text, '>', ref position), pattern);
        }

        var start = position;
        var isNumber = char.IsAsciiDigit(text[position]);
        while (position < text.Length && (isNumber ? char.IsAsciiDigit(text[position]) : char.IsLetterOrDigit(text[position]) || text[position] == '_'))
            position++;

        return GetGroup(text[start..position], pattern);
    }

    /// <summary>
    /// Read the text after a backslash.
    /// </summary>
    /// <param name="text">The replacement text.</param>
    /// <param name="pattern">The pattern with the groups.</param>
    /// <param name="position">The position after the backslash.</param>
    /// <param name="characters">The characters before the escape. An escape of a character adds it.</param>
    private static Item? ReadEscape(string text, PcrePattern pattern, ref int position, StringBuilder characters)
    {
        if (position == text.Length)
            throw new FormatException("The text ends with a backslash.");

        var c = text[position++];
        if (!char.IsAsciiLetterOrDigit(c))
        {
            characters.Append(c);
            return null;
        }

        switch (c)
        {
            case 'U':
                return new Item(ItemKind.Upper);
            case 'L':
                return new Item(ItemKind.Lower);
            case 'E':
                return new Item(ItemKind.EndCase);
            case 'u':
                return new Item(ItemKind.NextUpper);
            case 'l':
                return new Item(ItemKind.NextLower);
            case 'Q':
                var end = text.IndexOf(@"\E", position, StringComparison.Ordinal);
                characters.Append(text, position, (end < 0 ? text.Length : end) - position);
                position = end < 0 ? text.Length : end + 2;
                return null;
            case 'g' when position < text.Length && text[position] == '<':
                return GetGroup(ReadUntil(text, '>', ref position), pattern);
            case >= '0' and <= '9':
                return ReadNumber(text, pattern, ref position, characters);
        }

        var codePoint = c switch
        {
            'a' => '\a',
            'b' => '\b',
            'e' => '\u001B',
            'f' => '\f',
            'n' => '\n',
            'r' => '\r',
            't' => '\t',
            'v' => '\v',
            'x' => ReadHexadecimal(text, ref position),
            'o' when position < text.Length && text[position] == '{' => PcreTranslator.ParseCodePoint(ReadUntil(text, '}', ref position), 8),
            _ => throw new FormatException("The escape is not correct.")
        };
        characters.Append(char.ConvertFromUtf32(codePoint));
        return null;
    }

    /// <summary>
    /// Read the number after a backslash. A zero with a digit after it and a number of three digits are octal codes. The
    /// other numbers are groups.
    /// </summary>
    private static Item? ReadNumber(string text, PcrePattern pattern, ref int position, StringBuilder characters)
    {
        var start = position - 1;
        var octalLength = 0;
        while (octalLength < 3 && start + octalLength < text.Length && text[start + octalLength] is >= '0' and <= '7')
            octalLength++;

        if (octalLength == 3 && text[start] > '3')
            octalLength = 2;

        if (octalLength == 3 || (octalLength == 2 && text[start] == '0'))
        {
            position = start + octalLength;
            characters.Append((char)PcreTranslator.ParseCodePoint(text[start..position], 8));
            return null;
        }

        if (text[start] == '0')
            throw new FormatException("The escape is not correct.");

        while (position < text.Length && char.IsAsciiDigit(text[position]))
            position++;

        return GetGroup(text[start..position], pattern);
    }

    private static int ReadHexadecimal(string text, ref int position)
    {
        if (position < text.Length && text[position] == '{')
            return PcreTranslator.ParseCodePoint(ReadUntil(text, '}', ref position), 16);

        var start = position;
        while (position < start + 2 && position < text.Length && char.IsAsciiHexDigit(text[position]))
            position++;

        return start == position ? 0 : PcreTranslator.ParseCodePoint(text[start..position], 16);
    }

    /// <summary>
    /// Read the text between brackets. The position is at the opening bracket.
    /// </summary>
    private static string ReadUntil(string text, char end, ref int position)
    {
        var start = position + 1;
        var endPosition = text.IndexOf(end, start);
        if (endPosition < 0)
            throw new FormatException("A bracket has no end.");

        position = endPosition + 1;
        return text[start..endPosition];
    }

    private static Item GetGroup(string group, PcrePattern pattern)
    {
        if (!int.TryParse(group, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return GetNamedGroup(group, pattern);

        return number <= pattern.GroupCount ? new Item(ItemKind.Group, Group: number) : throw new FormatException("The group does not exist.");
    }

    private static Item GetNamedGroup(string name, PcrePattern pattern)
    {
        return pattern.GroupNames.TryGetValue(name, out var number)
            ? new Item(ItemKind.Group, Group: number)
            : throw new FormatException("The group does not exist.");
    }

    /// <param name="Kind">The kind of the item.</param>
    /// <param name="Text">The text of <see cref="ItemKind.Text"/>.</param>
    /// <param name="Group">The number of <see cref="ItemKind.Group"/>. The number 0 is the whole match.</param>
    private readonly record struct Item(ItemKind Kind, string Text = "", int Group = 0);

    /// <summary>
    /// Changes the case of the letters after <c>\U</c>, <c>\L</c>, <c>\u</c> and <c>\l</c>. One character stays one
    /// character, e.g. the letter ß.
    /// </summary>
    private struct LetterCase
    {
        private ItemKind? _all;
        private ItemKind? _next;

        internal void Set(ItemKind kind)
        {
            // The case of the next letter has priority, also before the case of all letters, e.g. \u\L.
            if (kind is ItemKind.NextUpper or ItemKind.NextLower)
                _next = kind;
            else if (kind == ItemKind.EndCase)
                (_all, _next) = (null, null);
            else
                _all = kind;
        }

        internal void Append(StringBuilder result, ReadOnlySpan<char> text)
        {
            if (text.Length == 0)
                return;

            if (_next is { } nextCase)
            {
                Rune.DecodeFromUtf16(text, out var first, out var length);
                result.Append((nextCase == ItemKind.NextUpper ? ToUpper(first) : ToLower(first, isWordEnd: true)).ToString());
                text = text[length..];
                _next = null;
            }

            if (_all is null)
            {
                result.Append(text);
                return;
            }

            while (text.Length > 0)
            {
                Rune.DecodeFromUtf16(text, out var letter, out var length);
                text = text[length..];
                var isWordEnd = Rune.DecodeFromUtf16(text, out var next, out _) != OperationStatus.Done || !Rune.IsLetter(next);
                result.Append((_all == ItemKind.Upper ? ToUpper(letter) : ToLower(letter, isWordEnd)).ToString());
            }
        }

        // The invariant culture of .NET does not change the letter i without a dot.
        private static Rune ToUpper(Rune letter) => letter.Value == 0x0131 ? new Rune('I') : Rune.ToUpperInvariant(letter);

        /// <summary>
        /// The Greek letter sigma has a different form at the end of a word.
        /// </summary>
        private static Rune ToLower(Rune letter, bool isWordEnd) => letter.Value == 0x03A3 && isWordEnd ? new Rune('\u03C2') : Rune.ToLowerInvariant(letter);
    }
}
