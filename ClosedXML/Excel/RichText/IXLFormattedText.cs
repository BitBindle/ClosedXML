using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    public interface IXLFormattedText<T> : IEnumerable<IXLRichString>, IEquatable<IXLFormattedText<T>>, IXLWithRichString
    {
        Boolean Bold { set; }
        Boolean Italic { set; }
        XLFontUnderlineValues Underline { set; }
        Boolean Strikethrough { set; }
        XLFontVerticalTextAlignmentValues VerticalAlignment { set; }
        Boolean Shadow { set; }
        Double FontSize { set; }
        XLColor FontColor { set; }
        String FontName { set; }
        XLFontFamilyNumberingValues FontFamilyNumbering { set; }

        IXLFormattedText<T> SetBold(); IXLFormattedText<T> SetBold(Boolean value);
        IXLFormattedText<T> SetItalic(); IXLFormattedText<T> SetItalic(Boolean value);
        IXLFormattedText<T> SetUnderline(); IXLFormattedText<T> SetUnderline(XLFontUnderlineValues value);
        IXLFormattedText<T> SetStrikethrough(); IXLFormattedText<T> SetStrikethrough(Boolean value);
        IXLFormattedText<T> SetVerticalAlignment(XLFontVerticalTextAlignmentValues value);
        IXLFormattedText<T> SetShadow(); IXLFormattedText<T> SetShadow(Boolean value);
        IXLFormattedText<T> SetFontSize(Double value);
        IXLFormattedText<T> SetFontColor(XLColor value);
        IXLFormattedText<T> SetFontName(String value);
        IXLFormattedText<T> SetFontFamilyNumbering(XLFontFamilyNumberingValues value);

        /// <summary>
        /// Add a string with a font at the end of the text.
        /// </summary>
        /// <exception cref="InvalidOperationException">The text is a result of <see cref="Substring(int, int)"/>.</exception>
        IXLRichString AddText(String text, IXLFontBase font);

        /// <summary>
        /// Remove all strings.
        /// </summary>
        /// <returns>This text.</returns>
        /// <exception cref="InvalidOperationException">The text is a result of <see cref="Substring(int, int)"/>.</exception>
        IXLFormattedText<T> ClearText();

        /// <summary>
        /// Set the default font of the container to all characters. For a cell, it is the font of the cell. For a result of
        /// <see cref="Substring(int, int)"/>, the method changes only the characters of the part.
        /// </summary>
        /// <returns>This text.</returns>
        IXLFormattedText<T> ClearFont();

        /// <summary>
        /// Get the part of the text from the <paramref name="index"/> to the end.
        /// </summary>
        /// <param name="index">The index of the first character of the part.</param>
        /// <returns>The part. See <see cref="Substring(int, int)"/>.</returns>
        IXLFormattedText<T> Substring(Int32 index);

        /// <summary>
        /// Get a part of the text.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The part has the strings of the whole text. A change of the format or of a string of the part changes the whole
        /// text, and thus the cell or the comment. This also applies to <see cref="ClearFont"/> and to a part of a part. If a
        /// string is longer than the part, the method splits the string. This alone does not change the cell.
        /// </para>
        /// <para>
        /// <see cref="ClearText"/> and <see cref="CopyFrom"/> of the whole text remove its strings. A later change of an older
        /// part or of an older string then throws <see cref="InvalidOperationException"/>.
        /// </para>
        /// <para>
        /// The part cannot get other strings, and it has no phonetics of the whole text. So <c>AddText</c>, <c>AddNewLine</c>,
        /// <see cref="ClearText"/>, <see cref="CopyFrom"/> and each change of the <see cref="Phonetics"/> throw
        /// <see cref="InvalidOperationException"/>. Call them for the whole text. To replace the characters of the part, change
        /// <see cref="IXLRichString.Text"/> of its strings.
        /// </para>
        /// </remarks>
        /// <param name="index">The index of the first character of the part.</param>
        /// <param name="length">The number of characters.</param>
        /// <returns>The part.</returns>
        /// <exception cref="IndexOutOfRangeException">The part is not in the text, or it has no characters.</exception>
        IXLFormattedText<T> Substring(Int32 index, Int32 length);

        /// <summary>
        /// Replace the text and formatting of this text by texts and formatting from the <paramref name="original"/> text.
        /// </summary>
        /// <param name="original">Original to copy from.</param>
        /// <returns>This text.</returns>
        /// <exception cref="InvalidOperationException">This text is a result of <see cref="Substring(int, int)"/>.</exception>
        IXLFormattedText<T> CopyFrom(IXLFormattedText<T> original);

        /// <summary>
        /// How many rich strings is the formatted text composed of.
        /// </summary>
        Int32 Count { get; }

        /// <summary>
        /// Length of the whole formatted text.
        /// </summary>
        Int32 Length { get; }

        /// <summary>
        /// Get text of the whole formatted text.
        /// </summary>
        String Text { get; }

        /// <summary>
        /// Does this text has phonetics? Unlike accessing the <see cref="Phonetics"/> property, this method
        /// doesn't create a new instance on access.
        /// </summary>
        Boolean HasPhonetics { get; }

        /// <summary>
        /// Get or create phonetics for the text. Use <see cref="HasPhonetics"/> to check for existence to avoid unnecessary creation.
        /// </summary>
        /// <remarks>
        /// The phonetics of a result of <see cref="Substring(int, int)"/> are empty, and each change of them throws
        /// <see cref="InvalidOperationException"/>.
        /// </remarks>
        IXLPhonetics Phonetics { get; }
    }
}
