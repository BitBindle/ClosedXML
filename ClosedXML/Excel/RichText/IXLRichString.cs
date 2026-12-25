using System;

namespace ClosedXML.Excel
{
    public interface IXLWithRichString
    {
        /// <summary>
        /// Adds a string at the end of the whole text. This also applies to a call for one string of the text.
        /// </summary>
        IXLRichString AddText(String text);

        /// <summary>
        /// Adds a line feed (<c>\n</c>). Excel uses a line feed for a new line.
        /// </summary>
        IXLRichString AddNewLine();
    }
    public interface IXLRichString : IXLFontBase, IEquatable<IXLRichString>, IXLWithRichString
    {
        /// <summary>
        /// Gets or sets the text of the string.
        /// </summary>
        /// <remarks>
        /// A later <see cref="IXLFormattedText{T}.Substring(int, int)"/> can split the string. The new strings then replace it
        /// in the text. A change of the format of the old string changes all strings that replaced it. A different text has no
        /// clear place in these strings, so the property throws an exception.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// A split replaced the string, and the new text is different. Or the whole text no longer has the string.
        /// </exception>
        String Text { get; set; }

        IXLRichString SetBold(); IXLRichString SetBold(Boolean value);
        IXLRichString SetItalic(); IXLRichString SetItalic(Boolean value);
        IXLRichString SetUnderline(); IXLRichString SetUnderline(XLFontUnderlineValues value);
        IXLRichString SetStrikethrough(); IXLRichString SetStrikethrough(Boolean value);
        IXLRichString SetVerticalAlignment(XLFontVerticalTextAlignmentValues value);
        IXLRichString SetShadow(); IXLRichString SetShadow(Boolean value);
        IXLRichString SetFontSize(Double value);
        IXLRichString SetFontColor(XLColor value);
        IXLRichString SetFontName(String value);
        IXLRichString SetFontFamilyNumbering(XLFontFamilyNumberingValues value);
        IXLRichString SetFontCharSet(XLFontCharSet value);

        /// <inheritdoc cref="IXLFontBase.FontScheme"/>
        IXLRichString SetFontScheme(XLFontScheme value);
    }
}
