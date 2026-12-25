using System;
using System.Collections.Generic;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The result of <see cref="IXLFormattedText{T}.Substring(int, int)"/>. It has the same strings as the whole text, so a
    /// change of a string also changes the whole text.
    /// </summary>
    internal sealed class XLFormattedTextPart<T> : XLFormattedText<T>
    {
        internal XLFormattedTextPart(List<XLRichString> strings, XLFontFormatValue defaultFont, XLWorkbookStyles styles)
            : base(defaultFont, styles)
        {
            foreach (var richString in strings)
                AddText(richString);
        }

        // Each string tells the whole text about its change.
        private protected override void SetFont(List<XLRichString> strings, XLFontFormatValue font)
        {
            strings.ForEach(rt => rt.SetFont(font));
        }

        /// <summary>
        /// This method is called after a change of the list of strings or of the phonetics. The whole text does not get such
        /// a change, so the change must not be lost without an exception.
        /// </summary>
        protected override void OnContentChanged()
        {
            throw new InvalidOperationException("The result of Substring can change only the text and the format of its strings. Change the whole text instead.");
        }
    }
}
