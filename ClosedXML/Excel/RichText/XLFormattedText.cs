using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    internal class XLFormattedText<T> : IXLFormattedText<T>
    {
        protected readonly XLWorkbookStyles Styles;

        /// <summary>
        /// Font used for a new rich text run, never modified. It is generally provided by a container of the formatted text.
        /// </summary>
        private readonly XLFontFormatValue _defaultFont;
        private List<XLRichString> _richTexts = new();
        private XLPhonetics? _phonetics;

        /// <summary>
        /// The strings of the text. The property puts the parts in the place of each split string. A split can come from this
        /// text, from a part of it or from the whole text.
        /// </summary>
        private List<XLRichString> Strings
        {
            get
            {
                if (_richTexts.Exists(static rt => rt.IsSplit))
                {
                    var strings = new List<XLRichString>(_richTexts.Count + 2);
                    foreach (var richText in _richTexts)
                    {
                        if (richText.IsSplit)
                            strings.AddRange(richText.GetParts());
                        else
                            strings.Add(richText);
                    }

                    _richTexts = strings;
                }

                return _richTexts;
            }
        }

        protected XLFormattedText(XLFontFormatValue defaultFont, XLWorkbookStyles styles)
        {
            Debug.Assert(styles.Fonts.ContainsValue(defaultFont));
            _defaultFont = defaultFont;
            Styles = styles;
        }

        IXLPhonetics IXLFormattedText<T>.Phonetics => Phonetics;

        public Int32 Count => Strings.Count;

        public int Length
        {
            get
            {
                var length = 0;
                foreach (var richText in Strings)
                    length += richText.Text.Length;

                return length;
            }
        }

        public String Text => ToString();

        public Boolean HasPhonetics => _phonetics is not null;

        /// <inheritdoc cref="IXLFormattedText{T}.Phonetics"/>
        internal XLPhonetics Phonetics
        {
            get => _phonetics ??= new XLPhonetics(_defaultFont, _defaultFont, Styles, OnContentChanged);
            init => _phonetics = value;
        } 

        public IXLRichString AddText(String text)
        {
            ArgumentNullException.ThrowIfNull(text);
            var richText = new XLRichString(text, _defaultFont, this, Styles, OnStringChanged);
            AddChangedText(richText);
            return richText;
        }

        public IXLRichString AddText(String text, IXLFontBase font)
        {
            ArgumentNullException.ThrowIfNull(text);
            var richFont = XLFontFormatValue.FromFontBase(font, Styles);
            var richText = new XLRichString(text, richFont, this, Styles, OnStringChanged);
            AddChangedText(richText);
            return richText;
        }

        public IXLRichString AddNewLine()
        {
            return AddText("\n");
        }

        public IXLFormattedText<T> ClearText()
        {
            ReplaceTexts(new List<XLRichString>());
            return this;
        }

        public IXLFormattedText<T> ClearFont()
        {
            SetFont(Strings, _defaultFont);
            return this;
        }

        /// <summary>
        /// Set the font of all strings and use the change one time. If the owner refuses the change, the strings keep their
        /// fonts. The method keeps the strings, because the caller can still have them.
        /// </summary>
        private protected virtual void SetFont(List<XLRichString> strings, XLFontFormatValue font)
        {
            var oldFonts = strings.ConvertAll(static rt => rt.Font);
            strings.ForEach(rt => rt.SetFontWithoutChange(font));
            try
            {
                OnContentChanged();
            }
            catch
            {
                for (var i = 0; i < strings.Count; ++i)
                    strings[i].SetFontWithoutChange(oldFonts[i]);

                throw;
            }
        }

        public override string ToString()
        {
            var strings = Strings;
            var sb = new StringBuilder(strings.Count);
            strings.ForEach(rt => sb.Append(rt.Text));
            return sb.ToString();
        }

        public IXLFormattedText<T> Substring(Int32 index)
        {
            return Substring(index, Length - index);
        }

        public IXLFormattedText<T> Substring(Int32 index, Int32 length)
        {
            if (index < 0 || length <= 0 || length > Length - index)
                throw new IndexOutOfRangeException("Index and length must refer to a location within the string.");

            // The text and the formats stay the same, so a split is not a change. The next change writes the new strings.
            var strings = new List<XLRichString>();
            var position = 0;
            foreach (var rt in Strings)
            {
                // An empty string is a part of the result, if it is between two characters of the result.
                var textLength = rt.Text.Length;
                if (position < index + length && position + textLength > index)
                    strings.Add(rt.Split(Math.Max(index - position, 0), Math.Min(index + length - position, textLength)));

                position += textLength;
            }

            return new XLFormattedTextPart<T>(strings, _defaultFont, Styles);
        }

        public IXLFormattedText<T> CopyFrom(IXLFormattedText<T> original)
        {
            var newRichTexts = new List<XLRichString>(original.Count);
            foreach (var richText in original)
            {
                var copyFont = XLFontFormatValue.FromFontBase(richText, Styles);
                var copyText = new XLRichString(richText.Text, copyFont, this, Styles, OnStringChanged);
                newRichTexts.Add(copyText);
            }

            ReplaceTexts(newRichTexts);
            return this;
        }

        public List<XLRichString>.Enumerator GetEnumerator() => Strings.GetEnumerator();

        IEnumerator<IXLRichString> IEnumerable<IXLRichString>.GetEnumerator() => GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

        public Boolean Bold { set { Strings.ForEach(rt => rt.Bold = value); } }
        public Boolean Italic { set { Strings.ForEach(rt => rt.Italic = value); } }
        public XLFontUnderlineValues Underline { set { Strings.ForEach(rt => rt.Underline = value); } }
        public Boolean Strikethrough { set { Strings.ForEach(rt => rt.Strikethrough = value); } }
        public XLFontVerticalTextAlignmentValues VerticalAlignment { set { Strings.ForEach(rt => rt.VerticalAlignment = value); } }
        public Boolean Shadow { set { Strings.ForEach(rt => rt.Shadow = value); } }
        public Double FontSize { set { Strings.ForEach(rt => rt.FontSize = value); } }
        public XLColor FontColor { set { Strings.ForEach(rt => rt.FontColor = value); } }
        public String FontName { set { Strings.ForEach(rt => rt.FontName = value); } }
        public XLFontFamilyNumberingValues FontFamilyNumbering { set { Strings.ForEach(rt => rt.FontFamilyNumbering = value); } }

        public IXLFormattedText<T> SetBold() { Bold = true; return this; }
        public IXLFormattedText<T> SetBold(Boolean value) { Bold = value; return this; }
        public IXLFormattedText<T> SetItalic() { Italic = true; return this; }
        public IXLFormattedText<T> SetItalic(Boolean value) { Italic = value; return this; }
        public IXLFormattedText<T> SetUnderline() { Underline = XLFontUnderlineValues.Single; return this; }
        public IXLFormattedText<T> SetUnderline(XLFontUnderlineValues value) { Underline = value; return this; }
        public IXLFormattedText<T> SetStrikethrough() { Strikethrough = true; return this; }
        public IXLFormattedText<T> SetStrikethrough(Boolean value) { Strikethrough = value; return this; }
        public IXLFormattedText<T> SetVerticalAlignment(XLFontVerticalTextAlignmentValues value) { VerticalAlignment = value; return this; }
        public IXLFormattedText<T> SetShadow() { Shadow = true; return this; }
        public IXLFormattedText<T> SetShadow(Boolean value) { Shadow = value; return this; }
        public IXLFormattedText<T> SetFontSize(Double value) { FontSize = value; return this; }
        public IXLFormattedText<T> SetFontColor(XLColor value) { FontColor = value; return this; }
        public IXLFormattedText<T> SetFontName(String value) { FontName = value; return this; }
        public IXLFormattedText<T> SetFontFamilyNumbering(XLFontFamilyNumberingValues value) { FontFamilyNumbering = value; return this; }

        public bool Equals(IXLFormattedText<T>? other)
        {
            if (other is null)
                return false;

            if (ReferenceEquals(this, other))
                return true;

            if (Count != other.Count)
                return false;

            if (!Strings.SequenceEqual(other))
                return false;

            return (_phonetics is null && !other.HasPhonetics) || Phonetics.Equals(other.Phonetics);
        }

        protected void AddText(XLRichString richText)
        {
            _richTexts.Add(richText);
        }

        /// <summary>
        /// Add the text and use the change. If the owner refuses the change, for example because the text is too long, the
        /// formatted text stays as it was.
        /// </summary>
        private void AddChangedText(XLRichString richText)
        {
            AddText(richText);
            try
            {
                OnContentChanged();
            }
            catch
            {
                _richTexts.RemoveAt(_richTexts.Count - 1);
                throw;
            }
        }

        /// <summary>
        /// This method is called when a string changed its text or its format.
        /// </summary>
        /// <remarks>
        /// The caller can keep a string that this text no longer has, for example after <see cref="ClearText"/>. The owner does
        /// not get the change of such a string, so the change must not be lost without an exception.
        /// </remarks>
        /// <exception cref="InvalidOperationException">The text no longer has the string.</exception>
        protected void OnStringChanged(XLRichString changedText)
        {
            // Search from the end, because a caller usually sets the format of the string that it added last.
            var strings = Strings;
            for (var i = strings.Count - 1; i >= 0; --i)
            {
                if (ReferenceEquals(strings[i], changedText))
                {
                    OnContentChanged();
                    return;
                }
            }

            throw new InvalidOperationException("The string isn't a part of the text. ClearText or CopyFrom removed it from the text.");
        }

        /// <summary>
        /// This method is called every time the formatted text is changed (new runs, font props, phonetics...).
        /// </summary>
        protected virtual void OnContentChanged()
        {
            // Do nothing, intended to be overriden.
        }

        /// <summary>
        /// Replace all strings and use the change. If the owner refuses the change, the formatted text stays as it was.
        /// </summary>
        private void ReplaceTexts(List<XLRichString> newRichTexts)
        {
            var oldRichTexts = _richTexts;
            _richTexts = newRichTexts;
            try
            {
                OnContentChanged();
            }
            catch
            {
                _richTexts = oldRichTexts;
                throw;
            }
        }
    }
}
