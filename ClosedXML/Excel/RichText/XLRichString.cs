using System;
using System.Collections.Generic;
using System.Diagnostics;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// An API object to modify a rich string.
    /// </summary>
    [DebuggerDisplay("{Text}")]
    internal class XLRichString : IXLRichString
    {
        private readonly XLWorkbookStyles _styles;
        private readonly IXLWithRichString _withRichString;
        private readonly Action<XLRichString>? _onChange;
        private string _text;
        private XLFontFormatValue _font;

        /// <summary>
        /// The strings that replaced this string in its owner, in the order of the text. <c>null</c>, if no split replaced it.
        /// </summary>
        /// <remarks>
        /// The caller can still have this string. It is then only a list of its parts, and they have the text and the fonts.
        /// </remarks>
        private List<XLRichString>? _parts;

        internal XLRichString(String text, XLFontFormatValue font, IXLWithRichString withRichString, XLWorkbookStyles styles, Action<XLRichString>? onChange)
        {
            _text = text;
            _font = font;
            _withRichString = withRichString;
            _styles = styles;
            _onChange = onChange;
        }

        public String Text
        {
            get => _parts is null ? _text : string.Concat(GetParts().ConvertAll(static part => part._text));
            set
            {
                ArgumentNullException.ThrowIfNull(value);
                if (_parts is not null)
                {
                    if (value == Text)
                        return;

                    throw new InvalidOperationException("The text can't change, because Substring split the string. Change the text of the strings that replaced it.");
                }

                Change(ref _text, value);
            }
        }

        public IXLRichString AddText(String text)
        {
            return _withRichString.AddText(text);
        }

        public IXLRichString AddNewLine()
        {
            return AddText("\n");
        }

        public Boolean Bold
        {
            get => Font.Bold;
            set => ChangeFont(f => f with { Bold = value });
        }

        public Boolean Italic
        {
            get => Font.Italic;
            set => ChangeFont(f => f with { Italic = value });
        }

        public XLFontUnderlineValues Underline
        {
            get => Font.Underline;
            set => ChangeFont(f => f with { Underline = value });
        }

        public Boolean Strikethrough
        {
            get => Font.Strikethrough;
            set => ChangeFont(f => f with { Strikethrough = value });
        }

        public XLFontVerticalTextAlignmentValues VerticalAlignment
        {
            get => Font.VerticalAlignment;
            set => ChangeFont(f => f with { VerticalAlignment = value });
        }

        public Boolean Shadow
        {
            get => Font.Shadow;
            set => ChangeFont(f => f with { Shadow = value });
        }

        public Double FontSize
        {
            get => Font.Size.Points;
            set => ChangeFont(f => f with { Size = XLFontSize.FromPoints(value) });
        }

        public XLColor FontColor
        {
            get => Font.Color;
            set => ChangeFont(f => f with { Color = value });
        }

        public String FontName
        {
            get => Font.Name.Text;
            set => ChangeFont(f => f with { Name = value });
        }

        public XLFontFamilyNumberingValues FontFamilyNumbering
        {
            get => Font.Family;
            set => ChangeFont(f => f with { Family = value });
        }

        public XLFontCharSet FontCharSet
        {
            get => Font.Charset;
            set => ChangeFont(f => f with { Charset = value });
        }

        public XLFontScheme FontScheme
        {
            get => Font.Scheme;
            set => ChangeFont(f => f with { Scheme = value });
        }

        /// <summary>
        /// The font of the string. For a split string, it is the font of the first part, because each part can have a different font.
        /// </summary>
        internal XLFontFormatValue Font => _parts is null ? _font : GetParts()[0]._font;

        /// <summary>
        /// Did a split replace this string with its parts?
        /// </summary>
        internal bool IsSplit => _parts is not null;

        public IXLRichString SetBold()
        {
            Bold = true; return this;
        }

        public IXLRichString SetBold(Boolean value)
        {
            Bold = value; return this;
        }

        public IXLRichString SetItalic()
        {
            Italic = true; return this;
        }

        public IXLRichString SetItalic(Boolean value)
        {
            Italic = value; return this;
        }

        public IXLRichString SetUnderline()
        {
            Underline = XLFontUnderlineValues.Single; return this;
        }

        public IXLRichString SetUnderline(XLFontUnderlineValues value)
        {
            Underline = value; return this;
        }

        public IXLRichString SetStrikethrough()
        {
            Strikethrough = true; return this;
        }

        public IXLRichString SetStrikethrough(Boolean value)
        {
            Strikethrough = value; return this;
        }

        public IXLRichString SetVerticalAlignment(XLFontVerticalTextAlignmentValues value)
        {
            VerticalAlignment = value; return this;
        }

        public IXLRichString SetShadow()
        {
            Shadow = true; return this;
        }

        public IXLRichString SetShadow(Boolean value)
        {
            Shadow = value; return this;
        }

        public IXLRichString SetFontSize(Double value)
        {
            FontSize = value; return this;
        }

        public IXLRichString SetFontColor(XLColor value)
        {
            FontColor = value; return this;
        }

        public IXLRichString SetFontName(String value)
        {
            FontName = value; return this;
        }

        public IXLRichString SetFontFamilyNumbering(XLFontFamilyNumberingValues value)
        {
            FontFamilyNumbering = value; return this;
        }

        public IXLRichString SetFontCharSet(XLFontCharSet value)
        {
            FontCharSet = value; return this;
        }

        public IXLRichString SetFontScheme(XLFontScheme value)
        {
            FontScheme = value; return this;
        }

        public override bool Equals(object? obj) => Equals(obj as XLRichString);

        public Boolean Equals(IXLRichString? other) => Equals(other as XLRichString);

        public Boolean Equals(XLRichString? other)
        {
            if (other is null)
                return false;

            if (ReferenceEquals(this, other))
                return true;

            return Text == other.Text && Font.Equals(other.Font);
        }

        public override int GetHashCode()
        {
            // Since all properties of type are mutable, can't have different hashcode for any instance.
            // Don't ever use this class in a dictionary, e.g. SST.
            return 4; // Chosen by fair dice roll. Guaranteed to be random.
        }

        /// <summary>
        /// Set all properties of the font.
        /// </summary>
        internal void SetFont(XLFontFormatValue font) => ChangeFont(_ => font);

        /// <summary>
        /// Set all properties of the font of a string without parts. The caller must tell the owner about the change.
        /// </summary>
        internal void SetFontWithoutChange(XLFontFormatValue font)
        {
            Debug.Assert(_parts is null);
            _font = font;
        }

        /// <summary>
        /// Replace this string with two or three strings, if the part is not the whole string. The text and the formats stay
        /// the same, so this is not a change.
        /// </summary>
        /// <param name="start">The index of the first character of the part.</param>
        /// <param name="end">The index after the last character of the part.</param>
        /// <returns>The string of the part. It is this string, if the part is the whole string.</returns>
        internal XLRichString Split(int start, int end)
        {
            Debug.Assert(_parts is null && start <= end);
            if (start == 0 && end == _text.Length)
                return this;

            var part = CreatePart(start, end);
            var parts = new List<XLRichString>(3);
            if (start > 0)
                parts.Add(CreatePart(0, start));

            parts.Add(part);
            if (end < _text.Length)
                parts.Add(CreatePart(end, _text.Length));

            _parts = parts;
            return part;
        }

        /// <summary>
        /// Get the strings without a split that replaced this split string.
        /// </summary>
        internal List<XLRichString> GetParts()
        {
            Debug.Assert(_parts is not null);
            if (!_parts.Exists(static part => part.IsSplit))
                return _parts;

            // Many calls of Substring make a deep tree, so do not use a recursion.
            var parts = new List<XLRichString>();
            var remaining = new Stack<XLRichString>();
            remaining.Push(this);
            while (remaining.TryPop(out var next))
            {
                if (next._parts is null)
                {
                    parts.Add(next);
                    continue;
                }

                for (var i = next._parts.Count - 1; i >= 0; --i)
                    remaining.Push(next._parts[i]);
            }

            return _parts = parts;
        }

        private XLRichString CreatePart(int start, int end) => new(_text[start..end], _font, _withRichString, _styles, _onChange);

        private void ChangeFont(Func<XLFontFormatValue, XLFontFormatValue> modifyFont)
        {
            if (_parts is not null)
            {
                foreach (var part in GetParts())
                    part.ChangeFont(modifyFont);

                return;
            }

            Change(ref _font, _styles.GetRegisteredFontFormat(_font, modifyFont));
        }

        /// <summary>
        /// Set a field and use the change. If the owner refuses the change, for example because the text is too long, the
        /// field keeps its value.
        /// </summary>
        private void Change<TValue>(ref TValue field, TValue value)
        {
            var oldValue = field;
            field = value;
            try
            {
                _onChange?.Invoke(this);
            }
            catch
            {
                field = oldValue;
                throw;
            }
        }
    }
}
