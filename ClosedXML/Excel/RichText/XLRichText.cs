using System;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// An API object for manipulating rich text. Every time it is changed, it calls
    /// <see cref="OnContentChanged"/> to project changes back to the <see cref="SharedStringTable"/>.
    /// </summary>
    internal class XLRichText : XLFormattedText<IXLRichText>, IXLRichText
    {
        // Should be set as the last thing in ctor to prevent firing changes to immutable rich text during ctor
        private readonly XLCell? _cell;

        private readonly XLFontFormatValue _defaultFont;

        /// <summary>
        /// The content that this object read from the cell or wrote to it. <c>null</c>, if it did not do this. For an empty text
        /// of a table header, the cell has a name such as <c>Column1</c>, and this object stays empty.
        /// </summary>
        private XLImmutableRichText? _content;

        /// <summary>
        /// Copy ctor to return user modifiable rich text from an immutable rich text stored
        /// in the shared string table.
        /// </summary>
        internal XLRichText(XLCell cell, XLFontFormatValue defaultFont, XLImmutableRichText original)
            : base(defaultFont, cell.Worksheet.Workbook.Styles)
        {
            foreach (var originalRun in original.Runs)
            {
                var runText = original.GetRunText(originalRun);
                AddText(new XLRichString(runText, originalRun.Font, this, Styles, OnStringChanged));
            }

            var hasPhonetics = original.PhoneticRuns.Count > 0 || original.PhoneticsProperties.HasValue;
            if (hasPhonetics)
            {
                XLPhonetics phonetics;
                if (original.PhoneticsProperties.HasValue)
                {
                    var originalProps = original.PhoneticsProperties.Value;
                    phonetics = new XLPhonetics(originalProps.Font, defaultFont, Styles, OnContentChanged)
                    {
                        Type = originalProps.Type,
                        Alignment = originalProps.Alignment
                    };
                }
                else
                {
                    phonetics = new XLPhonetics(defaultFont, defaultFont, Styles, OnContentChanged);
                }

                foreach (var phoneticRun in original.PhoneticRuns)
                    phonetics.Add(phoneticRun.Text, phoneticRun.StartIndex, phoneticRun.EndIndex);

                Phonetics = phonetics;
            }

            // TODO Styles: Convert to a factory method. The cell is set at the end to avoid false change trigger. Refactor so it's not needed anymore
            _cell = cell;
            _defaultFont = defaultFont;
            _content = original;
        }

        internal XLRichText(XLCell cell, XLFontFormatValue defaultFont, String text)
            : this(cell, defaultFont)
        {
            AddText(new XLRichString(text, defaultFont, this, Styles, OnStringChanged));
        }

        internal XLRichText(XLCell cell, XLFontFormatValue defaultFont)
            : base(defaultFont, cell.Worksheet.Workbook.Styles)
        {
            _cell = cell;
            _defaultFont = defaultFont;
        }

        protected sealed override void OnContentChanged()
        {
            // The rich text is still being created
            if (_cell is null)
                return;

            if (_cell.IsInferiorMergedCell())
            {
                // The cell does not change, but a content that is not valid throws for each cell.
                XLCellValue.ThrowIfTooLong(XLImmutableRichText.Create(this).Text);
                return;
            }

            WriteContent(_cell);
        }

        /// <summary>
        /// Write the changed content to the cell.
        /// </summary>
        protected virtual void WriteContent(XLCell cell)
        {
            // Do not write over the change of a different object of the cell, or over the text that a sort put in the cell.
            if (cell.DataType != XLDataType.Text || !cell.HasRichText || !cell.RichText!.HasSameContent(_content, _defaultFont))
                throw new InvalidOperationException("The rich text isn't a content of a cell. The cell changed after the read of the rich text.");

            var content = XLImmutableRichText.Create(this);
            _content = cell.UpdateRichText(content);
        }

        /// <summary>
        /// Keep the current content as the one that this object read from the cell.
        /// </summary>
        protected void KeepContent() => _content = XLImmutableRichText.Create(this);

        /// <summary>
        /// Replace the value or the formula of the cell with this rich text.
        /// </summary>
        internal void ReplaceContent()
        {
            var content = XLImmutableRichText.Create(this);
            _content = _cell!.ReplaceWithRichText(content);
        }
    }
}
