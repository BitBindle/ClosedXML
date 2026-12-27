using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Formatting;
using ClosedXML.Parser;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace ClosedXML.Excel
{
    internal class XLConditionalFormat : IXLDxfContainer, IXLConditionalFormat, IXLAreaFormulas
    {
        private readonly XLWorksheet _worksheet;
        private sealed class NoRangeCfComparer : IEqualityComparer<XLConditionalFormat>
        {
            public bool Equals(XLConditionalFormat? xx, XLConditionalFormat? yy)
            {
                if (ReferenceEquals(xx, yy)) return true;
                if (ReferenceEquals(xx, null)) return false;
                if (ReferenceEquals(yy, null)) return false;
                if (xx.GetType() != yy.GetType()) return false;

                var xxValues = GetValues(xx);
                var yyValues = GetValues(yy);
                var xxFormulas = GetRelativeFormulas(xx);
                var yyFormulas = GetRelativeFormulas(yy);
                var xStyle = xx.FormatValue;
                var yStyle = yy.FormatValue;
                return Equals(xStyle, yStyle)
                    && xx.ConditionalFormatType == yy.ConditionalFormatType
                    && xx.TimePeriod == yy.TimePeriod
                    && xx.IconSetStyle == yy.IconSetStyle
                    && xx.Operator == yy.Operator
                    && xx.Bottom == yy.Bottom
                    && xx.Percent == yy.Percent
                    && xx.ReverseIconOrder == yy.ReverseIconOrder
                    && xx.StopIfTrue == yy.StopIfTrue
                    && xx.ShowIconOnly == yy.ShowIconOnly
                    && xx.ShowBarOnly == yy.ShowBarOnly
                    && xx.Gradient == yy.Gradient
                    && xx.DataBarOptions == yy.DataBarOptions
                    && xx.AverageOptions == yy.AverageOptions
                    && SetEquals(xxValues, yyValues)
                    && SetEquals(xxFormulas, yyFormulas)
                    && Equals(xx.Colors, yy.Colors)
                    && Equals(xx.ContentTypes, yy.ContentTypes)
                    && Equals(xx.IconSetOperators, yy.IconSetOperators);
            }

            public int GetHashCode(XLConditionalFormat obj)
            {
                var xx = obj;

                // Equal formats must have the same hash code. A dictionary contributes its count, because Equals
                // compares its items. The values and the formulas are sets, so their order must not change the hash.
                // A data bar or a color scale has no style.
                unchecked
                {
                    var hashCode = xx.FormatValue?.GetHashCode() ?? 0;
                    hashCode = (hashCode * 397) ^ xx.Colors.Count;
                    hashCode = (hashCode * 397) ^ xx.ContentTypes.Count;
                    hashCode = (hashCode * 397) ^ xx.IconSetOperators.Count;
                    hashCode = (hashCode * 397) ^ (int)xx.ConditionalFormatType;
                    hashCode = (hashCode * 397) ^ (int)xx.TimePeriod;
                    hashCode = (hashCode * 397) ^ (int)xx.IconSetStyle;
                    hashCode = (hashCode * 397) ^ (int)xx.Operator;
                    hashCode = (hashCode * 397) ^ xx.Bottom.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.Percent.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.ReverseIconOrder.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.ShowIconOnly.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.ShowBarOnly.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.Gradient.GetHashCode();
                    hashCode = (hashCode * 397) ^ xx.StopIfTrue.GetHashCode();
                    hashCode = (hashCode * 397) ^ GetSetHashCode(GetValues(xx));
                    hashCode = (hashCode * 397) ^ GetSetHashCode(GetRelativeFormulas(xx));
                    return hashCode;
                }
            }

            private static IEnumerable<string?> GetValues(XLConditionalFormat format)
            {
                return format.Values.Values.Where(v => v == null || !v.IsFormula).Select(v => v?.Value);
            }

            /// <returns>The formulas in R1C1 for the first cell, or null if the format has no areas.</returns>
            private static IEnumerable<string>? GetRelativeFormulas(XLConditionalFormat format)
            {
                if (format.Areas.Count == 0)
                    return null;

                return format.Values.Values.OfType<XLFormula>().Where(v => v.IsFormula).Select(formula => ((XLCell)format.Range.FirstCell()).GetFormulaR1C1(formula.Value));
            }

            private static int GetSetHashCode<T>(IEnumerable<T>? items)
            {
                var hashCode = 0;
                foreach (var item in (items ?? []).Distinct())
                    hashCode = unchecked(hashCode + (item?.GetHashCode() ?? 0));

                return hashCode;
            }

            private static bool SetEquals<T>(IEnumerable<T>? first, IEnumerable<T>? second)
            {
                // A format without areas has no formulas to compare. It is equal only to another format
                // without areas, so formats with areas and formats without areas are not merged.
                if (first is null || second is null)
                    return first is null && second is null;

                return new HashSet<T>(second, EqualityComparer<T>.Default)
                    .SetEquals(first);
            }

            private static bool Equals<TValue>(Dictionary<int, TValue> x, Dictionary<int, TValue> y)
            {
                if (x.Count != y.Count)
                    return false;
                if (x.Keys.Except(y.Keys).Any())
                    return false;
                if (y.Keys.Except(x.Keys).Any())
                    return false;
                var valueComparer = EqualityComparer<TValue>.Default;
                foreach (var pair in x)
                    if (!valueComparer.Equals(pair.Value, y[pair.Key]))
                        return false;

                return true;
            }
        }

        internal static IEqualityComparer<XLConditionalFormat> NoRangeComparer { get; } = new NoRangeCfComparer();

        /// <summary>
        /// Can ClosedXML read all formulas? A formula from a file can be invalid. It can't move to a different cell.
        /// </summary>
        internal bool HasOnlyValidFormulas()
        {
            try
            {
                foreach (var formula in Values.Values.OfType<XLFormula>().Where(v => v.IsFormula))
                    FormulaConverter.ToR1C1(formula.Value, 1, 1);

                return true;
            }
            catch (ParsingException)
            {
                return false;
            }
        }

        #region Constructors

        internal XLConditionalFormat(XLWorksheet worksheet, XLAreaList areaList)
        {
            _worksheet = worksheet;
            Id = Guid.NewGuid();
            Areas = areaList;
            Values = new XLDictionary<XLFormula?>();
            Colors = new XLDictionary<XLColor>();
            ContentTypes = new XLDictionary<XLCFContentType>();
            IconSetOperators = new XLDictionary<XLCFIconSetOperator>();
        }

        /// <summary>
        /// Copy ctor.
        /// </summary>
        internal XLConditionalFormat(XLWorksheet worksheet, XLConditionalFormat other, XLAreaList areaList)
            : this(worksheet, areaList)
        {
            var otherDxf = other.FormatValue;
            FormatValue = otherDxf is not null
                ? _worksheet.Workbook.Styles.GetRegisteredDxFormat(otherDxf, static x => x)
                : null;
            ConditionalFormatType = other.ConditionalFormatType;
            TimePeriod = other.TimePeriod;
            IconSetStyle = other.IconSetStyle;
            Operator = other.Operator;
            Bottom = other.Bottom;
            Percent = other.Percent;
            ReverseIconOrder = other.ReverseIconOrder;
            ShowIconOnly = other.ShowIconOnly;
            ShowBarOnly = other.ShowBarOnly;
            Gradient = other.Gradient;
            DataBarOptions = other.DataBarOptions;
            AverageOptions = other.AverageOptions;
            StopIfTrue = other.StopIfTrue;
            ExtensionElement = other.ExtensionElement;
            if (ExtensionElement is not null && worksheet == other._worksheet)
                ExtensionRuleId = other.ExtensionRuleId;

            var sourceAnchor = other.Areas[0].FirstPoint;
            var targetAnchor = Areas[0].FirstPoint;
            foreach (var (key, originalValue) in other.Values)
                Values.Add(key, originalValue is null ? null : new XLFormula(originalValue));

            if (worksheet.Workbook != other._worksheet.Workbook)
                ChangeFormulas(formula => new XLFormula(other._worksheet.Workbook.GetFormulaForCopy(formula.Value, worksheet.Workbook)) { IsFormula = true });
            MoveFormulas(sourceAnchor, targetAnchor);

            Colors = other.Colors.CopyDictionary();
            ContentTypes = other.ContentTypes.CopyDictionary();
            IconSetOperators = other.IconSetOperators.CopyDictionary();
        }

        #endregion Constructors

        public Guid Id { get; internal set; }

        /// <summary>
        /// The id of the rule in the file, for a rule of <see cref="XLExtensionRules"/>. The parts of a split rule have the same id
        /// until the save. A copy of a cell or of a sheet has no id until the save.
        /// </summary>
        internal string? ExtensionRuleId { get; set; }

        /// <summary>
        /// The element of the rule in the file, for a rule of <see cref="XLExtensionRules"/>. It has the properties of the rule
        /// for a copy. The areas, the formulas, the priority and the id of the element can be old.
        /// </summary>
        internal X14.ConditionalFormattingRule? ExtensionElement { get; init; }

        /// <summary>
        /// The largest priority number after a load. A rule of the sheet can have no priority in the file, and it is then the last rule.
        /// The copies of other rules can be after it.
        /// </summary>
        internal const int MaxLoadedPriority = 2_000_000_000;

        /// <summary>
        /// Priority of formatting rule. Lower values have higher priority than higher values.
        /// Minimum value is 1. It is basically used for ordering of CF during saving.
        /// </summary>
        internal Int32 Priority { get; set; }

        public XLDxfValue? FormatValue { get; set; }

        internal XLDxFormat Format => new(_worksheet.Workbook.Styles, this);

        public IXLStyle Style
        {
            get => Format;
            set => Format.SetStyle(value);
        }

        public XLDictionary<XLFormula?> Values { get; }

        /// <summary>
        /// Get a value of the <see cref="Values"/>. The value must not be null.
        /// </summary>
        internal XLFormula GetRequiredValue(int index)
        {
            return Values[index] ?? throw new InvalidOperationException($"The conditional format has no value at index {index}.");
        }

        public XLDictionary<XLColor> Colors { get; }

        public XLDictionary<XLCFContentType> ContentTypes { get; }

        public XLDictionary<XLCFIconSetOperator> IconSetOperators { get; }

        public IXLRange Range
        {
            get => _worksheet.Range(Areas[0]);
            set => Areas = XLAreaList.FromRange(_worksheet, value);
        }

        public IEnumerable<IXLRange> Ranges
        {
            get
            {
                var ranges = new XLRanges(_worksheet);
                foreach (var area in Areas)
                    ranges.Add(_worksheet.Range(area));

                return ranges;
            }
            set => Areas = XLAreaList.FromRanges(_worksheet, value);
        }

        public XLConditionalFormatType ConditionalFormatType { get; set; }

        public XLTimePeriod TimePeriod { get; set; }

        public XLIconSetStyle IconSetStyle { get; set; }

        public XLCFOperator Operator { get; set; }

        public Boolean Bottom { get; set; }

        public Boolean Percent { get; set; }

        public Boolean ReverseIconOrder { get; set; }

        public Boolean ShowIconOnly { get; set; }

        public Boolean ShowBarOnly { get; set; }

        public Boolean Gradient { get; set; } = true;

        /// <summary>
        /// The options of a data bar that only an Excel 2010 rule has. The record is immutable, so a copy can share it.
        /// </summary>
        internal XLCFDataBarOptions DataBarOptions { get; set; } = XLCFDataBarOptions.Default;

        /// <summary>
        /// The options of the type <see cref="XLConditionalFormatType.AboveAverage"/>. The API has no method to set them, but
        /// the save writes the options from the file.
        /// </summary>
        internal XLCFAverageOptions AverageOptions { get; set; } = XLCFAverageOptions.Default;

        public Boolean StopIfTrue { get; set; }

        internal XLAreaList Areas { get; set; }

        XLAreaList IXLAreaFormulas.Areas
        {
            get => Areas;
            set => Areas = value;
        }

        /// <inheritdoc/>
        public void MoveFormulas(Point origin, Point destination)
        {
            if (origin != destination)
                ChangeFormulas(formula => formula.GetAdjustedCopy(origin, destination));
        }

        /// <inheritdoc/>
        public void ModifyFormulas(string sheetName, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            ChangeFormulas(formula => SheetRangeEndVisitor.CanChange(refMod, formula.Value)
                ? new XLFormula(FormulaConverter.ModifyA1(formula.Value, sheetName, origin.Row, origin.Column, refMod)) { IsFormula = true }
                : formula);
        }

        /// <summary>
        /// Change the structured references and the defined names to the new names.
        /// </summary>
        internal void RenameReferences(XLReferenceRename rename, XLWorksheet sheet, Point origin)
        {
            ChangeFormulas(formula => new XLFormula(rename.Rename(formula.Value, sheet, origin)) { IsFormula = true });
        }

        /// <inheritdoc/>
        IReadOnlyList<string> IXLAreaFormulas.GetRelativeFormulas()
        {
            var origin = Areas[0].FirstPoint;
            return Values.Values.Where(value => value is { IsFormula: true }).Select(value => GetRelativeFormula(value!.Value)).ToList();

            string GetRelativeFormula(string formula)
            {
                try
                {
                    return FormulaConverter.ToR1C1(formula, origin.Row, origin.Column);
                }
                catch (ParsingException)
                {
                    // A loaded formula can be invalid.
                    return formula;
                }
            }
        }

        /// <inheritdoc/>
        IXLAreaFormulas IXLAreaFormulas.CreateCopy(XLAreaList areas)
        {
            // The save sorts by the priority, so the copy must have the same one.
            return new XLConditionalFormat(_worksheet, this, areas) { Priority = Priority };
        }

        private void ChangeFormulas(Func<XLFormula, XLFormula> change)
        {
            foreach (var (key, formula) in Values.ToList())
            {
                if (formula is not { IsFormula: true })
                    continue;

                try
                {
                    Values[key] = change(formula);
                }
                catch (ParsingException)
                {
                    // A loaded formula can be invalid. Keep it, so the change of the sheet does not stop in the middle.
                }
            }
        }

        public IXLConditionalFormat SetStopIfTrue()
        {
            return SetStopIfTrue(true);
        }

        public IXLConditionalFormat SetStopIfTrue(bool value)
        {
            this.StopIfTrue = value;
            return this;
        }

        public IXLConditionalFormat CopyTo(IXLWorksheet targetSheet)
        {
            if (targetSheet == Range?.Worksheet)
                throw new InvalidOperationException("Cannot copy conditional format to the worksheet it already belongs to.");
            var newCf = new XLConditionalFormat((XLWorksheet)targetSheet, this, Areas);
            targetSheet.ConditionalFormats.Add(newCf);
            return newCf;
        }

        public IXLStyle WhenIsBlank()
        {
            ConditionalFormatType = XLConditionalFormatType.IsBlank;
            return Style;
        }

        public IXLStyle WhenNotBlank()
        {
            ConditionalFormatType = XLConditionalFormatType.NotBlank;
            return Style;
        }

        public IXLStyle WhenIsError()
        {
            ConditionalFormatType = XLConditionalFormatType.IsError;
            return Style;
        }

        public IXLStyle WhenNotError()
        {
            ConditionalFormatType = XLConditionalFormatType.NotError;
            return Style;
        }

        public IXLStyle WhenDateIs(XLTimePeriod timePeriod)
        {
            TimePeriod = timePeriod;
            ConditionalFormatType = XLConditionalFormatType.TimePeriod;
            return Style;
        }

        public IXLStyle WhenContains(String value)
        {
            Values.Initialize(XLFormula.Text(value));
            ConditionalFormatType = XLConditionalFormatType.ContainsText;
            Operator = XLCFOperator.Contains;
            return Style;
        }

        public IXLStyle WhenNotContains(String value)
        {
            Values.Initialize(XLFormula.Text(value));
            ConditionalFormatType = XLConditionalFormatType.NotContainsText;
            Operator = XLCFOperator.NotContains;
            return Style;
        }

        public IXLStyle WhenStartsWith(String value)
        {
            Values.Initialize(XLFormula.Text(value));
            ConditionalFormatType = XLConditionalFormatType.StartsWith;
            Operator = XLCFOperator.StartsWith;
            return Style;
        }

        public IXLStyle WhenEndsWith(String value)
        {
            Values.Initialize(XLFormula.Text(value));
            ConditionalFormatType = XLConditionalFormatType.EndsWith;
            Operator = XLCFOperator.EndsWith;
            return Style;
        }

        public IXLStyle WhenEquals(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.Equal;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenNotEquals(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.NotEqual;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenGreaterThan(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.GreaterThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenLessThan(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.LessThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenEqualOrGreaterThan(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.EqualOrGreaterThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenEqualOrLessThan(String value)
        {
            Values.Initialize(new XLFormula { Value = value });
            Operator = XLCFOperator.EqualOrLessThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenBetween(String minValue, String maxValue)
        {
            Values.Initialize(new XLFormula { Value = minValue });
            Values.Add(new XLFormula { Value = maxValue });
            Operator = XLCFOperator.Between;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenNotBetween(String minValue, String maxValue)
        {
            Values.Initialize(new XLFormula { Value = minValue });
            Values.Add(new XLFormula { Value = maxValue });
            Operator = XLCFOperator.NotBetween;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenEquals(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.Equal;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenNotEquals(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.NotEqual;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenGreaterThan(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.GreaterThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenLessThan(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.LessThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenEqualOrGreaterThan(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.EqualOrGreaterThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenEqualOrLessThan(Double value)
        {
            Values.Initialize(new XLFormula(value));
            Operator = XLCFOperator.EqualOrLessThan;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenBetween(Double minValue, Double maxValue)
        {
            Values.Initialize(new XLFormula(minValue));
            Values.Add(new XLFormula(maxValue));
            Operator = XLCFOperator.Between;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenNotBetween(Double minValue, Double maxValue)
        {
            Values.Initialize(new XLFormula(minValue));
            Values.Add(new XLFormula(maxValue));
            Operator = XLCFOperator.NotBetween;
            ConditionalFormatType = XLConditionalFormatType.CellIs;
            return Style;
        }

        public IXLStyle WhenIsDuplicate()
        {
            ConditionalFormatType = XLConditionalFormatType.IsDuplicate;
            return Style;
        }

        public IXLStyle WhenIsUnique()
        {
            ConditionalFormatType = XLConditionalFormatType.IsUnique;
            return Style;
        }

        public IXLStyle WhenIsTrue(String formula)
        {
            String f = formula.TrimStart()[0] == '=' ? formula : "=" + formula;
            Values.Initialize(new XLFormula { Value = f });
            ConditionalFormatType = XLConditionalFormatType.Expression;
            return Style;
        }

        public IXLStyle WhenIsTop(Int32 value, XLTopBottomType topBottomType = XLTopBottomType.Items)
        {
            Values.Initialize(new XLFormula(value));
            Percent = topBottomType == XLTopBottomType.Percent;
            ConditionalFormatType = XLConditionalFormatType.Top10;
            Bottom = false;
            return Style;
        }

        public IXLStyle WhenIsBottom(Int32 value, XLTopBottomType topBottomType = XLTopBottomType.Items)
        {
            Values.Initialize(new XLFormula(value));
            Percent = topBottomType == XLTopBottomType.Percent;
            ConditionalFormatType = XLConditionalFormatType.Top10;
            Bottom = true;
            return Style;
        }

        public IXLCFColorScaleMin ColorScale()
        {
            ConditionalFormatType = XLConditionalFormatType.ColorScale;
            return new XLCFColorScaleMin(this);
        }

        public IXLCFDataBarMin DataBar(XLColor color, Boolean showBarOnly = false)
        {
            Colors.Initialize(color);
            return DataBar(showBarOnly);
        }

        public IXLCFDataBarMin DataBar(XLColor positiveColor, XLColor negativeColor, Boolean showBarOnly = false)
        {
            Colors.Initialize(positiveColor);
            Colors.Add(negativeColor);
            return DataBar(showBarOnly);
        }

        private IXLCFDataBarMin DataBar(Boolean showBarOnly)
        {
            ShowBarOnly = showBarOnly;
            Gradient = true;
            ConditionalFormatType = XLConditionalFormatType.DataBar;

            // The caller sets new thresholds, so the thresholds from the file are not valid any more.
            DataBarOptions = DataBarOptions with { AutomaticMinimum = null, AutomaticMaximum = null };
            return new XLCFDataBarMin(this);
        }

        public IXLCFIconSet IconSet(XLIconSetStyle iconSetStyle, Boolean reverseIconOrder = false, Boolean showIconOnly = false)
        {
            IconSetOperators.Clear();
            Values.Clear();
            ContentTypes.Clear();
            ConditionalFormatType = XLConditionalFormatType.IconSet;
            IconSetStyle = iconSetStyle;
            ReverseIconOrder = reverseIconOrder;
            ShowIconOnly = showIconOnly;
            return new XLCFIconSet(this);
        }
    }
}
