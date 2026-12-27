using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    internal class XLDataValidation : IXLDataValidation, IXLAreaFormulas
    {
        private readonly XLWorksheet _worksheet;

        internal XLDataValidation(XLWorksheet worksheet)
        {
            _worksheet = worksheet;
            Initialize();
        }

        /// <summary>
        /// Create a copy of a data validation for other cells. The relative references of the formulas move
        /// with the cells. The copy does not belong to the <paramref name="worksheet"/> yet.
        /// </summary>
        /// <param name="worksheet">The sheet of the copy.</param>
        /// <param name="original">The copied data validation. It must have an area.</param>
        /// <param name="areas">The cells of the copy.</param>
        internal XLDataValidation(XLWorksheet worksheet, XLDataValidation original, XLAreaList areas)
            : this(worksheet)
        {
            Areas = areas;
            CopyFrom(original);
            MoveFormulas(original.Areas[0].FirstPoint, areas[0].FirstPoint);
        }

        internal XLWorksheet Worksheet => _worksheet;

        internal XLAreaList Areas { get; set; } = XLAreaList.Empty;

        XLAreaList IXLAreaFormulas.Areas
        {
            get => Areas;
            set => Areas = value;
        }

        public void Clear()
        {
            Initialize();
        }

        /// <summary>
        /// Copy the settings and the texts of the formulas. The method does not change the areas.
        /// </summary>
        internal void CopyFrom(IXLDataValidation dataValidation)
        {
            if (dataValidation == this) return;

            IgnoreBlanks = dataValidation.IgnoreBlanks;
            InCellDropdown = dataValidation.InCellDropdown;
            ShowErrorMessage = dataValidation.ShowErrorMessage;
            ShowInputMessage = dataValidation.ShowInputMessage;
            InputTitle = dataValidation.InputTitle;
            InputMessage = dataValidation.InputMessage;
            ErrorTitle = dataValidation.ErrorTitle;
            ErrorMessage = dataValidation.ErrorMessage;
            ErrorStyle = dataValidation.ErrorStyle;
            AllowedValues = dataValidation.AllowedValues;
            Operator = dataValidation.Operator;

            // A moved formula can be longer than the limit of the setter, so set the fields.
            minValue = GetFormula(dataValidation.MinValue);
            maxValue = GetFormula(dataValidation.MaxValue);

            string GetFormula(string formula)
            {
                return dataValidation is XLDataValidation source
                    ? source.Worksheet.Workbook.GetFormulaForCopy(formula, Worksheet.Workbook)
                    : formula;
            }
        }

        /// <inheritdoc/>
        public void MoveFormulas(Point origin, Point destination)
        {
            if (origin == destination)
                return;

            // The formula can become longer than the limit of the setter, so set the fields.
            minValue = MoveFormula(minValue, origin, destination);
            maxValue = MoveFormula(maxValue, origin, destination);
        }

        /// <inheritdoc/>
        public void ModifyFormulas(string sheetName, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            minValue = ModifyFormula(minValue, sheetName, origin, refMod);
            maxValue = ModifyFormula(maxValue, sheetName, origin, refMod);
        }

        /// <summary>
        /// Change the structured references and the defined names to the new names.
        /// </summary>
        internal void RenameReferences(XLReferenceRename rename)
        {
            // The formula can become longer than the limit of the setter, so set the fields.
            var origin = Areas.Count > 0 ? Areas[0].FirstPoint : new Point(1, 1);
            minValue = RenameFormula(minValue);
            maxValue = RenameFormula(maxValue);

            string RenameFormula(string formula)
            {
                // A user can write the formula with an equal sign. The parser does not accept it.
                var formulaA1 = formula.TrimFormulaEqual();
                var renamedFormula = rename.Rename(formulaA1, _worksheet, origin);
                return renamedFormula == formulaA1 ? formula : renamedFormula;
            }
        }

        /// <summary>
        /// Get the formulas in the R1C1 notation. Two data validations with the same texts do the same check, although
        /// they have different cells.
        /// </summary>
        internal (string MinValue, string MaxValue) GetFormulasR1C1()
        {
            if (Areas.Count == 0)
                return (minValue, maxValue);

            var origin = Areas[0].FirstPoint;
            return (
                ConvertToR1C1(minValue, origin) ?? minValue,
                ConvertToR1C1(maxValue, origin) ?? maxValue);
        }

        /// <inheritdoc/>
        IReadOnlyList<string> IXLAreaFormulas.GetRelativeFormulas()
        {
            var formulas = GetFormulasR1C1();
            return [formulas.MinValue, formulas.MaxValue];
        }

        /// <inheritdoc/>
        IXLAreaFormulas IXLAreaFormulas.CreateCopy(XLAreaList areas)
        {
            return new XLDataValidation(_worksheet, this, areas);
        }

        /// <summary>
        /// Set the formulas from a file. The limit of the setters is only for a formula of the user, because a change of
        /// the sheet can make a formula longer.
        /// </summary>
        internal void SetLoadedFormulas(string? formula1, string? formula2)
        {
            minValue = formula1 ?? minValue;
            maxValue = formula2 ?? maxValue;
        }

        private static string MoveFormula(string formula, Point origin, Point destination)
        {
            // A user can write the formula with an equal sign. The parser does not accept it.
            var text = formula.Trim();
            var formulaStart = text.StartsWith('=') ? 1 : 0;
            if (text.Length == formulaStart)
                return formula;

            try
            {
                return text[..formulaStart] + MovedFormulaVisitor.Move(text[formulaStart..], origin, destination);
            }
            catch (ParsingException)
            {
                // The value can be a text that is not a formula.
                return formula;
            }
        }

        /// <summary>
        /// Convert a formula to the R1C1 notation. The result is null when the value is not a formula.
        /// </summary>
        private static string? ConvertToR1C1(string formula, Point cell)
        {
            formula = formula.Trim();
            if (formula is "" or "=")
                return null;

            try
            {
                return XLCellFormula.GetFormula(formula, FormulaConversionType.A1ToR1C1, cell);
            }
            catch (ParsingException)
            {
                // The value can be a text that is not a formula.
                return null;
            }
        }

        private static string ModifyFormula(string formula, string sheetName, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            // A user can write the formula with an equal sign. It is not a part of the formula.
            var formulaStart = formula.Length - formula.AsSpan().TrimStart().Length;
            if (formulaStart < formula.Length && formula[formulaStart] == '=')
                formulaStart++;

            var formulaA1 = formula[formulaStart..].Trim();
            if (formulaA1.Length == 0 || !SheetRangeEndVisitor.CanChange(refMod, formulaA1))
                return formula;

            try
            {
                var modified = FormulaConverter.ModifyA1(formulaA1, sheetName, origin.Row, origin.Column, refMod);
                return modified == formulaA1 ? formula : formula[..formulaStart] + modified;
            }
            catch (ParsingException)
            {
                // The value can be a text that is not a formula. Keep it.
                return formula;
            }
        }

        public Boolean IsDirty()
        {
            return
                AllowedValues != XLAllowedValues.AnyValue
                || (ShowInputMessage &&
                   (!String.IsNullOrWhiteSpace(InputTitle) || !String.IsNullOrWhiteSpace(InputMessage)))
                || (ShowErrorMessage &&
                   (!String.IsNullOrWhiteSpace(ErrorTitle) || !String.IsNullOrWhiteSpace(ErrorMessage)));
        }

        [MemberNotNull(nameof(minValue), nameof(maxValue), nameof(InputTitle), nameof(InputMessage), nameof(ErrorTitle), nameof(ErrorMessage))]
        private void Initialize()
        {
            AllowedValues = XLAllowedValues.AnyValue;
            IgnoreBlanks = true;
            ShowErrorMessage = true;
            ShowInputMessage = true;
            InCellDropdown = true;
            InputTitle = String.Empty;
            InputMessage = String.Empty;
            ErrorTitle = String.Empty;
            ErrorMessage = String.Empty;
            ErrorStyle = XLErrorStyle.Stop;
            Operator = XLOperator.Between;
            Value = String.Empty;
            minValue = String.Empty;
            maxValue = String.Empty;
        }

        #region IXLDataValidation Members

        private String maxValue;
        private String minValue;
        public XLAllowedValues AllowedValues { get; set; }

        public XLDateCriteria Date
        {
            get
            {
                AllowedValues = XLAllowedValues.Date;
                return new XLDateCriteria(this);
            }
        }

        public XLDecimalCriteria Decimal
        {
            get
            {
                AllowedValues = XLAllowedValues.Decimal;
                return new XLDecimalCriteria(this);
            }
        }

        public String ErrorMessage { get; set; }
        public XLErrorStyle ErrorStyle { get; set; }
        public String ErrorTitle { get; set; }
        public Boolean IgnoreBlanks { get; set; }
        public Boolean InCellDropdown { get; set; }
        public String InputMessage { get; set; }
        public String InputTitle { get; set; }
        public String MaxValue { get => maxValue; set { Validate(value); maxValue = value; } }
        public String MinValue { get => minValue; set { Validate(value); minValue = value; } }
        public XLOperator Operator { get; set; }

        public IEnumerable<IXLRange> Ranges
        {
            get
            {
                var ranges = new XLRanges(Worksheet);
                foreach (var area in Areas)
                {
                    var range = _worksheet.Range(XLRangeAddress.FromSheetRange(_worksheet, area));
                    ranges.Add(range);
                }

                return ranges;
            }
        }

        public Boolean ShowErrorMessage { get; set; }

        public Boolean ShowInputMessage { get; set; }

        public XLTextLengthCriteria TextLength
        {
            get
            {
                AllowedValues = XLAllowedValues.TextLength;
                return new XLTextLengthCriteria(this);
            }
        }

        public XLTimeCriteria Time
        {
            get
            {
                AllowedValues = XLAllowedValues.Time;
                return new XLTimeCriteria(this);
            }
        }

        public String Value
        {
            get { return MinValue; }
            set { MinValue = value; }
        }

        public XLWholeNumberCriteria WholeNumber
        {
            get
            {
                AllowedValues = XLAllowedValues.WholeNumber;
                return new XLWholeNumberCriteria(this);
            }
        }

        /// <summary>
        /// Add a range to the collection of ranges this rule applies to.
        /// If the specified range does not belong to the worksheet of the data validation
        /// rule it is transferred to the target worksheet.
        /// </summary>
        /// <param name="range">A range to add.</param>
        public void AddRange(IXLRange range)
        {
            if (range == null)
                throw new ArgumentNullException(nameof(range));

            // Do not add area if the DV has been detached (e.g. a delete of its areas).
            var isDetached = !_worksheet.DataValidations.Contains(this);
            if (isDetached)
                return;

            // Ignore sheet of a range
            var area = Area.FromRangeAddress(range.RangeAddress);
            _worksheet.DataValidations.AddArea(this, area);
        }

        /// <summary>
        /// Add a collection of ranges to the collection of ranges this rule applies to.
        /// Ranges that do not belong to the worksheet of the data validation
        /// rule are transferred to the target worksheet.
        /// </summary>
        /// <param name="ranges">Ranges to add.</param>
        public void AddRanges(IEnumerable<IXLRange> ranges)
        {
            ranges = ranges ?? Enumerable.Empty<IXLRange>();

            foreach (var range in ranges)
            {
                AddRange(range);
            }
        }

        /// <summary>
        /// Detach data validation rule of all ranges it applies to.
        /// </summary>
        public void ClearRanges()
        {
            Areas = XLAreaList.Empty;
        }

        public void Custom(String customValidation)
        {
            AllowedValues = XLAllowedValues.Custom;
            Value = customValidation;
        }

        public void List(String list)
        {
            List(list, true);
        }

        public void List(String list, Boolean inCellDropdown)
        {
            AllowedValues = XLAllowedValues.List;
            InCellDropdown = inCellDropdown;
            Value = list;
        }

        public void List(IXLRange range)
        {
            List(range, true);
        }

        public void List(IXLRange range, Boolean inCellDropdown)
        {
            List(range.RangeAddress.ToStringFixed(XLReferenceStyle.A1, true), inCellDropdown);
        }

        /// <summary>
        /// Remove the specified range from the collection of range this rule applies to.
        /// </summary>
        /// <param name="range">A range to remove.</param>
        public bool RemoveRange(IXLRange range)
        {
            if (range == null)
                return false;

            var areaToDelete = SheetArea.From(range).Area;
            var originalAreas = Areas;
            this.SetAreas(Areas.Without(areaToDelete));
            var deleted = originalAreas.Count > Areas.Count;
            return deleted;
        }

        #endregion IXLDataValidation Members

        private void Validate(String value)
        {
            if (value.Length > 255)
                throw new ArgumentOutOfRangeException(nameof(value), "The maximum allowed length of the value is 255 characters.");
        }
    }
}
