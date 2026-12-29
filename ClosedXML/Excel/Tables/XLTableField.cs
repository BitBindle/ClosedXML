using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Excel.Formatting;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    [DebuggerDisplay("{Name}")]
    internal class XLTableField : IXLTableField
    {
        internal XLTotalsRowFunction totalsRowFunction;
        internal String? totalsRowLabel;
        private readonly XLTable table;

        private IXLRangeColumn? _column;
        private Int32 index;
        private String name;

        public XLTableField(XLTable table, String name)
        {
            this.table = table;
            this.name = name;
        }

        /// <summary>
        /// The id of the column in the table part. A slicer refers to it. The value is null, until a load or a save
        /// sets it.
        /// </summary>
        internal UInt32? Id { get; set; }

        public IXLRangeColumn Column
        {
            get
            {
                // An insert or a delete of cells in only a part of the table changes the address of the column, but not the table.
                if (_column == null || (table.RangeAddress.IsValid && Index < table.ColumnCount() && !IsColumnOfField(_column)))
                {
                    _column = table.AsRange().Column(this.Index + 1);
                }
                return _column;
            }
        }

        private bool IsColumnOfField(IXLRangeColumn column)
        {
            var area = table.Area;
            var columnNumber = area.LeftColumn + Index;
            return column.RangeAddress.IsValid &&
                   Area.FromRangeAddress(column.RangeAddress).Equals(new Area(area.TopRow, columnNumber, area.BottomRow, columnNumber));
        }

        /// <summary>
        /// Forgets the cached column. The next read of <see cref="Column"/> gets the column again.
        /// </summary>
        internal void InvalidateColumn()
        {
            _column = null;
        }

        public IXLCells DataCells
        {
            get
            {
                return Column.Cells(c =>
                {
                    if (table.ShowHeaderRow && c.Equals(HeaderCell))
                        return false;
                    if (table.ShowTotalsRow && c.Equals(TotalsCell))
                        return false;
                    return true;
                });
            }
        }

        public IXLCell? HeaderCell
        {
            get
            {
                if (!table.ShowHeaderRow)
                    return null;

                return Column.FirstCell();
            }
        }

        public Int32 Index
        {
            get { return index; }
            internal set
            {
                if (index == value) return;
                index = value;
                _column = null;
            }
        }

        /// <summary>
        /// The name after the last read of the header row. It can be different from the header cell after a calculation. The
        /// table uses it to find the field, because a read of <see cref="Name"/> can change the names of all fields.
        /// </summary>
        internal String LastReadName => name;

        public String Name
        {
            get
            {
                table.ReadChangedFieldNames();
                return name;
            }
            set
            {
                // A cell does not keep the quote prefix of a text. The table, the cell and the formulas use the same name.
                var newName = XLTable.GetHeaderText(value);

                // A calculation of a header formula could replace the name again, so the name also replaces an equal result.
                if (Name == newName && !HasHeaderFormula()) return;

                if (newName.Length == 0)
                    throw new ArgumentException("The name of a field must have at least one character.", nameof(value));

                // The table can have new columns before this field. The read of the names updates the index.
                _ = table.FieldNames;

                // The conversion throws for a text that is too long. The rename throws for the name of another field.
                // Thus both are before the change of the cell.
                XLCellValue cellValue = value;

                // A table that lost all its cells has no header cell and no totals cell. If the new name needs a cell, these reads
                // throw before the rename.
                var headerCell = table.ShowHeaderRow ? (XLCell)table.ShownHeadersRow(false).Cell(Index + 1) : null;
                if (table.ShowTotalsRow && HasTotalWithFunction)
                    _ = table.ShownTotalsRow().Cell(Index + 1);

                var oldName = name;
                table.RenameField(oldName, newName);
                headerCell?.SetValue(cellValue, setTableHeader: false, checkMergedRanges: true);
                SetNameFromCell(newName);
                table.RenameFieldsInFormulas([(this, oldName)]);
            }
        }

        internal bool HasHeaderFormula()
        {
            return table.ShowHeaderRow && XLTable.IsCalculated((XLCell)table.ShownHeadersRow(false).Cell(Index + 1));
        }

        /// <summary>
        /// Sets the name when the header cell and the table already have it.
        /// </summary>
        /// <param name="newName">The new name.</param>
        /// <param name="hasTotalsCell">Does the totals cell have the total? If not, the field keeps its total.</param>
        internal void SetNameFromCell(string newName, bool hasTotalsCell = true)
        {
            // Do not write the old function over a cell that a removed table does not know.
            if (table.ShowTotalsRow && hasTotalsCell && table.RangeAddress.IsValid)
                ReadTotalFromCell();

            name = newName;

            // The formula of the total refers to the name.
            UpdateTableFieldTotalsRowFormula();
        }

        /// <summary>
        /// Sets the name from a new result of a header formula. The change of all formulas also puts the name in the total. If a
        /// reference cannot have the old or the new name, only the function gives the formula of the total.
        /// </summary>
        internal void SetNameAfterCalculation(string newName)
        {
            var keepsReferences = ColumnReferenceVisitor.CanReferTo(name) && ColumnReferenceVisitor.CanReferTo(newName);
            name = newName;
            if (!keepsReferences)
                UpdateTableFieldTotalsRowFormula();
        }

        public IXLTable Table { get { return table; } }

        internal XLTable OwnerTable => table;

        /// <summary>
        /// The first data cell of the column. If the table has no data row, it is the cell of the first new row.
        /// </summary>
        internal Point FirstDataPoint
        {
            get
            {
                var area = table.Area;
                return new Point(table.ShowHeaderRow ? area.TopRow + 1 : area.TopRow, area.LeftColumn + Index);
            }
        }

        /// <summary>
        /// The formula of the column from the file, from the source of a copy or from the user. It is <c>null</c> if the save
        /// takes the formula from the cells. An insert of new data also puts the formula of the cells here for a short time.
        /// </summary>
        internal XLCalculatedColumnFormula? CalculatedColumnFormula { get; set; }

        public IXLCell? TotalsCell
        {
            get
            {
                if (!table.ShowTotalsRow)
                    return null;

                return Column.LastCell();
            }
        }

        public String TotalsRowFormulaA1
        {
            get { return table.ShownTotalsRow().Cell(Index + 1).FormulaA1; }
            set { SetTotalsRowFormula(value, isR1C1: false); }
        }

        public String TotalsRowFormulaR1C1
        {
            get { return table.ShownTotalsRow().Cell(Index + 1).FormulaR1C1; }
            set { SetTotalsRowFormula(value, isR1C1: true); }
        }

        private void SetTotalsRowFormula(String? value, bool isR1C1)
        {
            // The conversion can throw, so it is before the first change. A merged cell that is not the first cell gets no formula.
            var cell = (XLCell)table.ShownTotalsRow().Cell(Index + 1);
            var formula = cell.IsInferiorMergedCell() ? null : cell.CreateFormula(value, isR1C1);
            totalsRowFunction = formula is null ? XLTotalsRowFunction.None : XLTotalsRowFunction.Custom;
            totalsRowLabel = null;

            // A cell without a formula keeps its last result, and this result would become a label.
            if (formula is null)
                cell.SetValue(Blank.Value, setTableHeader: false, checkMergedRanges: true);
            else
                cell.WriteFormula(formula);
        }

        /// <summary>
        /// Set the formula of the table part. The cell keeps its formula if the text is the same, because the table
        /// part doesn't have the type and the value of the formula.
        /// </summary>
        internal void LoadTotalsRowFormula(string formula)
        {
            totalsRowFunction = XLTotalsRowFunction.Custom;
            totalsRowLabel = null;
            if (TotalsCell is { } cell && cell.FormulaA1 != formula)
                ((XLCell)cell).WriteFormulaA1(formula);
        }

        public XLTotalsRowFunction TotalsRowFunction
        {
            get { return totalsRowFunction; }
            set
            {
                if (!Enum.IsDefined(value))
                    throw new ArgumentOutOfRangeException(nameof(value), value, "The value is not a function of a totals row.");

                // The formula of the total refers to the name.
                table.ReadChangedFieldNames();

                // A table that lost all its cells has no totals cell. If the function needs the cell, this read throws before the change.
                var needsCell = table.RangeAddress.IsValid || value is not (XLTotalsRowFunction.None or XLTotalsRowFunction.Custom);
                var cell = table.ShowTotalsRow && needsCell ? (XLCell)table.ShownTotalsRow().Cell(Index + 1) : null;
                LoadTotalsRowFunction(value);

                // In Excel, a totals cell without a function also has no formula.
                if (value == XLTotalsRowFunction.None && cell is { HasFormula: true })
                    cell.SetValue(Blank.Value, setTableHeader: false, checkMergedRanges: true);
            }
        }

        /// <summary>
        /// Set the function of the table part. The method does not read the header row, because the other fields do not have
        /// their totals yet.
        /// </summary>
        internal void LoadTotalsRowFunction(XLTotalsRowFunction value)
        {
            // A new function does not get the attributes of the formula that it replaces.
            if (totalsRowFunction != value)
                _removedFormulaOfFunction = null;

            totalsRowFunction = value;

            // The totals cell has a label or a formula, not both.
            if (value != XLTotalsRowFunction.None)
                totalsRowLabel = null;

            UpdateTableFieldTotalsRowFormula();
        }

        public String? TotalsRowLabel
        {
            get { return totalsRowLabel; }
            set
            {
                var totalsRow = table.ShownTotalsRow();

                // The conversion throws for a text that is too long, so it is before the first change.
                XLCellValue cellValue = value;
                totalsRowFunction = XLTotalsRowFunction.None;
                ((XLCell)totalsRow.Cell(Index + 1)).SetValue(cellValue, setTableHeader: false, checkMergedRanges: true);
                totalsRowLabel = value;
            }
        }

        /// <summary>
        /// Set the label of the table part. The cell keeps its content if the text is the same, because it can have a rich text.
        /// </summary>
        internal void LoadTotalsRowLabel(string label)
        {
            if (TotalsCell is { HasFormula: false } cell && cell.CachedValue.Equals(label))
                SetTotalsRowLabelFromCell(label);
            else
                SetTotalsRowLabelText(label);
        }

        /// <summary>
        /// Set the label to the text of a cell and write the text to the totals cell. The text keeps a <c>'</c> at its start.
        /// </summary>
        internal void SetTotalsRowLabelText(string text)
        {
            totalsRowFunction = XLTotalsRowFunction.None;
            totalsRowLabel = GetLabelOfText(text);
            WriteLabelTo((XLCell)table.ShownTotalsRow().Cell(Index + 1), setTableHeader: false);
        }

        /// <summary>
        /// Write the label to a cell of the totals row. The label of the longest text of a cell can have a second <c>'</c>, and
        /// is then too long for a value.
        /// </summary>
        internal void WriteLabelTo(XLCell cell, bool setTableHeader)
        {
            var label = totalsRowLabel ?? string.Empty;
            if (label.StartsWith("''", StringComparison.Ordinal))
                cell.SetContent(label[1..], setTableHeader, checkMergedRanges: true);
            else
                cell.SetValue(label, setTableHeader, checkMergedRanges: true);
        }

        /// <summary>
        /// Set the label to the text that the totals cell already has.
        /// </summary>
        internal void SetTotalsRowLabelFromCell(string text)
        {
            totalsRowFunction = XLTotalsRowFunction.None;

            // Keep the label of the user, for example with a quote prefix, if the cell already shows it.
            if (text == GetTextWithoutPrefix(totalsRowLabel ?? string.Empty))
                return;

            totalsRowLabel = GetLabelOfText(text);
        }

        /// <summary>
        /// Get the label for the text of a cell. A label has a quote prefix, if its text starts with a quote.
        /// </summary>
        private static string GetLabelOfText(string text) => text.StartsWith('\'') ? "'" + text : text;

        /// <summary>
        /// The text of the label in the cell, or <c>null</c> without a label. The value of a cell does not have the quote
        /// prefix of the label.
        /// </summary>
        internal string? TotalsRowLabelText
        {
            get
            {
                if (string.IsNullOrWhiteSpace(totalsRowLabel))
                    return null;

                return GetTextWithoutPrefix(totalsRowLabel);
            }
        }

        private static string GetTextWithoutPrefix(string label) => label.StartsWith('\'') ? label[1..] : label;

        /// <summary>
        /// Gets the label for the file. Excel repairs a workbook that has a label in the table part and a different
        /// content in the totals cell. Thus the method returns <c>null</c> when the cell does not have the label.
        /// </summary>
        internal string? GetLabelOfTotalsCell()
        {
            if (TotalsRowLabelText is not { } cellText || !table.ShowTotalsRow)
                return null;

            var cell = table.ShownTotalsRow().Cell(Index + 1);
            return !cell.HasFormula && cell.CachedValue.Equals(cellText) ? cellText : null;
        }

        /// <summary>
        /// Is the total the formula of a function? The formula always uses the column of the field.
        /// </summary>
        internal bool HasTotalWithFunction => totalsRowFunction is not (XLTotalsRowFunction.None or XLTotalsRowFunction.Custom);

        /// <summary>
        /// Does the totals cell have the formula of the function with the last read name? The user can replace the total of a
        /// removed table, and the table does not see this change.
        /// </summary>
        internal bool HasFormulaOfFunction()
        {
            return HasTotalWithFunction &&
                   table.ShownTotalsRow().Cell(Index + 1) is { HasFormula: true } cell &&
                   GetFunctionOfFormula(cell.FormulaA1, string.Empty, table.NameInTotals) == totalsRowFunction;
        }

        /// <summary>
        /// Keeps the formula of the user, because the table deletes the totals cell.
        /// </summary>
        internal void KeepTotalsRowFormula() => HiddenTotalsRowFormula = ReadFormulaOfRemovedTotal();

        /// <summary>
        /// Read the formula of the totals cell. Call the method before the table removes the cell or its formula.
        /// </summary>
        /// <returns>The custom formula, or <c>null</c> if the total has no custom formula.</returns>
        internal XLHiddenTotalsRowFormula? ReadFormulaOfRemovedTotal()
        {
            _removedFormulaOfFunction = null;

            // A table that lost all its cells has no totals cell.
            if (totalsRowFunction == XLTotalsRowFunction.None || !table.RangeAddress.IsValid)
                return null;

            var cell = (XLCell)table.ShownTotalsRow().Cell(Index + 1);
            if (HasTotalWithFunction)
                _removedFormulaOfFunction = cell.Formula;

            return totalsRowFunction == XLTotalsRowFunction.Custom ? XLHiddenTotalsRowFormula.Create(table, cell) : null;
        }

        /// <summary>
        /// The formula of a total with a function, while the sheet does not have the totals cell. It gives the type and the
        /// attributes of the new formula. The function gives the text, because the name of the column can change.
        /// </summary>
        private XLCellFormula? _removedFormulaOfFunction;

        /// <summary>
        /// The custom formula of the user while the sheet does not have the totals cell.
        /// </summary>
        internal XLHiddenTotalsRowFormula? HiddenTotalsRowFormula { get; private set; }

        internal void CopyTotalsRowFrom(XLTableField field)
        {
            totalsRowLabel = field.totalsRowLabel;
            totalsRowFunction = field.totalsRowFunction;
            HiddenTotalsRowFormula = field.HiddenTotalsRowFormula?.CopyTo(table);
            _removedFormulaOfFunction = field._removedFormulaOfFunction;
        }

        /// <summary>
        /// Writes the label or the formula to the new totals cell.
        /// </summary>
        internal void RestoreTotalsCell()
        {
            if (!string.IsNullOrEmpty(totalsRowLabel))
                WriteLabelTo((XLCell)table.ShownTotalsRow().Cell(Index + 1), setTableHeader: false);
            else
                RestoreTotalsRowFormula(HiddenTotalsRowFormula);

            HiddenTotalsRowFormula = null;
            _removedFormulaOfFunction = null;
        }

        /// <summary>
        /// Writes the formula of the function or the custom formula to the new totals cell.
        /// </summary>
        internal void RestoreTotalsRowFormula(XLHiddenTotalsRowFormula? customFormula)
        {
            if (totalsRowFunction == XLTotalsRowFunction.Custom)
                customFormula?.WriteTo((XLCell)table.ShownTotalsRow().Cell(Index + 1));
            else
                UpdateTableFieldTotalsRowFormula();
        }

        /// <summary>
        /// Removes the label or the formula from the cell of the old totals row, after the totals row got other cells.
        /// </summary>
        /// <param name="oldTotalsPoint">The old cell.</param>
        /// <param name="onlyFunction">Keep a label and a formula of the user?</param>
        internal void RemoveOldTotal(Point oldTotalsPoint, bool onlyFunction)
        {
            var cell = table.Worksheet.Cell(oldTotalsPoint.Row, oldTotalsPoint.Column);
            var hasTotal = totalsRowFunction switch
            {
                XLTotalsRowFunction.None => !onlyFunction && TotalsRowLabelText is { } labelText && cell.Value.Equals(labelText),
                XLTotalsRowFunction.Custom => !onlyFunction && cell.HasFormula,
                _ => cell.HasFormula,
            };
            if (hasTotal)
                cell.SetValue(Blank.Value, setTableHeader: true, checkMergedRanges: true);
        }

        /// <summary>
        /// Removes the label, the function and the custom formula, as Excel does after a delete of the totals row.
        /// </summary>
        internal void ClearTotals()
        {
            totalsRowLabel = null;
            totalsRowFunction = XLTotalsRowFunction.None;
            HiddenTotalsRowFormula = null;
            _removedFormulaOfFunction = null;
        }

        /// <summary>
        /// Dxf of header row cells of the fields column.
        /// </summary>
        internal XLDxfValue? HeaderFormatValue { get; set; }

        /// <summary>
        /// Dxf of total data cells of the fields column.
        /// </summary>
        internal XLDxfValue? DataFormatValue { get; set; }

        /// <summary>
        /// Dxf of total row cells of the fields column.
        /// </summary>
        internal XLDxfValue? TotalFormatValue { get; set; }

        /// <summary>
        /// The cell styles of the column. The load sets them, and the save writes them without a change.
        /// </summary>
        internal XLTableCellStyles CellStyles { get; set; } = XLTableCellStyles.None;

        public void Delete()
        {
            // The table can have new columns before this field. The read of the names updates the index.
            _ = table.FieldNames;
            Delete(table.AsRange().ColumnQuick(Index + 1).AsRange());
        }

        /// <summary>
        /// Deletes the cells and their fields.
        /// </summary>
        /// <param name="cells">
        /// All cells of the field. The range can also have the next columns, and cells above and below the table.
        /// </param>
        internal void Delete(XLRange cells)
        {
            var firstIndex = Index;
            var lastIndex = firstIndex + cells.ColumnCount() - 1;
            var fields = table.Fields.Where(f => f.Index >= firstIndex).Select(f => (Field: f, f.Index)).ToArray();

            // The delete can already remove the fields and change the index of the next fields.
            cells.Delete(XLShiftDeletedCells.ShiftCellsLeft);
            foreach (var (field, oldIndex) in fields)
            {
                if (oldIndex > lastIndex)
                    field.Index = oldIndex - (lastIndex - firstIndex + 1);
                else
                    table.RemoveField(field);
            }
        }

        public bool IsConsistentDataType()
        {
            var dataTypes = this.Column
                .Cells()
                .Skip(this.table.ShowHeaderRow ? 1 : 0)
                .Select(c => c.DataType);

            if (this.table.ShowTotalsRow)
                dataTypes = dataTypes.SkipLast();

            var distinctDataTypes = dataTypes
                .GroupBy(dt => dt)
                .Select(g => new { Key = g.Key, Count = g.Count() });

            return distinctDataTypes.Count() == 1;
        }

        public Boolean IsConsistentFormula()
        {
            var formulas = this.Column
                .Cells()
                .Skip(this.table.ShowHeaderRow ? 1 : 0)
                .Select(c => c.FormulaR1C1);

            if (this.table.ShowTotalsRow)
                formulas = formulas.SkipLast();

            var distinctFormulas = formulas
                .GroupBy(f => f)
                .Select(g => new { Key = g.Key, Count = g.Count() });

            return distinctFormulas.Count() == 1;
        }

        /// <summary>
        /// Get the formula for the new rows of the column. The formula of the file stays, until the user gives all data cells
        /// a different formula or removes the formulas of all cells.
        /// </summary>
        internal (string Text, bool IsArray)? GetCalculatedColumnFormula()
        {
            if (CalculatedColumnFormula is not null)
            {
                ReadCalculatedColumnFormula(isBeforeRemoval: false);
                return CalculatedColumnFormula?.GetFormula();
            }

            if (!IsConsistentFormula())
                return null;

            var firstCell = (XLCell)Column.Cells().Skip(table.ShowHeaderRow ? 1 : 0).First();
            return firstCell.HasFormula ? (firstCell.FormulaA1, firstCell.HasDynamicFormula || firstCell.HasArrayFormula) : null;
        }

        /// <summary>
        /// Change the formula of the column to the formula that the user gave all data cells. Call the method before a change
        /// of the data rows, because a new row has no formula.
        /// </summary>
        /// <param name="isBeforeRemoval">Will a shift follow that can remove cells from the column?</param>
        internal void ReadCalculatedColumnFormula(Boolean isBeforeRemoval)
        {
            CalculatedColumnFormula = CalculatedColumnFormula?.ReadCells(isBeforeRemoval);
        }

        public bool IsConsistentStyle()
        {
            var styles = this.Column
                .Cells()
                .Skip(this.table.ShowHeaderRow ? 1 : 0)
                .OfType<XLCell>()
                .Select(c => c.Format);

            if (this.table.ShowTotalsRow)
                styles = styles.SkipLast();

            var distinctStyles = styles
                .Distinct();

            return distinctStyles.Count() == 1;
        }

        /// <summary>
        /// The first arguments of <c>SUBTOTAL</c> for the functions of a total.
        /// </summary>
        private static readonly (XLTotalsRowFunction Function, string Code)[] _functionCodes =
        [
            (XLTotalsRowFunction.Sum, "109"),
            (XLTotalsRowFunction.Minimum, "105"),
            (XLTotalsRowFunction.Maximum, "104"),
            (XLTotalsRowFunction.Average, "101"),
            (XLTotalsRowFunction.Count, "103"),
            (XLTotalsRowFunction.CountNumbers, "102"),
            (XLTotalsRowFunction.StandardDeviation, "107"),
            (XLTotalsRowFunction.Variance, "110"),
        ];

        /// <summary>
        /// Get the reference to the column in the formula of a function.
        /// </summary>
        private string GetReferenceInTotal()
        {
            // The calculation of the workbook would throw for a name that a reference can't have. The next name gives the total a
            // reference again.
            return ColumnReferenceVisitor.CanReferTo(LastReadName) ? ColumnReferenceVisitor.GetColumnReference(LastReadName) : XLHelper.RefError;
        }

        /// <summary>
        /// Changes the total to the content of the totals cell. See <see cref="XLTable.ReadTotals()"/>.
        /// </summary>
        internal void ReadTotalFromCell()
        {
            var cell = (XLCell)table.ShownTotalsRow().Cell(Index + 1);
            if (cell.HasFormula)
            {
                // Excel always writes the name of the table.
                totalsRowFunction = GetFunctionOfFormula(cell.FormulaA1, string.Empty, table.NameInTotals);
                totalsRowLabel = null;
            }
            else if (GetLabelOfTotalsCell() is null)
            {
                totalsRowFunction = XLTotalsRowFunction.None;
                totalsRowLabel = cell.CachedValue.IsBlank ? null : GetLabelOfText(cell.CachedValue.ToString(CultureInfo.CurrentCulture));
            }
        }

        /// <summary>
        /// Get the function that has the formula. The user can also write the formula of a function in the cell.
        /// </summary>
        /// <param name="formula">The formula of the totals cell.</param>
        /// <param name="tableNames">The possible names of the table. A name is empty if the formula omits the name.</param>
        private XLTotalsRowFunction GetFunctionOfFormula(string formula, params string[] tableNames)
        {
            var isOfColumn = TryGetFunction(formula, out var function, out var argument) &&
                             tableNames.Any(tableName => argument.Equals(GetArgumentOfFunction(tableName), StringComparison.OrdinalIgnoreCase));
            return isOfColumn ? function : XLTotalsRowFunction.Custom;
        }

        /// <summary>
        /// Get the function from a formula that has the form of a total with a function.
        /// </summary>
        /// <param name="formula">The formula.</param>
        /// <param name="function">The function of the total.</param>
        /// <param name="argument">The text of the second argument. It can be a different text than a reference to a column.</param>
        internal static bool TryGetFunction(string formula, out XLTotalsRowFunction function, out string argument)
        {
            const string start = "SUBTOTAL(";
            const int argumentStart = 13;
            function = XLTotalsRowFunction.Custom;
            argument = string.Empty;
            if (!formula.StartsWith(start, StringComparison.OrdinalIgnoreCase) || !formula.EndsWith(')') ||
                formula.Length <= argumentStart || formula[argumentStart - 1] != ',')
                return false;

            var code = formula[start.Length..(argumentStart - 1)];
            function = _functionCodes.Where(x => x.Code == code).Select(x => x.Function).FirstOrDefault(XLTotalsRowFunction.Custom);
            argument = formula[argumentStart..^1];
            return function != XLTotalsRowFunction.Custom;
        }

        /// <summary>
        /// Get the reference to the column in the formula of a total with a function.
        /// </summary>
        /// <param name="tableName">The name of the table, or an empty text for a reference without the name.</param>
        internal string GetArgumentOfFunction(string tableName) => tableName + GetReferenceInTotal();

        private XLCellFormula? GetIfOfFunction(XLCellFormula? formula)
        {
            return formula is not null && TryGetFunction(formula.A1, out var function, out _) && function == totalsRowFunction ? formula : null;
        }

        internal void UpdateTableFieldTotalsRowFormula()
        {
            // A table that does not show the totals row keeps the function, but has no cell for the formula.
            if (HasTotalWithFunction && table.ShowTotalsRow)
            {
                var cell = (XLCell)table.ShownTotalsRow().Cell(Index + 1);
                var prependTableName = GetReferenceInTotal().Contains(' ');
                var argument = GetArgumentOfFunction(prependTableName ? table.NameInTotals : string.Empty);
                var code = _functionCodes.Single(x => x.Function == totalsRowFunction).Code;
                var formula = $"SUBTOTAL({code},{argument})";

                // The formula keeps its type and its attributes, if the total keeps its function.
                if ((GetIfOfFunction(cell.Formula) ?? GetIfOfFunction(_removedFormulaOfFunction)) is { } source)
                    cell.WriteCopiedFormulaA1(source, formula);
                else
                    cell.WriteFormulaA1(formula);

                _removedFormulaOfFunction = null;

                var lastCell = table.LastRow().Cell(Index + 1);
                if (lastCell.DataType != XLDataType.Text)
                {
                    cell.Style.NumberFormat = lastCell.Style.NumberFormat;
                }
            }
        }
    }
}
