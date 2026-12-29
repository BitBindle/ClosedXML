using System;
using System.Collections.Generic;
using System.Diagnostics;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    internal enum FormulaType : byte
    {
        Normal,
        Array,
        DataTable,
        Shared // Not used
    }

    internal enum FormulaConversionType
    {
        A1ToR1C1,
        R1C1ToA1
    };

    /// <summary>
    /// A representation of a cell formula, not the formula itself (i.e. the tree).
    /// </summary>
    [DebuggerDisplay("Cell:{Range} - Type: {Type} - Formula: {A1}")]
    internal sealed class XLCellFormula
    {
        private Point _input1;
        private Point _input2;
        private FormulaFlags _flags;

        /// <summary>
        /// Is this formula dirty, i.e. is it potentially out of date due to changes
        /// to precedent cells?
        /// </summary>
        internal bool IsDirty { get; set; }

        /// <summary>
        /// Formula in A1 notation. Doesn't start with <c>=</c> sign.
        /// </summary>
        internal string A1 { get; private set; }

        internal FormulaType Type { get; private init; }

        /// <summary>
        /// Range for array and data table formulas, the last spill range for a dynamic array formula,
        /// otherwise default value. Read the range of a dynamic array formula with <see cref="GetSpillRange"/>.
        /// </summary>
        /// <remarks>Doesn't contain sheet, so it doesn't have to deal with
        /// sheet renames and moving formula around.</remarks>
        internal Area Range { get; set; }

        /// <summary>
        /// True, if 1D data table formula is the row (the displayed formula in Excel is missing the second argument <c>{=TABLE(A1;)}</c>).
        /// False the 1D data table is a column. (the displayed formula in Excel is missing the first argument <c>{=TABLE(;A1)}</c>)
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        /// <remarks>
        /// <para>
        /// If data table is in row (i.e. the value returns <c>true</c>) that means it calculates values in a row,
        /// it takes formula from a cell from a column one less than its range and replaces the input cell with value
        /// at the intersection of current cell column and the row above the range. When data table is a column, it works
        /// pretty much same, except axis are reversed.
        /// </para>
        /// <para>
        /// Just because data table is 1D doesn't mean its range has to be. It can be rectangular even for 1D
        /// data table. It just means that data table is applied separately to each row/column (depending on whether
        /// the data table is row or column).
        /// </para>
        /// </remarks>
        internal Boolean IsRowDataTable => _flags.HasFlag(FormulaFlags.Is1DRow);

        /// <summary>
        /// True, if data table is 2D and uses both inputs. Input1 gets the value above the table in the
        /// current column. Input2 gets the value to the left of the table in the current row.
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        internal Boolean Is2DDataTable => _flags.HasFlag(FormulaFlags.Is2D);

        /// <summary>
        /// Returns a cell that data table formula uses as a variable to replace with values
        /// for the actual table. Used for 1D data table formula as a single input (row or column)
        /// and as row for 2D data table. Must be present, even if input marked as deleted.
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        internal Point Input1 => _input1;

        /// <summary>
        /// Returns a cell that 2D data table formula uses as a variable to replace with values
        /// for the actual table. The value is to the left of the table in the current row.
        /// Must be present for 2D, even if input marked as deleted.
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        internal Point Input2 => _input2;

        /// <summary>
        /// Returns true, if data table formula has its input1 deleted.
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        internal Boolean Input1Deleted => _flags.HasFlag(FormulaFlags.Input1Deleted);

        /// <summary>
        /// Returns true, if data table formula has its input2 deleted.
        /// This property is meaningless, if called for non-data-table formula.
        /// </summary>
        internal Boolean Input2Deleted => _flags.HasFlag(FormulaFlags.Input2Deleted);

        /// <summary>
        /// Does Excel always calculate the whole array? It is the attribute <c>aca</c> of the file.
        /// This property is meaningless, if called for a formula that is not an array formula or a dynamic array formula.
        /// </summary>
        internal Boolean AlwaysCalculateArray
        {
            get => _flags.HasFlag(FormulaFlags.AlwaysCalculateArray);
            set => SetFlag(FormulaFlags.AlwaysCalculateArray, value);
        }

        /// <summary>
        /// Does Excel always calculate the cell? It is the attribute <c>ca</c> of the file. Excel sets it for a formula with
        /// a volatile function. The save sets it for each data table, so this property is meaningless for a data table.
        /// </summary>
        internal Boolean AlwaysCalculateCell
        {
            get => _flags.HasFlag(FormulaFlags.AlwaysCalculateCell);
            set => SetFlag(FormulaFlags.AlwaysCalculateCell, value);
        }

        /// <summary>
        /// Is it a dynamic array formula? The formula is in one cell and has the type <see cref="FormulaType.Normal"/>.
        /// The calculation puts an array result in the cells of the spill range.
        /// </summary>
        internal Boolean IsDynamic => _flags.HasFlag(FormulaFlags.Dynamic);

        private XLCellFormula(string a1)
        {
            A1 = a1;
        }

        /// <summary>
        /// Get stored formula in R1C1 notation. Returned formula doesn't contain equal sign.
        /// </summary>
        public string GetFormulaR1C1(Point cellAddress)
        {
            return GetFormula(A1, FormulaConversionType.A1ToR1C1, cellAddress);
        }

        internal static string GetFormula(string strValue, FormulaConversionType conversionType, Point cellAddress)
        {
            if (String.IsNullOrWhiteSpace(strValue))
                return String.Empty;

            // Users and some producers might prefix formula with '=', but that is not a valid
            // formula, so strip and re-add if present.
            var formula = strValue.Trim();
            if (formula.StartsWith('='))
                formula = formula[1..];

            var converted = conversionType switch
            {
                FormulaConversionType.A1ToR1C1 => FormulaConverter.ToR1C1(formula, cellAddress.Row, cellAddress.Column),
                FormulaConversionType.R1C1ToA1 => FormulaConverter.ToA1(formula, cellAddress.Row, cellAddress.Column),
                _ => throw new NotSupportedException()
            };

            if (formula.Length != strValue.Length)
                converted = strValue[..^formula.Length] + converted;

            return converted;
        }

        /// <summary>
        /// Get the text that Excel shows for the formula, e.g. <c>=SUM(A1:A3)</c>. An array formula is in braces.
        /// </summary>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="point">The cell of the formula.</param>
        internal string GetDisplayText(XLWorksheet sheet, Point point)
        {
            return Type switch
            {
                FormulaType.Array => $"{{={DisplayTextVisitor.GetText(A1, sheet, point)}}}",
                FormulaType.DataTable => $"{{={GetDataTableFunction()}}}",
                _ => $"={DisplayTextVisitor.GetText(A1, sheet, point)}"
            };
        }

        /// <summary>
        /// A factory method to create a normal A1 formula. Doesn't affect recalculation version.
        /// </summary>
        /// <param name="formulaA1">Formula in A1 form. Shouldn't start with <c>=</c>.</param>
        internal static XLCellFormula NormalA1(string formulaA1)
        {
            return new XLCellFormula(formulaA1)
            {
                Type = FormulaType.Normal,
                _flags = FormulaFlags.None
            };
        }

        /// <summary>
        /// A factory method to create an array formula. Doesn't affect recalculation version.
        /// </summary>
        /// <param name="arrayFormulaA1">Isn't wrapped in <c>{}</c> and doesn't start with <c>=</c>.</param>
        /// <param name="range">A range of cells that are calculated through the array formula.</param>
        /// <param name="aca">A flag for always calculate array.</param>
        internal static XLCellFormula Array(string arrayFormulaA1, Area range, bool aca)
        {
            return new XLCellFormula(arrayFormulaA1)
            {
                Type = FormulaType.Array,
                _flags = aca ? FormulaFlags.AlwaysCalculateArray : FormulaFlags.None,
                Range = range
            };
        }

        /// <summary>
        /// A factory method to create a dynamic array formula. Doesn't affect recalculation version.
        /// </summary>
        /// <param name="formulaA1">Formula in A1 form. Shouldn't start with <c>=</c>.</param>
        internal static XLCellFormula DynamicA1(string formulaA1)
        {
            return new XLCellFormula(formulaA1)
            {
                Type = FormulaType.Normal,
                _flags = FormulaFlags.Dynamic
            };
        }

        /// <summary>
        /// Create a formula of one cell with a different text and the same flags. A dynamic array formula stays dynamic.
        /// </summary>
        /// <param name="formulaA1">Formula in A1 form. Shouldn't start with <c>=</c>.</param>
        internal XLCellFormula WithA1(string formulaA1)
        {
            Debug.Assert(Type == FormulaType.Normal, "An array formula and a data table have more than one cell.");
            return new XLCellFormula(formulaA1)
            {
                Type = FormulaType.Normal,
                _flags = _flags
            };
        }

        /// <summary>
        /// Get the current spill range of a dynamic array formula, including the cell of the formula.
        /// </summary>
        /// <param name="point">
        /// The cell of the formula. An insert or a delete of cells moves the formula, but it removes the spill
        /// first. Thus a range that starts in a different cell is not a spill range.
        /// </param>
        internal Area GetSpillRange(Point point)
        {
            Debug.Assert(IsDynamic);
            return Range.FirstPoint == point ? Range : new Area(point);
        }

        /// <summary>
        /// A factory method to create a cell formula for 1D data table formula. Doesn't affect recalculation version.
        /// </summary>
        /// <param name="range">Range of the data table formula. Even 1D table can have rectangular range.</param>
        /// <param name="input1Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
        /// <param name="input1Deleted">Was the original address deleted?</param>
        /// <param name="isRowDataTable">Is data table in row (<c>true</c>) or columns (<c>false</c>)?</param>
        internal static XLCellFormula DataTable1D(
            Area range,
            Point input1Address,
            bool input1Deleted,
            bool isRowDataTable)
        {
            var formula = new XLCellFormula(string.Empty)
            {
                Range = range,
                Type = FormulaType.DataTable,
                _input1 = input1Address,
                _flags =
                    (isRowDataTable ? FormulaFlags.Is1DRow : FormulaFlags.None) |
                    (input1Deleted ? FormulaFlags.Input1Deleted : FormulaFlags.None)
            };
            formula.A1 = formula.GetDataTableText();
            return formula;
        }

        /// <summary>
        /// A factory method to create a 2D data table formula. Doesn't affect recalculation version.
        /// </summary>
        /// <param name="range">Range of the formula.</param>
        /// <param name="input1Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
        /// <param name="input1Deleted">Was the original address deleted?</param>
        /// <param name="input2Address">Address of the input cell that will be replaced in the data table. If input deleted, ignored and value can be anything.</param>
        /// <param name="input2Deleted">Was the original address deleted?</param>
        internal static XLCellFormula DataTable2D(
            Area range,
            Point input1Address,
            bool input1Deleted,
            Point input2Address,
            bool input2Deleted)
        {
            var formula = new XLCellFormula(string.Empty)
            {
                Range = range,
                Type = FormulaType.DataTable,
                _input1 = input1Address,
                _input2 = input2Address,
                _flags = FormulaFlags.Is2D |
                         (input1Deleted ? FormulaFlags.Input1Deleted : FormulaFlags.None) |
                         (input2Deleted ? FormulaFlags.Input2Deleted : FormulaFlags.None)
            };
            formula.A1 = formula.GetDataTableText();
            return formula;
        }

        /// <summary>
        /// Get the placeholder text of a data table formula from its inputs.
        /// </summary>
        private string GetDataTableText() => $"{{{GetDataTableFunction()}}}";

        /// <summary>
        /// Get the function that Excel shows for a data table. The first argument is the row input cell, and the second one is the
        /// column input cell.
        /// </summary>
        private string GetDataTableFunction()
        {
            var input1 = Input1Deleted ? XLHelper.RefError : _input1.ToString();
            if (Is2DDataTable)
                return $"TABLE({input1},{(Input2Deleted ? XLHelper.RefError : _input2.ToString())})";

            return IsRowDataTable ? $"TABLE({input1},)" : $"TABLE(,{input1})";
        }

        /// <summary>
        /// An enum to efficiently store various flags for formulas (bool takes up 1-4 bytes due to alignment).
        /// Note that each type of formula uses different flags.
        /// </summary>
        [Flags]
        private enum FormulaFlags : byte
        {
            None = 0,

            /// <summary>
            /// For an array formula and a dynamic array formula. The attribute <c>aca</c> of the file.
            /// </summary>
            AlwaysCalculateArray = 1,

            /// <summary>
            /// For data table formula. Flag whether the data table is 2D and has two inputs.
            /// </summary>
            Is2D = 2,

            /// <summary>
            /// For data table formula. If the set, the data table is in row, not column. It uses input1 in both case, but the position
            /// is interpreted differently.
            /// </summary>
            Is1DRow = 4,

            /// <summary>
            /// For data table formula. When the input 1 cell has been deleted (not content, but the row or a column where cell was),
            /// this flag is set.
            /// </summary>
            Input1Deleted = 8,

            /// <summary>
            /// For data table formula. When the input 2 cell has been deleted (not content, but the row or a column where cell was),
            /// this flag is set.
            /// </summary>
            Input2Deleted = 16,

            /// <summary>
            /// For a formula of one cell. The formula has the dynamic array flag in the cell metadata.
            /// </summary>
            Dynamic = 32,

            /// <summary>
            /// For each type of formula except a data table. The attribute <c>ca</c> of the file.
            /// </summary>
            AlwaysCalculateCell = 64,
        }

        private void SetFlag(FormulaFlags flag, bool value) => _flags = value ? _flags | flag : _flags & ~flag;

        /// <summary>
        /// Get a lazy initialized AST for the formula.
        /// </summary>
        /// <param name="engine">Engine to parse the formula into AST, if necessary.</param>
        public Formula GetAst(XLCalcEngine engine)
        {
            var ast = engine.Parse(A1);
            return ast;
        }

        public override string ToString()
        {
            return A1;
        }

        public void RenameSheet(Point origin, string oldSheetName, string newSheetName)
        {
            // The input cells of a data table are always in the sheet of the data table.
            if (Type == FormulaType.DataTable)
                return;

            var a1 = A1;
            var res = FormulaConverter.ModifyA1(a1, newSheetName, origin.Row, origin.Column, new RenameRefModVisitor
            {
                Sheets = new Dictionary<string, string> { { oldSheetName, newSheetName } }
            });

            if (res != a1)
            {
                A1 = res;
                IsDirty = true;
            }
        }

        /// <summary>
        /// Change the references to a deleted or moved sheet, see <see cref="DeletedSheetVisitor"/> and <see cref="MovedSheetVisitor"/>.
        /// </summary>
        /// <param name="origin">The cell of the formula, or the first cell of an array formula.</param>
        /// <param name="sheetName">The name of the sheet of the formula.</param>
        /// <param name="visitor">The visitor for the changed sheet.</param>
        internal void ChangeSheet(Point origin, string sheetName, SheetRangeEndVisitor visitor)
        {
            // The input cells of a data table are always in the sheet of the data table.
            if (Type == FormulaType.DataTable)
                return;

            var a1 = ShiftText(A1, sheetName, origin, visitor);
            if (a1 == A1)
                return;

            A1 = a1;
            IsDirty = true;
        }

        /// <summary>
        /// Change the structured references and the defined names to the new names. The calculation engine gets the change from the
        /// table or from the defined name.
        /// </summary>
        /// <param name="rename">The new names.</param>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="origin">The cell of the formula, or the first cell of an array formula.</param>
        internal void RenameReferences(XLReferenceRename rename, XLWorksheet sheet, Point origin)
        {
            // The input cells of a data table do not have names.
            if (Type != FormulaType.DataTable && !rename.KeepsFormula(sheet, origin))
                A1 = rename.Rename(A1, sheet, origin);
        }

        /// <summary>
        /// Get a copy of the formula that uses new names of tables.
        /// </summary>
        /// <param name="origin">The cell of the formula, or the first cell of an array formula.</param>
        /// <param name="sheetName">The name of the sheet of the formula.</param>
        /// <param name="tableRename">The visitor that changes the names of the tables.</param>
        /// <returns>The changed copy, or <c>null</c> when the formula does not use the tables.</returns>
        internal XLCellFormula? GetCopyWithTableNames(Point origin, string sheetName, RenameRefModVisitor tableRename)
        {
            // Most formulas do not use a table, so do not parse them.
            if (Type == FormulaType.DataTable || !A1.Contains('['))
                return null;

            string renamed;
            try
            {
                renamed = FormulaConverter.ModifyA1(A1, sheetName, origin.Row, origin.Column, tableRename);
            }
            catch (ParsingException)
            {
                // The parser cannot find the tables of an unparsable formula. The formula stays the same.
                return null;
            }

            if (renamed == A1)
                return null;

            var copy = GetCopy();
            copy.A1 = renamed;
            return copy;
        }

        /// <summary>
        /// Shift the references of an array formula or a data table formula, after an insert or a
        /// delete of cells. The cells of the formula share it, so the method changes it for all of
        /// them. The type of the formula stays the same.
        /// </summary>
        /// <param name="sheetName">The name of the sheet of the formula cells.</param>
        /// <param name="refMod">The visitor that shifts each reference.</param>
        internal void ShiftReferences(string sheetName, CopyVisitor refMod)
        {
            Debug.Assert(Type is FormulaType.Array or FormulaType.DataTable, "A normal formula has no range.");
            var origin = Range.FirstPoint;
            if (Type == FormulaType.Array)
            {
                A1 = ShiftText(A1, sheetName, origin, refMod);
            }
            else
            {
                if (!Input1Deleted)
                    ShiftInput(ref _input1, FormulaFlags.Input1Deleted, sheetName, origin, refMod);

                if (Is2DDataTable && !Input2Deleted)
                    ShiftInput(ref _input2, FormulaFlags.Input2Deleted, sheetName, origin, refMod);

                A1 = GetDataTableText();
            }

            // A deleted range has no cells, so the range doesn't matter.
            if (Area.TryParse(ShiftText(Range.ToString(), sheetName, origin, refMod), out var shiftedRange))
                Range = shiftedRange;

            IsDirty = true;
        }

        private void ShiftInput(ref Point input, FormulaFlags deletedFlag, string sheetName, Point origin, CopyVisitor refMod)
        {
            var shiftedInput = ShiftText(input.ToString(), sheetName, origin, refMod);
            if (Point.TryParse(shiftedInput, out var shiftedPoint))
                input = shiftedPoint;
            else
                _flags |= deletedFlag;
        }

        /// <summary>
        /// Change the references of a formula text.
        /// </summary>
        internal static string ShiftText(string formulaA1, string sheetName, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> refMod)
        {
            try
            {
                return FormulaConverter.ModifyA1(formulaA1, sheetName, origin.Row, origin.Column, refMod);
            }
            catch (ParsingException)
            {
                // The parser cannot find the references of an unparsable formula. The formula stays the same.
                return formulaA1;
            }
        }

        /// <summary>
        /// Get a copy of the formula with the same text, range and flags. A sheet copy uses it, because
        /// the cells of the copy have the same addresses.
        /// </summary>
        internal XLCellFormula GetCopy()
        {
            var copy = (XLCellFormula)MemberwiseClone();
            copy.IsDirty = true;
            return copy;
        }

        /// <summary>
        /// Get a copy of the formula with a different text for the same references.
        /// </summary>
        internal XLCellFormula GetCopy(string formulaA1)
        {
            var copy = GetCopy();
            copy.A1 = formulaA1;
            return copy;
        }

        /// <summary>
        /// Get a copy of an array formula for a different range with the same size. The relative
        /// references of the copy move by the same number of rows and columns as the range.
        /// </summary>
        /// <param name="range">The range of the copy.</param>
        internal XLCellFormula GetArrayCopy(Area range)
        {
            Debug.Assert(Type == FormulaType.Array, "Only an array formula has a range with the formula in each cell.");
            Debug.Assert(range.Width == Range.Width && range.Height == Range.Height, "The copy has the same size.");
            var origin = Range.FirstPoint;
            var destination = range.FirstPoint;
            var originR1C1 = FormulaConverter.ToR1C1(A1, origin.Row, origin.Column);
            var targetA1 = FormulaConverter.ToA1(originR1C1, destination.Row, destination.Column);
            var copy = Array(targetA1, range, AlwaysCalculateArray);
            copy.AlwaysCalculateCell = AlwaysCalculateCell;
            copy.IsDirty = true;
            return copy;
        }

        internal void ThrowIfNotMovable()
        {
            // I could in theory swap 1x1 array or dataTable, but not worth it in this path.
            if (Type != FormulaType.Normal)
                throw new InvalidOperationException("Can only swap normal formulas.");
        }

        internal XLCellFormula GetMovedTo(Point origin, Point destination)
        {
            ThrowIfNotMovable();

            var targetFormula = WithA1(GetTargetA1());
            targetFormula.IsDirty = true;
            return targetFormula;

            string GetTargetA1()
            {
                try
                {
                    var originR1C1 = FormulaConverter.ToR1C1(A1, origin.Row, origin.Column);
                    return FormulaConverter.ToA1(originR1C1, destination.Row, destination.Column);
                }
                catch (ParsingException)
                {
                    // The references are not known. Keep the text, so the swap of the cells does not stop in the middle.
                    return A1;
                }
            }
        }
    }
}
