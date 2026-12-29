// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace ClosedXML.Excel
{
    /// <summary>
    /// A value that is in the cell.
    /// </summary>
    public enum XLDataType
    {
        /// <summary>
        /// The value is a blank (either blank cells or the omitted optional argument of a function, e.g. <c>IF(TRUE,,)</c>.
        /// </summary>
        /// <remarks>Keep as the first, so the default values are blank.</remarks>
        Blank = 0,

        /// <summary>
        /// The value is a logical value.
        /// </summary>
        Boolean = 1,

        /// <summary>
        /// The value is a double-precision floating points number, excluding <see cref="Double.NaN"/>,
        /// <see cref="Double.PositiveInfinity"/> or <see cref="double.NegativeInfinity"/>.
        /// </summary>
        Number = 2,

        /// <summary>
        /// A text or a rich text. Can't be <c>null</c> and can be at most 32767 characters long.
        /// </summary>
        Text = 3,

        /// <summary>
        /// The value is one of <see cref="XLError"/>.
        /// </summary>
        Error = 4,

        /// <summary>
        /// The value is a <see cref="DateTime"/>, represented as a serial date time number.
        /// </summary>
        /// <remarks>
        /// Serial date time 60 is a 1900-02-29, nonexistent day kept for compatibility,
        /// but unrepresentable by <c>DateTime</c>. Don't use.
        /// </remarks>
        DateTime = 5,

        /// <summary>
        /// The value is a <see cref="TimeSpan"/>, represented in a serial date time (24 hours is 1, 36 hours is 1.5 ect.).
        /// </summary>
        TimeSpan = 6,
    }

    public enum XLTableCellType { None, Header, Data, Total }

    public interface IXLCell
    {
        /// <summary>
        /// Is this cell the <see cref="IXLWorksheet.ActiveCell">active cell of
        /// the worksheet</see>? Setting false deactivates cell only when the
        /// cell is currently active.
        /// </summary>
        Boolean Active { get; set; }

        /// <summary>Gets this cell's address, relative to the worksheet.</summary>
        /// <value>The cell's address.</value>
        IXLAddress Address { get; }

        /// <summary>
        /// Get the value of a cell without evaluation of a formula. If the cell contains
        /// a formula, it returns the last calculated value or a blank value. If the cell
        /// doesn't contain a formula, it returns same value as <see cref="Value"/>.
        /// May hold invalid value when <see cref="NeedsRecalculation"/> flag is True.
        /// </summary>
        /// <remarks>Can be useful to decrease a number of formula evaluations.</remarks>
        XLCellValue CachedValue { get; }

        /// <summary>
        /// Returns the current region. The current region is a range bounded by any combination of blank rows and blank columns
        /// </summary>
        /// <value>
        /// The current region.
        /// </value>
        IXLRange CurrentRegion { get; }

        /// <summary>
        /// Gets the type of this cell's data.
        /// </summary>
        /// <value>
        /// The type of the cell's data.
        /// </value>
        XLDataType DataType { get; }

        /// <summary>
        /// Gets or sets the cell's formula with A1 references.
        /// </summary>
        /// <remarks>
        /// Setter trims the formula and if formula starts with an <c>=</c>, it is removed. If the
        /// formula contains unprefixed future function (e.g. <c>CONCAT</c>), it will be correctly
        /// prefixed (e.g. <c>_xlfn.CONCAT</c>). The name of a table gets the brackets of a file, e.g.
        /// <c>SUM(T)</c> becomes <c>SUM(T[])</c>.
        /// </remarks>
        /// <value>
        /// The formula with A1 references. For a cell of a data table, it is a text such as <c>{TABLE(A1,A2)}</c>. The first
        /// argument is the row input cell, and the second one is the column input cell.
        /// </value>
        /// <exception cref="InvalidOperationException">
        /// The set removes the formula of only part of an array formula or a data table. Change all cells of the formula
        /// together, for example with <see cref="IXLRangeBase.Value"/>.
        /// </exception>
        [AllowNull]
        String FormulaA1 { get; set; }

        /// <summary>
        /// Gets or sets the cell's formula with R1C1 references.
        /// </summary>
        /// <remarks>
        /// Setter trims the formula and if formula starts with an <c>=</c>, it is removed. If the
        /// formula contains unprefixed future function (e.g. <c>CONCAT</c>), it will be correctly
        /// prefixed (e.g. <c>_xlfn.CONCAT</c>). The name of a table gets the brackets of a file, e.g.
        /// <c>SUM(T)</c> becomes <c>SUM(T[])</c>. In the R1C1 form, <c>A1</c> is a name, and <c>A:A</c> is a range between two names.
        /// The text of the cell A1 is <c>R1C1</c>, and the text of the column A is <c>C1</c>.
        /// </remarks>
        /// <value>The formula with R1C1 references.</value>
        /// <exception cref="InvalidOperationException">
        /// The set removes the formula of only part of an array formula or a data table. Change all cells of the formula
        /// together, for example with <see cref="IXLRangeBase.Value"/>.
        /// </exception>
        [AllowNull]
        String FormulaR1C1 { get; set; }

        /// <summary>
        /// An indication that value of this cell is calculated by a array formula
        /// that calculates values for cells in the referenced address. Null if not part of such formula.
        /// For the cell of a dynamic array formula, it is the spill range of the last calculation.
        /// </summary>
        /// <exception cref="ArgumentException">
        /// The set value is <c>null</c>, and the cell has an array formula or a data table. Or the cell has a dynamic
        /// array formula, because the calculation sets its range.
        /// </exception>
        IXLRangeAddress? FormulaReference { get; set; }

        Boolean HasArrayFormula { get; }

        /// <summary>
        /// Does the cell have a dynamic array formula? The other cells of the spill range have no formula.
        /// </summary>
        /// <seealso cref="SetDynamicFormulaA1"/>
        Boolean HasDynamicFormula { get; }

        Boolean HasComment { get; }

        Boolean HasDataValidation { get; }

        Boolean HasFormula { get; }

        Boolean HasHyperlink { get; }

        /// <summary>
        /// Is the value of the cell a rich text? The result of a formula is never a rich text.
        /// </summary>
        Boolean HasRichText { get; }

        Boolean HasSparkline { get; }

        /// <summary>
        /// Flag indicating that previously calculated cell value may be not valid anymore and has to be re-evaluated.
        /// Only cells with formula may return <c>true</c>, value cells always return <c>false</c>.
        /// </summary>
        Boolean NeedsRecalculation { get; }

        /// <summary>
        /// Gets or sets a value indicating whether this cell's text should be shared or not.
        /// </summary>
        /// <value>
        ///   If false the cell's text will not be shared and stored as an inline value.
        /// </value>
        Boolean ShareString { get; set; }

        /// <summary>
        /// The sparkline of the cell, or <c>null</c> if the cell has no sparkline.
        /// </summary>
        IXLSparkline? Sparkline { get; }

        /// <summary>
        /// Gets or sets the cell's style.
        /// </summary>
        IXLStyle Style { get; set; }

        /// <summary>
        /// Gets or sets the cell's value.
        /// <para>
        /// Getter will return value of a cell or value of formula. Getter will evaluate a formula, if the cell
        /// <see cref="NeedsRecalculation"/>, before returning up-to-date value.
        /// </para>
        /// <para>
        /// Setter will clear a formula, if the cell contains a formula.
        /// If the value is a text that starts with a single quote, setter will prefix the value with a single quote through
        /// <see cref="IXLStyle.IncludeQuotePrefix"/> in Excel too and the value of cell is set to to non-quoted text.
        /// </para>
        /// </summary>
        /// <exception cref="InvalidOperationException">
        /// The set removes the formula of only part of an array formula or a data table. Change all cells of the formula
        /// together, for example with <see cref="IXLRangeBase.Value"/>.
        /// </exception>
        XLCellValue Value { get; set; }

        IXLWorksheet Worksheet { get; }

        /// <summary>
        /// Should the cell show phonetic (i.e. furigana) above the rich text of the cell?
        /// It shows phonetic runs in the rich text, it is not autogenerated. Default
        /// is <c>false</c>.
        /// </summary>
        Boolean ShowPhonetic { get; set; }

        IXLConditionalFormat AddConditionalFormat();

        /// <summary>
        /// Creates a named range out of this cell.
        /// <para>If the named range exists, it will add this range to that named range.</para>
        /// <para>The default scope for the named range is Workbook.</para>
        /// </summary>
        /// <param name="rangeName">Name of the range.</param>
        IXLCell AddToNamed(String rangeName);

        /// <summary>
        /// Creates a named range out of this cell.
        /// <para>If the named range exists, it will add this range to that named range.</para>
        /// <param name="rangeName">Name of the range.</param>
        /// <param name="scope">The scope for the named range.</param>
        /// </summary>
        IXLCell AddToNamed(String rangeName, XLScope scope);

        /// <summary>
        /// Creates a named range out of this cell.
        /// <para>If the named range exists, it will add this range to that named range.</para>
        /// <param name="rangeName">Name of the range.</param>
        /// <param name="scope">The scope for the named range.</param>
        /// <param name="comment">The comments for the named range.</param>
        /// </summary>
        IXLCell AddToNamed(String rangeName, XLScope scope, String comment);

        /// <summary>
        /// Returns this cell as an IXLRange.
        /// </summary>
        IXLRange AsRange();

        IXLCell CellAbove();

        IXLCell CellAbove(Int32 step);

        IXLCell CellBelow();

        IXLCell CellBelow(Int32 step);

        IXLCell CellLeft();

        IXLCell CellLeft(Int32 step);

        IXLCell CellRight();

        IXLCell CellRight(Int32 step);

        /// <summary>
        /// Clears the contents of this cell.
        /// </summary>
        /// <param name="clearOptions">Specify what you want to clear.</param>
        /// <exception cref="InvalidOperationException">The clear removes the contents of only part of an array formula or a data table.</exception>
        IXLCell Clear(XLClearOptions clearOptions = XLClearOptions.All);

        /// <summary>
        /// Copy a different cell to this cell.
        /// </summary>
        /// <remarks><inheritdoc cref="CopyTo(IXLCell)" path="/remarks/node()"/></remarks>
        /// <param name="otherCell">The cell to copy.</param>
        /// <returns>This cell.</returns>
        IXLCell CopyFrom(IXLCell otherCell);

        /// <summary><inheritdoc cref="CopyFrom(IXLCell)" path="/summary/node()"/></summary>
        /// <remarks><inheritdoc cref="CopyTo(IXLCell)" path="/remarks/node()"/></remarks>
        /// <param name="otherCell">The address of the cell to copy. An address without a sheet name is in the sheet of this cell.</param>
        /// <returns>This cell.</returns>
        IXLCell CopyFrom(String otherCell);

        /// <summary>
        /// Copy range content to an area of same size starting at the cell.
        /// Original content of cells is overwritten.
        /// </summary>
        /// <remarks>
        /// The copy first clears the target area, also for a row or a column. An empty cell of the target gets the visible
        /// format of the copied cell. The format of the copied cell can come from its row, its column or the sheet.
        /// </remarks>
        /// <param name="rangeBase">Range whose content to copy.</param>
        /// <returns>This cell.</returns>
        /// <exception cref="InvalidOperationException">
        /// The copied area has only part of an array formula, or the target area has only part of an array formula or a data
        /// table. The target of a row or a column is the full row or column, also its cells that get no value.
        /// </exception>
        IXLCell CopyFrom(IXLRangeBase rangeBase);

        /// <summary>
        /// Copy this cell to a target cell.
        /// </summary>
        /// <remarks>
        /// The copy changes the data validation of only the target cells. It moves the relative references of a copied
        /// data validation with the cells.
        /// A copy of a cell without a hyperlink removes the hyperlink of the target cell.
        /// A copied comment keeps its size. At a different address, it gets the default position beside the target cell.
        /// In the header row of a table, the copied text is the new name of the field. If a different field has the name, the
        /// copy gets a number, for example <c>Sales2</c>.
        /// </remarks>
        /// <param name="target">The cell that gets the copy.</param>
        /// <returns>The target cell.</returns>
        IXLCell CopyTo(IXLCell target);

        IXLCell CopyTo(String target);

        /// <summary>
        /// Creates a new comment for the cell, replacing the existing one.
        /// </summary>
        IXLComment CreateComment();

        /// <summary>
        /// Creates a new data validation rule for the cell, replacing the existing one.
        /// </summary>
        IXLDataValidation CreateDataValidation();

        /// <summary>
        /// Creates a new hyperlink replacing the existing one.
        /// </summary>
        XLHyperlink CreateHyperlink();

        /// <summary>
        /// Replaces a value of the cell with a newly created rich text object.
        /// </summary>
        /// <remarks>
        /// <para>
        /// The rich text has the text of the value. It replaces the formula of the cell, the same as a new value.
        /// </para>
        /// <para>
        /// A merged cell that is not the first cell of its range does not change, the same as for a new value. The method
        /// returns an object, but a change of the object does not change the cell.
        /// </para>
        /// <para>
        /// In the header row of a table, each new text is the new name of the field. The exceptions of
        /// <see cref="GetRichText"/> also apply to the returned object.
        /// </para>
        /// </remarks>
        /// <exception cref="InvalidOperationException">The cell is only a part of an array formula or a data table.</exception>
        /// <exception cref="ArgumentException">The cell is a header cell of a table, and a different field has the name.</exception>
        IXLRichText CreateRichText();

        /// <summary>
        /// Deletes the current cell and shifts the surrounding cells according to the shiftDeleteCells parameter.
        /// </summary>
        /// <remarks>A moved cell keeps its visible format.</remarks>
        /// <param name="shiftDeleteCells">How to shift the surrounding cells.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would delete the header row of
        /// a table, but not the full table. Or it would put a table on cells of a different table or of the autofilter of the
        /// sheet. The method does not change the sheet.
        /// </exception>
        void Delete(XLShiftDeletedCells shiftDeleteCells);

        /// <summary>
        /// Returns the comment for the cell or create a new instance if there is no comment on the cell.
        /// </summary>
        IXLComment GetComment();

        /// <summary>
        /// Returns a data validation rule assigned to the cell, if any, or creates a new instance of data validation rule if no rule exists.
        /// </summary>
        IXLDataValidation GetDataValidation();

        /// <summary>
        /// Gets the cell's value as a Boolean.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetBoolean()</c></remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not a logical.</exception>
        Boolean GetBoolean();

        /// <summary>
        /// Gets the cell's value as a Double.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetNumber()</c></remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not a number.</exception>
        Double GetDouble();

        /// <summary>
        /// Gets the cell's value as a String.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetText()</c>. Returned value is never null.</remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not a text.</exception>
        String GetText();

        /// <summary>
        /// Gets the cell's value as a XLError.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetError()</c></remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not an error.</exception>
        XLError GetError();

        /// <summary>
        /// Gets the cell's value as a DateTime.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetDateTime()</c></remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not a DateTime.</exception>
        DateTime GetDateTime();

        /// <summary>
        /// Gets the cell's value as a TimeSpan.
        /// </summary>
        /// <remarks>Shortcut for <c>Value.GetTimeSpan()</c></remarks>
        /// <exception cref="InvalidCastException">If the value of the cell is not a TimeSpan.</exception>
        TimeSpan GetTimeSpan();

        /// <summary>
        /// Try to get cell's value converted to the T type.
        /// <para>
        /// Supported <typeparamref name="T"/> types:
        /// <list type="bullet">
        ///   <item>Boolean - uses a logic of <see cref="XLCellValue.TryConvert(out Boolean)"/></item>
        ///   <item>Number (<c>s/byte</c>, <c>u/short</c>, <c>u/int</c>, <c>u/long</c>, <c>float</c>, <c>double</c>, or <c>decimal</c>)
        ///         - uses a logic of <see cref="XLCellValue.TryConvert(out Double, System.Globalization.CultureInfo)"/> and succeeds,
        ///         if the value fits into the target type. A cell keeps a number as a <c>double</c>. The conversion
        ///         to <c>decimal</c> keeps at most 15 significant digits, for example <c>12345678901234567.89m</c>
        ///         gives <c>12345678901234600m</c>.</item>
        ///   <item>String - sets the result to a text representation of a cell value (using current culture).</item>
        ///   <item>DateTime - uses a logic of <see cref="XLCellValue.TryConvert(out DateTime)"/>. A number is a serial date of the
        ///         date system of the workbook, see <see cref="IXLWorkbook.Use1904DateSystem"/>.</item>
        ///   <item>TimeSpan - uses a logic of <see cref="XLCellValue.TryConvert(out TimeSpan, System.Globalization.CultureInfo)"/></item>
        ///   <item>XLError - if the value is of type <see cref="XLDataType.Error"/>, it will return the value.</item>
        ///   <item>Enum - tries to parse a value to a member by comparing the text of a cell value and a member name.</item>
        /// </list>
        /// </para>
        /// <para>
        /// If the <typeparamref name="T"/> is a nullable value type and the value of cell is blank or empty string, return null value.
        /// </para>
        /// <para>
        /// If the cell value can't be determined because formula function is not implemented, the method always returns <c>false</c>.
        /// </para>
        /// </summary>
        /// <typeparam name="T">The requested type into which will the value be converted.</typeparam>
        /// <param name="value">Value to store the value.</param>
        /// <returns><c>true</c> if the value was converted and the result is in the <paramref name="value"/>, <c>false</c> otherwise.</returns>
        Boolean TryGetValue<T>([MaybeNullWhen(false)] out T value);

        /// <summary>
        /// <inheritdoc cref="TryGetValue{T}"/>
        /// </summary>
        /// <remarks>Conversion logic is identical with <see cref="TryGetValue{T}"/>.</remarks>
        /// <typeparam name="T">The requested type into which will the value be converted.</typeparam>
        /// <exception cref="InvalidCastException">If the value can't be converted to the type of T</exception>
        T GetValue<T>();

        /// <summary>
        /// Return cell's value represented as a string. Doesn't use cell's formatting or style.
        /// </summary>
        String GetString();

        /// <summary>
        /// Gets the cell's value formatted depending on the cell's data type and style.
        /// </summary>
        /// <param name="culture">Culture used to format the string. If <c>null</c> (default value), use current culture.</param>
        String GetFormattedString(CultureInfo? culture = null);

        /// <summary>
        /// Returns a hyperlink for the cell, if any, or creates a new instance is there is no hyperlink.
        /// </summary>
        XLHyperlink GetHyperlink();

        /// <summary>
        /// Returns the value of the cell if it formatted as a rich text.
        /// </summary>
        /// <remarks>
        /// <para>
        /// If the cell has no rich text and no formula, the method writes the value to the cell as a rich text.
        /// </para>
        /// <para>
        /// If a formula calculates the value, the method does not change the cell. This also applies to a cell of a spill range.
        /// The returned object has the text of the result at the time of the call. The first change of its text, its format or
        /// its phonetics writes the rich text to the cell and removes the formula. In a spill range, the write removes the spill.
        /// </para>
        /// <para>
        /// The change throws <see cref="InvalidOperationException"/> and does not change the cell in these cases:
        /// </para>
        /// <list type="bullet">
        ///   <item>The cell is only a part of an array formula or a data table.</item>
        ///   <item>The cell got a different formula or content after the call. For example, a change of a different object from
        ///   this method already changed the cell. A sort or a copy to the cell also replaces the formula.</item>
        ///   <item>An insert or a delete of cells moved the formula after the call.</item>
        /// </list>
        /// <para>
        /// Then call the method again to get the current content. A new result of the same formula does not change the object. The
        /// first change then writes the old text of the object.
        /// </para>
        /// <para>
        /// A cell can have 32767 characters. A change that makes a longer text throws <see cref="ArgumentOutOfRangeException"/>
        /// and does not change the cell or the object.
        /// </para>
        /// <para>
        /// A merged cell that is not the first cell of its range does not change, the same as for a new value. The changes
        /// apply only to the returned object.
        /// </para>
        /// <para>
        /// In the header row of a table, each new text is the new name of the field. If a different field has the name, the
        /// change throws <see cref="ArgumentException"/> and does not change the cell or the object. This also applies to the
        /// text after each <c>AddText</c>. After an empty text, the field and the cell get a name such as <c>Column1</c>. The
        /// object stays empty, so <c>AddText</c> of the same object then replaces this name.
        /// </para>
        /// </remarks>
        IXLRichText GetRichText();

        /// <summary>
        /// Inserts cells above this cell. This cell and the cells below it move down.
        /// </summary>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsAbove(int numberOfRows);

        /// <summary>
        /// Inserts cells to the right of this cell. The cells to the right of it move right.
        /// </summary>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsAfter(int numberOfColumns);

        /// <summary>
        /// Inserts cells to the left of this cell. This cell and the cells to the right of it move right.
        /// </summary>
        /// <param name="numberOfColumns">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsBefore(int numberOfColumns);

        /// <summary>
        /// Inserts cells below this cell. The cells below it move down.
        /// </summary>
        /// <param name="numberOfRows">Number of cells to insert.</param>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method does not change the sheet.
        /// </exception>
        IXLCells InsertCellsBelow(int numberOfRows);

        /// <summary>
        /// Inserts the IEnumerable data elements and returns the range it occupies.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <returns>The range occupied by the inserted data, or <c>null</c> if <paramref name="data"/> is <c>null</c> or a string.</returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// The method reads each record one time. If a record throws, the sheet can keep the values of the records before it.
        /// </remarks>
        IXLRange? InsertData(IEnumerable? data);

        /// <summary>
        /// Inserts the IEnumerable data elements and returns the range it occupies.
        /// </summary>
        /// <param name="data">The IEnumerable data.</param>
        /// <param name="transpose">if set to <c>true</c> the data will be transposed before inserting.</param>
        /// <returns>The range occupied by the inserted data, or <c>null</c> if <paramref name="data"/> is <c>null</c> or a string.</returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// The method reads each record one time. If a record throws, the sheet can keep the values of the records before it.
        /// </remarks>
        IXLRange? InsertData(IEnumerable? data, Boolean transpose);

        /// <summary>
        /// Inserts the data of a data table.
        /// </summary>
        /// <param name="dataTable">The data table.</param>
        /// <returns>The range occupied by the inserted data, or <c>null</c> if <paramref name="dataTable"/> is <c>null</c>.</returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a written cell is a part of an array formula or
        /// a data table, the method removes that formula from all its cells. The other cells keep the values of the last
        /// calculation.
        /// </remarks>
        IXLRange? InsertData(DataTable? dataTable);

        /// <summary>
        /// Inserts the IEnumerable data elements as a table and returns it.
        /// <para>The new table will receive a generic name: Table#</para>
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a record throws, the sheet can keep the headings and the records
        /// before it.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// A written cell is a part of an array formula or a data table with more than one cell. Or the new table overlaps a
        /// different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable InsertTable<T>(IEnumerable<T> data);

        /// <summary>
        /// Inserts the IEnumerable data elements as a table and returns it.
        /// <para>The new table will receive a generic name: Table#</para>
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="createTable">
        /// if set to <c>true</c> it will create an Excel table.
        /// <para>if set to <c>false</c> the table will be created in memory.</para>
        /// </param>
        /// <remarks>
        /// The method removes the formulas of the written cells. If <paramref name="createTable"/> is <c>false</c> and a
        /// written cell is a part of an array formula or a data table, the method removes that formula from all its
        /// cells. The other cells keep the values of the last calculation.
        /// If a record throws, the sheet can keep the headings and the records before it.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// <paramref name="createTable"/> is <c>true</c> and a written cell is a part of an array formula or a data table with
        /// more than one cell. Or the new table overlaps a different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable InsertTable<T>(IEnumerable<T> data, Boolean createTable);

        /// <summary>
        /// Creates an Excel table from the given IEnumerable data elements.
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="tableName">Name of the table.</param>
        /// <remarks>
        /// The method removes the formulas of the written cells. If a record throws, the sheet can keep the headings and the records
        /// before it.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the workbook has the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// A written cell is a part of an array formula or a data table with more than one cell. Or the new table overlaps a
        /// different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable InsertTable<T>(IEnumerable<T> data, String? tableName);

        /// <summary>
        /// Inserts the IEnumerable data elements as a table and returns it.
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="tableName">Name of the table.</param>
        /// <param name="createTable">
        /// if set to <c>true</c> it will create an Excel table.
        /// <para>if set to <c>false</c> the table will be created in memory.</para>
        /// </param>
        /// <remarks>
        /// The method removes the formulas of the written cells. If <paramref name="createTable"/> is <c>false</c> and a
        /// written cell is a part of an array formula or a data table, the method removes that formula from all its
        /// cells. The other cells keep the values of the last calculation.
        /// If a record throws, the sheet can keep the headings and the records before it.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the sheet has the name. If <paramref name="createTable"/> is <c>true</c>,
        /// also a table of a different sheet must not have the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// <paramref name="createTable"/> is <c>true</c> and a written cell is a part of an array formula or a data table with
        /// more than one cell. Or the new table overlaps a different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable InsertTable<T>(IEnumerable<T> data, String? tableName, Boolean createTable);

        /// <summary>
        /// Inserts the DataTable data elements as a table and returns it.
        /// <para>The new table will receive a generic name: Table#</para>
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <returns>The table, or <c>null</c> if <paramref name="data"/> is <c>null</c> or has no columns.</returns>
        /// <remarks>The method removes the formulas of the written cells.</remarks>
        /// <exception cref="InvalidOperationException">
        /// A written cell is a part of an array formula or a data table with more than one cell. Or the new table overlaps a
        /// different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable? InsertTable(DataTable? data);

        /// <summary>
        /// Inserts the DataTable data elements as a table and returns it.
        /// <para>The new table will receive a generic name: Table#</para>
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="createTable">
        /// if set to <c>true</c> it will create an Excel table.
        /// <para>if set to <c>false</c> the table will be created in memory.</para>
        /// </param>
        /// <returns>The table, or <c>null</c> if <paramref name="data"/> is <c>null</c> or has no columns.</returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If <paramref name="createTable"/> is <c>false</c> and a
        /// written cell is a part of an array formula or a data table, the method removes that formula from all its
        /// cells. The other cells keep the values of the last calculation.
        /// </remarks>
        /// <exception cref="InvalidOperationException">
        /// <paramref name="createTable"/> is <c>true</c> and a written cell is a part of an array formula or a data table with
        /// more than one cell. Or the new table overlaps a different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable? InsertTable(DataTable? data, Boolean createTable);

        /// <summary>
        /// Creates an Excel table from the given DataTable data elements.
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="tableName">Name of the table.</param>
        /// <returns>The table, or <c>null</c> if <paramref name="data"/> is <c>null</c> or has no columns.</returns>
        /// <remarks>The method removes the formulas of the written cells.</remarks>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the workbook has the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// The name is a cell reference. Or a written cell is a part of an array formula or a data table with more than one cell. Or
        /// the new table overlaps a different table or the filter of the sheet. The method then writes no cell.
        /// </exception>
        IXLTable? InsertTable(DataTable? data, String? tableName);

        /// <summary>
        /// Inserts the DataTable data elements as a table and returns it.
        /// </summary>
        /// <param name="data">The table data.</param>
        /// <param name="tableName">Name of the table.</param>
        /// <param name="createTable">
        /// if set to <c>true</c> it will create an Excel table.
        /// <para>if set to <c>false</c> the table will be created in memory.</para>
        /// </param>
        /// <returns>The table, or <c>null</c> if <paramref name="data"/> is <c>null</c> or has no columns.</returns>
        /// <remarks>
        /// The method removes the formulas of the written cells. If <paramref name="createTable"/> is <c>false</c> and a
        /// written cell is a part of an array formula or a data table, the method removes that formula from all its
        /// cells. The other cells keep the values of the last calculation.
        /// </remarks>
        /// <exception cref="ArgumentException">
        /// Excel does not accept the name, or a table of the sheet has the name. If <paramref name="createTable"/> is <c>true</c>,
        /// also a table of a different sheet must not have the name. The method then does not change the workbook.
        /// </exception>
        /// <exception cref="InvalidOperationException">
        /// <paramref name="createTable"/> is <c>true</c> and a written cell is a part of an array formula or a data table with
        /// more than one cell. Or the new table overlaps a different table or the filter of the sheet. Or the name is a cell
        /// reference. The method then writes no cell.
        /// </exception>
        IXLTable? InsertTable(DataTable? data, String? tableName, Boolean createTable);

        /// <summary>
        /// Invalidate <see cref="CachedValue"/> so the formula will be re-evaluated next time <see cref="Value"/> is accessed.
        /// If cell does not contain formula nothing happens.
        /// </summary>
        void InvalidateFormula();

        Boolean IsEmpty();

        Boolean IsEmpty(XLCellsUsedOptions options);

        Boolean IsMerged();

        /// <summary>
        /// Gets the merged range that contains the cell.
        /// </summary>
        /// <returns>The merged range, or <c>null</c> if the cell is not merged.</returns>
        IXLRange? MergedRange();

        void Select();

        IXLCell SetActive(Boolean value = true);

        /// <inheritdoc cref="FormulaA1"/>
        /// <param name="formula">The formula in A1 form. An empty text removes the formula.</param>
        /// <returns>This cell.</returns>
        IXLCell SetFormulaA1(String formula);

        /// <summary>
        /// Set a dynamic array formula. The formula calculates without implicit intersection. When the result is an
        /// array, the calculation puts the values in the cells below and to the right (the spill range).
        /// </summary>
        /// <remarks>
        /// <para>
        /// If something blocks the spill range, the value of this cell is <see cref="XLError.Spill"/>. The other cells
        /// stay as they are.
        /// </para>
        /// <para>
        /// The operator <c>#</c> gives the spill range in a formula, e.g. <c>SUM(D1#)</c>. A change of a spill cell
        /// removes the values of the spill. The next calculation finds whether the result can spill again.
        /// </para>
        /// </remarks>
        /// <param name="formula">The formula in A1 form. An empty text removes the formula.</param>
        /// <returns>This cell.</returns>
        /// <exception cref="InvalidOperationException">
        /// The set removes the formula of only part of an array formula or a data table. Change all cells of the formula
        /// together, for example with <see cref="IXLRangeBase.Value"/>.
        /// </exception>
        IXLCell SetDynamicFormulaA1(String? formula);

        /// <inheritdoc cref="FormulaR1C1"/>
        /// <param name="formula">The formula in R1C1 form. An empty text removes the formula.</param>
        /// <returns>This cell.</returns>
        IXLCell SetFormulaR1C1(String formula);

        /// <summary>
        /// Set hyperlink of a cell. When user clicks on a cell with hyperlink,
        /// the Excel opens the target or moves cursor to the target cells in a
        /// worksheet. The text of hyperlink is a cell value, the hyperlink
        /// target and tooltip are defined by the <paramref name="hyperlink"/>
        /// parameter.
        /// </summary>
        /// <remarks>
        /// If the cell uses worksheet style, the method also sets <see cref="XLThemeColor.Hyperlink">
        /// hyperlink font color from theme</see> and the underline property.
        /// </remarks>
        /// <param name="hyperlink">The new cell hyperlink. Use <c>null</c> to
        ///   remove the hyperlink.</param>
        void SetHyperlink(XLHyperlink? hyperlink);

        /// <inheritdoc cref="Value"/>
        /// <returns>This cell.</returns>
        IXLCell SetValue(XLCellValue value);

        XLTableCellType TableCellType();

        /// <summary>
        /// Returns a string that represents the current state of the cell according to the format.
        /// </summary>
        /// <param name="format">A: address, F: formula, NF: number format, BG: background color, FG: foreground color, V: formatted value</param>
        string ToString(string format);

        IXLColumn WorksheetColumn();

        IXLRow WorksheetRow();
    }
}
