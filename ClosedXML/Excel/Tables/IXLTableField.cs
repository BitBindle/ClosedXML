using System;

namespace ClosedXML.Excel
{
    public enum XLTotalsRowFunction
    {
        None,
        Sum,
        Minimum,
        Maximum,
        Average,
        Count,
        CountNumbers,
        StandardDeviation,
        Variance,
        Custom
    }

    public interface IXLTableField
    {
        /// <summary>
        /// Gets the corresponding column for this table field.
        /// Includes the header and footer cells
        /// </summary>
        /// <value>
        /// The column.
        /// </value>
        IXLRangeColumn Column { get; }

        /// <summary>
        /// Gets the collection of data cells for this field
        /// Excludes the header and footer cells
        /// </summary>
        /// <value>
        /// The data cells
        /// </value>
        IXLCells DataCells { get; }

        /// <summary>
        /// Gets the footer cell for the table field. 
        /// </summary>
        /// <value>
        /// The footer cell. <c>null</c>, if the table
        /// doesn't have set <see cref="IXLTable.ShowTotalsRow"/>.
        /// </value>
        IXLCell? TotalsCell { get; }

        /// <summary>
        /// Gets the header cell for the table field.
        /// </summary>
        /// <value>
        /// The header cell.<c>null</c>, if the table
        /// doesn't have set <see cref="IXLTable.ShowHeaderRow"/>.
        /// </value>
        IXLCell? HeaderCell { get; }

        /// <summary>
        /// Gets the index of the column (0-based).
        /// </summary>
        /// <value>
        /// The index.
        /// </value>
        Int32 Index { get; }

        /// <summary>
        /// Gets or sets the name/header of this table field.
        /// The corresponding header cell's value will change if you set this.
        /// </summary>
        /// <remarks>
        /// If the header cell has a formula, the name is the text of its last result. A read of the name does not calculate.
        /// A result that is equal to the text of a different header cell gets a number. A set name replaces
        /// the formula, also if the result has the same text.
        /// <para>
        /// All structured references of the workbook get a set name. This also applies to a new text of the header cell, and to a
        /// new result of a header formula after the calculation. So each reference stays at its column. If a reference can't have
        /// the name, or if the table loses the field, the reference becomes <c>#REF!</c>. The references also get the names of a
        /// removed table, because the user can add it again.
        /// </para>
        /// <para>
        /// A <c>'</c> at the start of a set name is a quote prefix, as in <see cref="IXLCell.Value"/>. The name does not have it.
        /// </para>
        /// </remarks>
        /// <value>
        /// The name.
        /// </value>
        /// <exception cref="ArgumentException">The name is empty. Or another field of the table has the name. The comparison ignores the case.</exception>
        String Name { get; set; }

        /// <summary>
        /// Gets the underlying table for this table field.
        /// </summary>
        IXLTable Table { get; }

        /// <summary>
        /// Gets or sets the totals row formula in A1 format.
        /// </summary>
        /// <value>
        /// The totals row formula a1.
        /// </value>
        /// <remarks>The formula replaces the <see cref="TotalsRowLabel"/>. An empty text removes the total.</remarks>
        String TotalsRowFormulaA1 { get; set; }

        /// <summary>
        /// Gets or sets the totals row formula in R1C1 format.
        /// </summary>
        /// <value>
        /// The totals row formula r1 c1.
        /// </value>
        /// <remarks>The formula replaces the <see cref="TotalsRowLabel"/>. An empty text removes the total.</remarks>
        String TotalsRowFormulaR1C1 { get; set; }

        /// <summary>
        /// Gets or sets the totals row function.
        /// </summary>
        /// <value>
        /// The totals row function.
        /// </value>
        /// <remarks>
        /// The function replaces the <see cref="TotalsRowLabel"/>. Its formula follows a new <see cref="Name"/>. A new formula in
        /// the <see cref="TotalsCell"/> replaces the function.
        /// <see cref="XLTotalsRowFunction.None"/> removes the formula of the cell, also a formula of the user. A label stays.
        /// </remarks>
        /// <exception cref="ArgumentOutOfRangeException">The value is not a member of the enumeration.</exception>
        XLTotalsRowFunction TotalsRowFunction { get; set; }

        /// <summary>
        /// Gets or sets the totals row label (the leftmost cell in the totals row).
        /// </summary>
        /// <value>
        /// The totals row label.
        /// </value>
        /// <exception>If the totals row is not displayed for the table.</exception>
        String? TotalsRowLabel { get; set; }

        /// <summary>
        /// Deletes this table field from the table.
        /// </summary>
        /// <exception cref="InvalidOperationException">
        /// The change would move only some cells of a table, an array formula or a data table. Or it would put a table on cells of a
        /// different table or of the autofilter of the sheet. The method moves no cell. An empty header cell can get the name of its field.
        /// </exception>
        void Delete();

        /// <summary>
        /// Determines whether all cells this table field have a consistent data type.
        /// </summary>
        Boolean IsConsistentDataType();

        /// <summary>
        /// Determines whether all cells this table field have a consistent formula.
        /// </summary>
        Boolean IsConsistentFormula();

        /// <summary>
        /// Determines whether all cells this table field have a consistent style.
        /// </summary>
        Boolean IsConsistentStyle();
    }
}
