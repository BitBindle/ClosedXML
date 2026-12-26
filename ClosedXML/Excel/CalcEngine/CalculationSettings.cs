using System;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The states of a workbook that a function reads, but that are not the value of a cell. A change of such a state can
/// change the result of a formula, although no cell of the formula changes.
/// </summary>
[Flags]
internal enum CalculationSettings
{
    None = 0,

    /// <summary>
    /// The rows that a filter hides. <c>SUBTOTAL</c> and <c>AGGREGATE</c> ignore them.
    /// </summary>
    FilteredRows = 1,

    /// <summary>
    /// The calculation mode is a result of <c>INFO</c>.
    /// </summary>
    CalculationMode = 2,

    /// <summary>
    /// The file of the workbook is a result of <c>CELL</c>. <c>INDIRECT</c> compares its name with the name in the text.
    /// </summary>
    FileName = 4,

    /// <summary>
    /// The text of a formula is the result of <c>FORMULATEXT</c>. The new name of a sheet changes the text without a change
    /// of the value.
    /// </summary>
    FormulaText = 8,

    /// <summary>
    /// The next random number. Each calculation of <c>RAND</c>, <c>RANDARRAY</c> or <c>RANDBETWEEN</c> has a different one.
    /// </summary>
    RandomNumbers = 16,

    /// <summary>
    /// The values and the names of a different workbook. A copy of a formula from a different <see cref="XLWorkbook"/> can add some.
    /// <see cref="FormulaDependencies.ExternalBooks"/> has the numbers of the workbooks.
    /// </summary>
    ExternalBook = 32,

    All = FilteredRows | CalculationMode | FileName | FormulaText | RandomNumbers | ExternalBook
}
