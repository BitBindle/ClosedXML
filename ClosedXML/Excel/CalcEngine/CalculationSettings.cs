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
    /// The rows that a filter hides. <c>SUBTOTAL</c> ignores them.
    /// </summary>
    FilteredRows = 1,

    /// <summary>
    /// The calculation mode is a result of <c>INFO</c>.
    /// </summary>
    CalculationMode = 2,

    /// <summary>
    /// The file of the workbook is a result of <c>CELL</c>.
    /// </summary>
    FileName = 4,

    All = FilteredRows | CalculationMode | FileName
}
