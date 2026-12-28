namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// How a function reads each item of a <see cref="ReferencesArray"/> in a parameter that accepts a range. The kinds follow
/// recorded results of Excel in the repository DnaCalc/DnaCalc.
/// </summary>
internal enum ReferenceItems
{
    /// <summary>
    /// Each reference is <c>#VALUE!</c>, e.g. in <c>MEDIAN</c>. A function that moves items keeps the references in its result, e.g.
    /// <c>VSTACK</c>.
    /// </summary>
    ValueError,

    /// <summary>Each reference is the value of its first cell, e.g. in <c>SUM</c>.</summary>
    FirstCell,

    /// <summary>Each reference to one cell is the value of the cell, and a larger one is <c>#VALUE!</c>, e.g. in <c>XIRR</c>.</summary>
    OneCell,

    /// <summary>Each reference is a text without characters, e.g. in <c>SUMPRODUCT</c>.</summary>
    Text,

    /// <summary>Each reference is <c>#NUM!</c>, e.g. in <c>CORREL</c>.</summary>
    NumberError,

    /// <summary>Each reference is <c>#N/A</c>, e.g. in <c>AND</c>.</summary>
    NotAvailableError,

    /// <summary>
    /// The function has one result for each reference, e.g. <c>ROW</c>. In a normal formula, it uses only the first one.
    /// </summary>
    EachInArrayFormula,

    /// <summary>
    /// The function has one result for each reference, also in a normal formula, e.g. <c>SUBTOTAL</c>.
    /// </summary>
    Each,
}
