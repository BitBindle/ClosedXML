namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// How a function reads the arrays that are items of an array. See <see cref="NestedArray"/>.
/// </summary>
internal enum NestedArrayItems
{
    /// <summary>
    /// The function has the rule for the references of an array, if <see cref="ReferenceItems"/> has one for this case. If not, the
    /// value of each array is <c>#VALUE!</c>.
    /// </summary>
    Default,

    /// <summary>The function reads all values of each array, e.g. <c>SUM</c>.</summary>
    AllValues,

    /// <summary>The result is <c>#N/A</c>, if the arguments have no other error, e.g. for <c>MAX</c>.</summary>
    NotAvailableError,
}
