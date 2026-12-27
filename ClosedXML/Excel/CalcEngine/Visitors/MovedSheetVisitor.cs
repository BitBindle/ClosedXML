using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for a sheet with a new position. If the first or the last sheet of a 3D reference moves to the other side of the
/// other end, the reference loses it. A 3D reference keeps its ends for each other move, as in Excel.
/// </summary>
internal sealed class MovedSheetVisitor : SheetRangeEndVisitor
{
    private readonly int _newPosition;

    /// <param name="movedSheet">The sheet with its old position.</param>
    /// <param name="newPosition">The new position. The first sheet has the position 1.</param>
    internal MovedSheetVisitor(XLWorksheet movedSheet, int newPosition)
        : base(movedSheet)
    {
        _newPosition = newPosition;
    }

    /// <remarks>
    /// A move changes only 3D references. The text around the colon can have spaces and apostrophes, e.g. <c>First : Last!A1</c> or
    /// <c>First:'Last sheet'!A1</c>.
    /// </remarks>
    internal override bool CanChange(string formula) => formula.Contains(':') && base.CanChange(formula);

    private protected override bool KeepsEnd(int changedPosition, int? otherPosition)
    {
        // The other end also moves by one position if the sheet moves to its position.
        if (otherPosition is null || changedPosition == otherPosition)
            return true;

        return changedPosition < otherPosition ? _newPosition < otherPosition : _newPosition > otherPosition;
    }
}
