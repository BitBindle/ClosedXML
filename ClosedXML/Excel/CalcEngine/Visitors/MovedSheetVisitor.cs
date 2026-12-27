using System;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for a sheet with a new position. If the first or the last sheet of a 3D reference moves to the other side of the
/// other end, the reference loses it. A 3D reference keeps its text for each other move, as in Excel.
/// </summary>
internal sealed class MovedSheetVisitor : SheetRangeEndVisitor
{
    private readonly int _newPosition;

    private readonly string _firstSheetText;

    private readonly string _lastSheetText;

    /// <param name="movedSheet">The sheet with its old position.</param>
    /// <param name="newPosition">The new position. The first sheet has the position 1.</param>
    internal MovedSheetVisitor(XLWorksheet movedSheet, int newPosition)
        : base(movedSheet)
    {
        _newPosition = newPosition;

        // One pair of apostrophes is around both names of a 3D reference, e.g. in 'First sheet:Last sheet'!A1.
        _firstSheetText = NameInFormula + ":";
        _lastSheetText = ":" + NameInFormula;
    }

    /// <remarks>A move does not change the references to only one sheet, so most formulas are not parsed.</remarks>
    internal override bool CanChange(string formula)
    {
        return formula.Contains(_firstSheetText, StringComparison.OrdinalIgnoreCase) || formula.Contains(_lastSheetText, StringComparison.OrdinalIgnoreCase);
    }

    private protected override bool KeepsEnd(int changedPosition, int? otherPosition)
    {
        // The other end also moves by one position if the sheet moves to its position.
        if (otherPosition is null || changedPosition == otherPosition)
            return true;

        return changedPosition < otherPosition ? _newPosition < otherPosition : _newPosition > otherPosition;
    }
}
