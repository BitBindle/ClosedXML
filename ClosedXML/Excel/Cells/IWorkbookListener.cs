using ClosedXML.Excel.CalcEngine.Visitors;

namespace ClosedXML.Excel;

/// <summary>
/// Listener for components that need to be notified about structural changes of a workbook
/// (adding/removing sheet, renaming). See <see cref="ISheetListener"/> for similar listener about
/// structural changes of a sheet.
/// </summary>
internal interface IWorkbookListener
{
    /// <summary>
    /// Method is called when sheet has already been renamed. Each component is responsible only
    /// for changing data in itself, not other components. The goal is to separate concerns so
    /// each component is not too dependent on others and can achieve the goal in efficient manner.
    /// </summary>
    /// <param name="oldSheetName">Old sheet name.</param>
    /// <param name="newSheetName">New sheet name, different from old one.</param>
    void OnSheetRenamed(string oldSheetName, string newSheetName);

    /// <summary>
    /// The workbook deletes a sheet. Each component changes its references to the sheet, see <see cref="DeletedSheetVisitor"/>. The
    /// workbook does not call the method for the components of the deleted sheet.
    /// </summary>
    /// <param name="visitor">The visitor that changes the formulas. It has the name of the deleted sheet.</param>
    void OnSheetDeleted(DeletedSheetVisitor visitor);

    /// <summary>
    /// A sheet has a new position. Each component changes its 3D references that lose the sheet, see <see cref="MovedSheetVisitor"/>.
    /// </summary>
    /// <param name="visitor">The visitor that changes the formulas. It has the name of the moved sheet.</param>
    void OnSheetMoved(MovedSheetVisitor visitor);

    /// <summary>
    /// The user gave a new name to a table or to its fields. Each component changes the structured references of its formulas.
    /// </summary>
    /// <param name="rename">All new names of the change.</param>
    void OnReferencesRenamed(XLReferenceRename rename);
}
