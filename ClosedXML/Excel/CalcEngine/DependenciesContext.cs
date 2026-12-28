using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Context for <see cref="DependenciesVisitor"/>, it is used
    /// to collect all objects a formula depends on during calculation.
    /// </summary>
    internal class DependenciesContext
    {
        private readonly Dictionary<string, ValueNode?> _nameNodes = new();

        internal DependenciesContext(SheetArea formulaArea, XLWorkbook workbook)
        {
            FormulaArea = formulaArea;
            Workbook = workbook;
        }

        /// <summary>
        /// An area of a formula, in most cases just one cell, for array formulas area of cells.
        /// </summary>
        internal SheetArea FormulaArea { get; }

        internal XLWorkbook Workbook { get; }

        /// <summary>
        /// The result. Visitor adds all areas/names formula depends on to this.
        /// </summary>
        internal FormulaDependencies Dependencies { get; } = new();

        /// <summary>
        /// Add areas to a list of areas the formula depends on. Disregards duplicate entries.
        /// </summary>
        internal void AddAreas(List<SheetArea> sheetAreas) => Dependencies.AddAreas(sheetAreas);

        /// <summary>
        /// Does the formula have a spill range operator or <c>ANCHORARRAY</c>? The result of the operator can be
        /// larger than the area of the operand, but it always contains the operand.
        /// </summary>
        internal bool HasSpillReference { get; set; }

        /// <summary>
        /// The names of <c>LET</c> and the parameters of <c>LAMBDA</c> that the visited part of the formula can use.
        /// </summary>
        internal LocalNames<LocalDependency>? LocalNames { get; set; }

        /// <summary>
        /// The sheet of the defined name that contains the visited part of the formula. A name without a sheet in this
        /// part is first a name of this sheet.
        /// </summary>
        internal XLWorksheet? NameScope { get; set; }

        /// <summary>
        /// The scopes and the formulas of the defined names that contain the visited part of the formula.
        /// </summary>
        internal HashSet<(XLWorksheet? Scope, string Formula)> VisitedNames { get; } = new();

        /// <summary>
        /// The lambda calls that contain the visited part of the formula.
        /// </summary>
        internal Stack<LambdaCall> LambdaCalls { get; } = new();

        /// <summary>
        /// The number of all visited lambda calls.
        /// </summary>
        internal int VisitedLambdaCalls { get; set; }

        /// <summary>
        /// Add all cells of the workbook to the areas the formula depends on. Use it if the areas are known only
        /// after the calculation. The part of the formula that the visitor does not know can also read each setting.
        /// </summary>
        internal void AddAllCells()
        {
            if (Dependencies.HasAllCells)
                return;

            Dependencies.HasAllCells = true;
            Dependencies.Settings = CalculationSettings.All;
            foreach (var sheet in Workbook.WorksheetsInternal)
                AddAreas(new List<SheetArea> { new(sheet.Name, Area.Full) });
        }

        /// <summary>
        /// Get the root node of the formula of a defined name. The nodes of a formula are the same for each call, so the
        /// visitor can find a lambda that calls itself.
        /// </summary>
        /// <returns>
        /// <c>false</c> if the parser can't read the formula, e.g. <c>YEAR()</c>. Each calculation of the name throws, until
        /// the name gets a different formula. So the name adds no areas. The formula still depends on its other areas.
        /// </returns>
        internal bool TryGetNameNode(string formula, [NotNullWhen(true)] out ValueNode? node)
        {
            if (!_nameNodes.TryGetValue(formula, out node))
            {
                try
                {
                    node = Workbook.CalcEngine.ParseNameFormula(formula, isValid: true);
                }
                catch (ExpressionParseException ex) when (!ex.IsTooDeep)
                {
                    node = null;
                }

                _nameNodes.Add(formula, node);
            }

            return node is not null;
        }

        /// <summary>
        /// Add name to a list of names the formula depends on. Disregards duplicate entries.
        /// </summary>
        internal void AddName(XLName name) => Dependencies.AddName(name);
    }
}
