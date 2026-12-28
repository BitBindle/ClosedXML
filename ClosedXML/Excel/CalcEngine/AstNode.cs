using ClosedXML.Parser;
using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Base class for all AST nodes. All AST nodes must be immutable.
    /// </summary>
    internal abstract class AstNode
    {
        /// <summary>
        /// Method to accept a visitor (=call a method of visitor with correct type of the node).
        /// </summary>
        public abstract TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor);
    }

    /// <summary>
    /// A base class for all AST nodes that can be evaluated to produce a value.
    /// </summary>
    internal abstract class ValueNode : AstNode
    {
    }

    /// <summary>
    /// AST node that contains a blank, logical, number, text or an error value.
    /// </summary>
    internal class ScalarNode : ValueNode
    {
        public ScalarNode(ScalarValue value)
        {
            Value = value;
        }

        public ScalarValue Value { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// AST node that contains a constant array. Array is at least 1x1.
    /// </summary>
    internal class ArrayNode : ValueNode
    {
        public ArrayNode(Array value)
        {
            Value = value;
        }

        public Array Value { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    internal enum UnaryOp
    {
        Add,
        Subtract,
        Percentage,
        SpillRange,
        ImplicitIntersection
    }

    /// <summary>
    /// Unary expression, e.g. +123
    /// </summary>
    internal class UnaryNode : ValueNode
    {
        public UnaryNode(UnaryOp operation, ValueNode expr)
        {
            Operation = operation;
            Expression = expr;
        }

        public UnaryOp Operation { get; }

        public ValueNode Expression { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    internal enum BinaryOp
    {
        // Text operators
        Concat,
        // Arithmetic
        Add,
        Sub,
        Mult,
        Div,
        Exp,
        // Comparison operators
        Lt,
        Lte,
        Eq,
        Neq,
        Gte,
        Gt,
        // References operators
        Range,
        Union,
        Intersection
    }

    /// <summary>
    /// Binary expression, e.g. 1+2
    /// </summary>
    internal class BinaryNode : ValueNode
    {
        public BinaryNode(BinaryOp operation, ValueNode exprLeft, ValueNode exprRight)
        {
            Operation = operation;
            LeftExpression = exprLeft;
            RightExpression = exprRight;
        }

        public BinaryOp Operation { get; }

        public ValueNode LeftExpression { get; }

        public ValueNode RightExpression { get; }

        /// <summary>
        /// Is the operation in braces, e.g. <c>(A1-B1)</c>?
        /// </summary>
        internal bool IsInBraces { get; set; }

        /// <summary>
        /// Is the result of the operation the result of the formula? Then an addition or a subtraction gives zero if the
        /// result is almost zero. See <see cref="Functions.XLMath.ToZeroIfAlmostZero"/>.
        /// </summary>
        internal bool IsLastOperation { get; set; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// The function <c>LET</c>. It gives names to values, and the names and the result can use the names before them.
    /// </summary>
    internal class LetNode : ValueNode
    {
        public LetNode(IReadOnlyList<(string Name, ValueNode Value)> names, ValueNode result)
        {
            Names = names;
            Result = result;
        }

        /// <summary>
        /// The names without the prefix and their values.
        /// </summary>
        public IReadOnlyList<(string Name, ValueNode Value)> Names { get; }

        public ValueNode Result { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// The function <c>LAMBDA</c>. Its value is a function that a different part of the formula can call.
    /// </summary>
    internal class LambdaNode : ValueNode
    {
        public LambdaNode(IReadOnlyList<string> parameters, int requiredCount, ValueNode result)
        {
            Parameters = parameters;
            RequiredCount = requiredCount;
            Result = result;
        }

        /// <summary>
        /// The names of the parameters without the prefix.
        /// </summary>
        public IReadOnlyList<string> Parameters { get; }

        /// <summary>
        /// The number of parameters that a call must have. The parameters after them are optional.
        /// </summary>
        public int RequiredCount { get; }

        public ValueNode Result { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// A call of a lambda after the function that returns it, e.g. <c>LAMBDA(x,x+1)(5)</c>, or after an expression in
    /// braces, e.g. <c>(Name)(5)</c>.
    /// </summary>
    internal class LambdaCallNode : ValueNode
    {
        public LambdaCallNode(ValueNode function, IReadOnlyList<ValueNode> arguments)
        {
            Function = function;
            Arguments = arguments;
        }

        /// <summary>
        /// The function, the name or the reference before the call. For <c>F(1)(2)</c>, it is <c>F(1)</c>.
        /// </summary>
        public ValueNode Function { get; }

        public IReadOnlyList<ValueNode> Arguments { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// A function call, e.g. <c>SIN(0.5)</c>.
    /// </summary>
    internal class FunctionNode : ValueNode
    {
        public FunctionNode(string name, IReadOnlyList<ValueNode> parms) : this(null, name, parms)
        {
        }

        public FunctionNode(PrefixNode? prefix, string name, IReadOnlyList<ValueNode> parms)
        {
            Prefix = prefix;
            Name = name;
            Parameters = parms;
        }

        public PrefixNode? Prefix { get; }

        /// <summary>
        /// Name of the function.
        /// </summary>
        public string Name { get; }

        /// <summary>
        /// AST nodes for arguments of the function.
        /// </summary>
        public IReadOnlyList<ValueNode> Parameters { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// An placeholder node for AST nodes that are not yet supported in ClosedXML.
    /// </summary>
    internal class NotSupportedNode : ValueNode
    {
        public NotSupportedNode(string featureName)
        {
            FeatureName = featureName;
        }

        public string FeatureName { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// AST node for an reference to an external file in a formula.
    /// </summary>
    internal class FileNode : AstNode
    {
        /// <summary>
        /// If the file is references indirectly, numeric identifier of a file.
        /// </summary>
        public int? Numeric { get; }

        /// <summary>
        /// If a file is referenced directly, a path to the file on the disc/UNC/web link, .
        /// </summary>
        public string? Path { get; }

        public FileNode(string path)
        {
            Path = path;
        }

        public FileNode(int numeric)
        {
            Numeric = numeric;
        }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }

    /// <summary>
    /// AST node for prefix of a reference in a formula. Prefix is a specification where to look for a reference.
    /// <list type="bullet">
    /// <item>Prefix specifies a <c>Sheet</c> - used for references in the local workbook.</item>
    /// <item>Prefix specifies a <c>FirstSheet</c> and a <c>LastSheet</c> - 3D reference, references uses all sheets between first and last.</item>
    /// <item>Prefix specifies a <c>File</c>, no sheet is specified - used for named ranges in external file.</item>
    /// <item>Prefix specifies a <c>File</c> and a <c>Sheet</c> - references looks for its address in the sheet of the file.</item>
    /// </list>
    /// </summary>
    internal class PrefixNode : AstNode
    {
        public PrefixNode(FileNode? file, string? sheet, string? firstSheet, string? lastSheet)
        {
            File = file;
            Sheet = sheet;
            FirstSheet = firstSheet;
            LastSheet = lastSheet;
        }

        /// <summary>
        /// If prefix references data from another file, can be empty.
        /// </summary>
        public FileNode? File { get; }

        /// <summary>
        /// Name of the sheet, without ! or escaped quotes. Can be null in some cases e.g. reference to a named range in an another file).
        /// </summary>
        public string? Sheet { get; }

        /// <summary>
        /// If the prefix is for 3D reference, name of first sheet. Empty otherwise.
        /// </summary>
        public string? FirstSheet { get; }

        /// <summary>
        /// If the prefix is for 3D reference, name of the last sheet. Empty otherwise.
        /// </summary>
        public string? LastSheet { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

        /// <summary>
        /// Get the values of the different workbook of <see cref="File"/>.
        /// </summary>
        internal XLExternalBook GetExternalBook(XLWorkbook wb)
        {
            var index = File?.Numeric - 1;
            return (index >= 0 && index < wb.ExternalBooks.Count ? wb.ExternalBooks[index.Value] : null)
                   ?? throw new NotImplementedException("The workbook does not have the values of the different workbook for the reference.");
        }

        internal OneOf<IXLWorksheet, XLError> GetWorksheet(XLWorkbook wb)
        {
            if (FirstSheet is not null || LastSheet is not null)
                throw new InvalidOperationException("3D reference doesn't have a single sheet.");

            if (Sheet is null || !wb.TryGetWorksheet(Sheet, out XLWorksheet? worksheet))
                return XLError.CellReference;

            return OneOf<IXLWorksheet, XLError>.FromT0(worksheet);
        }

        /// <summary>
        /// Get sheets of a 3D reference, from the first to the last sheet in the order of tabs.
        /// The order of <see cref="FirstSheet"/> and <see cref="LastSheet"/> doesn't matter.
        /// </summary>
        /// <returns>The sheets or <c>null</c>, if the prefix is not for a 3D reference or the workbook doesn't contain one of the sheets.</returns>
        internal List<XLWorksheet>? GetWorksheets(XLWorkbook wb)
        {
            if (FirstSheet is null || LastSheet is null ||
                !wb.TryGetWorksheet(FirstSheet, out XLWorksheet? firstSheet) ||
                !wb.TryGetWorksheet(LastSheet, out XLWorksheet? lastSheet))
                return null;

            var from = Math.Min(firstSheet.Position, lastSheet.Position);
            var to = Math.Max(firstSheet.Position, lastSheet.Position);
            return ((IEnumerable<XLWorksheet>)wb.WorksheetsInternal)
                .Where(sheet => sheet.Position >= from && sheet.Position <= to)
                .OrderBy(sheet => sheet.Position)
                .ToList();
        }
    }

    /// <summary>
    /// AST node for a reference of an area in some sheet.
    /// </summary>
    internal class ReferenceNode : ValueNode
    {
        public ReferenceNode(PrefixNode? prefix, ReferenceArea referenceArea, bool isA1)
        {
            Prefix = prefix;
            Address = isA1 ? referenceArea.GetDisplayStringA1() : referenceArea.GetDisplayStringR1C1();
            ReferenceArea = referenceArea;
            IsA1 = isA1;
        }

        /// <summary>
        /// An optional prefix for reference item.
        /// </summary>
        public PrefixNode? Prefix { get; }

        /// <summary>
        /// An address of a reference that corresponds to <see cref="Type"/>. Always without sheet (that is in the prefix).
        /// </summary>
        public string Address { get; }

        /// <summary>
        /// An area from a parser.
        /// </summary>
        public ReferenceArea ReferenceArea { get; }

        /// <summary>
        /// Is the reference in A1 style? If <c>false</c>, then it is R1C1.
        /// </summary>
        public bool IsA1 { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

        public AnyValue GetReference(CalcContext ctx)
        {
            if (Prefix is null)
                return new Reference(GetNormalAddress(null, ctx.ReferenceAnchor));

            if (Prefix.File is not null)
                return Prefix.GetExternalBook(ctx.Workbook).GetReference(this, ctx.ReferenceAnchor);

            if (Prefix is { FirstSheet: not null, LastSheet: not null })
            {
                // 3D reference has one area for each sheet.
                var sheets = Prefix.GetWorksheets(ctx.Workbook);
                if (sheets is null)
                    return XLError.CellReference;

                // The lambda does not use the parameter, because the compiler would then make an object for each call of the method.
                var anchor = ctx.ReferenceAnchor;

                // Excel changes a range of one sheet to a normal reference.
                var areas = sheets.Select(sheet => GetNormalAddress(sheet, anchor)).ToList();
                return new Reference(areas) { IsThreeDimensional = areas.Count > 1 };
            }

            if (!Prefix.GetWorksheet(ctx.Workbook).TryPickT0(out var ws, out var err))
                return err;

            // TODO: XLRangeAddress can parse all types of reference item type, utilize known type for faster parsing + cache
            return new Reference(GetNormalAddress((XLWorksheet)ws!, ctx.ReferenceAnchor));
        }

        /// <summary>
        /// The formula keeps the text of the user, for example <c>B1:A3</c>. The calculation uses the area <c>A1:B3</c>.
        /// </summary>
        /// <param name="sheet">The sheet of the reference.</param>
        /// <param name="anchor">The cell of a relative reference in the formula of a defined name.</param>
        internal XLRangeAddress GetNormalAddress(XLWorksheet? sheet, Point anchor)
        {
            return IsA1 ? new XLRangeAddress(sheet, Address).Normalize() : new XLReference(ReferenceArea).ToRangeAddress(sheet, anchor);
        }
    }

    /// <summary>
    /// A name node in the formula. Name can refers to a generic formula, in most cases a reference, but it can be any kind of calculation (e.g. <c>A1+7</c>).
    /// </summary>
    internal class NameNode : ValueNode
    {
        public NameNode(PrefixNode? prefix, string name)
        {
            Prefix = prefix;
            Name = name;
        }

        /// <summary>
        /// An optional prefix for reference item.
        /// </summary>
        public PrefixNode? Prefix { get; }

        public string Name { get; }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);

        /// <param name="context">The context of the formula that uses the name.</param>
        /// <param name="isCall">
        /// Is the name in a call? Without a value for the name, the call is a call of an unknown function, not a use of
        /// a blocked name.
        /// </param>
        public AnyValue GetValue(CalcContext context, bool isCall = false)
        {
            if (Prefix is null && LocalNames<AnyValue>.TryGetValue(context.LocalNames, Name, out var localValue))
                return localValue;

            if (Prefix?.File is not null)
            {
                context.Workbook.ThrowIfBlockedName(null, Name);
                return Prefix.GetExternalBook(context.Workbook).GetName(Prefix.Sheet, Name, context.CalcEngine, context.ReferenceAnchor);
            }

            var ctxWs = context.Worksheet;
            var worksheet = context.NameScope ?? ctxWs;
            if (Prefix is not null)
            {
                if (!Prefix.GetWorksheet(ctxWs.Workbook).TryPickT0(out var ws, out var err))
                    return err;

                worksheet = (XLWorksheet)ws!;
            }

            if (!TryGetNameRange(worksheet, out var definedName))
            {
                if (!isCall)
                    worksheet.Workbook.ThrowIfBlockedName(null, Name);

                return XLError.NameNotRecognized;
            }

            var scope = definedName.Scope == XLNamedRangeScope.Worksheet ? worksheet : null;
            worksheet.Workbook.ThrowIfBlockedName(scope, definedName.Name);

            // Parser needs an equal sign for a union of ranges (or braces around formula)
            var nameFormula = definedName.RefersTo;
            nameFormula = nameFormula.StartsWith("=") ? nameFormula : "=" + nameFormula;
            return context.CalcEngine.EvaluateName(nameFormula, scope, context);
        }

        internal bool TryGetNameRange(IXLWorksheet ws, [NotNullWhen(true)] out IXLDefinedName? definedName)
        {
            if (ws.DefinedNames.TryGetValue(Name, out var sheetDefinedName))
            {
                definedName = sheetDefinedName;
                return true;
            }

            if (ws.Workbook.DefinedNamesInternal.TryGetValue(Name, out var bookDefinedName))
            {
                definedName = bookDefinedName;
                return true;
            }

            definedName = null;
            return false;
        }
    }

    internal class StructuredReferenceNode : ValueNode
    {
        public StructuredReferenceNode(PrefixNode? prefix, string? table, StructuredReferenceArea area, string? firstColumn, string? lastColumn)
        {
            Prefix = prefix;
            Table = table;
            Area = area;
            FirstColumn = firstColumn;
            LastColumn = lastColumn;
        }

        /// <summary>
        /// Can be empty if no prefix available.
        /// </summary>
        public PrefixNode? Prefix { get; }

        /// <summary>
        /// Table of the reference. It can be empty, if formula using the reference is within
        /// the table itself (e.g. total formulas).
        /// </summary>
        public string? Table { get; }

        /// <summary>
        /// Area of the table that is considered for the range of cell of reference.
        /// </summary>
        public StructuredReferenceArea Area { get; }

        /// <summary>
        /// First column of column range. If the reference refers to the whole table,
        /// the value is null.
        /// </summary>
        public string? FirstColumn { get; }

        /// <summary>
        /// Last column of column range. If structured reference refers only to one column,
        /// it is same as <see cref="FirstColumn"/>. If the reference refers to the whole table,
        /// the value is null.
        /// </summary>
        public string? LastColumn { get; }

        /// <summary>
        /// Get the rows of the reference.
        /// </summary>
        /// <param name="table">The table of the reference.</param>
        /// <param name="formulaRow">The row of the formula. Only a reference to this row uses it.</param>
        /// <param name="firstRow">The first row on the sheet.</param>
        /// <param name="lastRow">The last row on the sheet.</param>
        /// <param name="error">The result of the reference, if the table does not have the rows.</param>
        internal bool TryGetRows(XLTable table, int formulaRow, out int firstRow, out int lastRow, out XLError error)
        {
            // The rows are always continuous, because the grammar doesn't allow [[#Headers],[#Totals]].
            var area = table.Area;
            var hasHeaders = table.ShowHeaderRow;
            var hasTotals = table.ShowTotalsRow;
            var firstDataRow = hasHeaders ? area.TopRow + 1 : area.TopRow;
            var lastDataRow = hasTotals ? area.BottomRow - 1 : area.BottomRow;
            error = XLError.CellReference;
            switch (Area)
            {
                case StructuredReferenceArea.None:
                case StructuredReferenceArea.Data:
                    (firstRow, lastRow) = (firstDataRow, lastDataRow);
                    break;
                case StructuredReferenceArea.Headers:
                    (firstRow, lastRow) = (area.TopRow, area.TopRow);
                    return hasHeaders;
                case StructuredReferenceArea.Headers | StructuredReferenceArea.Data:
                    (firstRow, lastRow) = (area.TopRow, lastDataRow);
                    break;
                case StructuredReferenceArea.Totals:
                    (firstRow, lastRow) = (area.BottomRow, area.BottomRow);
                    return hasTotals;
                case StructuredReferenceArea.Totals | StructuredReferenceArea.Data:
                    (firstRow, lastRow) = (firstDataRow, area.BottomRow);
                    break;
                case StructuredReferenceArea.All:
                    (firstRow, lastRow) = (area.TopRow, area.BottomRow);
                    break;
                case StructuredReferenceArea.ThisRow:
                    error = XLError.IncompatibleValue;
                    (firstRow, lastRow) = (formulaRow, formulaRow);
                    return firstDataRow <= formulaRow && formulaRow <= lastDataRow;
                default:
                    throw new NotSupportedException($"Unexpected value {Area}.");
            }

            // A table can be without data rows.
            return firstRow <= lastRow;
        }

        public override TResult Accept<TContext, TResult>(TContext context, IFormulaVisitor<TContext, TResult> visitor) => visitor.Visit(context, this);
    }
}
