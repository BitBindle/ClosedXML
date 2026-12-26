using System;
using System.Collections.Generic;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// A visitor for <see cref="FormulaConverter"/> that maps one name of a function to another.
/// </summary>
internal class RenameFunctionsVisitor : ColumnKeepingRefModVisitor
{
    /// <summary>
    /// Case insensitive dictionary of function names.
    /// </summary>
    private readonly Lazy<IReadOnlyDictionary<string, string>> _functionMap;

    internal RenameFunctionsVisitor(Lazy<IReadOnlyDictionary<string, string>> functionMap)
    {
        _functionMap = functionMap;
    }

    /// <summary>
    /// Did the visitor change the name of a function?
    /// </summary>
    internal bool HasRenamed { get; private set; }

    protected override ReadOnlySpan<char> ModifyFunction(ModContext ctx, ReadOnlySpan<char> functionName)
    {
        if (_functionMap.Value.TryGetValue(functionName.ToString(), out var mapped))
        {
            HasRenamed = true;
            return mapped.AsSpan();
        }

        return functionName;
    }
}
