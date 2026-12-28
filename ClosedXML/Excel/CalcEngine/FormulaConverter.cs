using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;
using ParserConverter = ClosedXML.Parser.FormulaConverter;

namespace ClosedXML.Excel;

/// <summary>
/// The methods of <see cref="ParserConverter"/>, with a text that <see cref="ThisRowOperator"/> does not change. The parser
/// writes <c>T[@Sales]</c> for the column <c>T[[@Sales]]</c>.
/// This class has the name of the parser class, so the code of the library can't call the parser methods by mistake.
/// </summary>
internal static class FormulaConverter
{
    /// <inheritdoc cref="ParserConverter.ToA1"/>
    internal static string ToA1(string formulaR1C1, int row, int column)
    {
        return ThisRowOperator.AddColumnBrackets(ParserConverter.ToA1(formulaR1C1, row, column));
    }

    /// <inheritdoc cref="ParserConverter.ToR1C1"/>
    internal static string ToR1C1(string formulaA1, int row, int column)
    {
        return ThisRowOperator.AddColumnBrackets(ParserConverter.ToR1C1(formulaA1, row, column));
    }

    /// <inheritdoc cref="ParserConverter.ModifyA1(string, string, int, int, IAstFactory{TransformedSymbol, TransformedSymbol, ModContext})"/>
    internal static string ModifyA1(string formulaA1, string sheetName, int row, int column, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> factory)
    {
        return ThisRowOperator.AddColumnBrackets(ParserConverter.ModifyA1(formulaA1, sheetName, row, column, factory));
    }
}
