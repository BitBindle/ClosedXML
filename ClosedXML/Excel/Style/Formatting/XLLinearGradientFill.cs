namespace ClosedXML.Excel.Formatting;

/// <summary>
/// A linear gradient fill format of a cell.
/// </summary>
internal record XLLinearGradientFill
{
    /// <summary>
    /// The colors of the gradient and their positions.
    /// </summary>
    public required XLGradientStops Stops { get; init; }

    public required double Degrees { get; init; }
}
