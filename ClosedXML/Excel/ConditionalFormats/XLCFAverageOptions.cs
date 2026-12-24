namespace ClosedXML.Excel;

/// <summary>
/// The options of a conditional format that compares a cell with the average of the range.
/// </summary>
internal sealed record XLCFAverageOptions
{
    /// <summary>
    /// The options with the default values of the file format.
    /// </summary>
    public static readonly XLCFAverageOptions Default = new();

    /// <summary>
    /// The format is for the values above the average. If not, it is for the values below the average.
    /// </summary>
    public bool AboveAverage { get; init; } = true;

    /// <summary>
    /// The format is also for a value that is equal to the average.
    /// </summary>
    public bool EqualAverage { get; init; }

    /// <summary>
    /// The number of standard deviations between the average and the limit. The value is null if the limit is the average.
    /// </summary>
    public int? StdDev { get; init; }
}
