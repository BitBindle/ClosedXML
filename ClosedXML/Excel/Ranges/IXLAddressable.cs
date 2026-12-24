namespace ClosedXML.Excel
{
    /// <summary>
    /// A very lightweight interface for entities that have an address as
    /// a rectangular range.
    /// </summary>
    public interface IXLAddressable
    {
        /// <summary>
        ///   Gets an object with the boundaries of this range.
        /// </summary>
        /// <remarks>
        /// The first address is the top left cell, and the last address is the bottom right cell. This is also true when
        /// the caller gave the corners in a different order, for example <c>B1:A3</c>.
        /// </remarks>

        IXLRangeAddress RangeAddress { get; }
    }
}
