using System;

namespace ClosedXML.Excel.CalcEngine.Exceptions
{
    /// <summary>
    /// A function needs an array with more than <see cref="Array.MaxItems"/> items. The call of the function gives <c>#NUM!</c>.
    /// </summary>
    internal class ArrayTooLargeException() : Exception("The array has too many items.");
}
