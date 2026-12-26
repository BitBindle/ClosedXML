using System;
using System.Collections.Generic;
using ClosedXML.Excel;

namespace ClosedXML.Extensions
{
    internal static class XLErrorExtensions
    {
        public static string ToDisplayString(this XLError error) =>
            error switch
            {
                XLError.CellReference => "#REF!",
                XLError.IncompatibleValue => "#VALUE!",
                XLError.DivisionByZero => "#DIV/0!",
                XLError.NameNotRecognized => "#NAME?",
                XLError.NoValueAvailable => "#N/A",
                XLError.NullValue => "#NULL!",
                XLError.NumberInvalid => "#NUM!",
                XLError.GettingData => "#GETTING_DATA",
                XLError.Spill => "#SPILL!",
                XLError.Calculation => "#CALC!",
                _ => throw new ArgumentOutOfRangeException()
            };

        /// <summary>
        /// Get the text of an error in a file. The file format has no text for the errors of dynamic array formulas.
        /// Excel writes <c>#VALUE!</c> for them.
        /// </summary>
        public static string ToFileString(this XLError error) => error.ToFileError().ToDisplayString();

        /// <summary>
        /// Get the error that a file has for an error. See <see cref="ToFileString"/>.
        /// </summary>
        public static XLError ToFileError(this XLError error) =>
            error is XLError.Spill or XLError.Calculation ? XLError.IncompatibleValue : error;
    }

    internal static class XLErrorParser
    {
        private static readonly Dictionary<string, XLError> ErrorMap = new(StringComparer.Ordinal)
        {
            ["#REF!"] = XLError.CellReference,
            ["#VALUE!"] = XLError.IncompatibleValue,
            ["#DIV/0!"] = XLError.DivisionByZero,
            ["#NAME?"] = XLError.NameNotRecognized,
            ["#N/A"] = XLError.NoValueAvailable,
            ["#NULL!"] = XLError.NullValue,
            ["#NUM!"] = XLError.NumberInvalid,
            ["#GETTING_DATA"] = XLError.GettingData,
            ["#SPILL!"] = XLError.Spill,
            ["#CALC!"] = XLError.Calculation
        };

        public static bool TryParseError(String input, out XLError error)
            => ErrorMap.TryGetValue(input.Trim(), out error);
    }
}
