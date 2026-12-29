using System;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// The exception that is thrown when the strings to be parsed to an expression is invalid.
    /// </summary>
    public class ExpressionParseException : Exception
    {
        /// <summary>
        /// Initializes a new instance of the ExpressionParseException class with a 
        /// specified error message.
        /// </summary>
        /// <param name="message">The message that describes the error.</param>
        public ExpressionParseException(string message)
            : base(message)
        {
        }

        /// <summary>
        /// Does the formula have too many nesting levels for the stack of the thread, or does a <c>LAMBDA</c> call
        /// itself too many times?
        /// </summary>
        internal bool IsTooDeep { get; init; }

        /// <summary>
        /// Did a <c>LAMBDA</c> call itself too many times? Excel stops the calculation of the complete formula, and its result is
        /// <c>#NUM!</c>. A function such as <c>IFERROR</c> can't catch this error.
        /// </summary>
        internal bool IsRecursion { get; init; }

        /// <summary>
        /// Create the exception for a recursion that needs more levels than the calculation has.
        /// </summary>
        internal static ExpressionParseException CreateForRecursion()
        {
            return new ExpressionParseException("A lambda calls itself too many times.") { IsTooDeep = true, IsRecursion = true };
        }
    }
}
