using System;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Function flags that indicate what does function do. It is used by CalcEngine for calculation
    /// chain and formula execution.
    /// </summary>
    [Flags]
    internal enum FunctionFlags
    {
        /// <summary>
        /// Function that takes an input and returns an output. It is designed for a single value arguments.
        /// If scalar function is used for array formula or dynamic array formula, the function is called for each element separately.
        /// </summary>
        Scalar = 0,

        /// <summary>
        /// Non-scalar function. At least one of arguments of the function accepts a range. It means that
        /// implicit intersection works differently.
        /// </summary>
        Range = 1,

        /// <summary>
        /// Function has side effects, e.g. it changes something.
        /// </summary>
        /// <example>HYPERLINK</example>
        SideEffect = 2,

        /// <summary>
        /// Function returns array. Functions without this flag return a scalar value.
        /// CalcEngine treats such functions differently for array formulas.
        /// </summary>
        ReturnsArray = 4,

        /// <summary>
        /// Function is not deterministic.
        /// </summary>
        /// <example>RAND(), DATE()</example>
        Volatile = 8,

        /// <summary>
        /// The function is a future function (i.e. functions not present in Excel 2007). Future
        /// functions are displayed to the user with a name (e.g <c>SEC</c>), but are actually
        /// stored in the workbook with a prefix <c>_xlfn</c> (e.g. <c>_xlfn.SEC</c>).
        /// The prefix is there for backwards compatibility, to not clash with user defined
        /// functions and other such reasons. See [MS-XLSX] 2.3.3 for complete list.
        /// </summary>
        Future = 16,

        /// <summary>
        /// The parameters of the function that accept a range take an array, e.g. all parameters of SUMPRODUCT or
        /// the first parameter of INDEX. Their arguments are evaluated as an array formula, even in a normal formula,
        /// so operators don't do implicit intersection, e.g. <c>SUMPRODUCT(A1:A3*B1:B3)</c>.
        /// </summary>
        ArrayParameters = 32,

        /// <summary>
        /// The function can tell a single value from an array with one item, also when the function is calculated for each
        /// item of an argument.
        /// <list type="bullet">
        ///   <item>
        ///     A parameter that accepts a range gets a single value as it is, not as a 1x1 array. So the function finds an
        ///     error and an omitted argument, e.g. <c>XMATCH({1;2},#REF!)</c> is <c>#REF!</c>. Without the flag, the error is
        ///     an item of the array, as SUMIF needs it.
        ///   </item>
        ///   <item>
        ///     A parameter of a single value gets a blank item as a 1x1 array. Only an omitted argument is a blank value.
        ///     So the function doesn't use the default value for a blank cell, e.g. in <c>SEQUENCE(A1:A2)</c>.
        ///   </item>
        ///   <item>
        ///     The blank result of a nested function is also a 1x1 array, e.g. in <c>SEQUENCE(IFERROR(A1,1))</c>.
        ///   </item>
        /// </list>
        /// </summary>
        KeepsSingleValue = 64,

        /// <summary>
        /// In a normal formula, the function uses only the first item of an array. The flag is only for <c>INDEX</c>. <c>IF</c> and
        /// <c>CHOOSE</c> calculate each item for a parameter that accepts an array, see <see cref="FirstResultArray"/>.
        /// </summary>
        UsesFirstItem = 128,

        /// <summary>
        /// The function has one reference for each item of its arguments. The result is a <see cref="ReferencesArray"/>.
        /// </summary>
        /// <example>OFFSET</example>
        ReturnsReferences = 256
    }
}
