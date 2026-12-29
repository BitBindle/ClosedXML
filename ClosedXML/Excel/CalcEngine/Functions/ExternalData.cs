using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that get a value from a data source outside of the workbook: an OLAP cube or a program with real-time data.
/// </summary>
/// <remarks>
/// The calculation has no access to the data source. Excel gives <c>#N/A</c> if it can't find the connection or the program, so the
/// functions have this result.
/// </remarks>
internal static class ExternalData
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("CUBEKPIMEMBER", 3, 4, GetValue, FunctionFlags.Range, AllowRange.All); // Returns a property of a key performance indicator
        ce.RegisterFunction("CUBEMEMBER", 2, 3, GetValue, FunctionFlags.Range, AllowRange.All); // Returns a member or tuple of a cube
        ce.RegisterFunction("CUBEMEMBERPROPERTY", 3, 3, GetValue, FunctionFlags.Range, AllowRange.All); // Returns a property of a member of a cube
        ce.RegisterFunction("CUBERANKEDMEMBER", 3, 4, GetValue, FunctionFlags.Range, AllowRange.All); // Returns the member with a rank in a set
        ce.RegisterFunction("CUBESET", 2, 5, GetValue, FunctionFlags.Range, AllowRange.All); // Defines a set of members of a cube
        ce.RegisterFunction("CUBESETCOUNT", 1, 1, GetValue, FunctionFlags.Range, AllowRange.All); // Returns the number of items in a set
        ce.RegisterFunction("CUBEVALUE", 1, 255, GetValue, FunctionFlags.Range, AllowRange.All); // Returns an aggregated value of a cube
        ce.RegisterFunction("RTD", 3, 255, GetValue, FunctionFlags.Range, AllowRange.All); // Returns real-time data of a program
    }

    private static AnyValue GetValue(CalcContext ctx, Span<AnyValue> args)
    {
        foreach (var arg in args)
        {
            // A range or an array can have a set or a member in each item. The functions do not read them.
            if (arg.TryPickSingleError(ctx, out var error))
                return error;
        }

        return XLError.NoValueAvailable;
    }
}
