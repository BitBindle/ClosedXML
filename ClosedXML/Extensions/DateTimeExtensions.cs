// Keep this file CodeMaid organised and cleaned
using System;

namespace ClosedXML.Excel;

internal static class DateTimeExtensions
{
    public static double ToSerialDateTime(this DateTime dateTime)
    {
        // Excel says 1900 was a leap year  :( Replicate an incorrect behavior thanks
        // to Lotus 1-2-3 decision from 1983...
        var oDate = dateTime.ToOADate();
        const int march1900SerialDate = 61;
        return oDate < march1900SerialDate ? oDate - 1 : oDate;
    }

    /// <summary>
    /// Get the serial date in a date system. In the 1904 date system, a date before 1904-01-01 has a negative serial date.
    /// </summary>
    public static double ToSerialDateTime(this DateTime dateTime, bool use1904DateSystem)
    {
        // The 1904 date system has no day 1900-02-29, so its serial date needs no correction.
        return use1904DateSystem
            ? (dateTime - XLHelper.Calendar1904Epoch).ToSerialDateTime()
            : dateTime.ToSerialDateTime();
    }
}
