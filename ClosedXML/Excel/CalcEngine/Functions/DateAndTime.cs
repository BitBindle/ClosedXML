using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Numerics;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class DateAndTime
    {
        /// <summary>
        /// Serial date of 9999-12-31 in the 1900 date system.
        /// </summary>
        private const int Year10K = 2958465;

        public static void Register(FunctionRegistry ce)
        {
            var dateValue = DateValue;
            var timeValue = TimeValue;
            ce.RegisterFunction("DATE", 3, 3, Adapt(Date), FunctionFlags.Scalar); // Returns the serial number of a particular date
            ce.RegisterFunction("DATEDIF", 3, 3, Adapt(DateDif), FunctionFlags.Scalar); // Calculates the number of days, months, or years between two dates
            ce.RegisterFunction("DATEVALUE", 1, 1, Adapt(dateValue), FunctionFlags.Scalar); // Converts a date in the form of text to a serial number
            ce.RegisterFunction("DAY", 1, 1, Adapt(Day), FunctionFlags.Scalar); // Converts a serial number to a day of the month
            ce.RegisterFunction("DAYS", 2, 2, WithErrorOrder(Adapt(Days), 0, 1), FunctionFlags.Scalar | FunctionFlags.Future); // Returns the number of days between two dates.
            ce.RegisterFunction("DAYS360", 2, 3, AdaptLastOptional(Days360, false), FunctionFlags.Scalar); // Calculates the number of days between two dates based on a 360-day year
            ce.RegisterFunction("EDATE", 2, 2, WithoutOmitted(WithUnmovedTextDates(AdaptWithoutLogical(2, static (ctx, x) => EDate(ctx, x[0], x[1]), CheckStartDate), 1), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the serial number of the date that is the indicated number of months before or after the start date
            ce.RegisterFunction("EOMONTH", 2, 2, WithoutOmitted(WithUnmovedTextDates(AdaptWithoutLogical(2, static (ctx, x) => Eomonth(ctx, x[0], x[1]), CheckStartDate), 1), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the serial number of the last day of the month before or after a specified number of months
            ce.RegisterFunction("HOUR", 1, 1, Adapt(Hour), FunctionFlags.Scalar); // Converts a serial number to an hour
            ce.RegisterFunction("ISOWEEKNUM", 1, 1, Adapt(IsoWeekNum), FunctionFlags.Scalar | FunctionFlags.Future); // Returns number of the ISO week number of the year for a given date.
            ce.RegisterFunction("MINUTE", 1, 1, Adapt(Minute), FunctionFlags.Scalar); // Converts a serial number to a minute
            ce.RegisterFunction("MONTH", 1, 1, Adapt(Month), FunctionFlags.Scalar); // Converts a serial number to a month
            ce.RegisterFunction("NETWORKDAYS", 2, 3, WithoutOmitted(AdaptLastOptional(NetWorkDays), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 2); // Returns the number of whole workdays between two dates
            ce.RegisterFunction("NETWORKDAYS.INTL", 2, 4, WithoutOmitted(WithDefaults(AdaptLastTwoOptional(NetWorkDaysIntl, 1), 2, 1), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 3); // Returns the number of whole workdays between two dates with custom weekend days
            ce.RegisterFunction("NOW", 0, 0, Adapt(Now), FunctionFlags.Scalar | FunctionFlags.Volatile); // Returns the serial number of the current date and time
            ce.RegisterFunction("SECOND", 1, 1, Adapt(Second), FunctionFlags.Scalar); // Converts a serial number to a second
            ce.RegisterFunction("TIME", 3, 3, Adapt(Time), FunctionFlags.Scalar); // Returns the serial number of a particular time
            ce.RegisterFunction("TIMEVALUE", 1, 1, Adapt(timeValue), FunctionFlags.Scalar); // Converts a time in the form of text to a serial number
            ce.RegisterFunction("TODAY", 0, 0, Adapt(Today), FunctionFlags.Scalar | FunctionFlags.Volatile); // Returns the serial number of today's date
            ce.RegisterFunction("WEEKDAY", 1, 2, AdaptLastOptional(Weekday, (ScalarValue)1), FunctionFlags.Scalar); // Converts a serial number to a day of the week
            ce.RegisterFunction("WEEKNUM", 1, 2, WithoutOmitted(WithDefaults(AdaptWeekNum(), 1, 1), 1), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Converts a serial number to a number representing where the week falls numerically with a year
            ce.RegisterFunction("WORKDAY", 2, 3, WithoutOmitted(AdaptLastOptional(Workday), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 2); // Returns the serial number of the date before or after a specified number of workdays
            ce.RegisterFunction("WORKDAY.INTL", 2, 4, WithoutOmitted(WithDefaults(AdaptLastTwoOptional(WorkdayIntl, 1), 2, 1), 2), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 3); // Returns the serial number of the date before or after a specified number of workdays with custom weekend days
            ce.RegisterFunction("YEAR", 1, 1, Adapt(Year), FunctionFlags.Scalar); // Converts a serial number to a year
            ce.RegisterFunction("YEARFRAC", 2, 3, WithoutOmitted(WithUnmovedTextDates(AdaptWithoutLogical(3, static (ctx, x) => YearFrac(ctx, x[0], x[1], x[2]), CheckYearFraction, readsLastFirst: true), 2), 2), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns the year fraction representing the number of whole days between start_date and end_date

            ce.RefuseRanges("EDATE", "EOMONTH", "NETWORKDAYS", "WEEKNUM", "WORKDAY", "YEARFRAC");
            ce.RefuseRangesExcept(2, "NETWORKDAYS.INTL", "WORKDAY.INTL");
        }

        private static int BusinessDaysUntil(CalcContext ctx, int firstDay, int lastDay, ICollection<int> distinctHolidays, WeekendDays weekend)
        {
            if (firstDay > lastDay)
                return -BusinessDaysUntil(ctx, lastDay, firstDay, distinctHolidays, weekend);

            var workDays = lastDay - firstDay + 1;
            var fullWeekCount = Math.DivRem(workDays, 7, out var remainingDays);

            // find out if there are weekends during the time exceeding the full weeks
            for (var day = lastDay - remainingDays + 1; day <= lastDay; ++day)
            {
                if (weekend.Contains(day))
                    workDays--;
            }

            // subtract the weekends during the full weeks in the interval
            workDays -= fullWeekCount * (7 - weekend.WorkdaysPerWeek);

            // subtract the number of bank holidays during the time interval
            foreach (var holidayDate in distinctHolidays)
            {
                ctx.ThrowIfCancelled();
                if (firstDay <= holidayDate && holidayDate <= lastDay)
                {
                    if (!weekend.Contains(holidayDate))
                        --workDays;
                }
            }

            return workDays;
        }

        private static ScalarValue Date(CalcContext ctx, double year, double month, double day)
        {
            // Unlike most functions, values are floored - not truncated.
            year = XLMath.ToLowerWholeNumber(year);
            month = XLMath.ToLowerWholeNumber(month);
            day = XLMath.ToLowerWholeNumber(day);

            if (year >= 10000 || month is < -short.MaxValue or >= short.MaxValue)
                return XLError.NumberInvalid;

            // Excel behaves out of spec. Spec says 0-99 are interpreted as year + 1900,
            // but reality is that anything below 1900 is interpreted as year + 1900.
            // That seems to be true for both 1900 and 1904 date systems.
            if (year < 1900)
                year += 1900;

            // Excel buggy implementation :) Should probably return error,
            // but silently changes the result instead.
            if (day is < short.MinValue or > short.MaxValue)
                day = short.MaxValue;

            // Excel allows months and days outside the normal range, and adjusts the date
            // accordingly.
            var yearAdjustment = Math.Floor((month - 1d) / 12.0);
            year += yearAdjustment;
            month -= yearAdjustment * 12;

            // The years of the date system. A 1904 workbook has the same limit here, and a check of the date below.
            if (year is < 1900 or > 9999)
                return XLError.NumberInvalid;

            var startOfMonth = new DateTime((int)year, (int)month, 1).ToSerialDateTime();
            var serialDate = startOfMonth + day - 1 - ctx.DateSystemOffset;
            if (serialDate < 0 || serialDate >= ctx.DateSystemUpperLimit)
                return XLError.NumberInvalid;

            return serialDate;
        }

        private static ScalarValue DateDif(CalcContext ctx, double startDateTime, double endDateTime, string unit)
        {
            if (!TryGetDate(ctx, startDateTime, out var startSerialDate))
                return XLError.NumberInvalid;

            if (!TryGetDate(ctx, endDateTime, out var endSerialDate))
                return XLError.NumberInvalid;

            if (startSerialDate > endSerialDate)
                return XLError.NumberInvalid;

            var startDate = DateParts.From(startSerialDate);
            var endDate = DateParts.From(endSerialDate);
            unit = unit.ToUpperInvariant();

            if (unit == "Y")
            {
                // Calculate number of complete years the end date is from the start date
                var isLastYearComplete = endDate.Month > startDate.Month ||
                                         (endDate.Month == startDate.Month && endDate.Day >= startDate.Day);
                return endDate.Year - startDate.Year - (isLastYearComplete ? 0 : 1);
            }

            if (unit == "M")
            {
                // Calculate number of complete months the end date is from start date
                var isLastMonthComplete = endDate.Day >= startDate.Day;
                return (endDate.Year - startDate.Year) * 12 + endDate.Month - startDate.Month - (isLastMonthComplete ? 0 : 1);
            }

            if (unit == "D")
            {
                return endSerialDate - startSerialDate;
            }

            if (unit == "MD")
            {
                // The difference between the days in startDate and endDate, ignore year and month
                // of startDate, only days are used
                if (endDate.Day >= startDate.Day)
                    return endDate.Day - startDate.Day;

                var adjacentStartDate = startDate with
                {
                    Month = (endDate.Month - 2 + 12) % 12 + 1,
                    Year = endDate.Month > 1 ? endDate.Year : endDate.Year - 1
                };
                return endSerialDate - adjacentStartDate.SerialDate;
            }

            if (unit == "YM")
            {
                // The difference between the months in start-date and end-date. Add 12 and then
                // modulo, so result is always positive
                var isLastMonthComplete = endDate.Day >= startDate.Day;
                return (endDate.Month + 12 - startDate.Month - (isLastMonthComplete ? 0 : 1)) % 12;
            }

            if (unit == "YD")
            {
                var endFollowsStart = endDate.Month > startDate.Month || (endDate.Month == startDate.Month && endDate.Day >= startDate.Day);
                var newEndYear = startDate.Year + (endFollowsStart ? 0 : 1);
                var newEndDate = endDate with { Year = newEndYear };
                var daysDiff = newEndDate.SerialDate - startSerialDate;

                // If start date is in 1900 jan/feb, there are sometimes errors. I couldn't decipher actual logic,
                // only condition when it happens. Based on the Excel vs ClosedXML comparisons, it seems to work.
                if (startSerialDate <= 60 && endDate is { Year: > 1900, Month: 3 } && endDate.Day < startDate.Day)
                    daysDiff--;

                return daysDiff;
            }

            return XLError.NumberInvalid;
        }

        private static ScalarValue DateValue(CalcContext ctx, ScalarValue value)
        {
            if (!value.TryPickText(out var text, out var error))
                return error;

            // VALUE also reads the texts of the second method, e.g. "January 2020".
            if (!ScalarValue.ToSerialDateTime(text, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem, out var serialDateTime) &&
                !Text.TryParseLongDate(text, ctx.Culture, ctx.Use1904DateSystem, out serialDateTime))
                return XLError.IncompatibleValue;

            return Math.Truncate(serialDateTime);
        }

        private static ScalarValue Day(CalcContext ctx, double serialDateTime)
        {
            if (!TryGetDate(ctx, RoundToSecond(serialDateTime), out var serialDate))
                return XLError.NumberInvalid;

            return DateParts.From(serialDate).Day;
        }

        private static ScalarValue Days(CalcContext ctx, double endSerialDate, double startSerialDate)
        {
            if (!TryGetDate(ctx, startSerialDate, out var startDate))
                return XLError.NumberInvalid;

            if (!TryGetDate(ctx, endSerialDate, out var endDate))
                return XLError.NumberInvalid;

            return endDate - startDate;
        }

        private static ScalarValue Days360(CalcContext ctx, double startDateTime, double endDateTime, bool isEuropean)
        {
            if (!TryGetDate(ctx, RoundToSecond(startDateTime), out var startDate))
                return XLError.NumberInvalid;

            if (!TryGetDate(ctx, RoundToSecond(endDateTime), out var endDate))
                return XLError.NumberInvalid;

            return Days360(ctx, startDate, endDate, isEuropean);
        }

        private static int Days360(CalcContext ctx, int startSerialDate, int endSerialDate, bool isEuropean)
        {
            var startDate = DateParts.From(startSerialDate);
            var (startYear, startMonth, startDay) = startDate;
            var (endYear, endMonth, endDay) = DateParts.From(endSerialDate);

            if (isEuropean)
            {
                if (startDay == 31)
                    startDay = 30;

                if (endDay == 31)
                    endDay = 30;
            }
            else
            {
                // There are several descriptions of the US algorithm: spec, wikipedia, function help,
                // ODF. Out of these, only ODF is correct (rest is incomplete/has different results).
                if (startDate.IsLastDayOfMonth())
                    startDay = 30;

                if (endDay == 31 && startDay == 30)
                    endDay = 30;
            }

            return 360 * (endYear - startYear) + 30 * (endMonth - startMonth) + (endDay - startDay);
        }

        /// <summary>
        /// Excel checks the start date of <c>EDATE</c> and <c>EOMONTH</c> before it reads the number of months.
        /// </summary>
        private static bool CheckStartDate(CalcContext ctx, int index, ReadOnlySpan<double> args)
        {
            return index != 0 || TryGetDateFrom1900(ctx, args[0], out _);
        }

        /// <summary>
        /// Excel checks the basis of <c>YEARFRAC</c> first, and then each date.
        /// </summary>
        private static bool CheckYearFraction(CalcContext ctx, int index, ReadOnlySpan<double> args)
        {
            return index < 2 ? TryGetDateFrom1900(ctx, args[index], out _) : DayCount.TryCreate(args[index], out _);
        }

        private static ScalarValue EDate(CalcContext ctx, double startSerialDate, double monthOffset)
        {
            if (!TryGetDateFrom1900(ctx, startSerialDate, out var startSerial))
                return XLError.NumberInvalid;

            if (!TryGetMonthsOffset(monthOffset, out var months))
                return XLError.NumberInvalid;

            var startDate = DateParts.From(startSerial);
            var endDate = startDate.AddMonths(months);
            return endDate.ToSerialDate(ctx)
                .Match<ScalarValue>(d => d, e => e);
        }

        private static ScalarValue Eomonth(CalcContext ctx, double startSerialDate, double monthOffset)
        {
            if (!TryGetDateFrom1900(ctx, startSerialDate, out var startSerial))
                return XLError.NumberInvalid;

            if (!TryGetMonthsOffset(monthOffset, out var months))
                return XLError.NumberInvalid;

            var startDate = DateParts.From(startSerial);
            var endDate = startDate.AddMonths(months);
            var endOfMonth = endDate.EndOfMonth();
            return endOfMonth.ToSerialDate(ctx)
                .Match<ScalarValue>(d => d, e => e);
        }

        private static ScalarValue Hour(CalcContext ctx, double serialTime)
        {
            return GetTimeComponent(ctx, serialTime, TimeComponent.Hour);
        }

        private static ScalarValue IsoWeekNum(CalcContext ctx, double serialDateTime)
        {
            // Uses ISO week algorithm from Wikipedia
            if (!TryGetDate(ctx, serialDateTime, out var serialDate))
                return XLError.NumberInvalid;

            var date = DateParts.From(serialDate);

            // Normalized to Monday = 1, Sunday = 7
            var dayOfWeek = ((int)date.DayOfWeek + 6) % 7 + 1;
            var week = (10 + date.DayOfYear - dayOfWeek) / 7;

            if (week < 1)
                return Weeks(date.Year - 1);

            if (week > Weeks(date.Year))
                return 1;

            return week;

            // Returns day of a week on the last day of a year - Dec 31
            static int DayOfWeekDec31(int year)
            {
                return (year + year / 4 - year / 100 + year / 400) % 7;
            }

            static int Weeks(int year)
            {
                // Year ends on Thursday
                if (DayOfWeekDec31(year) == 4)
                    return 53;

                // Previous year ends on Wednesday
                if (DayOfWeekDec31(year - 1) == 3)
                    return 53;

                return 52;
            }
        }

        private static ScalarValue Minute(CalcContext ctx, double serialTime)
        {
            return GetTimeComponent(ctx, serialTime, TimeComponent.Minute);
        }

        private static ScalarValue Month(CalcContext ctx, double serialDateTime)
        {
            if (!TryGetDate(ctx, RoundToSecond(serialDateTime), out var serialDate))
                return XLError.NumberInvalid;

            return DateParts.From(serialDate).Month;
        }

        private static ScalarValue NetWorkDays(CalcContext ctx, ScalarValue startDate, ScalarValue endDate, AnyValue holidays)
        {
            return NetWorkDays(ctx, startDate, endDate, WeekendDays.SaturdaySunday, holidays);
        }

        private static ScalarValue NetWorkDaysIntl(CalcContext ctx, ScalarValue startDate, ScalarValue endDate, ScalarValue weekendArg, AnyValue holidays)
        {
            if (!WeekendDays.Parse(ctx, weekendArg, XLError.IncompatibleValue).TryPickT0(out var weekend, out var weekendError))
                return weekendError;

            return NetWorkDays(ctx, startDate, endDate, weekend, holidays);
        }

        private static ScalarValue NetWorkDays(CalcContext ctx, ScalarValue startDate, ScalarValue endDate, WeekendDays weekend, AnyValue holidays)
        {
            if (!TryGetDate(ctx, startDate, out var startSerialDate, out var startDateError))
                return startDateError;

            if (!TryGetDate(ctx, endDate, out var endSerialDate, out var endDateError))
                return endDateError;

            // Use set to skip duplicate values
            var allHolidays = new HashSet<int>();
            foreach (var holidayValue in ctx.GetNonBlankValues(holidays))
            {
                ctx.ThrowIfCancelled();
                if (!TryGetDate(ctx, holidayValue, out var holidayDate, out var error))
                    return error;

                allHolidays.Add(holidayDate);
            }

            return BusinessDaysUntil(ctx, startSerialDate, endSerialDate, allHolidays, weekend);
        }

        private static ScalarValue Now(CalcContext ctx)
        {
            return CalculationRecorder.GetLocalNow(ctx.TimeProvider).DateTime.ToSerialDateTime(ctx.Use1904DateSystem);
        }

        private static ScalarValue Second(CalcContext ctx, double serialDate)
        {
            return GetTimeComponent(ctx, serialDate, TimeComponent.Second);
        }

        private static ScalarValue Time(CalcContext ctx, double hour, double minute, double second)
        {
            if (!TryGetComponent(hour, out var hourFloored))
                return XLError.NumberInvalid;

            if (!TryGetComponent(minute, out var minuteFloored))
                return XLError.NumberInvalid;

            if (!TryGetComponent(second, out var secondFloored))
                return XLError.NumberInvalid;

            const double secondsInDay = 24 * 60 * 60;
            var seconds = hourFloored * 3600d + minuteFloored * 60d + secondFloored;
            return seconds >= 0 ? seconds / secondsInDay % 1.0 : XLError.NumberInvalid;

            static bool TryGetComponent(double value, out int truncated)
            {
                value = XLMath.ToLowerWholeNumber(value);
                if (value is < short.MinValue or > short.MaxValue)
                {
                    truncated = default;
                    return false;
                }

                truncated = checked((int)value);
                return true;
            }
        }

        private static ScalarValue TimeValue(CalcContext ctx, ScalarValue value)
        {
            if (!value.TryPickText(out var text, out var error))
                return error;

            if (!ScalarValue.ToSerialDateTime(text, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem, out var serialDateTime))
                return XLError.IncompatibleValue;

            return serialDateTime % 1.0;
        }

        private static ScalarValue Today(CalcContext ctx)
        {
            return CalculationRecorder.GetLocalNow(ctx.TimeProvider).Date.ToSerialDateTime(ctx.Use1904DateSystem);
        }

        private static ScalarValue Weekday(CalcContext ctx, ScalarValue date, ScalarValue flag)
        {
            // Omitted flag is 1, but blank (e.g. empty argument) is 0
            var hasFlag = flag.ToNumber(ctx).TryPickT0(out var flagValue, out var flagError);
            if (!TryGetDate(ctx, date, out var serialDate, out var dateError, isWeekday: true))
            {
                // Excel converts both arguments to numbers before it checks if the first one is a date.
                return dateError == XLError.NumberInvalid && !date.IsError && !hasFlag ? flagError : dateError;
            }

            if (!hasFlag)
                return flagError;

            var result = Weekday(serialDate, (int)XLMath.ToWholeNumber(flagValue));

            if (!result.TryPickT0(out var weekday, out var weekdayError))
                return weekdayError;

            return weekday;
        }

        private static OneOf<int, XLError> Weekday(int serialDate, int startFlag)
        {
            // There are two offsets:
            // - what is the starting day
            // - how are days numbered (0-6, 1-7 ...)
            int? weekStartOffset = startFlag switch
            {
                1 => 0, // Sun
                2 => 6, // Mon
                3 => 6, // Mon
                11 => 6, // Mon
                12 => 5, // Tue
                13 => 4, // Wed
                14 => 3, // Thu
                15 => 2, // Fri
                16 => 1, // Sat
                17 => 0, // Sunday
                _ => null,
            };
            if (weekStartOffset is null)
                return XLError.NumberInvalid;

            var numberOffset = startFlag == 3 ? 0 : 1;

            // The date is a serial date of the 1900 date system and is not negative. So there is no need to deal with UTC vs Gregorian calendar.
            // It is affected by 1900 bug, so no accurate weekdays before 1900-02-29. It was Wednesday BTW :)
            var weekday = WeekdayCalc(serialDate, weekStartOffset.Value, numberOffset);
            return weekday;
        }

        /// <summary>
        /// Calculate week day. No checks. The default form is form 3 (week starts at Sun, range 1..7). 
        /// </summary>
        private static int WeekdayCalc(int serialDate, int weekStartOffset = 0, int numberOffset = 1)
        {
            return (serialDate + 6 + weekStartOffset) % 7 + numberOffset;
        }

        /// <summary>
        /// Excel checks the date of <c>WEEKNUM</c> before it reads the type.
        /// </summary>
        private static CalcEngineFunction AdaptWeekNum()
        {
            var withType = AdaptWithoutLogical(2, static (ctx, x) => WeekNum(ctx, x[0], x[1]), CheckDate);
            var withoutType = AdaptWithoutLogical(1, static (ctx, x) => WeekNum(ctx, x[0], 1), CheckDate);
            return (ctx, args) => (args.Length > 1 ? withType : withoutType)(ctx, args);

            static bool CheckDate(CalcContext ctx, int index, ReadOnlySpan<double> args)
            {
                return index != 0 || TryGetDate(ctx, args[0], out int _);
            }
        }

        private static ScalarValue WeekNum(CalcContext ctx, double serialDateTime, double weekStartFlag)
        {
            if (!TryGetDate(ctx, serialDateTime, out var serialDate))
                return XLError.NumberInvalid;

            var flag = (int)XLMath.ToWholeNumber(weekStartFlag);
            var firstDayOfWeek = flag switch
            {
                1 => DayOfWeek.Sunday,
                2 => DayOfWeek.Monday,
                11 => DayOfWeek.Monday,
                12 => DayOfWeek.Tuesday,
                13 => DayOfWeek.Wednesday,
                14 => DayOfWeek.Thursday,
                15 => DayOfWeek.Friday,
                16 => DayOfWeek.Saturday,
                17 => DayOfWeek.Sunday,
                21 => DayOfWeek.Monday,
                _ => (DayOfWeek)(-1),
            };

            if (firstDayOfWeek < 0)
                return XLError.NumberInvalid;

            // Use existing function
            if (flag == 21)
                return IsoWeekNum(ctx, serialDateTime);

            // When checking all values against Excel, there were two cases when week is 0
            if (serialDate == 0 && firstDayOfWeek == DayOfWeek.Sunday)
                return 0;

            var date = DateParts.From(serialDate);
            var startOfYearDate = (int)(new DateTime(date.Year, 1, 1).ToSerialDateTime());
            var startOfYearDayOfWeek = (DayOfWeek)((startOfYearDate + 6) % 7);
            var startOfWeekAdjust = firstDayOfWeek - startOfYearDayOfWeek;

            // In 1-17 flags, the start of a week must be at Jan 1st or in few last days of
            // previous year. Otherwise some first days of this year wouldn't belong to first
            // week, but last week of previous year (that is how ISO behaves).
            if (startOfWeekAdjust > 0)
                startOfWeekAdjust -= 7;

            var firstWeekStartDate = startOfYearDate + startOfWeekAdjust;
            var weekNum = (serialDate - firstWeekStartDate) / 7;
            return weekNum + 1;
        }

        private static ScalarValue Workday(CalcContext ctx, ScalarValue startDateScalar, ScalarValue dayOffsetValue, AnyValue holidays)
        {
            return Workday(ctx, startDateScalar, dayOffsetValue, static () => WeekendDays.SaturdaySunday, holidays, false);
        }

        private static ScalarValue WorkdayIntl(CalcContext ctx, ScalarValue startDateScalar, ScalarValue dayOffsetValue, ScalarValue weekendArg, AnyValue holidays)
        {
            return Workday(ctx, startDateScalar, dayOffsetValue, GetWeekend, holidays, true);

            OneOf<WeekendDays, XLError> GetWeekend()
            {
                // Excel reads a single holiday before the weekend, but a list of holidays after it.
                if (holidays.TryPickSingleError(ctx, out var holidayError))
                    return holidayError;

                if (!holidays.IsReference && holidays.TryPickScalar(out var holiday, out _) && !holiday.ToNumber(ctx).TryPickT0(out _, out holidayError))
                    return holidayError;

                if (!WeekendDays.Parse(ctx, weekendArg, XLError.NumberInvalid).TryPickT0(out var weekend, out var weekendError))
                    return weekendError;

                return weekend.WorkdaysPerWeek == 0 ? XLError.IncompatibleValue : weekend;
            }
        }

        private static ScalarValue Workday(CalcContext ctx, ScalarValue startDateScalar, ScalarValue dayOffsetValue, Func<OneOf<WeekendDays, XLError>> getWeekend, AnyValue holidays, bool readsBlankCells)
        {
            if (!TryGetDate(ctx, startDateScalar, out var startDate, out var startDateError))
                return startDateError;

            if (dayOffsetValue.IsLogical)
                return XLError.IncompatibleValue;

            if (!dayOffsetValue.ToNumber(ctx).TryPickT0(out var dayOffsetDouble, out var dayOffsetError))
                return dayOffsetError;

            // The result would not be a valid date. The check also prevents an overflow in the calculation.
            if (dayOffsetDouble is < -Year10K or > Year10K)
                return XLError.NumberInvalid;

            // A part of a day before the start date is one more day. Unlike DATE, Excel also rounds 0.9999999 down. But the
            // error of a binary fraction is not a part of a day, e.g. in -(0.1+0.2)*10.
            var dayOffset = (int)Math.Floor(XLMath.SnapToInteger(dayOffsetDouble));

            // When offset is zero, return the startDate, regardless if it is Saturday or Sunday.
            var firstDate = startDate - ctx.DateSystemOffset;
            if (dayOffset == 0)
                return firstDate;

            // Without weekends and holidays, the result is this date. Excel checks it before it reads the other arguments.
            if (firstDate + dayOffset < 0 || firstDate + dayOffset >= ctx.DateSystemUpperLimit)
                return XLError.NumberInvalid;

            if (!getWeekend().TryPickT0(out var weekend, out var weekendError))
                return weekendError;

            var cmp = dayOffset > 0 ? Comparer<int>.Default : Comparer<int>.Create(static (x, y) => y.CompareTo(x));
            var oneDay = dayOffset > 0 ? 1 : -1; // One day in a specified direction

            if (!GetHolidays(cmp).TryPickT0(out var orderedHolidays, out var holidaysError))
                return holidaysError;

            // The algorithm should count workdays for each segment between holiday days
            // and sum them up.

            // A date up to which we have counted workdays. It is inclusive, so if
            // the lastDateSoFar is a workday, it is already counted in workdaysSoFar.
            var lastDateSoFar = startDate;

            // Number of workdays that have already been processed from startDate up to
            // the lastDateSoFar (inclusive).
            var workdaysSoFar = 0;
            var startIsHoliday = orderedHolidays.Count > 0 && orderedHolidays[0] == startDate;
            for (var i = startIsHoliday ? 1 : 0; i < orderedHolidays.Count; ++i)
            {
                ctx.ThrowIfCancelled();
                var holidayDate = orderedHolidays[i];

                // Because workdays up to and including lastDateSoFar has already been counted, we add + 1.
                // The holidayDate is not a weekend day (it has been filtered out).
                // Because we know there is no holiday between lastDateSoFar (which might have been
                // a holiday or not) + 1 (by adding 1, we are sure it's not counted).
                // We are counting up to and including holidayDate. We can't use `holidayDate-1`, because
                // if two holidays were next to each other, the `holidayDate-1` might be *before* `lastDateSoFar+1`.
                // When days are same, BusinessDaysUntil returns 1 regardless of direction, so add a condition.
                var segmentWorkdays = lastDateSoFar + oneDay != holidayDate
                    ? BusinessDaysUntil(ctx, lastDateSoFar + oneDay, holidayDate, System.Array.Empty<int>(), weekend)
                    : oneDay;

                if (cmp.Compare(workdaysSoFar + segmentWorkdays, dayOffset) > 0)
                {
                    // We know that the target day for desired dayOffset is in this segment.
                    // Possibly at the start, in the middle or at the end. Because of it,
                    // we know that there are no holidays from `lastDateSoFar..{resultDate}`.
                    break;
                }

                // The segment workdays include holidayDate as a workday, use -1 so it is not counted.
                workdaysSoFar += segmentWorkdays - oneDay;
                lastDateSoFar = holidayDate;
            }

            // At this point, we can just have to find the target date without any interference from holidays.
            var remainingWorkdays = dayOffset - workdaysSoFar;
            var weekCount = Math.DivRem(remainingWorkdays, weekend.WorkdaysPerWeek, out var remaining);

            // When we start on Sunday and want 5 dayOffset, ensure that we end up on friday of same week, not Sunday.
            if (remaining == 0)
            {
                // We know that weekCount is at least 1, so decreasing one won't go negative.
                weekCount -= oneDay;
                remaining += oneDay * weekend.WorkdaysPerWeek;
            }

            var workday = lastDateSoFar + weekCount * 7;
            while (remaining != 0)
            {
                do
                {
                    workday += oneDay;
                } while (weekend.Contains(workday));
                remaining -= oneDay;
            }

            var serialDate = workday - ctx.DateSystemOffset;
            if (serialDate < 0 || serialDate >= ctx.DateSystemUpperLimit)
                return XLError.NumberInvalid;

            return serialDate;

            OneOf<List<int>, XLError> GetHolidays(IComparer<int> comparer)
            {
                // Use set to skip duplicate values
                var distinctHolidays = new HashSet<int>();
                var count = 0L;
                foreach (var holidayValue in ctx.GetNonBlankValues(holidays))
                {
                    ctx.ThrowIfCancelled();
                    if (!TryGetDate(ctx, holidayValue, out var holidayDate, out var error))
                        return error;

                    AddHoliday(holidayDate);
                    count++;
                }

                // For WORKDAY.INTL, a blank cell is the first day of the date system.
                if (readsBlankCells && holidays.TryPickArea(out var area, out _) && count < area.Size)
                    AddHoliday(ctx.DateSystemOffset);

                // Distinct, ordered holidays during a workweek
                var sortedHolidays = new List<int>(distinctHolidays);
                sortedHolidays.Sort(comparer);
                return sortedHolidays;

                void AddHoliday(int date)
                {
                    if (comparer.Compare(date, startDate) >= 0 && !weekend.Contains(date))
                        distinctHolidays.Add(date);
                }
            }
        }

        private static ScalarValue Year(CalcContext ctx, double serialDateTime)
        {
            if (!TryGetDate(ctx, RoundToSecond(serialDateTime), out var serialDate))
                return XLError.NumberInvalid;

            return DateParts.From(serialDate).Year;
        }

        private static ScalarValue YearFrac(CalcContext ctx, double startDateTime, double endDateTime, double basis)
        {
            if (!TryGetDateFrom1900(ctx, startDateTime, out var startDate))
                return XLError.NumberInvalid;

            if (!TryGetDateFrom1900(ctx, endDateTime, out var endDate))
                return XLError.NumberInvalid;

            if (!DayCount.TryCreate(basis, out var dayCount))
                return XLError.NumberInvalid;

            // The order of the dates has no effect.
            if (startDate > endDate)
                (startDate, endDate) = (endDate, startDate);

            var start = DateParts.From(startDate + ctx.DayCountOffset);
            var end = DateParts.From(endDate + ctx.DayCountOffset);
            return dayCount.GetDays(start, end) / dayCount.GetYearLength(ctx, start, end);
        }

        /// <summary>
        /// Get the serial date of the 1900 date system for a date argument.
        /// </summary>
        private static bool TryGetDate(CalcContext ctx, ScalarValue value, out int serialDate, out XLError error, bool isWeekday = false)
        {
            // For some reason, Excel dislikes logical for things that are "date" in functions.
            // Someone likely though it was a good idea 40yrs ago.
            if (value.IsLogical && !isWeekday)
            {
                serialDate = default;
                error = XLError.IncompatibleValue;
                return false;
            }

            if (!value.ToNumber(ctx).TryPickT0(out var serialDateTime, out error))
            {
                serialDate = default;
                return false;
            }

            if (isWeekday)
                serialDateTime = RoundToSecond(serialDateTime);

            error = XLError.NumberInvalid;
            return TryGetDate(ctx, serialDateTime, out serialDate);
        }

        private static bool TryGetMonthsOffset(double monthsOffset, out int months)
        {
            // Limit enough so integer math won't overflow when added to a date
            if (monthsOffset is < -9999 * 12 or > 9999 * 12)
            {
                months = default;
                return false;
            }

            months = checked((int)monthsOffset);
            return true;
        }

        /// <summary>
        /// Get the serial date of the 1900 date system, or <c>false</c> if the date system of the workbook does not have the
        /// date. The functions calculate with the 1900 date system, and only their results are in the date system of the workbook.
        /// </summary>
        internal static bool TryGetDate(CalcContext ctx, double serialDateTime, out int serialDate)
        {
            // The time of the last day is also valid.
            if (serialDateTime < 0 || serialDateTime >= ctx.DateSystemUpperLimit)
            {
                serialDate = default;
                return false;
            }

            serialDate = checked((int)Math.Truncate(serialDateTime)) + ctx.DateSystemOffset;
            return true;
        }

        /// <summary>
        /// As <see cref="TryGetDate(CalcContext, double, out int)"/>, but a date before 1904 is also valid in the 1904 date
        /// system. Its serial date is negative.
        /// </summary>
        private static bool TryGetDateFrom1900(CalcContext ctx, double serialDateTime, out int serialDate)
        {
            if (serialDateTime >= 0)
                return TryGetDate(ctx, serialDateTime, out serialDate);

            var serialDate1900 = Math.Floor(serialDateTime) + ctx.DateSystemOffset;
            serialDate = serialDate1900 >= 0 ? (int)serialDate1900 : default;
            return serialDate1900 >= 0;
        }

        /// <summary>
        /// Round a date and time to the nearest second. Excel shows the time in seconds, and the functions for the parts of
        /// a date and a time use the same value. So the last half second of a day is a part of the next day.
        /// </summary>
        private static double RoundToSecond(double serialDateTime)
        {
            const double secondsInDay = 24 * 60 * 60;

            // A negative number is not a date, also if it is nearly zero.
            return serialDateTime < 0 ? serialDateTime : Math.Floor(serialDateTime * secondsInDay + 0.5) / secondsInDay;
        }

        private enum TimeComponent
        {
            Hour,
            Minute,
            Second,
        }

        /// <summary>
        /// Get a part of the time. The steps are the ones of Excel, because the binary fractions of a time can change the result.
        /// For example, <c>SECOND(0.9288368055555555)</c> is <c>31</c>.
        /// </summary>
        private static ScalarValue GetTimeComponent(CalcContext ctx, double serialTime, TimeComponent component)
        {
            const double halfSecond = 0.5 / (24 * 60 * 60);
            var rounded = serialTime + halfSecond;
            if (serialTime < 0 || rounded >= ctx.DateSystemUpperLimit)
                return XLError.NumberInvalid;

            var hours = (rounded - Math.Floor(rounded)) * 24;
            var hour = Math.Floor(hours);
            if (component == TimeComponent.Hour)
                return hour;

            var minutes = (hours - hour) * 60;
            var minute = Math.Floor(minutes);
            return component == TimeComponent.Minute ? minute : Math.Floor((minutes - minute) * 60);
        }

        /// <summary>
        /// A date type unconstrained by DateTime limitations (1900-01-00 or 1900-02-29).
        /// Has some similar methods as DateTime, but without limit checks.
        /// </summary>
        internal readonly record struct DateParts(int Year, int Month, int Day)
        {
            private const int DaysPer400Years = 146097;

            private static readonly int[] DaysToMonth365 = { 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 365 };

            private static readonly int[] DaysToMonth366 = { 0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335, 366 };

            /// <summary>
            /// The date of the serial number 0 in the 1900 date system.
            /// </summary>
            internal static readonly DateParts Epoch1900 = new(1900, 1, 0);

            internal static readonly DateParts Feb29 = new(1900, 2, 29);

            /// <summary>
            /// The serial date of the 1900 date system. A coupon period can also start before 1900 or end after 9999. Such
            /// a date uses the same day of a different year, because 400 years always have the same number of days.
            /// </summary>
            internal int SerialDate => Year switch
            {
                < 1900 => (this with { Year = Year + 400 }).SerialDate - DaysPer400Years - 1, // Don't count 1900-02-29.
                > 9999 => (this with { Year = Year - 400 }).SerialDate + DaysPer400Years,
                _ => (int)(new DateTime(Year, Month, 1).ToSerialDateTime()) + Day - 1,
            };

            public DayOfWeek DayOfWeek => (DayOfWeek)((WeekdayCalc(SerialDate) + 7 - 1) % 7);

            /// <summary>
            /// Return day of year, starting from 1 to 365/366. Counts 1900 as 366 leap year.
            /// </summary>
            public int DayOfYear
            {
                get
                {
                    var startOfYear = new DateParts(Year, 1, 1);
                    return SerialDate - startOfYear.SerialDate + 1;
                }
            }

            public static bool operator >(DateParts left, DateParts right) => left.CompareTo(right) > 0;

            public static bool operator <(DateParts left, DateParts right) => left.CompareTo(right) < 0;

            private int CompareTo(DateParts other) => (Year, Month, Day).CompareTo((other.Year, other.Month, other.Day));

            /// <param name="serialDate">A serial date of the 1900 date system.</param>
            internal static DateParts From(int serialDate)
            {
                // Return value for 1900-01-00
                if (serialDate == 0)
                    return Epoch1900;

                // Everyone loves 29th Feb 1900
                if (serialDate == 60)
                    return Feb29;

                // January and February 1900. Because of non-existent feb29, adjust by one day
                if (serialDate < 60)
                    serialDate++;

                // The next day of the last date of Excel is in the year 10000.
                if (serialDate > XLHelper.Calendar1900UpperLimit - 1)
                {
                    var date = From(serialDate - DaysPer400Years);
                    return date with { Year = date.Year + 400 };
                }

                return From(DateTime.FromOADate(serialDate));
            }

            private static int DaysInMonth(int year, int month)
            {
                Debug.Assert(month is >= 1 and <= 12);
                var daysToMonth = IsLeapYear(year) ? DaysToMonth366 : DaysToMonth365;
                return daysToMonth[month] - daysToMonth[month - 1];
            }

            internal static bool IsLeapYear(int year)
            {
                return year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
            }

            private static DateParts From(DateTime date)
            {
                return new DateParts(date.Year, date.Month, date.Day);
            }

            internal bool IsLastDayOfMonth()
            {
                // 1900-02-29 is last day of a month per Excel, thus we have:
                // * return true for that date
                if (this == Feb29)
                    return true;

                // * can't return true for real end of month
                if (Year == 1900 && Month == 2 && Day == 28)
                    return false;

                return Day == DaysInMonth(Year, Month);
            }

            internal DateParts AddMonths(int months)
            {
                var shiftedMonth = Month + months - 1;
                var adjustYear = (int)Math.Floor(shiftedMonth / 12.0);
                var year = Year + adjustYear;
                var month = shiftedMonth - adjustYear * 12 + 1;
                var day = Math.Min(Day, DaysInMonth(year, month)); // Uses real Feb28
                return new DateParts(year, month, day);
            }

            /// <summary>
            /// Get the same day in a later year. February 29 becomes March 1 if the year is not a leap year.
            /// </summary>
            internal DateParts GetAnniversary(int years)
            {
                return From(new DateParts(Year + years, Month, 1).SerialDate + Day - 1);
            }

            internal DateParts EndOfMonth()
            {
                return this with { Day = DaysInMonth(Year, Month) };
            }

            /// <summary>
            /// Get the serial date in the date system of the workbook. In the 1904 date system, a result before 1904 is negative.
            /// </summary>
            internal OneOf<int, XLError> ToSerialDate(CalcContext ctx)
            {
                if (Year is > 9999 or < 1900)
                    return XLError.NumberInvalid;

                return SerialDate - ctx.DateSystemOffset;
            }
        }

        /// <summary>
        /// The weekend days of a week.
        /// </summary>
        /// <param name="Days">One bit per day. The lowest bit is Monday, the seventh bit is Sunday.</param>
        private readonly record struct WeekendDays(int Days)
        {
            internal static readonly WeekendDays SaturdaySunday = new(0b1100000);

            internal int WorkdaysPerWeek => 7 - BitOperations.PopCount((uint)Days);

            internal bool Contains(int date)
            {
                // Sunday is 1.
                var daysAfterMonday = (WeekdayCalc(date) + 5) % 7;
                return (Days & (1 << daysAfterMonday)) != 0;
            }

            /// <summary>
            /// Parse the weekend argument of <c>{NETWORKDAYS,WORKDAY}.INTL</c>. It is either a weekend number or a text
            /// with seven characters. The first character is Monday, <c>1</c> is a weekend day and <c>0</c> is a workday. A
            /// blank cell is the number 0, so it is not a weekend number.
            /// </summary>
            /// <param name="ctx">The context of the calculation.</param>
            /// <param name="value">The weekend argument.</param>
            /// <param name="errorOfError">The result of the function, if the weekend argument is an error.</param>
            internal static OneOf<WeekendDays, XLError> Parse(CalcContext ctx, ScalarValue value, XLError errorOfError)
            {
                if (value.IsError)
                    return errorOfError;

                if (value.IsText)
                {
                    var text = value.GetText();
                    if (text.Length != 7)
                        return XLError.IncompatibleValue;

                    var days = 0;
                    for (var i = 0; i < text.Length; ++i)
                    {
                        if (text[i] is not ('0' or '1'))
                            return XLError.IncompatibleValue;

                        days |= (text[i] - '0') << i;
                    }

                    return new WeekendDays(days);
                }

                if (!value.ToNumber(ctx).TryPickT0(out var number, out var error))
                    return error;

                // 1 is Saturday and Sunday, 2 is Sunday and Monday, 7 is Friday and Saturday.
                // 11 is only Sunday, 12 is only Monday, 17 is only Saturday.
                return Math.Truncate(number) switch
                {
                    >= 1 and <= 7 => new WeekendDays(Bit(number + 4) | Bit(number + 5)),
                    >= 11 and <= 17 => new WeekendDays(Bit(number - 11 + 6)),
                    _ => XLError.NumberInvalid,
                };

                static int Bit(double daysAfterMonday) => 1 << ((int)daysAfterMonday % 7);
            }
        }
    }
}
