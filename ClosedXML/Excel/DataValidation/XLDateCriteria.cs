// Keep this file CodeMaid organised and cleaned
using System;

namespace ClosedXML.Excel
{
    public class XLDateCriteria : XLValidationCriteria
    {
        public XLDateCriteria(IXLDataValidation dataValidation)
            : base(dataValidation)
        {
        }

        /// <summary>
        /// Get the text of the serial date in the date system of the workbook.
        /// </summary>
        private string GetSerialDate(DateTime date)
        {
            var use1904DateSystem = dataValidation is XLDataValidation { Worksheet.Workbook.Use1904DateSystem: true };
            return (use1904DateSystem ? date.ToSerialDateTime(use1904DateSystem) : date.ToOADate()).ToInvariantString();
        }

        public void Between(DateTime minValue, DateTime maxValue)
        {
            dataValidation.MinValue = GetSerialDate(minValue);
            dataValidation.MaxValue = GetSerialDate(maxValue);
            dataValidation.Operator = XLOperator.Between;
        }

        public void EqualOrGreaterThan(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.EqualOrGreaterThan;
        }

        public void EqualOrLessThan(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.EqualOrLessThan;
        }

        public void EqualTo(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.EqualTo;
        }

        public void GreaterThan(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.GreaterThan;
        }

        public void LessThan(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.LessThan;
        }

        public void NotBetween(DateTime minValue, DateTime maxValue)
        {
            dataValidation.MinValue = GetSerialDate(minValue);
            dataValidation.MaxValue = GetSerialDate(maxValue);
            dataValidation.Operator = XLOperator.NotBetween;
        }

        public void NotEqualTo(DateTime value)
        {
            dataValidation.Value = GetSerialDate(value);
            dataValidation.Operator = XLOperator.NotEqualTo;
        }
    }
}
