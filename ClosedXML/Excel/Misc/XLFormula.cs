using ClosedXML.Parser;
using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace ClosedXML.Excel
{
    public class XLFormula
    {
        public XLFormula()
        {}

        public XLFormula(XLFormula defaultFormula)
        {
            _value = defaultFormula._value;
            IsFormula = defaultFormula.IsFormula;
        }

        public XLFormula(String? value)
        {
            Value = value;
        }

        public XLFormula(double value)
        {
            Value = value.ToInvariantString();
        }

        public XLFormula(int value)
        {
            Value = value.ToInvariantString();
        }

        internal String _value = String.Empty;

        /// <summary>
        /// The value or the formula without the leading <c>=</c>. A null value sets an empty value.
        /// </summary>
        [AllowNull]
        public String Value
        {
            get { return _value; }
            set
            {
                if (value == null)
                {
                    _value = String.Empty;
                }
                else
                {
                    _value = value.Trim();
                    IsFormula = !String.IsNullOrWhiteSpace(_value) && _value.TrimStart()[0] == '=' ;
                    if (IsFormula)
                        _value = _value.Substring(1);
                }


            }
        }

        public Boolean IsFormula { get; internal set; }

        /// <summary>
        /// Create a literal text value. The method keeps the text as it is, also when the text starts with <c>=</c>.
        /// </summary>
        internal static XLFormula Text(String? value)
        {
            return new XLFormula { _value = value ?? String.Empty, IsFormula = false };
        }

        /// <summary>
        /// Create a threshold of a color scale, a data bar or an icon set. A threshold of the type
        /// <see cref="XLCFContentType.Formula"/> is also a formula without the equal sign. A file never has the equal sign.
        /// The other types can have a number or a formula.
        /// </summary>
        internal static XLFormula CreateThreshold(XLCFContentType? type, String? value)
        {
            var threshold = new XLFormula(value);
            var isFormula = type switch
            {
                XLCFContentType.Formula => threshold.Value.Length > 0,
                XLCFContentType.Number or XLCFContentType.Percent or XLCFContentType.Percentile => threshold.Value.Length > 0 && !IsNumber(threshold.Value),
                _ => false
            };
            if (isFormula)
                threshold.IsFormula = true;

            return threshold;

            static bool IsNumber(string text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _);
        }

        internal XLFormula GetAdjustedCopy(Point sourceAnchor, Point targetAnchor)
        {
            if (!IsFormula)
                return new XLFormula(this);

            var formulaR1C1 = FormulaConverter.ToR1C1(Value, sourceAnchor.Row, sourceAnchor.Column);
            var formulaA1 = FormulaConverter.ToA1(formulaR1C1, targetAnchor.Row, targetAnchor.Column);
            return new XLFormula { _value = formulaA1, IsFormula = true };
        }
    }
}
