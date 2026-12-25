// Keep this file CodeMaid organised and cleaned
using System;

namespace ClosedXML.Excel
{
    public class SaveOptions
    {
        public SaveOptions()
        {
#if DEBUG
            this.ValidatePackage = true;
#else
            this.ValidatePackage = false;
#endif
        }

        /// <summary>
        /// Write equal conditional formats as one conditional format with the ranges of all of them, if this does not
        /// change the priorities. The option changes only the file. The workbook keeps its conditional formats. The default
        /// is <c>true</c>.
        /// </summary>
        public Boolean ConsolidateConditionalFormatRanges { get; set; } = true;

        /// <summary>
        /// Write equal data validations as one data validation with the ranges of all of them. The option changes only the
        /// file. The workbook keeps its data validations. The default is <c>true</c>.
        /// </summary>
        public Boolean ConsolidateDataValidationRanges { get; set; } = true;

        /// <summary>
        /// Evaluate a cells with a formula and save the calculated value along with the formula.
        /// <list type="bullet">
        /// <item>
        ///   True - formulas are evaluated and the calculated values are saved to the file.
        ///   If evaluation of a formula throws an exception, value is not saved but file is still saved.
        /// </item>
        /// <item>
        ///   False (default) - formulas are not evaluated and the formula cells don't have their values saved to the file.
        /// </item>
        /// </list>
        /// </summary>
        public Boolean EvaluateFormulasBeforeSaving { get; set; } = false;

        /// <summary>
        /// Gets or sets the filter privacy flag. Set to null to leave the current property in saved workbook unchanged
        /// </summary>
        public Boolean? FilterPrivacy { get; set; }

        public Boolean GenerateCalculationChain { get; set; } = true;
        public Boolean ValidatePackage { get; set; }
    }
}
