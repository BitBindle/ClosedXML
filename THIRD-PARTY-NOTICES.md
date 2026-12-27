# Third-party notices

ClosedXML has parts of the projects in this file. The license of ClosedXML does not replace their licenses.

## DnaCalc

Source: https://github.com/DnaCalc/dnacalc

ClosedXML uses these parts of DnaCalc:

- The rules of the `FORECAST.ETS` functions. Microsoft does not document this calculation. DnaCalc found the rules with
  recorded results of Excel: the step of a timeline, the position of its points, missing points and the season of a series.
- The lists of smoothing parameters, the initial state and the final state of the exponential smoothing.
- The rules for a text with two or three fields of a date, e.g. `1jan5`.
- The names of months and days, and the texts for `AM/PM`, that Excel writes for each language.
- The rules for the arguments of `GETPIVOTDATA`.
- The steps of the functions of complex numbers, e.g. `IMSQRT`, and their limits.
- The steps of the functions of loans and investments, e.g. `PMT`, `RATE` and `IRR`.
- The steps of the depreciation functions `DB`, `DDB`, `SYD` and `VDB`.
- The steps of the functions of securities `DISC`, `PRICE`, `YIELD`, `ODDFPRICE` and `ODDFYIELD`.
- The steps and the coefficients of the binomial, hypergeometric, Poisson, gamma, chi-squared and normal distributions, and
  of the functions `ERF`, `ERFC` and `GAMMALN`.
- The steps of the variance and of the standard deviation. They are in `Statistical.cs`.
- The steps of the regression functions `LINEST`, `LOGEST`, `TREND` and `GROWTH`.
- Recorded results of Excel, in the tests. The tests of `GETPIVOTDATA` have a workbook with
  recorded results and a part of a different workbook.

Some coefficients of the gamma distribution are from the published algorithms 451 and 654 of the ACM. The algorithm 654 is also
in the NSWC Library of Mathematics Subroutines, a work of the government of the United States.

The C# code is a new implementation of the rules. The rules and the names are in these files of the directory
`ClosedXML/Excel/CalcEngine/Functions`:

- `Annuity.cs`
- `CalendarPeriod.cs`
- `ComplexNumber.cs`
- `ContinuedFraction.cs`
- `Depreciation.cs`
- `Distributions.cs`
- `ErrorFunction.cs`
- `ExponentialSmoothing.cs`
- `IncompleteGamma.cs`
- `InternalRateOfReturn.cs`
- `LanguageNames.Table.cs`
- `LeastSquares.cs`
- `NormalDistribution.cs`
- `PivotTableData.cs`
- `ProbabilityMass.cs`
- `RegisterMath.cs`
- `SeasonDetector.cs`
- `Securities.cs`
- `SecurityPayments.cs`
- `SmoothingModel.cs`
- `SpecialFunctions.cs`
- `TimelineGrid.cs`
- `TimelineStep.cs`
- `TimeSeries.cs`
- `WholeShapeBeta.cs`

The rules for the text of a date are in `ClosedXML/Excel/CalcEngine/DateTextParser.cs`.

DnaCalc has this license:

```text
MIT License

Copyright (c) 2026 DNA Kode, Inc.

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
