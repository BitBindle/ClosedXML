# Third-party notices

ClosedXML has parts of the projects in this file. The license of ClosedXML does not replace their licenses.

## DnaCalc

Source: https://github.com/DnaCalc/dnacalc

Microsoft does not document the calculation of the `FORECAST.ETS` functions. DnaCalc found its rules with recorded results of
Excel. ClosedXML uses these parts of DnaCalc:

- The rules for the step of a timeline, for the position of its points, and for missing points.
- The rules that find the season of a series.
- The lists of smoothing parameters, the initial state and the final state of the exponential smoothing.
- The rules for a text with two or three fields of a date, e.g. `1jan5`.
- Recorded results of Excel, in the tests.

The C# code is a new implementation of the rules. It is in these files of the directory
`ClosedXML/Excel/CalcEngine/Functions`:

- `CalendarPeriod.cs`
- `ExponentialSmoothing.cs`
- `SeasonDetector.cs`
- `SmoothingModel.cs`
- `TimelineGrid.cs`
- `TimelineStep.cs`
- `TimeSeries.cs`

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
