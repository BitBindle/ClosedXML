# Third-party notices

ClosedXML has parts of the projects in this file. The license of ClosedXML does not replace their licenses.

## DnaCalc

Source: https://github.com/DnaCalc/dnacalc

ClosedXML uses these parts of DnaCalc:

- The rules of the `FORECAST.ETS` functions. Microsoft does not document this calculation. DnaCalc found the rules with
  recorded results of Excel: the step of a timeline, the order and the position of its points, missing points and the season of a
  series.
- The lists of smoothing parameters and the steps of the exponential smoothing.
- The rules for a text with two or three fields of a date, e.g. `1jan5`.
- The names of months and days, and the texts for `AM/PM`, that Excel writes for each language.
- The letters for the parts of a date that `TEXT` accepts in each language.
- The rules for the arguments of `GETPIVOTDATA`.
- The sizes of the units of `CONVERT` and the steps of the conversion.
- The steps of the functions of complex numbers, e.g. `IMSQRT`, and their limits.
- The steps of the financial functions, e.g. `PMT`, `IRR`, `XNPV`, `VDB`, `AMORLINC`, `PRICE`, `DURATION` and `TBILLEQ`.
- The steps and the coefficients of the binomial, negative binomial, hypergeometric, Poisson, gamma, chi-squared and normal
  distributions.
- The steps and the coefficients of the functions `CHISQ.TEST`, `ERF`, `ERFC` and `GAMMALN`.
- The steps and the coefficients of the beta, F and Student's t-distributions.
- The steps and the coefficients of the function `GAMMA`, and of the exponential, lognormal and Weibull distributions.
- The steps and the coefficients of the Bessel functions, e.g. `BESSELJ`, and the angle reduction of `SIN` and `COS`.
- The steps of the logarithms, the inverse circular functions, the hyperbolic functions and `POWER`. They are in
  `ElementaryMath.cs`, `MathTrig.cs` and `XLMath.cs`.
- The steps of the functions that count combinations, e.g. `COMBIN`, `PERMUT` and `MULTINOMIAL`. They are in `MathTrig.cs`,
  `Statistical.cs` and `XLMath.cs`.
- The steps of the variance and of the standard deviation. They are in `Statistical.cs`.
- The steps of `MOD`, `RANDBETWEEN` and the matrix functions `MDETERM`, `MINVERSE` and `MMULT`. They are in `MathTrig.cs`
  and `MatrixFactorization.cs`.
- The steps of the conversion between a number and its 15 decimal digits.
- The rules for an array or a range in the third argument of `VLOOKUP`, `HLOOKUP` and `MATCH`. They are in `Lookup.cs` and
  `ClosedXML/Excel/CalcEngine/FunctionDefinition.cs`.
- The rules of `TRANSPOSE` in a normal formula and of `INDEX` with one index. Also the rules of the errors of `SUMPRODUCT` and
  of a constant condition in the database functions. They are in `Lookup.cs`, `MathTrig.cs`, `Database.cs`, `Criteria.cs`
  and `ClosedXML/Excel/CalcEngine/CalculationVisitor.cs`.
- The rules of `MODE`, `DVAR`, `DSTDEV` and `NUMBERVALUE`, and of the quantifier `{,2}` of a regular expression. They are in
  `Statistical.cs`, `Database.cs`, `Text.cs` and `PcreTranslator.cs`.
- The order of the errors of `PERCENTILE.EXC`, the very small significance of the `CEILING` and `FLOOR` functions, and the
  exponent 0 of `POWER`. They are in `Statistical.cs`, `MathTrig.cs` and `XLMath.cs`.
- The implicit intersection of `FVSCHEDULE`, `Z.TEST`, `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT`. It is in `Financial.cs`,
  `Statistical.cs` and `Text.cs`.
- The steps of the regression functions `LINEST`, `LOGEST`, `TREND` and `GROWTH`.
- The steps of the functions of samples, e.g. `GEOMEAN`, `TRIMMEAN`, `CORREL`, `KURT`, `T.TEST` and `Z.TEST`. They are in
  `Statistical.cs`.
- The rules for a valid number format of `TEXT`.
- Recorded results of Excel, in the tests. The tests of `GETPIVOTDATA` have a workbook with
  recorded results and a part of a different workbook.

Some coefficients of the gamma distribution are from the published algorithms 451 and 654 of the ACM. The algorithm 654 is also
in the NSWC Library of Mathematics Subroutines, a work of the government of the United States.

The C# code is a new implementation of the rules. The rules and the names are in these files of the directory
`ClosedXML/Excel/CalcEngine/Functions`:

- `Annuity.cs`
- `BesselFunctions.cs`
- `CalendarPeriod.cs`
- `CircularMath.cs`
- `ComplexNumber.cs`
- `ContinuedFraction.cs`
- `Depreciation.cs`
- `Distributions.cs`
- `ElementaryMath.cs`
- `ErrorFunction.cs`
- `ExponentialSmoothing.cs`
- `Financial.cs`
- `GammaFunction.cs`
- `IncompleteBeta.cs`
- `IncompleteBetaInverse.cs`
- `IncompleteGamma.cs`
- `InternalRateOfReturn.cs`
- `LanguageNames.Table.cs`
- `LeastSquares.cs`
- `LocalFormatCode.cs`
- `MatrixFactorization.cs`
- `NormalDistribution.cs`
- `PivotTableData.cs`
- `ProbabilityMass.cs`
- `RegisterMath.cs`
- `RegisterNumber.cs`
- `SeasonDetector.cs`
- `Securities.cs`
- `SecurityPayments.cs`
- `SignificantDigits.cs`
- `SmoothingModel.cs`
- `SpecialFunctions.cs`
- `TimelineGrid.cs`
- `TimelineStep.cs`
- `TimeSeries.cs`
- `UnitConverter.cs`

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

## ExcelFinancialFunctions

Source: https://github.com/fsprojects/ExcelFinancialFunctions, by Luca Bolognese, Copyright 2010-2013

Parts of the bond functions of DnaCalc are a changed translation of this project. ClosedXML has these steps in the files
`Securities.cs` and `SecurityPayments.cs`. They are a new implementation in C#, and each step has the rounding of Excel. The
project has the Apache License, Version 2.0. The text is at the end of this file.

## SheetJS/bessel and ITK

DnaCalc has the steps of the Bessel functions from two other projects:

- SheetJS/bessel, https://github.com/SheetJS/bessel, Copyright (C) 2013-present SheetJS LLC. It is the source of the
  functions J and Y.
- `itkGaussianOperator.hxx` of the Insight Toolkit (ITK), https://github.com/InsightSoftwareConsortium/ITK,
  Copyright 1999-2019 Insight Software Consortium, Copyright 2020-present NumFOCUS. It is the source of the function I.

ClosedXML changed these parts. They are a new implementation in C# in the file
`ClosedXML/Excel/CalcEngine/Functions/BesselFunctions.cs`. Each step has the rounding of Excel, and two coefficients of the
function J are different.

The two projects have the Apache License, Version 2.0. The text is at the end of this file.

## Unicode Character Database

Source: https://www.unicode.org/ucd/

ClosedXML has the compatibility decompositions of Unicode 16 in the file `ClosedXML/Excel/CalcEngine/CharacterParts.cs`. The
format of the data is different.

The data have this license:

```text
UNICODE LICENSE V3

COPYRIGHT AND PERMISSION NOTICE

Copyright © 2016-2025 Unicode, Inc.

NOTICE TO USER: Carefully read the following legal agreement. BY
DOWNLOADING, INSTALLING, COPYING OR OTHERWISE USING DATA FILES, AND/OR
SOFTWARE, YOU UNEQUIVOCALLY ACCEPT, AND AGREE TO BE BOUND BY, ALL OF THE
TERMS AND CONDITIONS OF THIS AGREEMENT. IF YOU DO NOT AGREE, DO NOT
DOWNLOAD, INSTALL, COPY, DISTRIBUTE OR USE THE DATA FILES OR SOFTWARE.

Permission is hereby granted, free of charge, to any person obtaining a
copy of data files and any associated documentation (the "Data Files") or
software and any associated documentation (the "Software") to deal in the
Data Files or Software without restriction, including without limitation
the rights to use, copy, modify, merge, publish, distribute, and/or sell
copies of the Data Files or Software, and to permit persons to whom the
Data Files or Software are furnished to do so, provided that either (a)
this copyright and permission notice appear with all copies of the Data
Files or Software, or (b) this copyright and permission notice appear in
associated Documentation.

THE DATA FILES AND SOFTWARE ARE PROVIDED "AS IS", WITHOUT WARRANTY OF ANY
KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF
MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT OF
THIRD PARTY RIGHTS.

IN NO EVENT SHALL THE COPYRIGHT HOLDER OR HOLDERS INCLUDED IN THIS NOTICE
BE LIABLE FOR ANY CLAIM, OR ANY SPECIAL INDIRECT OR CONSEQUENTIAL DAMAGES,
OR ANY DAMAGES WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS,
WHETHER IN AN ACTION OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION,
ARISING OUT OF OR IN CONNECTION WITH THE USE OR PERFORMANCE OF THE DATA
FILES OR SOFTWARE.

Except as contained in this notice, the name of a copyright holder shall
not be used in advertising or otherwise to promote the sale, use or other
dealings in these Data Files or Software without prior written
authorization of the copyright holder.

SPDX-License-Identifier: Unicode-3.0
```

## Apache License, Version 2.0

```text
                                 Apache License
                           Version 2.0, January 2004
                        http://www.apache.org/licenses/

   TERMS AND CONDITIONS FOR USE, REPRODUCTION, AND DISTRIBUTION

   1. Definitions.

      "License" shall mean the terms and conditions for use, reproduction,
      and distribution as defined by Sections 1 through 9 of this document.

      "Licensor" shall mean the copyright owner or entity authorized by
      the copyright owner that is granting the License.

      "Legal Entity" shall mean the union of the acting entity and all
      other entities that control, are controlled by, or are under common
      control with that entity. For the purposes of this definition,
      "control" means (i) the power, direct or indirect, to cause the
      direction or management of such entity, whether by contract or
      otherwise, or (ii) ownership of fifty percent (50%) or more of the
      outstanding shares, or (iii) beneficial ownership of such entity.

      "You" (or "Your") shall mean an individual or Legal Entity
      exercising permissions granted by this License.

      "Source" form shall mean the preferred form for making modifications,
      including but not limited to software source code, documentation
      source, and configuration files.

      "Object" form shall mean any form resulting from mechanical
      transformation or translation of a Source form, including but
      not limited to compiled object code, generated documentation,
      and conversions to other media types.

      "Work" shall mean the work of authorship, whether in Source or
      Object form, made available under the License, as indicated by a
      copyright notice that is included in or attached to the work
      (an example is provided in the Appendix below).

      "Derivative Works" shall mean any work, whether in Source or Object
      form, that is based on (or derived from) the Work and for which the
      editorial revisions, annotations, elaborations, or other modifications
      represent, as a whole, an original work of authorship. For the purposes
      of this License, Derivative Works shall not include works that remain
      separable from, or merely link (or bind by name) to the interfaces of,
      the Work and Derivative Works thereof.

      "Contribution" shall mean any work of authorship, including
      the original version of the Work and any modifications or additions
      to that Work or Derivative Works thereof, that is intentionally
      submitted to Licensor for inclusion in the Work by the copyright owner
      or by an individual or Legal Entity authorized to submit on behalf of
      the copyright owner. For the purposes of this definition, "submitted"
      means any form of electronic, verbal, or written communication sent
      to the Licensor or its representatives, including but not limited to
      communication on electronic mailing lists, source code control systems,
      and issue tracking systems that are managed by, or on behalf of, the
      Licensor for the purpose of discussing and improving the Work, but
      excluding communication that is conspicuously marked or otherwise
      designated in writing by the copyright owner as "Not a Contribution."

      "Contributor" shall mean Licensor and any individual or Legal Entity
      on behalf of whom a Contribution has been received by Licensor and
      subsequently incorporated within the Work.

   2. Grant of Copyright License. Subject to the terms and conditions of
      this License, each Contributor hereby grants to You a perpetual,
      worldwide, non-exclusive, no-charge, royalty-free, irrevocable
      copyright license to reproduce, prepare Derivative Works of,
      publicly display, publicly perform, sublicense, and distribute the
      Work and such Derivative Works in Source or Object form.

   3. Grant of Patent License. Subject to the terms and conditions of
      this License, each Contributor hereby grants to You a perpetual,
      worldwide, non-exclusive, no-charge, royalty-free, irrevocable
      (except as stated in this section) patent license to make, have made,
      use, offer to sell, sell, import, and otherwise transfer the Work,
      where such license applies only to those patent claims licensable
      by such Contributor that are necessarily infringed by their
      Contribution(s) alone or by combination of their Contribution(s)
      with the Work to which such Contribution(s) was submitted. If You
      institute patent litigation against any entity (including a
      cross-claim or counterclaim in a lawsuit) alleging that the Work
      or a Contribution incorporated within the Work constitutes direct
      or contributory patent infringement, then any patent licenses
      granted to You under this License for that Work shall terminate
      as of the date such litigation is filed.

   4. Redistribution. You may reproduce and distribute copies of the
      Work or Derivative Works thereof in any medium, with or without
      modifications, and in Source or Object form, provided that You
      meet the following conditions:

      (a) You must give any other recipients of the Work or
          Derivative Works a copy of this License; and

      (b) You must cause any modified files to carry prominent notices
          stating that You changed the files; and

      (c) You must retain, in the Source form of any Derivative Works
          that You distribute, all copyright, patent, trademark, and
          attribution notices from the Source form of the Work,
          excluding those notices that do not pertain to any part of
          the Derivative Works; and

      (d) If the Work includes a "NOTICE" text file as part of its
          distribution, then any Derivative Works that You distribute must
          include a readable copy of the attribution notices contained
          within such NOTICE file, excluding those notices that do not
          pertain to any part of the Derivative Works, in at least one
          of the following places: within a NOTICE text file distributed
          as part of the Derivative Works; within the Source form or
          documentation, if provided along with the Derivative Works; or,
          within a display generated by the Derivative Works, if and
          wherever such third-party notices normally appear. The contents
          of the NOTICE file are for informational purposes only and
          do not modify the License. You may add Your own attribution
          notices within Derivative Works that You distribute, alongside
          or as an addendum to the NOTICE text from the Work, provided
          that such additional attribution notices cannot be construed
          as modifying the License.

      You may add Your own copyright statement to Your modifications and
      may provide additional or different license terms and conditions
      for use, reproduction, or distribution of Your modifications, or
      for any such Derivative Works as a whole, provided Your use,
      reproduction, and distribution of the Work otherwise complies with
      the conditions stated in this License.

   5. Submission of Contributions. Unless You explicitly state otherwise,
      any Contribution intentionally submitted for inclusion in the Work
      by You to the Licensor shall be under the terms and conditions of
      this License, without any additional terms or conditions.
      Notwithstanding the above, nothing herein shall supersede or modify
      the terms of any separate license agreement you may have executed
      with Licensor regarding such Contributions.

   6. Trademarks. This License does not grant permission to use the trade
      names, trademarks, service marks, or product names of the Licensor,
      except as required for reasonable and customary use in describing the
      origin of the Work and reproducing the content of the NOTICE file.

   7. Disclaimer of Warranty. Unless required by applicable law or
      agreed to in writing, Licensor provides the Work (and each
      Contributor provides its Contributions) on an "AS IS" BASIS,
      WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or
      implied, including, without limitation, any warranties or conditions
      of TITLE, NON-INFRINGEMENT, MERCHANTABILITY, or FITNESS FOR A
      PARTICULAR PURPOSE. You are solely responsible for determining the
      appropriateness of using or redistributing the Work and assume any
      risks associated with Your exercise of permissions under this License.

   8. Limitation of Liability. In no event and under no legal theory,
      whether in tort (including negligence), contract, or otherwise,
      unless required by applicable law (such as deliberate and grossly
      negligent acts) or agreed to in writing, shall any Contributor be
      liable to You for damages, including any direct, indirect, special,
      incidental, or consequential damages of any character arising as a
      result of this License or out of the use or inability to use the
      Work (including but not limited to damages for loss of goodwill,
      work stoppage, computer failure or malfunction, or any and all
      other commercial damages or losses), even if such Contributor
      has been advised of the possibility of such damages.

   9. Accepting Warranty or Additional Liability. While redistributing
      the Work or Derivative Works thereof, You may choose to offer,
      and charge a fee for, acceptance of support, warranty, indemnity,
      or other liability obligations and/or rights consistent with this
      License. However, in accepting such obligations, You may act only
      on Your own behalf and on Your sole responsibility, not on behalf
      of any other Contributor, and only if You agree to indemnify,
      defend, and hold each Contributor harmless for any liability
      incurred by, or claims asserted against, such Contributor by reason
      of your accepting any such warranty or additional liability.

   END OF TERMS AND CONDITIONS

   APPENDIX: How to apply the Apache License to your work.

      To apply the Apache License to your work, attach the following
      boilerplate notice, with the fields enclosed by brackets "[]"
      replaced with your own identifying information. (Don't include
      the brackets!)  The text should be enclosed in the appropriate
      comment syntax for the file format. We also recommend that a
      file or class name and description of purpose be included on the
      same "printed page" as the copyright notice for easier
      identification within third-party archives.

   Copyright [yyyy] [name of copyright owner]

   Licensed under the Apache License, Version 2.0 (the "License");
   you may not use this file except in compliance with the License.
   You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed to in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
```
