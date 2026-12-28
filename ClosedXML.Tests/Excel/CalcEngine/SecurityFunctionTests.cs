using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the functions for bonds, Treasury bills and other securities.
/// </summary>
[TestFixture]
[Issue("20")]
public class SecurityFunctionTests
{
    [TestCase("ACCRINT(39508,39691,39569,0.1,1000,2,0)", 16.666667, 1e-6)]
    [TestCase("ACCRINT(DATE(2008,3,5),39691,39569,0.1,1000,2,0,FALSE)", 15.555556, 1e-6)]
    [TestCase("ACCRINT(DATE(2008,4,5),39691,39569,0.1,1000,2,0,TRUE)", 7.2222222, 1e-7)]
    [TestCase("ACCRINTM(39539,39614,0.1,1000,3)", 20.54794521, 1e-8)]
    [TestCase("COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 71, 0)]
    [TestCase("COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)", 181, 0)]
    [TestCase("COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)", 110, 0)]
    [TestCase("COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)", 40678, 0)]
    [TestCase("COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)", 4, 0)]
    [TestCase("COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)", 40497, 0)]
    [TestCase("DISC(DATE(2018,7,1),DATE(2038,1,1),97.975,100,1)", 0.001038, 1e-6)] // The page has the year 2048, but its result is for 2038.
    [TestCase("DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)", 10.9191453, 1e-7)]
    [TestCase("INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)", 0.05768, 1e-5)]
    [TestCase("MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)", 5.736, 1e-3)]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)", 113.6, 5e-3)]
    [TestCase("ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)", 0.0772, 5e-5)]
    [TestCase("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)", 99.88, 5e-3)]
    [TestCase("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)", 0.04519, 1e-5)]
    [TestCase("PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)", 94.63, 5e-3)]
    [TestCase("PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)", 99.8, 5e-3)]
    [TestCase("PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)", 99.98, 5e-3)]
    [TestCase("RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)", 1014584.65, 5e-3)]
    [TestCase("TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)", 0.09415, 5e-6)]
    [TestCase("TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)", 98.45, 5e-3)]
    [TestCase("TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)", 0.0914, 5e-5)]
    [TestCase("YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)", 0.065, 1e-8)]
    [TestCase("YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)", 0.052823, 1e-6)]
    [TestCase("YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)", 0.060954, 1e-6)]
    public void Functions_give_the_results_of_the_Microsoft_documentation(string formula, double expected, double tolerance)
    {
        Assert.AreEqual(expected, Evaluate(formula), tolerance);
    }

    // The expected values are results of Excel.
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2010,7,5),DATE(2010,6,5),0.07,12030.34,4,3)", 14539.90188384)]
    [TestCase("ACCRINT(DATE(1999,4,2),DATE(2010,7,5),DATE(2010,6,5),0.1,10000,1,4)", 11175)]
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2002,1,2),DATE(1996,3,30),0.07,10000,2,3)", 2155.616438356)]
    [TestCase("ACCRINT(DATE(1999,4,2),DATE(2010,7,5),DATE(2010,6,5),0.07,10000,4,0)", 7822.5)]
    [TestCase("ACCRINT(DATE(1999,4,2),DATE(2002,1,2),DATE(2000,7,2),0.1,10000,1,1)", 1249.315068493)]
    [TestCase("ACCRINT(DATE(2000,3,28),DATE(2010,7,5),DATE(2010,6,5),0.1,10000,2,0)", 10186.11111111)]
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2010,7,5),DATE(2010,6,5),0.1,12030.34,2,4)", 20775.72882778)]
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2010,7,5),DATE(2010,6,5),0.07,12030.34,4,2)", 14543.01017944)]
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2002,1,2),DATE(1995,3,1),0.07,12030.34,2,2)", 1611.731383889)]
    [TestCase("ACCRINT(DATE(1999,4,2),DATE(2010,7,5),DATE(2010,6,5),0.07,10000,4,3)", 7822.739726027)]
    [TestCase("ACCRINT(DATE(1993,2,28),DATE(2002,1,2),DATE(2000,7,2),0.07,10000,1,1)", 5137.808219178)]
    [TestCase("ACCRINT(DATE(1990,3,4),DATE(2010,7,5),DATE(2000,7,2),0.07,12030.34,4,4)", 8697.267467778)]
    [TestCase("ACCRINTM(DATE(1990,3,4),DATE(2010,6,5),0.1,10000,0)", 20252.77777778)]
    [TestCase("ACCRINTM(DATE(1995,5,31),DATE(2000,7,2),0.07,10000,1)", 3561.952554745)]
    [TestCase("ACCRINTM(DATE(1995,5,31),DATE(2010,6,5),0.07,10000,4)", 10509.72222222)]
    [TestCase("ACCRINTM(DATE(1999,4,2),DATE(2010,6,5),0.07,10000,1)", 7823.134839151)]
    [TestCase("ACCRINTM(DATE(2000,3,28),DATE(2000,7,2),0.1,10000,0)", 261.1111111111)]
    [TestCase("ACCRINTM(DATE(1990,3,4),DATE(2010,6,5),0.1,12030.34,2)", 24722.3487)]
    [TestCase("ACCRINTM(DATE(1990,3,4),DATE(1995,2,28),0.07,12030.34,4)", 4196.583603333)]
    [TestCase("COUPDAYBS(DATE(1980,2,15),DATE(2000,2,28),1,0)", 345)]
    [TestCase("COUPDAYBS(DATE(1981,3,31),DATE(2000,2,28),4,4)", 32)]
    [TestCase("COUPDAYBS(DATE(1980,2,15),DATE(1994,1,31),4,1)", 15)]
    [TestCase("COUPDAYBS(DATE(2003,2,14),DATE(2009,10,1),2,4)", 133)]
    [TestCase("COUPDAYBS(DATE(1981,3,31),DATE(2000,2,28),2,2)", 31)]
    [TestCase("COUPDAYBS(DATE(1980,3,15),DATE(2010,6,5),4,0)", 10)]
    [TestCase("COUPDAYBS(DATE(1993,12,31),DATE(2004,3,31),2,3)", 92)]
    [TestCase("COUPDAYS(DATE(2003,2,14),DATE(2003,5,14),1,1)", 365)]
    [TestCase("COUPDAYS(DATE(2003,2,14),DATE(2003,5,14),4,3)", 91.25)]
    [TestCase("COUPDAYS(DATE(2003,2,14),DATE(2003,5,14),1,0)", 360)]
    [TestCase("COUPDAYS(DATE(2003,2,14),DATE(2003,5,14),2,2)", 180)]
    [TestCase("COUPDAYSNC(DATE(1981,3,31),DATE(2008,2,29),4,1)", 61)]
    [TestCase("COUPDAYSNC(DATE(1980,3,15),DATE(1994,1,31),4,2)", 46)]
    [TestCase("COUPDAYSNC(DATE(2007,10,31),DATE(2010,6,30),1,3)", 243)]
    [TestCase("COUPDAYSNC(DATE(1980,3,15),DATE(2004,3,31),4,2)", 16)]
    [TestCase("COUPDAYSNC(DATE(1980,2,15),DATE(1980,5,4),1,2)", 79)]
    [TestCase("COUPDAYSNC(DATE(1980,2,15),DATE(2008,2,29),4,3)", 14)]
    [TestCase("COUPDAYSNC(DATE(2007,10,31),DATE(2010,6,5),2,1)", 35)]
    [TestCase("COUPNCD(DATE(1981,3,31),DATE(1994,1,31),1,0)", 29982)]
    [TestCase("COUPNCD(DATE(1980,2,15),DATE(2009,10,1),2,2)", 29312)]
    [TestCase("COUPNCD(DATE(1993,12,31),DATE(2010,6,5),2,2)", 34490)]
    [TestCase("COUPNCD(DATE(2004,3,31),DATE(2010,6,30),4,3)", 38168)]
    [TestCase("COUPNCD(DATE(1980,3,15),DATE(2004,3,31),4,1)", 29311)]
    [TestCase("COUPNCD(DATE(1993,12,31),DATE(2009,10,1),2,2)", 34425)]
    [TestCase("COUPNCD(DATE(1980,2,15),DATE(2008,2,29),2,4)", 29280)]
    [TestCase("COUPNUM(DATE(1980,2,15),DATE(1995,11,30),1,1)", 16)]
    [TestCase("COUPNUM(DATE(2004,3,31),DATE(2010,6,30),4,1)", 25)]
    [TestCase("COUPNUM(DATE(1993,2,28),DATE(2010,6,5),4,3)", 70)]
    [TestCase("COUPNUM(DATE(1980,2,15),DATE(2000,2,28),1,2)", 21)]
    [TestCase("COUPNUM(DATE(1980,3,15),DATE(2008,2,29),2,4)", 56)]
    [TestCase("COUPNUM(DATE(1980,3,15),DATE(2008,2,29),1,0)", 28)]
    [TestCase("COUPNUM(DATE(1980,2,15),DATE(2010,6,30),2,4)", 61)]
    [TestCase("COUPPCD(DATE(2003,2,14),DATE(2009,10,1),1,3)", 37530)]
    [TestCase("COUPPCD(DATE(1993,12,31),DATE(2003,5,14),2,0)", 34287)]
    [TestCase("COUPPCD(DATE(1981,3,31),DATE(2000,2,28),2,2)", 29645)]
    [TestCase("COUPPCD(DATE(1993,12,31),DATE(2010,6,5),1,3)", 34125)]
    [TestCase("COUPPCD(DATE(1993,12,31),DATE(2004,3,31),2,0)", 34242)]
    [TestCase("COUPPCD(DATE(1980,2,15),DATE(2008,2,29),4,0)", 29189)]
    [TestCase("COUPPCD(DATE(2007,10,31),DATE(2010,6,5),2,0)", 39238)]
    [TestCase("DISC(DATE(1993,12,31),DATE(2000,2,28),23,100,4)", 0.1249774571686)]
    [TestCase("DISC(DATE(1993,12,31),DATE(2010,6,5),200,100,2)", -0.06)]
    [TestCase("DISC(DATE(2003,2,14),DATE(2004,3,31),23,67,0)", 0.5808793868495)]
    [TestCase("DISC(DATE(1980,2,15),DATE(2010,6,5),200,130,3)", -0.01775736009563)]
    [TestCase("DISC(DATE(2003,2,14),DATE(2003,5,14),200,67,0)", -7.940298507463)]
    [TestCase("DISC(DATE(2003,2,14),DATE(2004,3,31),100,67,1)", -0.4380106765443)]
    [TestCase("DISC(DATE(1980,2,15),DATE(1995,11,30),23,130,1)", 0.05212915660722)]
    [TestCase("DURATION(DATE(1980,3,15),DATE(2009,10,1),23,0.03,1,1)", 12.87575712557)]
    [TestCase("DURATION(DATE(1980,3,15),DATE(1995,11,30),200,0.1,2,1)", 5.961943085407)]
    [TestCase("DURATION(DATE(2007,10,31),DATE(2010,6,5),100,0.03,4,0)", 1.330193980271)]
    [TestCase("DURATION(DATE(2004,3,31),DATE(2008,2,29),23,0.1,2,4)", 2.05308870046)]
    [TestCase("DURATION(DATE(2003,2,14),DATE(2004,3,31),200,0.1,2,4)", 0.6131532718489)]
    [TestCase("DURATION(DATE(1980,3,15),DATE(2000,2,28),23,0.1,2,0)", 7.150728739641)]
    [TestCase("DURATION(DATE(2007,10,31),DATE(2010,6,30),200,0.1,2,0)", 1.347557900365)]
    [TestCase("INTRATE(DATE(1980,2,15),DATE(1980,5,4),100,67,2)", -1.503797468354)]
    [TestCase("INTRATE(DATE(1993,12,31),DATE(1995,11,30),23,130,4)", 2.427221172023)]
    [TestCase("INTRATE(DATE(1980,3,15),DATE(2004,3,31),100,130,1)", 0.01247825096789)]
    [TestCase("INTRATE(DATE(1993,2,28),DATE(1995,11,30),23,100,0)", 1.217391304348)]
    [TestCase("INTRATE(DATE(2004,3,31),DATE(2009,10,1),100,67,4)", -0.05996971226653)]
    [TestCase("INTRATE(DATE(1980,3,15),DATE(2000,2,28),23,100,2)", 0.1653474264377)]
    [TestCase("INTRATE(DATE(1980,2,15),DATE(2008,2,29),23,100,1)", 0.1194102197022)]
    [TestCase("MDURATION(DATE(1993,12,31),DATE(2009,10,1),200,0.1,4,1)", 5.712399027749)]
    [TestCase("MDURATION(DATE(2007,10,31),DATE(2010,6,30),100,0.03,4,4)", 1.391976379646)]
    [TestCase("MDURATION(DATE(1980,2,15),DATE(2003,5,14),200,0.03,1,3)", 10.03725283372)]
    [TestCase("MDURATION(DATE(1980,2,15),DATE(2003,5,14),200,0.03,2,4)", 10.23687503413)]
    [TestCase("MDURATION(DATE(1980,2,15),DATE(2010,6,5),100,0.1,1,4)", 7.820838216199)]
    [TestCase("MDURATION(DATE(1980,3,15),DATE(2010,6,5),200,0.1,4,0)", 8.407169234285)]
    [TestCase("MDURATION(DATE(1981,3,31),DATE(2003,5,14),100,0.03,1,4)", 9.548883077036)]
    [TestCase("ODDFPRICE(DATE(1993,11,30),DATE(2008,2,29),DATE(1992,11,30),DATE(1999,2,28),0.07,0.03,130,4,4)", 162.3166650487)]
    [TestCase("ODDFPRICE(DATE(1999,2,28),DATE(2010,6,30),DATE(1992,11,30),DATE(2009,6,30),0.07,0.03,67,4,4)", 94.29975187619)]
    [TestCase("ODDFPRICE(DATE(2008,6,30),DATE(2010,6,30),DATE(2001,3,31),DATE(2009,6,30),0.1,0.1,100,2,2)", 91.82311445365)]
    [TestCase("ODDFPRICE(DATE(2001,5,14),DATE(2010,6,30),DATE(1998,2,28),DATE(2009,6,30),0.07,0.1,100,4,0)", 54.72342254457)]
    [TestCase("ODDFPRICE(DATE(2001,5,14),DATE(2004,3,31),DATE(1997,2,28),DATE(2003,3,31),0.07,0.03,130,1,2)", 131.3590876018)]
    [TestCase("ODDFPRICE(DATE(1998,2,28),DATE(2010,6,30),DATE(1977,5,4),DATE(2009,6,30),0.07,0.03,67,4,4)", 65.9028673875)]
    [TestCase("ODDFPRICE(DATE(2002,3,31),DATE(2004,3,31),DATE(2001,3,31),DATE(2003,3,31),0.1,0.03,100,4,4)", 113.134880597)]
    [TestCase("ODDFPRICE(DATE(2002,3,31),DATE(2010,6,30),DATE(1998,2,28),DATE(2009,6,30),0.1,0.03,130,4,2)", 159.2870914885)]
    [TestCase("ODDFPRICE(DATE(2002,3,31),DATE(2004,3,31),DATE(1977,5,4),DATE(2003,3,31),0.07,0.1,100,1,1)", 78.94357522925)]
    [TestCase("ODDFPRICE(DATE(1998,2,28),DATE(2008,2,29),DATE(1997,2,28),DATE(2000,2,29),0.07,0.1,67,2,1)", 66.73525675744)]
    [TestCase("ODDFPRICE(DATE(2001,5,14),DATE(2010,6,30),DATE(1992,11,30),DATE(2009,6,30),0.07,0.1,100,2,3)", 32.69138741824)]
    [TestCase("ODDFPRICE(DATE(1998,2,28),DATE(2003,5,14),DATE(1977,5,4),DATE(2002,5,14),0.1,0.1,130,2,2)", 39.10752236628)]
    [TestCase("ODDFPRICE(DATE(1998,2,28),DATE(2008,2,29),DATE(1992,11,30),DATE(1999,2,28),0.1,0.03,130,4,2)", 180.114970982)]
    [TestCase("ODDFPRICE(DATE(1978,5,4),DATE(2008,2,29),DATE(1977,5,4),DATE(2000,2,29),0.1,0.03,100,4,0)", 186.8406242213)]
    [TestCase("ODDFPRICE(DATE(1993,11,30),DATE(2010,6,30),DATE(1992,11,30),DATE(2003,3,31),0.1,0.03,130,4,4)", 196.5042190507)]
    [TestCase("ODDFPRICE(DATE(1993,11,30),DATE(2008,2,29),DATE(1977,5,4),DATE(2000,2,29),0.07,0.03,67,1,2)", 99.97367367202)]
    [TestCase("ODDFYIELD(DATE(2008,12,11),DATE(2021,4,1),DATE(2008,10,15),DATE(2009,4,1),0.06,100,100,4,1)", 0.05997699855589)]
    [TestCase("ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)", 0.0772455415973)]
    [TestCase("ODDFYIELD(DATE(2009,2,28),DATE(2020,5,30),DATE(2008,9,15),DATE(2009,5,30),0.05,75,89,1,2)", 0.07763359756356)]
    [TestCase("ODDFYIELD(DATE(2009,10,31),DATE(2021,12,31),DATE(2009,10,15),DATE(2009,12,31),0.06,100,100,4,1)", 0.05999989486267)]
    [TestCase("ODDLPRICE(DATE(2002,3,31),DATE(2010,6,5),DATE(1992,11,30),0.1,0.03,67,1,1)", 101.0951563298)]
    [TestCase("ODDLPRICE(DATE(2008,6,30),DATE(2009,10,1),DATE(1977,5,4),0.1,0.1,67,1,3)", 35.94322471356)]
    [TestCase("ODDLPRICE(DATE(2001,5,14),DATE(2008,2,29),DATE(2001,3,31),0.1,0.1,67,2,3)", 79.86757341888)]
    [TestCase("ODDLPRICE(DATE(1999,2,28),DATE(2003,5,14),DATE(1992,11,30),0.07,0.1,100,2,1)", 78.16322674278)]
    [TestCase("ODDLPRICE(DATE(1978,5,4),DATE(2004,3,31),DATE(1977,5,4),0.1,0.03,130,4,2)", 214.5459376661)]
    [TestCase("ODDLPRICE(DATE(1999,2,28),DATE(2008,2,29),DATE(1998,2,28),0.1,0.03,67,2,4)", 121.5179352581)]
    [TestCase("ODDLPRICE(DATE(1999,2,28),DATE(2009,10,1),DATE(1992,11,30),0.1,0.1,67,4,1)", 51.82567959884)]
    [TestCase("ODDLPRICE(DATE(1999,2,28),DATE(2009,10,1),DATE(1977,5,4),0.1,0.1,67,1,4)", -28.24355861325)]
    [TestCase("ODDLPRICE(DATE(1999,2,28),DATE(2010,6,30),DATE(1977,5,4),0.07,0.03,100,2,4)", 95.08004186876)]
    [TestCase("ODDLPRICE(DATE(2008,6,30),DATE(2010,6,5),DATE(1992,11,30),0.07,0.1,100,1,4)", 77.4940822662)]
    [TestCase("ODDLPRICE(DATE(1998,2,28),DATE(2004,3,31),DATE(1997,2,28),0.07,0.1,130,2,3)", 104.6461748634)]
    [TestCase("ODDLPRICE(DATE(1998,2,28),DATE(2010,6,5),DATE(1997,2,28),0.07,0.1,67,4,1)", 64.79599804783)]
    [TestCase("ODDLYIELD(DATE(2008,6,30),DATE(2010,6,5),DATE(2007,6,30),0.07,100,100,4,0)", 0.06542056074766)]
    [TestCase("ODDLYIELD(DATE(1993,11,30),DATE(2009,10,1),DATE(1977,5,4),0.07,130,100,4,3)", 0.02075532291705)]
    [TestCase("ODDLYIELD(DATE(2001,5,14),DATE(2010,6,30),DATE(2000,5,14),0.07,100,130,2,4)", 0.09613710957276)]
    [TestCase("ODDLYIELD(DATE(2002,3,31),DATE(2008,2,29),DATE(2000,5,14),0.1,67,130,1,2)", 0.2406884881051)]
    [TestCase("ODDLYIELD(DATE(2001,5,14),DATE(2009,10,1),DATE(1977,5,4),0.07,67,100,1,4)", 0.04650486736336)]
    [TestCase("ODDLYIELD(DATE(1978,5,4),DATE(2008,2,29),DATE(1977,5,4),0.07,67,67,1,2)", 0.09459459459459)]
    [TestCase("ODDLYIELD(DATE(2001,5,14),DATE(2010,6,5),DATE(2000,5,14),0.07,67,67,1,4)", 0.09459459459459)]
    [TestCase("ODDLYIELD(DATE(1998,2,28),DATE(2009,10,1),DATE(1977,5,4),0.1,100,67,2,1)", 0.0232054480125)]
    [TestCase("ODDLYIELD(DATE(1999,2,28),DATE(2009,10,1),DATE(1998,2,28),0.1,67,100,2,1)", 0.1703304391863)]
    [TestCase("ODDLYIELD(DATE(1998,2,28),DATE(2000,2,28),DATE(1977,5,4),0.1,67,100,1,4)", 0.09630526953362)]
    [TestCase("PRICE(DATE(1980,3,15),DATE(2010,6,5),0.1,0.03,100,4,3)", 238.7782335336)]
    [TestCase("PRICE(DATE(1980,2,15),DATE(1995,11,30),0.1,0.03,100,1,3)", 186.9936458678)]
    [TestCase("PRICE(DATE(1980,2,15),DATE(2003,5,14),0.07,0.1,100,2,4)", 73.08276223308)]
    [TestCase("PRICE(DATE(1993,12,31),DATE(1994,1,31),0.1,0.03,100,1,2)", 100.4844041614)]
    [TestCase("PRICE(DATE(2007,10,31),DATE(2009,10,1),0.07,0.1,130,2,2)", 119.753388721)]
    [TestCase("PRICE(DATE(1993,2,28),DATE(1995,11,30),0.1,0.03,100,4,1)", 118.4111804068)]
    [TestCase("PRICE(DATE(1993,12,31),DATE(2010,6,30),0.1,0.03,130,1,2)", 208.4037129463)]
    [TestCase("PRICE(DATE(1980,2,15),DATE(1994,1,31),0.1,0.03,100,1,2)", 178.8765298875)]
    [TestCase("PRICE(DATE(1980,2,15),DATE(2008,2,29),0.07,0.03,130,4,4)", 188.6379889039)]
    [TestCase("PRICE(DATE(1980,3,15),DATE(2003,5,14),0.07,0.03,100,2,1)", 166.436348491)]
    [TestCase("PRICEDISC(DATE(1980,3,15),DATE(2004,3,31),0.01,130,0)", 98.74222222222)]
    [TestCase("PRICEDISC(DATE(1993,12,31),DATE(2003,5,14),0.01,130,2)", 117.6463888889)]
    [TestCase("PRICEDISC(DATE(2007,10,31),DATE(2008,2,29),0.01,130,0)", 129.5702777778)]
    [TestCase("PRICEDISC(DATE(1993,2,28),DATE(2000,2,28),0.01,100,4)", 93)]
    [TestCase("PRICEDISC(DATE(1980,2,15),DATE(2010,6,5),2,130,4)", -7749.444444444)]
    [TestCase("PRICEDISC(DATE(1980,2,15),DATE(2003,5,14),0.25,100,1)", -481.0403832991)]
    [TestCase("PRICEDISC(DATE(1993,12,31),DATE(1994,1,31),0.75,130,4)", 121.875)]
    [TestCase("PRICEMAT(DATE(1993,12,31),DATE(2010,6,5),DATE(1990,3,4),0.07,0.03,4)", 135.1888113623)]
    [TestCase("PRICEMAT(DATE(2004,3,31),DATE(2009,10,1),DATE(1999,4,2),0.07,0.03,0)", 113.9297925608)]
    [TestCase("PRICEMAT(DATE(2003,2,14),DATE(2004,3,31),DATE(2000,3,28),0.07,0.03,1)", 103.6950367916)]
    [TestCase("PRICEMAT(DATE(2003,2,14),DATE(2009,10,1),DATE(1990,3,4),0.1,0.1,1)", 48.3708855441)]
    [TestCase("PRICEMAT(DATE(2007,10,31),DATE(2010,6,5),DATE(1999,4,2),0.07,0.1,2)", 81.04440046907)]
    [TestCase("PRICEMAT(DATE(1993,2,28),DATE(2010,6,5),DATE(1990,3,4),0.07,0.03,2)", 138.6158964274)]
    [TestCase("PRICEMAT(DATE(1993,2,28),DATE(2010,6,30),DATE(1990,3,4),0.1,0.1,2)", 80.66253818011)]
    [TestCase("RECEIVED(DATE(1993,2,28),DATE(2004,3,31),100,0.01,4)", 112.4718820295)]
    [TestCase("RECEIVED(DATE(1981,3,31),DATE(2010,6,5),200,0.01,3)", 282.4858757062)]
    [TestCase("RECEIVED(DATE(1980,3,15),DATE(2010,6,30),100,0.01,1)", 143.4533190763)]
    [TestCase("RECEIVED(DATE(1981,3,31),DATE(2004,3,31),23,0.01,4)", 29.87012987013)]
    [TestCase("RECEIVED(DATE(1980,2,15),DATE(1980,5,4),200,0.01,3)", 200.4338156558)]
    [TestCase("RECEIVED(DATE(1980,2,15),DATE(1980,5,4),100,0.25,3)", 105.7204923968)]
    [TestCase("RECEIVED(DATE(1993,2,28),DATE(2008,2,29),200,0.01,1)", 235.2960123687)]
    [TestCase("TBILLEQ(DATE(1980,2,15),DATE(1980,8,23),0.01)", 0.01019063395621)]
    [TestCase("TBILLEQ(DATE(1993,2,28),DATE(1993,12,31),0.01)", 0.01020479352113)]
    [TestCase("TBILLEQ(DATE(2008,2,13),DATE(2009,1,11),0.25)", 0.3082483889053)]
    [TestCase("TBILLEQ(DATE(1993,12,31),DATE(1994,7,9),0.01)", 0.01019063395621)]
    [TestCase("TBILLEQ(DATE(1993,12,31),DATE(1994,7,9),0.25)", 0.2903362798279)]
    [TestCase("TBILLEQ(DATE(1980,2,15),DATE(1980,9,21),0.25)", 0.2918378544924)]
    [TestCase("TBILLEQ(DATE(2004,3,31),DATE(2004,10,7),0.25)", 0.2903362798279)]
    [TestCase("TBILLPRICE(DATE(1980,2,15),DATE(1980,4,29),0.25)", 94.86111111111)]
    [TestCase("TBILLPRICE(DATE(1993,2,28),DATE(1994,2,14),0.01)", 99.025)]
    [TestCase("TBILLPRICE(DATE(1981,3,31),DATE(1981,5,15),0.75)", 90.625)]
    [TestCase("TBILLPRICE(DATE(2007,10,31),DATE(2007,12,15),0.01)", 99.875)]
    [TestCase("TBILLPRICE(DATE(1980,2,15),DATE(1980,3,31),0.25)", 96.875)]
    [TestCase("TBILLPRICE(DATE(1980,2,15),DATE(1980,9,21),0.25)", 84.79166666667)]
    [TestCase("TBILLPRICE(DATE(2003,2,14),DATE(2003,3,31),2)", 75)]
    [TestCase("TBILLYIELD(DATE(2003,2,14),DATE(2003,3,31),75)", 2.666666666667)]
    [TestCase("TBILLYIELD(DATE(1980,2,15),DATE(1980,4,29),130)", -1.122661122661)]
    [TestCase("TBILLYIELD(DATE(2004,3,31),DATE(2004,5,15),130)", -1.846153846154)]
    [TestCase("TBILLYIELD(DATE(1993,2,28),DATE(1993,12,31),75)", 0.3921568627451)]
    [TestCase("TBILLYIELD(DATE(1980,2,15),DATE(1980,4,29),75)", 1.621621621622)]
    [TestCase("TBILLYIELD(DATE(2007,10,31),DATE(2007,12,15),75)", 2.666666666667)]
    [TestCase("TBILLYIELD(DATE(1980,2,15),DATE(1980,3,15),130)", -2.864721485411)]
    [TestCase("YIELDDISC(DATE(1993,12,31),DATE(2009,10,1),23,100,4)", 0.2125229044797)]
    [TestCase("YIELDDISC(DATE(1993,2,28),DATE(2008,2,29),23,130,0)", 0.3101449275362)]
    [TestCase("YIELDDISC(DATE(2003,2,14),DATE(2010,6,5),200,67,1)", -0.0910386994003)]
    [TestCase("YIELDDISC(DATE(1993,2,28),DATE(2000,2,28),200,67,3)", -0.09496283255086)]
    [TestCase("YIELDDISC(DATE(2004,3,31),DATE(2009,10,1),23,67,0)", 0.3476505058929)]
    [TestCase("YIELDDISC(DATE(1993,2,28),DATE(2010,6,5),200,67,0)", -0.03851971037812)]
    [TestCase("YIELDDISC(DATE(1993,2,28),DATE(2009,10,1),100,67,0)", -0.01989616479652)]
    [TestCase("YIELDMAT(DATE(2007,10,31),DATE(2010,6,5),DATE(1990,3,4),0.07,75,0)", 0.08376272045014)]
    [TestCase("YIELDMAT(DATE(1993,2,28),DATE(2003,5,14),DATE(1990,3,4),0.1,130,3)", 0.04416006086833)]
    [TestCase("YIELDMAT(DATE(1993,12,31),DATE(2003,5,14),DATE(1993,2,28),0.07,130,4)", 0.02796047277877)]
    [TestCase("YIELDMAT(DATE(1993,2,28),DATE(2010,6,30),DATE(1990,3,4),0.1,100,0)", 0.07702182284981)]
    [TestCase("YIELDMAT(DATE(1993,2,28),DATE(2010,6,30),DATE(1990,3,4),0.07,100,1)", 0.057885621137)]
    [TestCase("YIELDMAT(DATE(1993,12,31),DATE(2010,6,30),DATE(1990,3,4),0.07,75,1)", 0.08365597806931)]
    [TestCase("YIELDMAT(DATE(2003,2,14),DATE(2010,6,5),DATE(1999,4,2),0.07,130,2)", 0.01874367060006)]
    [TestCase("COUPNCD(DATE(2024,3,15),DATE(2026,8,29),2,1)", 45533)]
    [TestCase("COUPPCD(DATE(2024,1,15),DATE(2026,8,30),2,0)", 45168)]
    [TestCase("COUPPCD(DATE(2024,3,15),DATE(2026,8,31),2)", 45351)]
    [TestCase("INTRATE(DATE(2027,2,15),DATE(2027,5,15),2000001,2040001.02,1)", 0.0820224719101124)]
    [TestCase("MDURATION(DATE(2024,1,15),DATE(2026,8,30),0.05,0.06,2,1)", 2.371799429378395)]
    [TestCase("ODDFPRICE(DATE(2024,1,15),DATE(2026,8,30),DATE(2023,12,1),DATE(2024,2,29),0.05,0.06,100,2,0)", 97.60899947639362)]
    [TestCase("ODDFPRICE(DATE(2020,3,17),DATE(2030,3,1),DATE(2020,1,15),DATE(2021,3,1),0.075,0.067,120,2.3,2)", 115.85503392508934)]
    [TestCase("ODDFPRICE(DATE(2020,3,17),DATE(2030,3,1),DATE(2020,1,15),DATE(2021,3,1),0.08,0.06,120,2,3.3)", 125.7274306207402)]
    [TestCase("ODDFPRICE(DATE(2020,3,1),DATE(2030,3,1),DATE(2020,1,15),DATE(2021,3,1),0.075,0.067,1E-19,1,2)", 53.30610981955664)]
    [TestCase("ODDLPRICE(DATE(2024,3,15),DATE(2024,8,30),DATE(2024,2,29),0.05,0.06,100,2,0)", 99.56214263670627)]
    [TestCase("PRICE(DATE(2024,1,15),DATE(2026,8,31),0.05,0.06,100,2,1)", 97.59856272392635)]
    [TestCase("TBILLEQ(20000,20182,0.5)", 0.6784386617100372)]
    [TestCase("TBILLEQ(2040,2223,0.8)", 1.364497682211261)]
    [TestCase("TBILLEQ(45332,45650,0.1)", 0.10869554506360148)]
    [TestCase("YIELD(DATE(2024,1,15),DATE(2026,8,30),0.05,97,100,2,0)", 0.06253937810734618)]
    [TestCase("YIELD(DATE(2015,9,21),DATE(2015,10,15),0.04625,105.124,100,2,0)", -0.67428578540657702)]
    public void Functions_give_the_results_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-10 * Math.Max(1, Math.Abs(expected)));
    }

    // Excel counts the periods before the settlement only if calc_method is TRUE. The documentation says that FALSE gives
    // the interest from the first interest date.
    [TestCase("ACCRINT(DATE(2021,6,1),DATE(2021,12,1),DATE(2022,9,1),0.075,100,2,1,FALSE)", 9.364754098360656)]
    [TestCase("ACCRINT(DATE(2017,1,1),DATE(2017,12,1),DATE(2017,4,1),0.33,3000,4,1)", 241.12362637362637)]
    [TestCase("ACCRINT(DATE(2017,1,1),DATE(2017,12,1),DATE(2017,4,1),0.33,3000,4,1,FALSE)", -253.8763736263736)]
    [TestCase("ACCRINT(DATE(2021,6,1),DATE(2021,12,1),DATE(2022,3,1),0.025,5000,2,1,TRUE)", 93.23770491803279)]
    [TestCase("ACCRINT(DATE(2021,9,1),DATE(2021,12,1),DATE(2022,2,1),0.025,5000,4,1,TRUE)", 52.54120879120879)]
    [TestCase("ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,1,1),0.025,5000,2,1,TRUE)", 125.68681318681318)]
    [TestCase("ACCRINT(DATE(2020,1,1),DATE(2020,7,1),DATE(2021,4,1),0.075,100,2,1,TRUE)", 9.354395604395604)]
    public void AccrInt_gives_the_results_of_Excel_for_a_calculation_method(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-12);
    }

    [TestCase("ACCRINT(39508,39691,39569,0.1,,2,0)", "ACCRINT(39508,39691,39569,0.1,1000,2,0)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,,2)", "ACCRINT(39508,39691,39569,0.1,1000,2,0,TRUE)")]
    [TestCase("ACCRINT(39508,39691,39800,0.1,1000,2,0,)", "ACCRINT(39508,39691,39800,0.1,1000,2,0,TRUE)")]
    [TestCase("ACCRINT(39508,39691,39800,0.1,1000,2,0,0)", "ACCRINT(39508,39691,39800,0.1,1000,2,0,FALSE)")]
    [TestCase("ACCRINTM(39539,39614,0.1,,3)", "ACCRINTM(39539,39614,0.1,1000,3)")]
    public void Accrued_interest_has_defaults_for_omitted_arguments(string formula, string sameFormula)
    {
        Assert.AreEqual(Evaluate(sameFormula), Evaluate(formula));
    }

    [Test]
    public void Accrued_interest_does_not_use_the_default_par_for_a_blank_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("ACCRINT(39508,39691,39569,0.1,C9,2)"));
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("ACCRINTM(39539,39614,0.1,C9)"));
    }

    // Recorded results of Excel for Windows in the repository DnaCalc/dnacalc. Excel has the date 1900-02-29.
    [TestCase("COUPDAYS(0,30,1,1)", 365)]
    [TestCase("COUPDAYS(0,60,2,1)", 181)]
    [TestCase("COUPDAYS(0,60,4,1)", 90)]
    [TestCase("COUPDAYS(0,91,4,1)", 92)]
    [TestCase("COUPDAYS(1,59,4,1)", 92)]
    [TestCase("COUPDAYS(1,91,4,1)", 90)]
    [TestCase("COUPDAYS(1,14589,1,1)", 365)]
    [TestCase("COUPDAYS(5,335,2,1)", 181)]
    [TestCase("COUPDAYS(5,336,2,1)", 182)]
    [TestCase("COUPDAYS(30,212,4,1)", 31)]
    [TestCase("COUPDAYS(30,424,1,1)", 365)]
    [TestCase("COUPDAYS(59,60,2,1)", 181)]
    [TestCase("COUPDAYS(59,425,1,1)", 366)]
    [TestCase("COUPDAYS(150,335,2,1)", 181)]
    [TestCase("COUPDAYS(151,335,2,1)", 152)]
    [TestCase("COUPDAYS(152,335,2,1)", 183)]
    [TestCase("COUPPCD(0,91,4,1)", 0)]
    [TestCase("COUPNCD(0,91,4,1)", 91)]
    public void Coupon_period_at_the_start_of_the_calendar_has_the_result_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    [Test]
    public void AccrInt_has_an_error_for_a_calculation_method_that_is_not_logical()
    {
        Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("ACCRINT(39508,39691,39569,0.1,1000,2,0,\"x\")"));
    }

    // Excel steps back from the maturity without a return to the end of the month. The previous and the next coupon date use
    // the end of the month.
    [TestCase("COUPDAYS(DATE(2024,4,1),DATE(2026,8,31),2,1)", 182, 184)]
    [TestCase("COUPDAYS(DATE(2024,1,15),DATE(2026,8,30),2,1)", 184, 183)]
    // The recording of the next case has the 1904 date system, where Excel counts from the next day.
    [TestCase("COUPDAYS(DATE(2002,8,29),DATE(2005,2,28),2,1)", 184, 184)]
    [TestCase("COUPDAYS(36583,36950,1,1)", 365, 366)]
    [TestCase("COUPDAYS(36584,36950,1,1)", 366, 366)]
    [TestCase("COUPDAYS(36585,36950,1,1)", 365, 365)]
    [TestCase("COUPDAYS(DATE(2012,1,1),DATE(2016,2,29),2,1)", 184, 182)]
    public void CoupDays_can_differ_from_the_days_between_the_coupon_dates(string formula, double expected, double daysBetweenCoupons)
    {
        Assert.AreEqual(expected, Evaluate(formula));
        Assert.AreEqual(daysBetweenCoupons, Evaluate(formula.Replace("COUPDAYS", "COUPNCD") + "-" + formula.Replace("COUPDAYS", "COUPPCD")));
    }

    [Test]
    public void Coupon_dates_are_the_last_days_of_the_months_for_a_maturity_at_the_end_of_a_month([Values(1, 2, 4)] int frequency, [Values("2028-02-29", "2027-02-28", "2027-11-30", "2027-08-31")] string maturityText)
    {
        using var wb = new XLWorkbook();
        var maturity = DateTime.Parse(maturityText, CultureInfo.InvariantCulture);
        for (var settlement = new DateTime(2023, 1, 1); settlement < new DateTime(2025, 1, 1); settlement = settlement.AddDays(1))
        {
            var end = maturity;
            var count = 1;
            while (LastDay(end.AddMonths(-12 / frequency)) > settlement)
            {
                end = LastDay(end.AddMonths(-12 / frequency));
                count++;
            }

            var arguments = $"({settlement.ToOADate()},{maturity.ToOADate()},{frequency},1)";
            Assert.AreEqual(LastDay(end.AddMonths(-12 / frequency)).ToOADate(), (double)wb.Evaluate("COUPPCD" + arguments), arguments);
            Assert.AreEqual(end.ToOADate(), (double)wb.Evaluate("COUPNCD" + arguments), arguments);
            Assert.AreEqual(count, (double)wb.Evaluate("COUPNUM" + arguments), arguments);
        }

        static DateTime LastDay(DateTime date) => new(date.Year, date.Month, DateTime.DaysInMonth(date.Year, date.Month));
    }

    [TestCase("DATE(2023,2,28),DATE(2028,2,29)", 1, "2023-02-28", "2024-02-29")]
    [TestCase("DATE(2023,2,28),DATE(2028,2,28)", 1, "2023-02-28", "2024-02-28")]
    [TestCase("DATE(2024,2,28),DATE(2028,2,29)", 1, "2023-02-28", "2024-02-29")]
    [TestCase("DATE(2024,2,29),DATE(2028,2,28)", 1, "2024-02-28", "2025-02-28")]
    [TestCase("DATE(2023,12,1),DATE(2024,5,30)", 4, "2023-11-30", "2024-02-29")]
    [TestCase("DATE(2023,3,1),DATE(2024,8,30)", 2, "2023-02-28", "2023-08-30")]
    public void Coupon_dates_have_the_day_of_the_maturity_or_the_last_day_of_a_short_month(string dates, int frequency, string previous, string next)
    {
        Assert.AreEqual(DateTime.Parse(previous, CultureInfo.InvariantCulture).ToOADate(), Evaluate($"COUPPCD({dates},{frequency})"));
        Assert.AreEqual(DateTime.Parse(next, CultureInfo.InvariantCulture).ToOADate(), Evaluate($"COUPNCD({dates},{frequency})"));
    }

    // Excel discounts one more period than the number of the documentation, if the first coupon is at the end of a month and
    // the settlement is in the middle of a month without a coupon date.
    [TestCase("ODDFPRICE(DATE(1978,5,4),DATE(1995,11,30),DATE(1977,5,4),DATE(1994,11,30),0.1,0.03,100,1,0)", 158.0614393084)]
    [TestCase("ODDFPRICE(DATE(1978,5,4),DATE(2000,2,28),DATE(1977,5,4),DATE(1999,2,28),0.1,0.03,100,1,1)", 160.5182771716)]
    [TestCase("ODDFPRICE(DATE(1978,5,4),DATE(2000,2,28),DATE(1977,5,4),DATE(1999,2,28),0.1,0.03,100,2,2)", 162.0977033268)]
    public void OddFPrice_discounts_one_more_period_for_a_first_coupon_at_the_end_of_a_month(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula), 1e-9);
    }

    [Test]
    public void Yield_is_the_inverse_of_price([Values(0, 1, 2, 3, 4)] int basis, [Values(1, 2, 4)] int frequency)
    {
        using var wb = new XLWorkbook();
        foreach (var maturity in new[] { "DATE(2024,2,29)", "DATE(2025,8,31)", "DATE(2054,5,15)" })
        {
            foreach (var yield in new[] { "0", "1E-9", "0.0001", "0.05", "0.9", "30" })
            {
                foreach (var rate in new[] { "0", "0.04", "2" })
                {
                    var price = Get($"PRICE(DATE(2023,3,31),{maturity},{rate},{yield},100,{frequency},{basis})");
                    if (price < 1e-6)
                        continue;

                    // The yield of the last period has other days than the price. It has its own test.
                    if (basis > 1 && frequency == 1 && maturity == "DATE(2024,2,29)")
                        continue;

                    var expected = double.Parse(yield, CultureInfo.InvariantCulture);
                    Assert.AreEqual(expected, Get($"YIELD(DATE(2023,3,31),{maturity},{rate},{price.ToString("R", CultureInfo.InvariantCulture)},100,{frequency},{basis})"), 1e-9 * Math.Max(1, expected));
                }
            }
        }

        foreach (var yield in new[] { "0", "0.05", "0.3" })
        {
            var oddFirstPrice = Get($"ODDFPRICE(DATE(2023,3,31),DATE(2030,2,28),DATE(2022,1,10),DATE(2024,2,29),0.04,{yield},100,{frequency},{basis})");
            var oddLastPrice = Get($"ODDLPRICE(DATE(2023,3,31),DATE(2024,2,29),DATE(2022,1,10),0.04,{yield},100,{frequency},{basis})");
            var expected = double.Parse(yield, CultureInfo.InvariantCulture);
            Assert.AreEqual(expected, Get($"ODDFYIELD(DATE(2023,3,31),DATE(2030,2,28),DATE(2022,1,10),DATE(2024,2,29),0.04,{oddFirstPrice.ToString("R", CultureInfo.InvariantCulture)},100,{frequency},{basis})"), 1e-9);
            Assert.AreEqual(expected, Get($"ODDLYIELD(DATE(2023,3,31),DATE(2024,2,29),DATE(2022,1,10),0.04,{oddLastPrice.ToString("R", CultureInfo.InvariantCulture)},100,{frequency},{basis})"), 1e-9);
        }

        double Get(string formula) => (double)wb.Evaluate(formula);
    }

    [TestCase("ACCRINT(39508,39691,39569,0,1000,2,0)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,0,2,0)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,1000,3,0)")]
    [TestCase("ACCRINT(39508,39691,39569,0.1,1000,2,5)")]
    [TestCase("ACCRINT(39569,39691,39569,0.1,1000,2,0)")]
    [TestCase("ACCRINT(40,130,2958464,0.05,100,4,1)")] // The coupon date after the settlement is after the year 9999.
    [TestCase("ACCRINT(100,0,200,0.05,100,4,0)")]
    [TestCase("ACCRINTM(39615,39614,0.1,1000,3)")]
    [TestCase("ACCRINTM(39539,39614,0,1000,3)")]
    [TestCase("ACCRINTM(39539,39614,0.1,0,3)")]
    [TestCase("COUPDAYBS(40862,40862,2)")]
    [TestCase("COUPDAYS(40568,40862,0)")]
    [TestCase("COUPDAYSNC(40568,40862,-1)")]
    [TestCase("COUPNCD(40568,40862,1E300)")]
    [TestCase("COUPNUM(40568,40862,2,-1)")]
    [TestCase("COUPPCD(40568,40862,2,5)")]
    [TestCase("DISC(39000,40000,0,100)")]
    [TestCase("DISC(39000,40000,97,0)")]
    [TestCase("DISC(40000,40000,97,100)")]
    [TestCase("DURATION(39000,40000,-0.01,0.09,2)")]
    [TestCase("DURATION(39000,40000,0.08,-0.01,2)")]
    [TestCase("DURATION(39000,40000,0.08,0.01,3)")]
    [TestCase("INTRATE(39000,40000,0,100)")]
    [TestCase("INTRATE(39000,40000,100,0)")]
    [TestCase("INTRATE(40000,39000,100,100)")]
    [TestCase("MDURATION(39000,40000,-0.01,0.09,2)")]
    [TestCase("MDURATION(39000,40000,0.08,-0.01,2)")]
    [TestCase("MDURATION(39000,40000,0.08,0.01,2,5)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),-1,0.0625,100,2,1)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,-1,100,2,1)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,3,1)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,5)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2009,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)")]
    [TestCase("ODDFPRICE(DATE(2009,3,1),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)")]
    [TestCase("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,11,11),DATE(2009,3,1),0.0785,0.0625,100,2,1)")]
    [TestCase("ODDFPRICE(DATE(2020,3,1),DATE(2040,3,15),DATE(2020,1,15),DATE(2021,3,1),0.075,0.06,120,1,1)")] // No coupon date
    [TestCase("ODDFYIELD(DATE(2020,3,1),DATE(2040,3,15),DATE(2020,1,15),DATE(2021,3,1),0.075,97,120,1,1)")]
    [TestCase("ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,0,100,2,0)")]
    [TestCase("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2008,2,7),0.0375,0.0405,100,2,0)")]
    [TestCase("ODDLPRICE(DATE(2008,6,15),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)")]
    [TestCase("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),-0.0375,0.0405,100,2,0)")]
    [TestCase("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,-0.0405,100,2,0)")]
    [TestCase("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,5,0)")]
    [TestCase("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),-1,99.875,100,2,0)")]
    [TestCase("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,0,100,2,0)")]
    [TestCase("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2008,4,20),0.0375,99.875,100,2,0)")]
    [TestCase("PRICE(39000,40000,-0.01,0.065,100,2)")]
    [TestCase("PRICE(39000,40000,0.0575,-0.01,100,2)")]
    [TestCase("PRICE(39000,40000,0.0575,0.065,0,2)")]
    [TestCase("PRICE(39000,40000,0.0575,0.065,100,3)")]
    [TestCase("PRICEDISC(39000,40000,0,100)")]
    [TestCase("PRICEDISC(39000,40000,0.05,0)")]
    [TestCase("PRICEDISC(40000,40000,0.05,100)")]
    [TestCase("PRICEMAT(39493,39551,39397,-1,0.061,0)")]
    [TestCase("PRICEMAT(39493,39551,39397,0.061,-1,0)")]
    [TestCase("PRICEMAT(39493,39493,39397,0.061,0.061,0)")]
    [TestCase("PRICEMAT(39493,39551,39494,0.061,0.061,0)")]
    [TestCase("RECEIVED(39000,40000,0,0.05)")]
    [TestCase("RECEIVED(39000,40000,100,0)")]
    [TestCase("RECEIVED(DATE(2023,1,1),DATE(2024,1,1),100,1)")] // The discount takes the full amount.
    [TestCase("RECEIVED(DATE(2023,1,1),DATE(2024,1,1),100,1.1)")]
    [TestCase("TBILLEQ(39600,39538,0.0914)")]
    [TestCase("TBILLEQ(39538,39600,0)")]
    [TestCase("TBILLEQ(39538,39720,1.99)")]
    [TestCase("TBILLEQ(DATE(2023,3,31),DATE(2024,4,1),0.05)")] // More than one year
    [TestCase("TBILLPRICE(39600,39538,0.09)")]
    [TestCase("TBILLPRICE(39538,39600,0)")]
    [TestCase("TBILLPRICE(39538,39600,7)")]
    [TestCase("TBILLYIELD(39600,39538,98)")]
    [TestCase("TBILLYIELD(39538,39538,98)")]
    [TestCase("TBILLYIELD(39538,39600,0)")]
    [TestCase("TBILLYIELD(DATE(2023,3,31),DATE(2024,4,1),98)")]
    [TestCase("YIELD(39000,40000,-0.01,95,100,2)")]
    [TestCase("YIELD(39000,40000,0.0575,0,100,2)")]
    [TestCase("YIELD(39000,40000,0.0575,95,0,2)")]
    [TestCase("YIELD(39000,40000,0.0575,95,100,2,-1)")]
    [TestCase("YIELDDISC(39000,40000,0,100)")]
    [TestCase("YIELDDISC(39000,40000,95,0)")]
    [TestCase("YIELDDISC(40000,40000,95,100)")]
    [TestCase("YIELDMAT(39522,39755,39394,-0.0625,100,0)")]
    [TestCase("YIELDMAT(39522,39755,39394,0.0625,0,0)")]
    [TestCase("YIELDMAT(39522,39755,39523,0.0625,100,0)")]
    public void Invalid_numbers_are_number_errors(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    private static readonly Dictionary<string, (string Arguments, int DateCount)> ValidArguments = new()
    {
        ["ACCRINT"] = ("39508,39691,39569,0.1,1000,2,0", 3),
        ["ACCRINTM"] = ("39539,39614,0.1,1000,3", 2),
        ["COUPDAYBS"] = ("40568,40862,2,1", 2),
        ["COUPDAYS"] = ("40568,40862,2,1", 2),
        ["COUPDAYSNC"] = ("40568,40862,2,1", 2),
        ["COUPNCD"] = ("40568,40862,2,1", 2),
        ["COUPNUM"] = ("40568,40862,2,1", 2),
        ["COUPPCD"] = ("40568,40862,2,1", 2),
        ["DISC"] = ("39000,40000,97,100,1", 2),
        ["DURATION"] = ("39000,40000,0.08,0.09,2,1", 2),
        ["INTRATE"] = ("39493,39583,1000000,1014420,2", 2),
        ["MDURATION"] = ("39000,40000,0.08,0.09,2,1", 2),
        ["ODDFPRICE"] = ("39763,44256,39736,39873,0.0785,0.0625,100,2,1", 4),
        ["ODDFYIELD"] = ("39763,44256,39736,39873,0.0575,84.5,100,2,1", 4),
        ["ODDLPRICE"] = ("39485,39614,39370,0.0375,0.0405,100,2,1", 3),
        ["ODDLYIELD"] = ("39558,39614,39440,0.0375,99.875,100,2,1", 3),
        ["PRICE"] = ("39000,40000,0.0575,0.065,100,2,1", 2),
        ["PRICEDISC"] = ("39494,39508,0.0525,100,2", 2),
        ["PRICEMAT"] = ("39493,39551,39397,0.061,0.061,1", 3),
        ["RECEIVED"] = ("39493,39583,1000000,0.0575,2", 2),
        ["TBILLEQ"] = ("39538,39600,0.0914", 2),
        ["TBILLPRICE"] = ("39538,39600,0.09", 2),
        ["TBILLYIELD"] = ("39538,39600,98.45", 2),
        ["YIELD"] = ("39000,40000,0.0575,95,100,2,1", 2),
        ["YIELDDISC"] = ("39494,39508,99.795,100,2", 2),
        ["YIELDMAT"] = ("39522,39755,39394,0.0625,100.0123,1", 3),
    };

    public static IEnumerable<string> Functions => ValidArguments.Keys;

    [TestCaseSource(nameof(Functions))]
    public void Each_argument_has_the_conversion_of_a_number_except_for_a_logical_value(string function)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("H1").Value = true;
        var (text, dateCount) = ValidArguments[function];
        var arguments = text.Split(',');
        var expected = (double)ws.Evaluate($"{function}({text})");
        Assert.That(double.IsFinite(expected));
        for (var i = 0; i < arguments.Length; i++)
        {
            Assert.AreEqual(expected, ws.Evaluate(With(i, $"\"{arguments[i]}\"")), "Text of a number");
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate(With(i, "\"text\"")));
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate(With(i, "TRUE")));
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate(With(i, "H1")));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(With(i, "#N/A")));
            Assert.AreEqual(ws.Evaluate(With(i, "0")), ws.Evaluate(With(i, "H2")), "Blank cell");
            if (i < dateCount)
            {
                var date = DateTime.FromOADate(double.Parse(arguments[i], CultureInfo.InvariantCulture));
                Assert.AreEqual(expected, ws.Evaluate(With(i, $"\"{date:yyyy-MM-dd}\"")), "Text of a date");
                Assert.AreEqual(expected, ws.Evaluate(With(i, arguments[i] + ".9")), "The time of a day has no effect");
                Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate(With(i, "-1")));
                Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate(With(i, "2958466")));
            }
        }

        string With(int index, string argument)
        {
            return $"{function}({string.Join(",", arguments.Select((x, i) => i == index ? argument : x))})";
        }
    }

    [TestCaseSource(nameof(Functions))]
    public void Function_refuses_a_range_and_an_array_operand_gives_a_value_for_each_cell(string function)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var arguments = ValidArguments[function].Arguments.Split(',');
        var rest = string.Join(",", arguments.Skip(1));
        var date = double.Parse(arguments[0], CultureInfo.InvariantCulture);
        ws.Cell("A1").Value = date;
        ws.Cell("A2").Value = date + 1;
        ws.Cell("A3").Value = "text";
        ws.Cell("B2").FormulaA1 = $"{function}(A1:A3,{rest})";
        ws.Range("C1:C3").FormulaArrayA1 = $"{function}(+A1:A3,{rest})";
        ws.Range("D1:D3").FormulaArrayA1 = $"{function}(A1:A3,{rest})";

        var first = ws.Evaluate($"{function}({date},{rest})");
        var second = ws.Evaluate($"{function}({date + 1},{rest})");
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("B2").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("D1").Value);
        Assert.AreEqual(first, ws.Cell("C1").Value);
        Assert.AreEqual(second, ws.Cell("C2").Value);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("C3").Value);
    }

    // The longest term has 32,399 coupons. The coupon date before the settlement must not be before 1900.
    [TestCase("ACCRINT(91,2958465,2958464,0.05,100,4,1)")]
    [TestCase("ACCRINT(40,130,2958413,0.05,100,4,1)")]
    [TestCase("ACCRINT(91,2958465,2958464,1E308,1E308,4,1)")] // A coupon that is too large is 0.
    [TestCase("ACCRINT(91,2958465,92,0.05,100,4,1,FALSE)")]
    [TestCase("COUPDAYBS(0,59,1,1)")]
    [TestCase("COUPDAYS(1,2958465,4,1)")]
    [TestCase("COUPDAYSNC(0,59,1,1)")]
    [TestCase("COUPNUM(91,2958465,4,1)")]
    [TestCase("COUPNCD(2958464,2958465,4,1)")]
    [TestCase("DURATION(91,2958465,0.05,0.07,4,0)")]
    [TestCase("DURATION(91,2958465,0,0.07,4,0)")]
    [TestCase("MDURATION(91,2958465,0.05,0,4,1)")]
    [TestCase("ODDFPRICE(400,2958465,399,2958373,0.05,0.05,100,4,1)")]
    [TestCase("ODDFPRICE(456,2958465,399,547,0.05,0.05,100,4,1)")]
    [TestCase("ODDFYIELD(400,2958465,399,2958373,0,99,100,4,1)")]
    [TestCase("ODDFYIELD(39763,2958465,39736,39813,0.05,97,100,4,1)")]
    [TestCase("ODDLPRICE(92,2958374,1,0.05,0.05,100,4,1)")]
    [TestCase("ODDLYIELD(2958372,2958373,2958371,0.05,97,100,4,1)")]
    [TestCase("ODDLYIELD(92,2958374,1,0.05,97,100,4,1)")]
    [TestCase("PRICE(91,2958465,0.05,0,100,4,0)")]
    [TestCase("PRICE(91,2958465,1E308,0,1E308,4,0)")] // Excel uses 0 for a coupon that is too large.
    [TestCase("TBILLEQ(2958100,2958465,0.05)")]
    [TestCase("YIELD(91,2958465,0.05,97,100,4,0)")]
    [TestCase("YIELD(91,2958465,0,1E-9,100,4,1)")]
    [TestCase("YIELD(91,2958465,0.05,60,100,4,1)")]
    [TestCase("YIELD(91,2958465,0.05,120,100,4,1)")]
    [TestCase("YIELD(43000,43900,0.05,1E-9,1E9,1,1)")]
    [TestCase("YIELD(43000,43200,0.05,1E-300,1E300,4,1)")]
    [CancelAfter(30_000)]
    public void Extreme_arguments_have_a_number(string formula)
    {
        Assert.That(double.IsFinite(Evaluate(formula)));
    }

    [TestCase("DURATION(91,2958465,0.05,1E300,4,0)")] // The growth of all periods is too large.
    [TestCase("DURATION(91,2958465,1E-300,5,4,0)")]
    [TestCase("ODDLPRICE(300,2958465,250,0.05,0.05,100,4,1)")] // The last coupon date is after 9999.
    [TestCase("ODDLYIELD(2958464,2958465,2958463,0.05,97,100,4,1)")]
    [TestCase("ODDFYIELD(2,2958465,1,2958373,0,100,-100,4,1)")] // No yield gives this price.
    [TestCase("PRICE(91,2958465,0.05,1E300,100,4,0)")] // The discount of the last payment is too large.
    [CancelAfter(30_000)]
    public void Results_that_are_not_finite_are_number_errors(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    // Excel has a price for these arguments, but its search of the yield does not find a rate.
    [TestCase("ODDFYIELD(400,2958465,399,2958373,0.05,97,100,4,1)")]
    [TestCase("ODDFYIELD(400,2958465,399,2958373,0.05,1E9,100,4,1)")]
    [TestCase("ODDFYIELD(400,2958465,399,2958373,0.05,1E-9,100,4,1)")]
    [TestCase("YIELD(91,2958465,0.05,1E-9,100,4,1)")]
    [TestCase("YIELD(91,2958465,0.05,1E9,100,4,1)")]
    [TestCase("YIELD(91,2958465,0,1E300,100,4,1)")]
    [TestCase("YIELD(91,2958465,1E300,1,100,4,1)")]
    [TestCase("YIELD(43000,43900,0.05,1E9,1E-9,1,1)")]
    [TestCase("YIELD(43098,56200,0,25729.1282149082,100,1,0)")]
    [TestCase("YIELD(60,2958465,0.108517119133882,149.641330417362,100,2)")]
    [TestCase("YIELD(DATE(2024,1,1),DATE(2034,1,1),1E305,1E307,1E307,2,0)")]
    [TestCase("YIELD(DATE(2024,1,1),DATE(2034,1,1),0,1E308,100,2,0)")]
    [CancelAfter(30_000)]
    [Issue("381")]
    public void Search_of_the_yield_stops_with_an_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    // Excel stores each step with two roundings, so the last digits are different from the exact result.
    [TestCase("COUPDAYBS(60,425,1,0)", -1)] // 1900-02-28 is the day 30 and 1900-02-29 is the day 29.
    [TestCase("COUPDAYSNC(59,60,2,0)", 1)]
    [TestCase("COUPDAYSNC(60,425,1,0)", 361)]
    [TestCase("COUPDAYSNC(0,60,4,0)", 59)]
    [TestCase("DISC(40270,43195,95.5,100,0)", 0.005619146722164417)]
    [TestCase("DISC(45681,46265,99.6,100,0)", 0.0024956672443674196)]
    [TestCase("DISC(43282,54058,97.975,100,1)", 0.0006863841691213484)]
    [TestCase("DISC(45159,45896,99.636,100,3)", 0.001802713704206285)]
    [TestCase("DISC(45587,47012,85.9,93.26,2)", 0.019937469666015763)]
    [TestCase("DISC(39630,40879,84.1,105,4)", 0.058210514100034846)]
    [TestCase("ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,100,2,1)", 113.59771747407883)]
    [TestCase("ODDFPRICE(45566,46388,45546,45658,0.0625,2.82020460828539,100,2,0)", 4.177271741261626)]
    [TestCase("ODDFPRICE(DATE(2022,12,1),DATE(2030,8,31),DATE(2022,8,30),DATE(2023,8,31),0.05,0.06,100,2,1)", 91.0338791571708)] // The first period ends before the issue date
    [TestCase("ODDFPRICE(60,1520,59,790,0.05,0.05,100,1,0)", 99.77361034419093)]
    [TestCase("ODDFPRICE(DATE(2023,1,31),DATE(2025,5,1),DATE(2023,1,30),DATE(2023,5,1),0.05,0.06,100,4,3)", 97.69730766404354)] // The settlement is before the first coupon period
    [TestCase("ODDFPRICE(60,1553,59,457,0.05,0.05,100,4,0)", 99.89149715063685)]
    [TestCase("ODDFYIELD(39763,44256,39736,39873,0.0575,84.5,100,2,0)", 0.07724554159729888)]
    [TestCase("ODDFYIELD(380,1643,92,1277,0.05,100.5,100,4,0)", 0.04214531639138523)]
    [TestCase("ODDFYIELD(45292,45504,44892,45322,0.05,99.5,100,2,2)", 0.02992528445734833)]
    [TestCase("ODDFYIELD(45292,45839,45291,45474,0.05,99.5,100,4,1)", 0.053374846202851184)]
    [TestCase("ODDFYIELD(45321,45688,44892,45322,0.05,99.5,100,1,4)", 0.06561696785082098)]
    [TestCase("ODDFYIELD(45337,45952,45155,45587,0.05,99.5,100,4,2)", 0.052081346582411356)]
    [TestCase("ODDFYIELD(45566,46388,45546,45658,95,100,100,2,0)", 46.9323721179211)]
    [TestCase("PRICE(39493,43054,0.0575,0.065,100,2)", 94.63436162132213)]
    [TestCase("PRICE(44026,45658,0.08,0.02,100,4,2)", 125.56089553259564)]
    [TestCase("PRICE(44620,46081,0.07,0.02,105,4,1)", 123.7914081532389)]
    [TestCase("PRICE(45219,45717,0.045,0.2,100,2,3)", 82.21525842387346)]
    [TestCase("PRICE(44286,47118,0.04,0.02,99.5,1,4)", 113.79110467181874)]
    [TestCase("YIELD(39493,42689,0,95.04287,100,2,0)", 0.005818978223781135)]
    [TestCase("YIELD(39493,42689,0.0575,95.04287,100,2,0)", 0.06500000688073143)]
    [TestCase("YIELD(44013,44562,0.05,100.000732421875,100,2,0)", 0.049994871063042595)]
    [TestCase("YIELD(44197,45658,0.0325,91.3264791932238,97,1,4)", 0.05000000000034969)]
    [TestCase("YIELD(43890,45658,0.04125,97.45648834478,101.5,2,1)", 0.050000000000276046)]
    [TestCase("YIELD(44094,45658,0.06,106.226354752059,103,2,2)", 0.05000000000174747)]
    [TestCase("YIELD(45474,46753,2,100,100,1,0)", 1.608133172911265)]
    [TestCase("YIELD(46023,46753,0,1E+100,1E-302,1,2)", -0.8)]
    [Issue("381")]
    public void Results_have_the_digits_of_Excel(string formula, double expected)
    {
        // A different platform can have a different last digit for a power.
        Assert.That((double)Evaluate(formula), Is.EqualTo(expected).Within(2).Ulps);
    }

    // The yield of the last period uses the actual days to the maturity. The price uses the rest of a period with a fixed
    // length. So the yield is not the inverse of the price for Actual/360 and Actual/365.
    [TestCase("YIELD(44013,44197,0.05,100,100,2,2)", 0.04999999999999982)]
    [TestCase("YIELD(44013,44197,0.05,100,100,2,3)", 0.04999999999999982)]
    [TestCase("YIELD(43831,44197,0,95,100,1,0)", 0.052631578947368474)]
    [TestCase("YIELD(44014,44197,0.05,105,100,1,0)", -0.047025235288556275)]
    [TestCase("YIELD(44043,44197,0.04125,95,100,1,0)", 0.164447475603771)]
    [Issue("381")]
    public void Yield_of_the_last_period_has_the_actual_days(string formula, double expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
    }

    // Excel uses 0 for a product or a quotient that is outside the numbers of its cells.
    [TestCase("PRICE(DATE(2024,7,1),DATE(2025,1,1),1E+307,0,1E+308,1,0)", 1E+308)]
    [TestCase("PRICE(DATE(2024,12,30),DATE(2025,1,1),0.05,100,100,1,2)", -950.0555555555551)]
    [TestCase("PRICE(DATE(2024,12,30),DATE(2025,1,1),0.05,180,100,1,2)", -110.05555555555556)]
    [TestCase("YIELD(DATE(2024,7,1),DATE(2025,1,1),0,3E-306,1E-306,1,0)", -2)]
    [TestCase("YIELD(DATE(2024,7,1),DATE(2025,1,1),0,1E-306,0.5,1,0)", 0)]
    [TestCase("YIELD(DATE(2024,12,30),DATE(2025,1,1),0,1E-304,100,4,0)", 0)]
    [TestCase("YIELD(DATE(2024,12,30),DATE(2025,1,1),0,5E-304,100,4,0)", 7.200000000000001E+307)]
    [TestCase("YIELD(DATE(2024,1,1),DATE(2034,1,1),1E-306,5E-307,1E-305,2,0)", 106.1761702358483)]
    [TestCase("ODDFYIELD(DATE(2024,11,15),DATE(2039,1,15),DATE(2024,10,1),DATE(2025,1,15),0.05,1E+10,1E+306,2,0)", 57.80476942617709)]
    [Issue("381")]
    public void Steps_outside_the_numbers_of_a_cell_are_zero(string formula, double expected)
    {
        // A different platform can have a different last digit for a power.
        Assert.That((double)Evaluate(formula), Is.EqualTo(expected).Within(2).Ulps);
    }

    [TestCase("ODDFPRICE(380,2557,1,2192,0.05,0.05,100,1,1)")] // A period of the first coupon starts before 1900.
    [TestCase("ODDFPRICE(2,2958465,1,2958373,0.05,0.05,100,4,1)")]
    [TestCase("ODDFYIELD(2,2958465,1,2958373,0.05,97,100,4,1)")]
    [TestCase("ODDFYIELD(380,1552,90,1186,0.05,100.5,100,4,0)")]
    [TestCase("ODDFPRICE(20,DATE(1905,3,1),10,61,0.05,0.05,100,2,0)")]
    [TestCase("ODDFPRICE(39763,44256,39736,39873,0.0785,0.0625,0,2,1)")] // The redemption must be positive.
    [TestCase("ODDFYIELD(39763,44256,39736,39873,0.0575,84.5,-1,2,0)")]
    [TestCase("ODDFPRICE(45292,45659,44928,45293,0.05,0.04,100,1,0)")] // The first period has the length of the other periods.
    [TestCase("ODDFYIELD(45292,45475,45201,45293,0.05,99.5,100,4,0)")]
    [Issue("381")]
    public void Odd_first_period_has_an_error_for_some_dates(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    // Compare the price with the sum in simple arithmetic.
    [TestCase(0)]
    [TestCase(1e-14)]
    [TestCase(1e-7)]
    [TestCase(0.03)]
    [TestCase(5)]
    public void Price_is_the_sum_of_the_discounted_payments(double yield)
    {
        var sum = 100 / Math.Pow(1 + yield / 2, 60);
        for (var i = 1; i <= 60; i++)
            sum += 2.5 / Math.Pow(1 + yield / 2, i);

        Assert.AreEqual(sum, Evaluate($"PRICE(DATE(2020,5,15),DATE(2050,5,15),0.05,{yield.ToString("R", CultureInfo.InvariantCulture)},100,2)"), 1e-11);
    }

    [Test]
    public void Date_system_has_no_effect_on_dates_in_the_middle_of_a_month()
    {
        var formulas = new[]
        {
            "PRICE(A1,A2,0.05,0.06,100,2,1)",
            "YIELD(A1,A2,0.05,97,100,2,0)",
            "COUPDAYBS(A1,A2,4,0)",
            "ACCRINT(A1,A2,A2,0.05,100,2,1)",
            "AMORLINC(2400,A1,A2,300,0,0.15,1)",
            "_xlfn.DAYS(COUPNCD(A1,A2,2),A1)",
            "TBILLEQ(A1,A1+90,0.05)",
        };
        var expected = Calculate(false);
        CollectionAssert.AreEqual(expected, Calculate(true));
        Assert.That(expected, Is.All.Matches<XLCellValue>(static x => x.IsNumber));

        XLCellValue[] Calculate(bool use1904DateSystem)
        {
            using var stream = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.Use1904DateSystem = use1904DateSystem;
                var ws = wb.AddWorksheet();
                ws.Cell("A1").Value = new DateTime(2024, 3, 12);
                ws.Cell("A2").Value = new DateTime(2027, 8, 20);
                for (var i = 0; i < formulas.Length; i++)
                    ws.Cell(i + 1, 2).FormulaA1 = formulas[i];

                wb.SaveAs(stream);
            }

            using var loaded = new XLWorkbook(stream, new LoadOptions { RecalculateAllFormulas = true });
            Assert.AreEqual(use1904DateSystem, loaded.Use1904DateSystem);
            return Enumerable.Range(1, formulas.Length).Select(row => loaded.Worksheet(1).Cell(row, 2).Value).ToArray();
        }
    }

    [Test]
    public void Only_the_functions_of_Excel_2013_have_a_prefix_in_the_file()
    {
        var formulas = ValidArguments.ToDictionary(static x => x.Key, static x => x.Value.Arguments);
        formulas.Add("AMORDEGRC", "2400,39679,39813,300,1,0.15,1");
        formulas.Add("AMORLINC", "2400,39679,39813,300,1,0.15,1");
        formulas.Add("DOLLARDE", "1.02,16");
        formulas.Add("DOLLARFR", "1.125,16");
        formulas.Add("FVSCHEDULE", "1,{0.09,0.11,0.1}");
        formulas.Add("ISPMT", "0.1,1,3,8000000");
        formulas.Add("PDURATION", "0.025,2000,2200");
        formulas.Add("RRI", "96,10000,11000");
        formulas.Add("VDB", "2400,300,10,0,1");

        using var stream = new MemoryStream();
        var expected = new List<XLCellValue>();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            foreach (var (function, arguments) in formulas)
            {
                var cell = ws.Cell(expected.Count + 1, 1);
                cell.FormulaA1 = $"{function}({arguments})";
                expected.Add(cell.Value);
            }

            wb.SaveAs(stream);
        }

        Assert.That(expected, Is.All.Matches<XLCellValue>(static x => x.IsNumber));
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
        using (var reader = new StreamReader(archive.GetEntry("xl/worksheets/sheet1.xml")!.Open()))
        {
            var xml = reader.ReadToEnd();
            foreach (var function in formulas.Keys)
            {
                var prefix = function is "PDURATION" or "RRI" ? "_xlfn." : string.Empty;
                StringAssert.Contains($"f>{prefix}{function}(", xml);
            }
        }

        using var loaded = new XLWorkbook(stream, new LoadOptions { RecalculateAllFormulas = true });
        CollectionAssert.AreEqual(expected, Enumerable.Range(1, expected.Count).Select(row => loaded.Worksheet(1).Cell(row, 1).Value));
    }

    private static double Evaluate(string formula) => (double)XLWorkbook.EvaluateExpr(formula);
}
