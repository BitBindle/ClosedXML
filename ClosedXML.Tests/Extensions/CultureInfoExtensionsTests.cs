using System.Globalization;
using ClosedXML.Extensions;
using NUnit.Framework;

namespace ClosedXML.Tests.Extensions;

[TestFixture]
public class CultureInfoExtensionsTests
{
    // The parser of dates keeps the names of the months only for a culture that can't change.
    [TestCase("fi-FI")]
    [TestCase("fi")]
    [Issue("453")]
    public void Copy_with_a_colon_cannot_change(string name)
    {
        var culture = CultureInfo.GetCultureInfo(name);
        var copy = culture.WithColonInTime("18:30");
        Assert.AreEqual(":", copy.DateTimeFormat.TimeSeparator);
        Assert.IsTrue(copy.DateTimeFormat.IsReadOnly);
        Assert.AreSame(copy, culture.WithColonInTime("18.30"));
    }

    [TestCase("th-TH")]
    [TestCase("th")]
    [Issue("453")]
    public void Copy_with_the_gregorian_calendar_cannot_change(string name)
    {
        var culture = CultureInfo.GetCultureInfo(name);
        var copy = culture.WithGregorianCalendar();
        Assert.IsInstanceOf<GregorianCalendar>(copy.DateTimeFormat.Calendar);
        Assert.IsTrue(copy.DateTimeFormat.IsReadOnly);
        Assert.AreSame(copy, culture.WithGregorianCalendar());
    }

    [Test]
    [Issue("453")]
    public void Copy_of_a_culture_that_can_change_has_its_settings()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("fi-FI").Clone();
        culture.DateTimeFormat.LongTimePattern = "HH.mm.ss";
        Assert.AreEqual("HH:mm:ss", culture.WithColonInTime("18:30").DateTimeFormat.LongTimePattern);
        culture.DateTimeFormat.LongTimePattern = "H.mm";
        Assert.AreEqual("H:mm", culture.WithColonInTime("18:30").DateTimeFormat.LongTimePattern);
    }

    [Test]
    [Issue("453")]
    public void Text_without_a_separator_of_a_time_needs_no_copy()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("fi-FI").Clone();
        Assert.AreSame(culture, culture.WithColonInTime("A1"));
    }
}
