using System.Globalization;
using ClosedXML.Extensions;
using NUnit.Framework;

namespace ClosedXML.Tests.Extensions;

[TestFixture]
public class CultureInfoExtensionsTests
{
    // The parser of dates keeps the names of the months only for a culture that can't change.
    [Test]
    [Issue("453")]
    public void Copy_of_a_culture_that_cannot_change_also_cannot_change()
    {
        var finnish = CultureInfo.GetCultureInfo("fi-FI");
        Assert.IsTrue(finnish.WithColonInTime().DateTimeFormat.IsReadOnly);
        Assert.AreSame(finnish.WithColonInTime(), finnish.WithColonInTime());

        var thai = CultureInfo.GetCultureInfo("th-TH");
        Assert.IsInstanceOf<GregorianCalendar>(thai.WithGregorianCalendar().DateTimeFormat.Calendar);
        Assert.IsTrue(thai.WithGregorianCalendar().DateTimeFormat.IsReadOnly);
        Assert.AreSame(thai.WithGregorianCalendar(), thai.WithGregorianCalendar());
    }

    [Test]
    [Issue("453")]
    public void Copy_of_a_culture_that_can_change_has_its_settings()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("fi-FI").Clone();
        culture.DateTimeFormat.LongTimePattern = "HH.mm.ss";
        Assert.AreEqual("HH:mm:ss", culture.WithColonInTime().DateTimeFormat.LongTimePattern);
        culture.DateTimeFormat.LongTimePattern = "H.mm";
        Assert.AreEqual("H:mm", culture.WithColonInTime().DateTimeFormat.LongTimePattern);
    }
}
