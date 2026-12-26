using System;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Functions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The names of months and days for a language in a number format. The expected texts are recorded results of Excel from the project
/// DnaCalc. The file <c>THIRD-PARTY-NOTICES.md</c> has its license.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
internal class LanguageNamesTests
{
    private static readonly double FirstDay = new DateTime(2023, 1, 1).ToOADate();

    [TestCase("[$-407]mmmm", "Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember")]
    [TestCase("[$-407]mmm", "Jan|Feb|Mrz|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez")]
    [TestCase("[$-407]dddd", "Sonntag|Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag")]
    [TestCase("[$-407]ddd", "So|Mo|Di|Mi|Do|Fr|Sa")]
    [TestCase("[$-C07]mmmm", "Jänner|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember")]
    [TestCase("[$-C07]mmm", "Jän|Feb|Mär|Apr|Mai|Jun|Jul|Aug|Sep|Okt|Nov|Dez")]
    [TestCase("[$-C07]dddd", "Sonntag|Montag|Dienstag|Mittwoch|Donnerstag|Freitag|Samstag")]
    [TestCase("[$-C07]ddd", "So|Mo|Di|Mi|Do|Fr|Sa")]
    [TestCase("[$-419]mmmm", "Январь|Февраль|Март|Апрель|Май|Июнь|Июль|Август|Сентябрь|Октябрь|Ноябрь|Декабрь")]
    [TestCase("[$-419]mmm", "янв|фев|мар|апр|май|июн|июл|авг|сен|окт|ноя|дек")]
    [TestCase("[$-419]dddd", "воскресенье|понедельник|вторник|среда|четверг|пятница|суббота")]
    [TestCase("[$-419]ddd", "Вс|Пн|Вт|Ср|Чт|Пт|Сб")]
    [TestCase("[$-411]mmmm", "1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月")]
    [TestCase("[$-411]mmm", "1|2|3|4|5|6|7|8|9|10|11|12")]
    [TestCase("[$-411]dddd", "日曜日|月曜日|火曜日|水曜日|木曜日|金曜日|土曜日")]
    [TestCase("[$-411]ddd", "日|月|火|水|木|金|土")]
    [TestCase("[$-412]mmmm", "1월|2월|3월|4월|5월|6월|7월|8월|9월|10월|11월|12월")]
    [TestCase("[$-412]mmm", "1|2|3|4|5|6|7|8|9|10|11|12")]
    [TestCase("[$-412]dddd", "일요일|월요일|화요일|수요일|목요일|금요일|토요일")]
    [TestCase("[$-412]ddd", "일|월|화|수|목|금|토")]
    [TestCase("[$-40C]mmmm", "janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre")]
    [TestCase("[$-40C]mmm", "janv.|févr.|mars|avr.|mai|juin|juil.|août|sept.|oct.|nov.|déc.")]
    [TestCase("[$-40C]dddd", "dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi")]
    [TestCase("[$-40C]ddd", "dim.|lun.|mar.|mer.|jeu.|ven.|sam.")]
    [TestCase("[$-40A]mmmm", "enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre")]
    [TestCase("[$-40A]mmm", "ene.|feb.|mar.|abr.|may.|jun.|jul.|ago.|sep.|oct.|nov.|dic.")]
    [TestCase("[$-40A]dddd", "domingo|lunes|martes|miércoles|jueves|viernes|sábado")]
    [TestCase("[$-40A]ddd", "do.|lu.|ma.|mi.|ju.|vi.|sá.")]
    [TestCase("[$-415]mmmm", "styczeń|luty|marzec|kwiecień|maj|czerwiec|lipiec|sierpień|wrzesień|październik|listopad|grudzień")]
    [TestCase("[$-415]mmm", "sty|lut|mar|kwi|maj|cze|lip|sie|wrz|paź|lis|gru")]
    [TestCase("[$-415]dddd", "niedziela|poniedziałek|wtorek|środa|czwartek|piątek|sobota")]
    [TestCase("[$-415]ddd", "niedz.|pon.|wt.|śr.|czw.|pt.|sob.")]
    [TestCase("[$-416]mmmm", "janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro")]
    [TestCase("[$-416]mmm", "jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez")]
    [TestCase("[$-416]dddd", "domingo|segunda-feira|terça-feira|quarta-feira|quinta-feira|sexta-feira|sábado")]
    [TestCase("[$-416]ddd", "dom|seg|ter|qua|qui|sex|sáb")]
    [TestCase("[$-804]mmmm", "一月|二月|三月|四月|五月|六月|七月|八月|九月|十月|十一月|十二月")]
    [TestCase("[$-804]mmm", "1月|2月|3月|4月|5月|6月|7月|8月|9月|10月|11月|12月")]
    [TestCase("[$-804]dddd", "星期日|星期一|星期二|星期三|星期四|星期五|星期六")]
    [TestCase("[$-804]ddd", "周日|周一|周二|周三|周四|周五|周六")]
    [TestCase("[$-410]mmmm", "gennaio|febbraio|marzo|aprile|maggio|giugno|luglio|agosto|settembre|ottobre|novembre|dicembre")]
    [TestCase("[$-410]mmm", "gen|feb|mar|apr|mag|giu|lug|ago|set|ott|nov|dic")]
    [TestCase("[$-410]dddd", "domenica|lunedì|martedì|mercoledì|giovedì|venerdì|sabato")]
    [TestCase("[$-410]ddd", "dom|lun|mar|mer|gio|ven|sab")]
    [TestCase("[$-413]mmmm", "januari|februari|maart|april|mei|juni|juli|augustus|september|oktober|november|december")]
    [TestCase("[$-413]mmm", "jan|feb|mrt|apr|mei|jun|jul|aug|sep|okt|nov|dec")]
    [TestCase("[$-413]dddd", "zondag|maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag")]
    [TestCase("[$-413]ddd", "zo|ma|di|wo|do|vr|za")]
    [TestCase("[$-405]mmmm", "leden|únor|březen|duben|květen|červen|červenec|srpen|září|říjen|listopad|prosinec")]
    [TestCase("[$-405]mmm", "I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII")]
    [TestCase("[$-405]dddd", "neděle|pondělí|úterý|středa|čtvrtek|pátek|sobota")]
    [TestCase("[$-405]ddd", "ne|po|út|st|čt|pá|so")]
    [Issue("380")]
    public void Names_of_months_and_days_are_the_names_of_Excel(string format, string expected)
    {
        var names = expected.Split('|');

        // The first day of 2023 is a Sunday. The first weekday of Excel is also a Sunday.
        var dates = names.Length == 12
            ? Enumerable.Range(1, 12).Select(static month => new DateTime(2023, month, 1).ToOADate())
            : Enumerable.Range(0, 7).Select(static day => FirstDay + day);

        Assert.AreEqual(names, dates.Select(date => Format(date, format)));
    }

    [TestCase("[$-407]d. mmm yyyy", "2. Mrz 2023")]
    [TestCase("[$-de]d. mmm yyyy", "2. Mrz 2023")]
    [TestCase("[$-DE-de]d. mmm yyyy", "2. Mrz 2023")]
    [TestCase("[$-7]mmm", "Mrz")]
    [TestCase("[$-10407]mmm", "Mrz")]
    [TestCase("[$€-407]mmm", "€Mrz")]
    [TestCase("[$-0CEB]mmmm", "Marso")]
    [TestCase("[$-0DE]mmmm", "March")] // This is an unknown id and not the name "de".
    [TestCase("[$-419]mmmmm", "М")]
    [TestCase("[$-411]h AM/PM", "6 午後")]
    [TestCase("[$-407]h AM/PM", "6 PM")]
    [Issue("380")]
    public void Language_can_be_an_id_or_a_name(string format, string expected)
    {
        Assert.AreEqual(expected, Format(new DateTime(2023, 3, 2, 18, 0, 0).ToOADate(), format));
    }

    [Test]
    [SetCulture("de-DE")]
    [Issue("380")]
    public void Unknown_language_has_the_names_of_the_culture()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = new DateTime(2023, 3, 2);
        foreach (var format in new[] { "[$-7B]mmmm", "[$-F47B]mmmm", "[$-400]mmmm", "[$-800]mmmm" })
        {
            cell.Style.NumberFormat.Format = format;
            Assert.AreEqual("März", cell.GetFormattedString());
        }
    }

    [TestCase("[$USD]mmm")]
    [TestCase("[$-D07041E]mmm")]
    [TestCase("[$-60411]mmm")]
    [TestCase("[$-407")]
    [TestCase("mmm")]
    public void Names_of_other_formats_are_the_names_of_the_library(string format)
    {
        Assert.IsNull(LanguageNames.GetResolver(format));
    }

    [Test]
    [Issue("380")]
    public void Text_of_a_cell_has_the_names_of_Excel()
    {
        using var wb = new XLWorkbook();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.Value = new DateTime(2023, 3, 2);
        cell.Style.NumberFormat.Format = "[$-407]d. mmm";

        Assert.AreEqual("2. Mrz", cell.GetFormattedString());
    }

    [TestCase(43585, "[$-411]g", "H")]
    [TestCase(43585, "[$-411]gg", "平")]
    [TestCase(43585, "[$-411]ggg", "平成")]
    [TestCase(43585, "[$-411]ggge", "平成31")]
    [TestCase(43586, "[$-411]g", "R")]
    [TestCase(43586, "[$-411]ggge", "令和1")]
    [TestCase(43586, "[$-30411]ggge", "令和1")]
    [TestCase(43586, "[$-30409]ggge", "令和1")]
    // Only Japanese has eras.
    [TestCase(43586, "[$-407]gggd", "1")]
    [TestCase(43586, "[$411-407]gggd", "4111")]
    [Issue("380")]
    public void Japanese_language_or_calendar_shows_the_era(double date, string format, string expected)
    {
        Assert.AreEqual(expected, Format(date, format));
    }

    private static string Format(double value, string format)
    {
        return XLWorkbook.EvaluateExpr($"TEXT({value.ToString(CultureInfo.InvariantCulture)},\"{format}\")").GetText();
    }
}
