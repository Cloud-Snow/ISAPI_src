using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents an international calendar.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIntlCal
{
	/// <summary>The number of days in the week in the international calendar.</summary>
	public const int DaysInWeek = 7;

	/// <summary>The maximum value for a Julian day in the international calendar.</summary>
	public const int MaxJDay = 2666269;

	private static SPGregorianCalendar _GregorianCalendar;

	private static SPJapaneseCalendar _JapaneseCalendar;

	private static SPTaiwaneseCalendar _TaiwaneseCalendar;

	private static SPKoreanCalendar _KoreanCalendar;

	private static SPSakaCalendar _SakaCalendar;

	private static SPHijriCalendar _HijriCalendar;

	private static SPHebrewCalendar _HebrewCalendar;

	private static SPThaiCalendar _ThaiCalendar;

	private static SPChineseLunarCalendar _ChineseLunarCalendar;

	private static SPJapaneseLunarCalendar _JapaneseLunarCalendar;

	private static SPUmAlQuraCalendar _UmAlQuraCalendar;

	private static SPGregorianCalendar GregorianCalendar
	{
		get
		{
			if (_GregorianCalendar == null)
			{
				_GregorianCalendar = new SPGregorianCalendar();
			}
			return _GregorianCalendar;
		}
	}

	private static SPJapaneseCalendar JapaneseCalendar
	{
		get
		{
			if (_JapaneseCalendar == null)
			{
				_JapaneseCalendar = new SPJapaneseCalendar();
			}
			return _JapaneseCalendar;
		}
	}

	private static SPTaiwaneseCalendar TaiwaneseCalendar
	{
		get
		{
			if (_TaiwaneseCalendar == null)
			{
				_TaiwaneseCalendar = new SPTaiwaneseCalendar();
			}
			return _TaiwaneseCalendar;
		}
	}

	private static SPKoreanCalendar KoreanCalendar
	{
		get
		{
			if (_KoreanCalendar == null)
			{
				_KoreanCalendar = new SPKoreanCalendar();
			}
			return _KoreanCalendar;
		}
	}

	private static SPSakaCalendar SakaCalendar
	{
		get
		{
			if (_SakaCalendar == null)
			{
				_SakaCalendar = new SPSakaCalendar();
			}
			return _SakaCalendar;
		}
	}

	private static SPHijriCalendar HijriCalendar
	{
		get
		{
			if (_HijriCalendar == null)
			{
				_HijriCalendar = new SPHijriCalendar();
			}
			return _HijriCalendar;
		}
	}

	private static SPHebrewCalendar HebrewCalendar
	{
		get
		{
			if (_HebrewCalendar == null)
			{
				_HebrewCalendar = new SPHebrewCalendar();
			}
			return _HebrewCalendar;
		}
	}

	private static SPThaiCalendar ThaiCalendar
	{
		get
		{
			if (_ThaiCalendar == null)
			{
				_ThaiCalendar = new SPThaiCalendar();
			}
			return _ThaiCalendar;
		}
	}

	private static SPChineseLunarCalendar ChineseLunarCalendar
	{
		get
		{
			if (_ChineseLunarCalendar == null)
			{
				_ChineseLunarCalendar = new SPChineseLunarCalendar();
			}
			return _ChineseLunarCalendar;
		}
	}

	private static SPJapaneseLunarCalendar JapaneseLunarCalendar
	{
		get
		{
			if (_JapaneseLunarCalendar == null)
			{
				_JapaneseLunarCalendar = new SPJapaneseLunarCalendar();
			}
			return _JapaneseLunarCalendar;
		}
	}

	private static SPUmAlQuraCalendar UmAlQuraCalendar
	{
		get
		{
			if (_UmAlQuraCalendar == null)
			{
				_UmAlQuraCalendar = new SPUmAlQuraCalendar();
			}
			return _UmAlQuraCalendar;
		}
	}

	private SPIntlCal()
	{
	}

	/// <summary>Returns a Boolean value that indicates whether the international calendar supports the specified calendar type.</summary>
	/// <returns>true if the calendar type is supported; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	public static bool IsCalendarSupported(SPCalendarType calType)
	{
		try
		{
			GetLocalCalendar(calType);
			return true;
		}
		catch (Exception)
		{
		}
		return false;
	}

	/// <summary>Returns an <see cref="T:Microsoft.SharePoint.Utilities.ISPCalendar" /> object for the specified calendar type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.ISPCalendar" /> object for the calendar type.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	public static ISPCalendar GetLocalCalendar(SPCalendarType calType)
	{
		switch (calType)
		{
		case SPCalendarType.Gregorian:
		case SPCalendarType.GregorianMEFrench:
		case SPCalendarType.GregorianArabic:
		case SPCalendarType.GregorianXLITEnglish:
		case SPCalendarType.GregorianXLITFrench:
			return GregorianCalendar;
		case SPCalendarType.Japan:
			return JapaneseCalendar;
		case SPCalendarType.Taiwan:
			return TaiwaneseCalendar;
		case SPCalendarType.Korea:
			return KoreanCalendar;
		case SPCalendarType.SakaEra:
			return SakaCalendar;
		case SPCalendarType.Hijri:
			return HijriCalendar;
		case SPCalendarType.Hebrew:
			return HebrewCalendar;
		case SPCalendarType.Thai:
			return ThaiCalendar;
		case SPCalendarType.ChineseLunar:
			return ChineseLunarCalendar;
		case SPCalendarType.KoreaJapanLunar:
			return JapaneseLunarCalendar;
		case SPCalendarType.UmAlQura:
			return UmAlQuraCalendar;
		default:
			throw new ArgumentException("calType");
		}
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified year.</summary>
	/// <returns>true if the calendar type supports the year; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="year">A 32-bit integer that represents the year to evaluate.</param>
	public static bool IsSupportedLocalYear(SPCalendarType calType, int year)
	{
		return GetLocalCalendar(calType).IsSupportedYear(year);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified month.</summary>
	/// <returns>true if the calendar type supports the month; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="year">A 32-bit integer that represents a year.</param>
	/// <param name="month">A 32-bit integer that represents the month to evaluate.</param>
	public static bool IsSupportedLocalMonth(SPCalendarType calType, int year, int month)
	{
		return GetLocalCalendar(calType).IsSupportedMonth(year, month);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified date.</summary>
	/// <returns>true if the calendar type supports the date; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	public static bool IsSupportedLocalDate(SPCalendarType calType, ref SimpleDate di)
	{
		return GetLocalCalendar(calType).IsSupportedDate(ref di);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified date.</summary>
	/// <returns>true if the date is supported; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	public static bool IsLocalDateValid(SPCalendarType calType, ref SimpleDate di)
	{
		return GetLocalCalendar(calType).IsDateValid(ref di, 0, 0);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified date.</summary>
	/// <returns>true if the date is supported; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	public static bool IsLocalDateValid(SPCalendarType calType, ref SimpleDate di, int iAdvance)
	{
		return GetLocalCalendar(calType).IsDateValid(ref di, iAdvance, 0);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified date.</summary>
	/// <returns>true if the date is supported; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">A 32-bit integer that represents the advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">A 32-bit integer that represents the current Julian day.</param>
	public static bool IsLocalDateValid(SPCalendarType calType, ref SimpleDate di, int iAdvance, int jDayCurrent)
	{
		return GetLocalCalendar(calType).IsDateValid(ref di, iAdvance, jDayCurrent);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified calendar type supports the specified Julian day.</summary>
	/// <returns>true if the calendar type supports the Julian day; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="jDay">A 32-bit integer that represents the Julian day to evaluate.</param>
	public static bool IsSupportedLocalJulianDay(SPCalendarType calType, int jDay)
	{
		return GetLocalCalendar(calType).IsSupportedJulianDay(jDay);
	}

	/// <summary>Returns the Julian day of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the Julian day.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	public static int LocalToJulianDay(SPCalendarType calType, ref SimpleDate di)
	{
		return GetLocalCalendar(calType).DateToJulianDay(ref di, 0, 0);
	}

	/// <summary>Returns the Julian day of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the Julian day.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	/// <param name="iAdvance">A 32-bit integer that represents the advance value to use for a Hijri calendar date.</param>
	public static int LocalToJulianDay(SPCalendarType calType, ref SimpleDate di, int iAdvance)
	{
		return GetLocalCalendar(calType).DateToJulianDay(ref di, iAdvance, 0);
	}

	/// <summary>Returns the Julian day of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the Julian day.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	/// <param name="iAdvance">A 32-bit integer that represents the advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">A 32-bit integer that represents the current Julian day to use when evaluating a Hijri calendar date.</param>
	public static int LocalToJulianDay(SPCalendarType calType, ref SimpleDate di, int iAdvance, int jDayCurrent)
	{
		return GetLocalCalendar(calType).DateToJulianDay(ref di, iAdvance, jDayCurrent);
	}

	/// <summary>Returns the Julian day of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the Julian day.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="id">An <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> object that represents an international date value.</param>
	public static int LocalToJulianDay(SPCalendarType calType, IntlDate id)
	{
		SimpleDate di = new SimpleDate(id.Year, id.Month, id.Day, id.Era);
		return GetLocalCalendar(calType).DateToJulianDay(ref di, 0, 0);
	}

	/// <summary>Returns the date of the specified Julian day in the specified calendar type.</summary>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="jDay">A 32-bit integer that represents the Julian day to evaluate.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	public static void JulianDayToLocal(SPCalendarType calType, int jDay, ref SimpleDate di)
	{
		GetLocalCalendar(calType).JulianDayToDate(jDay, ref di, 0, 0);
	}

	/// <summary>Returns the date of the specified Julian day in the specified calendar type.</summary>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="jDay">A 32-bit integer that represents the Julian day to evaluate.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	public static void JulianDayToLocal(SPCalendarType calType, int jDay, ref SimpleDate di, int iAdvance)
	{
		GetLocalCalendar(calType).JulianDayToDate(jDay, ref di, iAdvance, 0);
	}

	/// <summary>Returns the date of the specified Julian day in the specified calendar type.</summary>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="jDay">A 32-bit integer that represents the Julian day to evaluate.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	/// <param name="iAdvance">A 32-bit integer that represents the advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">A 32-bit integer that represents the current Julian day to use when evaluating a Hijri calendar date.</param>
	public static void JulianDayToLocal(SPCalendarType calType, int jDay, ref SimpleDate di, int iAdvance, int jDayCurrent)
	{
		GetLocalCalendar(calType).JulianDayToDate(jDay, ref di, iAdvance, jDayCurrent);
	}

	/// <summary>Returns the date of the specified Julian day in the specified calendar type.</summary>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="jDay">A 32-bit integer that represents the Julian day to evaluate.</param>
	/// <param name="id">An <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> object.</param>
	public static void JulianDayToLocal(SPCalendarType calType, int jDay, IntlDate id)
	{
		SimpleDate di = new SimpleDate(0, 0, 0);
		GetLocalCalendar(calType).JulianDayToDate(jDay, ref di, 0, 0);
		id.Init(di.Year, di.Month, di.Day, di.Era, calType);
	}

	/// <summary>Returns the offset to use for dates in the specified calendar type and era.</summary>
	/// <returns>A 32-bit integer that represents the offset.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="era">A 32-bit integer that represents an era.</param>
	public static int EraOffset(SPCalendarType calType, int era)
	{
		return GetLocalCalendar(calType).GetEraOffset(era);
	}

	/// <summary>Returns the Julian day of the first day of the specified era in the specified calendar type.</summary>
	/// <returns>An integer value that represents the Julian day of the first day of the era.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="era">A 32-bit integer that represents an era.</param>
	public static int GetEraJulianDay(SPCalendarType calType, int era)
	{
		return GetLocalCalendar(calType).GetEraJulianDay(era);
	}

	/// <summary>Returns a Boolean value that indicates whether the specified year is a leap year in the specified calendar type.</summary>
	/// <returns>true if the year is a leap year; otherwise, false.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="year">A 32-bit integer that represents a year.</param>
	public static bool IsLocalYearLeap(SPCalendarType calType, int year)
	{
		return GetLocalCalendar(calType).IsYearLeap(year, 0);
	}

	/// <summary>Returns the number of months in the year of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the number of months in the year.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">A <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> object that represents a date value that contains the year, month, and day.</param>
	public static int MonthsInLocalYear(SPCalendarType calType, ref SimpleDate di)
	{
		return GetLocalCalendar(calType).MonthsInYear(ref di);
	}

	/// <summary>Returns the number of days in the month of the specified date in the international calendar.</summary>
	/// <returns>A 32-bit integer that represents the number of days in the month.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	public static int DaysInLocalMonth(SPCalendarType calType, ref SimpleDate di)
	{
		return GetLocalCalendar(calType).DaysInMonth(ref di);
	}

	/// <summary>Returns the number of days in the month of the specified date in the international calendar.</summary>
	/// <returns>A 32-bit integer that represents the number of days in the month.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	public static int DaysInLocalMonth(SPCalendarType calType, ref SimpleDate di, int iAdvance)
	{
		return GetLocalCalendar(calType).DaysInMonth(ref di, iAdvance);
	}

	/// <summary>Returns the week number of the specified date in the specified calendar type.</summary>
	/// <returns>An integer value that represents the week number.</returns>
	/// <param name="calType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="FirstDayOfWeek">A 32-bit integer that represents the first day of the week displayed in the calendar, in the range 0 through 6; where 0 indicates Sunday, 1 indicates Monday, and so on.</param>
	/// <param name="FirstWeekOfYear">A <see cref="T:System.Short" /> that that represents the first week of the year displayed in the calendar: 0 (the week in which January 1 occurs), 1 (the first week that has at least four days in the new year), or 2 (the first full week of the year). </param>
	public static int GetWeekNumber(SPCalendarType calType, SimpleDate di, int FirstDayOfWeek, short FirstWeekOfYear)
	{
		int num = di.Day;
		int num2 = di.Month;
		while (--num2 > 0)
		{
			SimpleDate di2 = new SimpleDate(di.Year, num2, 1);
			num += DaysInLocalMonth(calType, ref di2);
		}
		SimpleDate di3 = new SimpleDate(di.Year, 1, 1, di.Era);
		int num3 = LocalToJulianDay(calType, ref di3);
		int num4 = (num3 + 1) % 7;
		int num5 = (num - 1) / 7 + 1;
		if (num4 < FirstDayOfWeek)
		{
			num4 += 7;
		}
		if (FirstDayOfWeek < 7 && FirstDayOfWeek >= 0 && ((FirstWeekOfYear == 2 && num4 > FirstDayOfWeek + 3) || (FirstWeekOfYear == 1 && num4 != FirstDayOfWeek)))
		{
			num5--;
		}
		return num5;
	}
}
