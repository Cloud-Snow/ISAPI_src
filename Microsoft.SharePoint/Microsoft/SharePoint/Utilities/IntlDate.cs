using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents an international date value.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class IntlDate
{
	private int m_Year;

	private int m_Month;

	private int m_Day;

	private int m_Era;

	private int m_Jday;

	private SPCalendarType m_CalendarType;

	/// <summary>Gets or sets the integer year value of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the year of the international date. </returns>
	public int Year
	{
		get
		{
			return m_Year;
		}
		set
		{
			Init(value, m_Month, m_Day, m_CalendarType);
		}
	}

	/// <summary>Gets or sets the integer month value of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the month of the international date. </returns>
	public int Month
	{
		get
		{
			return m_Month;
		}
		set
		{
			Init(m_Year, value, m_Day, m_CalendarType);
		}
	}

	/// <summary>Gets or sets the integer day value of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the day of the international date. </returns>
	public int Day
	{
		get
		{
			return m_Day;
		}
		set
		{
			Init(m_Year, m_Month, value, m_CalendarType);
		}
	}

	/// <summary>Gets or sets the integer era value of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the era of the international date. </returns>
	public int Era
	{
		get
		{
			return m_Era;
		}
		set
		{
			Init(m_Year, m_Month, m_Day, value, m_CalendarType);
		}
	}

	/// <summary>Gets or sets the integer Julian day value of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> that represents the Julian day of the international date. </returns>
	public int JDay
	{
		get
		{
			return m_Jday;
		}
		set
		{
			Init(value, m_CalendarType);
		}
	}

	/// <summary>Gets or sets the calendar type of the international date.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents the calendar type. </returns>
	public SPCalendarType CalendarType
	{
		get
		{
			return m_CalendarType;
		}
		set
		{
			Init(m_Jday, value);
		}
	}

	/// <summary>Gets the integer day of the week of the international date.</summary>
	/// <returns>An <see cref="T:System.Integer" /> in the range 0 through 6 that indicates the day of the week of the international date; 0 indicates Sunday, 1 indicates Monday, and so on.</returns>
	public int DayOfWeek => (m_Jday + 1) % 7;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> class and uses the specified integer values for year, month, and day.</summary>
	/// <param name="year">A 32-bit integer that represents a year. </param>
	/// <param name="month">A 32-bit integer that represents a month. </param>
	/// <param name="day">A 32-bit integer that represents a day. </param>
	public IntlDate(int year, int month, int day)
	{
		Init(year, month, day, SPCalendarType.Gregorian);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> class and uses the specified integer values for year, month, and day, and the specified calendar type.</summary>
	/// <param name="year">A 32-bit integer that represents a year.</param>
	/// <param name="month">A 32-bit integer that represents a month.</param>
	/// <param name="day">A 32-bit integer that represents a day.</param>
	/// <param name="calendarType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type.</param>
	public IntlDate(int year, int month, int day, SPCalendarType calendarType)
	{
		Init(year, month, day, calendarType);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> class and uses the specified integer values for year, month, day, and era, and the specified calendar type.</summary>
	/// <param name="year">A 32-bit integer that represents a year.     </param>
	/// <param name="month">A 32-bit integer that represents a month. </param>
	/// <param name="day">A 32-bit integer that represents a day. </param>
	/// <param name="era">A 32-bit integer that represents a day. </param>
	/// <param name="calendarType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type. </param>
	public IntlDate(int year, int month, int day, int era, SPCalendarType calendarType)
	{
		Init(year, month, day, era, calendarType);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> class and uses the specified Julian day.</summary>
	/// <param name="julianDay">A 32-bit integer that represents a Julian day. </param>
	public IntlDate(int julianDay)
	{
		Init(julianDay, SPCalendarType.Gregorian);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.IntlDate" /> class and uses the specified Julian day and calendar type.</summary>
	/// <param name="julianDay">A 32-bit integer that represents a Julian day. </param>
	/// <param name="calendarType">An <see cref="T:Microsoft.SharePoint.SPCalendarType" /> object that represents a calendar type. </param>
	public IntlDate(int julianDay, SPCalendarType calendarType)
	{
		Init(julianDay, calendarType);
	}

	/// <summary>Returns a Boolean value that indicates whether the year of the international date is a leap year.</summary>
	/// <returns>true if the year is a leap year; otherwise, false.</returns>
	public bool IsYearLeap()
	{
		return SPIntlCal.IsLocalYearLeap(m_CalendarType, m_Year);
	}

	/// <summary>Returns an <see cref="T:System.Integer" /> that represents the number of months in the calendar year of the international date.</summary>
	public int MonthsInYear()
	{
		SimpleDate di = new SimpleDate(m_Year, m_Month, m_Day, m_Era);
		return SPIntlCal.MonthsInLocalYear(m_CalendarType, ref di);
	}

	/// <summary>Returns an <see cref="T:System.Integer" /> that represents the number of days in the calendar month of the international date.</summary>
	public int DaysInMonth()
	{
		SimpleDate di = new SimpleDate(m_Year, m_Month, m_Day, m_Era);
		return SPIntlCal.DaysInLocalMonth(m_CalendarType, ref di);
	}

	/// <summary>Adds the specified number of days to the Julian day value of the international date.</summary>
	/// <param name="days">A 32-bit integer that represents the number of days to add to the Julian day. </param>
	public void AddDays(int days)
	{
		JDay += days;
	}

	internal void Init(int year, int month, int day, SPCalendarType calendarType)
	{
		Init(year, month, day, 1, calendarType);
	}

	internal void Init(int year, int month, int day, int era, SPCalendarType calendarType)
	{
		m_Year = year;
		m_Month = month;
		m_Day = day;
		m_Era = era;
		m_CalendarType = calendarType;
		SimpleDate di = new SimpleDate(m_Year, m_Month, m_Day, m_Era);
		if (!SPIntlCal.IsLocalDateValid(calendarType, ref di))
		{
			throw new ArgumentOutOfRangeException();
		}
		m_Jday = SPIntlCal.LocalToJulianDay(m_CalendarType, ref di);
	}

	internal void Init(int julianDay, SPCalendarType calendarType)
	{
		SimpleDate di = new SimpleDate(0, 0, 0);
		SPIntlCal.JulianDayToLocal(calendarType, julianDay, ref di);
		m_Year = di.Year;
		m_Month = di.Month;
		m_Day = di.Day;
		m_Era = di.Era;
		m_CalendarType = calendarType;
		m_Jday = julianDay;
	}
}
