using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Provides methods for working with the local calendar.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPCalendar
{
	/// <summary>Returns a Boolean value that indicates whether the specified year is supported by the local calendar.</summary>
	/// <returns>true if the year is supported; otherwise, false.</returns>
	/// <param name="year">An integer value that represents the year.</param>
	bool IsSupportedYear(int year);

	/// <summary>Returns a Boolean value that indicates whether the specified month in the specified year is supported by the local calendar.</summary>
	/// <returns>true if the month is supported; otherwise, false.</returns>
	/// <param name="year">An integer value that represents the year of the specified month.</param>
	/// <param name="month">An integer value that represents the month to evaluate.</param>
	bool IsSupportedMonth(int year, int month);

	/// <summary>Returns a Boolean value that indicates whether the specified date is supported by the local calendar.</summary>
	/// <returns>true if the date is supported; otherwise, false.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	bool IsSupportedDate(ref SimpleDate di);

	/// <summary>Returns a Boolean value that indicates whether the specified <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> represents a valid date value.</summary>
	/// <returns>true if the date value is valid; otherwise, false.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">An integer value that represents the current Julian day to use when evaluating a Hijri calendar date.</param>
	bool IsDateValid(ref SimpleDate di, int iAdvance, int jDayCurrent);

	/// <summary>Returns the Julian day of the specified date.</summary>
	/// <returns>An integer that represents the Julian day of the specified date.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">An integer value that represents the current Julian day to use when evaluating a Hijri calendar date.</param>
	int DateToJulianDay(ref SimpleDate di, int iAdvance, int jDayCurrent);

	/// <summary>Returns the date of the specified Julian day.</summary>
	/// <param name="jDay">An integer value that represents a Julian day.</param>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to return as a ref parameter.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	/// <param name="jDayCurrent">An integer value that represents the current Julian day to use when evaluating a Hijri calendar date.</param>
	void JulianDayToDate(int jDay, ref SimpleDate di, int iAdvance, int jDayCurrent);

	/// <summary>Returns a Boolean value that indicates whether the specified Julian day is supported by the local calendar.</summary>
	/// <returns>true if the Julian day is supported; otherwise, false.</returns>
	/// <param name="JDay">An integer value that represents the Julian day to evaluate.</param>
	bool IsSupportedJulianDay(int JDay);

	/// <summary>Returns a Boolean value that indicates whether the specified year is a leap year.</summary>
	/// <returns>true if the year is a leap year; otherwise, false.</returns>
	/// <param name="year">An integer value that represents the year.</param>
	bool IsYearLeap(int year);

	/// <summary>Returns a Boolean value that indicates whether the specified year in the specified era is a leap year.</summary>
	/// <returns>true if the year is a leap year; otherwise, false.</returns>
	/// <param name="year">An integer value that represents the year.</param>
	/// <param name="era">An integer value that represents the era.</param>
	bool IsYearLeap(int year, int era);

	/// <summary>Returns the number of months in the year of the specified date.</summary>
	/// <returns>An integer that represents the number of months in the year of the specified date.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	int MonthsInYear(ref SimpleDate di);

	/// <summary>Returns the number of days in the month of the specified date.</summary>
	/// <returns>An integer that represents the number of days in the month of the specified date.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	int DaysInMonth(ref SimpleDate di);

	/// <summary>Returns the number of days in the month of the specified date.</summary>
	/// <returns>An integer that represents the number of days in the month of the specified date.</returns>
	/// <param name="di">The <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> to evaluate.</param>
	/// <param name="iAdvance">The advance value to use for a Hijri calendar date.</param>
	int DaysInMonth(ref SimpleDate di, int iAdvance);

	/// <summary>Returns the integer offset to use for dates in the specified era.</summary>
	/// <returns>An integer value that represents the offset.</returns>
	/// <param name="era">An integer value that represents an era.</param>
	int GetEraOffset(int era);

	/// <summary>Returns the Julian day of the first day of the specified era.</summary>
	/// <returns>An integer value that represents the Julian day of the first day of the era.</returns>
	/// <param name="era">An integer value that represents an era.</param>
	int GetEraJulianDay(int era);
}
