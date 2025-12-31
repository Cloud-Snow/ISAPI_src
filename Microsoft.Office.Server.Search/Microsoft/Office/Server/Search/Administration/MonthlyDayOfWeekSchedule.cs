using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawl schedule used to specify the days of the month, the weeks of the month, and the months of the year when the crawl should occur.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MonthlyDayOfWeekSchedule : Schedule
{
	/// <summary>Gets or sets the days of the week for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.DaysOfWeek" /> enumeration.</returns>
	public DaysOfWeek DaysOfWeek
	{
		get
		{
			return (DaysOfWeek)trigger.monthlyDayOfWeekTrigger.daysOfWeek;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "DaysOfWeek", 1, 127);
			trigger.monthlyDayOfWeekTrigger.daysOfWeek = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the weeks of the month for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.WeeksOfMonth" /> enumeration.</returns>
	public WeeksOfMonth WeeksOfMonth
	{
		get
		{
			return (WeeksOfMonth)trigger.monthlyDayOfWeekTrigger.weeksOfMonth;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "WeeksOfMonth", 1, 31);
			trigger.monthlyDayOfWeekTrigger.weeksOfMonth = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the months of the year for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.MonthsOfYear" /> enumeration.</returns>
	public MonthsOfYear MonthsOfYear
	{
		get
		{
			return (MonthsOfYear)trigger.monthlyDayOfWeekTrigger.monthsOfYear;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "MonthsOfYear", 1, 4095);
			trigger.monthlyDayOfWeekTrigger.monthsOfYear = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration." /><see cref="MonthlyDayofWeekSchedule" /> class based on the specified <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</summary>
	/// <param name="searchContext"></param>
	[Obsolete("This constructor is deprecated now.")]
	public MonthlyDayOfWeekSchedule(SearchContext searchContext)
		: base(searchContext)
	{
		Initialize();
	}

	public MonthlyDayOfWeekSchedule(SearchServiceApplication app)
		: base(app)
	{
		Initialize();
	}

	private void Initialize()
	{
		DaysOfWeek = DaysOfWeek.Sunday;
		WeeksOfMonth = WeeksOfMonth.First;
		MonthsOfYear = MonthsOfYear.January;
		trigger.type = 4u;
	}

	internal MonthlyDayOfWeekSchedule(Microsoft.Office.Server.Search.Administration.TaskTrigger trigger, SearchServiceApplication app)
		: base(trigger, app)
	{
	}
}
