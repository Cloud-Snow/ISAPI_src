using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawl schedule used to specify the days of the month, and months of the year, when the crawl should occur.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MonthlyDateSchedule : Schedule
{
	/// <summary>Gets or sets the days of the month for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.DaysOfMonth" /> enumeration.</returns>
	public DaysOfMonth DaysOfMonth
	{
		get
		{
			return (DaysOfMonth)trigger.monthlyDateTrigger.daysOfMonth;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "DaysOfMonth", 1, int.MaxValue);
			trigger.monthlyDateTrigger.daysOfMonth = (uint)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the months of the year for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.MonthsOfYear" /> enumeration.</returns>
	public MonthsOfYear MonthsOfYear
	{
		get
		{
			return (MonthsOfYear)trigger.monthlyDateTrigger.monthsOfYear;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "MonthsOfYear", 1, 4095);
			trigger.monthlyDateTrigger.monthsOfYear = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration." /><see cref="MonthlyDateSchedule" /> class based on the specified <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</summary>
	/// <param name="searchContext"></param>
	public MonthlyDateSchedule(SearchContext searchContext)
		: base(searchContext)
	{
		Initialize();
	}

	public MonthlyDateSchedule(SearchServiceApplication app)
		: base(app)
	{
		Initialize();
	}

	private void Initialize()
	{
		DaysOfMonth = DaysOfMonth.Day1;
		MonthsOfYear = MonthsOfYear.January;
		trigger.type = 3u;
	}

	internal MonthlyDateSchedule(Microsoft.Office.Server.Search.Administration.TaskTrigger trigger, SearchServiceApplication app)
		: base(trigger, app)
	{
	}
}
