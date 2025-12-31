using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawl schedule used to specify the number of weeks between crawls.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WeeklySchedule : Schedule
{
	/// <summary>Gets or sets the number of weeks between crawls.</summary>
	/// <returns>A 32-bit integer representing the number of weeks.</returns>
	public int WeeksInterval
	{
		get
		{
			return trigger.weeklyTrigger.weeksInterval;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "WeeksInterval", 1, 65535);
			trigger.weeklyTrigger.weeksInterval = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the days of the week for the crawl schedule.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.DaysOfWeek" /> enumeration.</returns>
	public DaysOfWeek DaysOfWeek
	{
		get
		{
			return (DaysOfWeek)trigger.weeklyTrigger.daysOfWeek;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "DaysOfWeek", 1, 127);
			trigger.weeklyTrigger.daysOfWeek = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.WeeklySchedule" /> class based on the specified <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</summary>
	/// <param name="searchContext"></param>
	[Obsolete("This constructor is deprecated now.")]
	public WeeklySchedule(SearchContext searchContext)
		: base(searchContext)
	{
		Initialize();
	}

	public WeeklySchedule(SearchServiceApplication app)
		: base(app)
	{
		Initialize();
	}

	private void Initialize()
	{
		WeeksInterval = 1;
		DaysOfWeek = DaysOfWeek.Sunday;
		trigger.type = 2u;
	}

	internal WeeklySchedule(Microsoft.Office.Server.Search.Administration.TaskTrigger trigger, SearchServiceApplication app)
		: base(trigger, app)
	{
	}
}
