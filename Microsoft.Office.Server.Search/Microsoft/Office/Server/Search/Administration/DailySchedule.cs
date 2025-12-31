using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a crawl schedule used to specify the number of days between crawls.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DailySchedule : Schedule
{
	/// <summary>Gets or sets the number of days between crawls.</summary>
	/// <returns>A 32-bit integer representing the number of days.</returns>
	public int DaysInterval
	{
		get
		{
			return trigger.dailyTrigger.daysInterval;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "DaysInterval", 1, 65535);
			trigger.dailyTrigger.daysInterval = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.DailySchedule" /> class based on the specified <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</summary>
	/// <param name="searchContext"></param>
	[Obsolete("This constructor is deprecated now.")]
	public DailySchedule(SearchContext searchContext)
		: base(searchContext)
	{
		Initialize();
	}

	public DailySchedule(SearchServiceApplication app)
		: base(app)
	{
		Initialize();
	}

	private void Initialize()
	{
		DaysInterval = 1;
		trigger.type = 1u;
	}

	internal DailySchedule(Microsoft.Office.Server.Search.Administration.TaskTrigger trigger, SearchServiceApplication app)
		: base(trigger, app)
	{
	}
}
