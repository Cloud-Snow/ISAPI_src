using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides the base class for Enterprise Search crawl schedules.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class Schedule
{
	private const int minsInDay = 1440;

	internal Microsoft.Office.Server.Search.Administration.TaskTrigger trigger;

	private SearchServiceApplication app;

	private string description;

	private DateTime nextStart;

	private DateTime lastRefresh;

	private static readonly TimeSpan GauranteedFreshInterval = new TimeSpan(0, 0, 15);

	/// <summary>Gets or sets the day of the month on which the crawl schedule starts.</summary>
	/// <returns>A 32-bit integer between 0 and 31 that specifies the start day for the crawl schedule.</returns>
	public int BeginDay
	{
		get
		{
			return trigger.beginDay;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "BeginDay", 1, 31);
			trigger.beginDay = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the month in which the crawl schedule starts.</summary>
	/// <returns>A 32-bit integer between 0 and 12 that specifies the start month for the crawl schedule.</returns>
	public int BeginMonth
	{
		get
		{
			return trigger.beginMonth;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "BeginMonth", 1, 12);
			trigger.beginMonth = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the year in which the crawl schedule starts.</summary>
	/// <returns>A 32-bit integer between 1601 and 30827 that specifies the start year for the crawl schedule.</returns>
	public int BeginYear
	{
		get
		{
			return trigger.beginYear;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "BeginYear", 1601, 30827);
			trigger.beginYear = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the hour the crawl schedule starts.</summary>
	/// <returns>A 32-bit integer between 0 and 23 that specifies the start minute for the crawl schedule.</returns>
	public int StartHour
	{
		get
		{
			return trigger.startHour;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "StartHour", 0, 23);
			trigger.startHour = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the minute the crawl schedule starts.</summary>
	/// <returns>A 32-bit integer between 0 and 59 that specifies the start minute for the crawl schedule.</returns>
	public int StartMinute
	{
		get
		{
			return trigger.startMinute;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "StartMinute", 0, 59);
			trigger.startMinute = (ushort)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the number of times to repeat the crawl schedule.</summary>
	/// <returns>A 32-bit integer specifying the number of times to repeat the schedule.</returns>
	public int RepeatDuration
	{
		get
		{
			return (int)trigger.duration;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "RepeatDuration", 0, 1440);
			trigger.duration = (uint)value;
			Invalidate();
		}
	}

	/// <summary>Gets or sets the number of minutes between each repeat interval for the crawl schedule.</summary>
	/// <returns>A 32-bit integer representing the number of minutes between each repeat interval.</returns>
	public int RepeatInterval
	{
		get
		{
			return (int)trigger.interval;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "RepeatInterval", 0, 1439);
			trigger.interval = (uint)value;
			Invalidate();
		}
	}

	/// <summary>Gets a description of the crawl schedule.</summary>
	/// <returns>A string that contains a description of a crawl schedule.</returns>
	public string Description
	{
		get
		{
			RefreshIfNeeded();
			return description;
		}
	}

	/// <summary>Gets the next time a crawl is scheduled to run.</summary>
	/// <returns>The next scheduled time to run the crawl.</returns>
	public DateTime NextRunTime
	{
		get
		{
			RefreshIfNeeded();
			return nextStart;
		}
	}

	internal unsafe static Schedule GetSchedule(SearchServiceApplication app, byte[] triggerBytes, string description, DateTime nextStartTime)
	{
		int num = Marshal.SizeOf(typeof(Microsoft.Office.Server.Search.Administration.TaskTrigger));
		if (triggerBytes == null || triggerBytes.Length != num)
		{
			return null;
		}
		Microsoft.Office.Server.Search.Administration.TaskTrigger taskTrigger = default(Microsoft.Office.Server.Search.Administration.TaskTrigger);
		fixed (byte* ptr = triggerBytes)
		{
			byte* ptr2 = ptr;
			byte* ptr3 = (byte*)(&taskTrigger);
			for (int i = 0; i < num; i++)
			{
				*(ptr3++) = *(ptr2++);
			}
		}
		Schedule schedule = null;
		switch (taskTrigger.type)
		{
		case 1u:
			schedule = new DailySchedule(taskTrigger, app);
			break;
		case 2u:
			schedule = new WeeklySchedule(taskTrigger, app);
			break;
		case 3u:
			schedule = new MonthlyDateSchedule(taskTrigger, app);
			break;
		case 4u:
			schedule = new MonthlyDayOfWeekSchedule(taskTrigger, app);
			break;
		default:
			ULS.SendTraceTag(1684813360u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unexpected schedule trigger encountered of type {0}.", taskTrigger.type);
			break;
		}
		schedule.description = description;
		schedule.nextStart = nextStartTime;
		schedule.lastRefresh = DateTime.Now;
		return schedule;
	}

	internal unsafe byte[] GetTriggerBytes()
	{
		int num = Marshal.SizeOf(typeof(Microsoft.Office.Server.Search.Administration.TaskTrigger));
		byte[] array = new byte[num];
		fixed (Microsoft.Office.Server.Search.Administration.TaskTrigger* ptr = &trigger)
		{
			fixed (byte* ptr2 = array)
			{
				byte* ptr3 = (byte*)ptr;
				byte* ptr4 = ptr2;
				for (int i = 0; i < num; i++)
				{
					*(ptr4++) = *(ptr3++);
				}
			}
		}
		return array;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected internal void Invalidate()
	{
		description = null;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Schedule" /> class based on the specified <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</summary>
	/// <param name="searchContext"></param>
	protected internal Schedule(SearchContext searchContext)
	{
		if (searchContext == null || searchContext.SearchApplication == null)
		{
			throw new ArgumentException("searchContext");
		}
		Initialize(searchContext.SearchApplication);
	}

	protected internal Schedule(SearchServiceApplication searchApplication)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		Initialize(searchApplication);
	}

	private void Initialize(SearchServiceApplication app)
	{
		DateTime now = DateTime.Now;
		BeginDay = now.Day;
		BeginMonth = now.Month;
		BeginYear = now.Year;
		StartHour = 0;
		StartMinute = 0;
		RepeatDuration = 0;
		RepeatInterval = 0;
		trigger.size = (ushort)Marshal.SizeOf(typeof(Microsoft.Office.Server.Search.Administration.TaskTrigger));
		trigger.flags = 0u;
		description = null;
		nextStart = DateTime.MaxValue;
		this.app = app;
	}

	internal Schedule(Microsoft.Office.Server.Search.Administration.TaskTrigger trigger, SearchServiceApplication app)
	{
		this.trigger = trigger;
		description = null;
		nextStart = DateTime.MaxValue;
		this.app = app;
	}

	private void RefreshIfNeeded()
	{
		TimeSpan timeSpan = DateTime.Now - lastRefresh;
		if (description == null || timeSpan.CompareTo(GauranteedFreshInterval) > 0)
		{
			TriggerUpdate triggerUpdate = app.SearchApi.ValidateScheduleTrigger(GetTriggerBytes());
			description = triggerUpdate.description;
			nextStart = triggerUpdate.nextStart;
			lastRefresh = DateTime.Now;
		}
	}
}
