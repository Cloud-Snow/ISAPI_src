using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a weekly schedule for a job definition.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWeeklySchedule : SPDailySchedule
{
	private DayOfWeek m_lBeginWeekday;

	private DayOfWeek m_lEndWeekday;

	/// <summary>Gets or sets the weekday on which the schedule begins.</summary>
	/// <returns>A 32-bit integer that specifies the beginning weekday.</returns>
	public DayOfWeek BeginDayOfWeek
	{
		get
		{
			return m_lBeginWeekday;
		}
		set
		{
			m_lBeginWeekday = value;
		}
	}

	/// <summary>Gets or sets the weekday on which the schedule ends.</summary>
	/// <returns>A 32-bit integer that specifies the ending weekday.</returns>
	public DayOfWeek EndDayOfWeek
	{
		get
		{
			return m_lEndWeekday;
		}
		set
		{
			m_lEndWeekday = value;
		}
	}

	public override string Description => SPResource.GetString("TimerJobDescWeekly");

	internal new bool IsFixed
	{
		get
		{
			if (base.WasFixed && m_lBeginWeekday == m_lEndWeekday)
			{
				return base.IsFixed;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPWeeklySchedule" /> class.</summary>
	public SPWeeklySchedule()
	{
		m_lBeginWeekday = DayOfWeek.Sunday;
		m_lEndWeekday = DayOfWeek.Sunday;
	}

	/// <summary>Returns the recurrence string of the schedule.</summary>
	/// <returns>A string that expresses the recurrence.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = "weekly ";
		if (IsFixed)
		{
			return text + string.Format(CultureInfo.InvariantCulture, "at {0} {1}", new object[2]
			{
				FormatWeekday(m_lBeginWeekday),
				FormatTime(bBegin: true)
			});
		}
		return text + string.Format(CultureInfo.InvariantCulture, "between {0} {1} and {2} {3}", FormatWeekday(m_lBeginWeekday), FormatTime(bBegin: true), FormatWeekday(m_lEndWeekday), FormatTime(bBegin: false));
	}

	/// <summary>Returns the next occurrence of the schedule based on the specified date and time.</summary>
	/// <returns>A System.DateTime value that represents the next occurrence.</returns>
	/// <param name="dt">A System.DateTime structure that specifies the date and time.</param>
	public override DateTime NextOccurrence(DateTime dt)
	{
		dt = NextOccurrence(dtRound: new DateTime(2004, 1, 1, base.BeginHour, base.BeginMinute, base.BeginSecond), dt: dt, wday: m_lBeginWeekday);
		if (IsFixed)
		{
			return dt;
		}
		DateTime dtEnd = NextOccurrence(dtRound: new DateTime(2004, 1, 1, base.EndHour, base.EndMinute, base.EndSecond), dt: dt, wday: m_lEndWeekday);
		return RandomizeOccurrence(dt, dtEnd);
	}

	internal static string FormatWeekday(DayOfWeek lWeekday)
	{
		for (int i = 0; i < SPSchedule.s_arrTokenMap.Length; i++)
		{
			if (SPSchedule.s_arrTokenMap[i].token == RecurToken.Sun)
			{
				return SPSchedule.s_arrTokenMap[(int)(i + lWeekday)].strToken;
			}
		}
		return null;
	}

	private DateTime NextOccurrence(DateTime dt, DayOfWeek wday, DateTime dtRound)
	{
		dt = RoundToHour(dt, dtRound);
		int num = wday - dt.DayOfWeek;
		if (num < 0)
		{
			num += 7;
		}
		return dt.AddDays(num);
	}
}
