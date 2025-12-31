using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a yearly schedule for a job definition.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPYearlySchedule : SPMonthlySchedule
{
	private int m_lBeginMonth;

	private int m_lEndMonth;

	/// <summary>Gets or sets the month that the schedule begins.</summary>
	/// <returns>A 32-bit integer that specifies the beginning month.</returns>
	public int BeginMonth
	{
		get
		{
			return m_lBeginMonth;
		}
		set
		{
			if (value < 1 || value > 12)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_lBeginMonth = value;
		}
	}

	/// <summary>Gets or sets the month that the schedule ends.</summary>
	/// <returns>A 32-bit integer that specifies the ending month.</returns>
	public int EndMonth
	{
		get
		{
			return m_lEndMonth;
		}
		set
		{
			if (value < 1 || value > 12)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_lEndMonth = value;
		}
	}

	public override string Description => SPResource.GetString("TimerJobDescYearly");

	internal new bool IsFixed
	{
		get
		{
			if (base.WasFixed && m_lBeginMonth == m_lEndMonth)
			{
				return base.IsFixed;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPYearlySchedule" /> class.</summary>
	public SPYearlySchedule()
	{
		m_lBeginMonth = 1;
		m_lEndMonth = 1;
	}

	/// <summary>Returns the recurrence string of the schedule.</summary>
	/// <returns>A string that expresses the recurrence.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = "yearly ";
		if (IsFixed)
		{
			return text + string.Format(CultureInfo.InvariantCulture, "at {0} {1}", new object[2]
			{
				FormatMonth(m_lBeginMonth),
				FormatDay(bBegin: true)
			});
		}
		return text + string.Format(CultureInfo.InvariantCulture, "between {0} {1} and {2} {3}", FormatMonth(m_lBeginMonth), FormatDay(bBegin: true), FormatMonth(m_lEndMonth), FormatDay(bBegin: false));
	}

	/// <summary>Returns the next occurrence of the schedule based on the specified date and time.</summary>
	/// <returns>A System.DateTime value that represents the next occurrence.</returns>
	/// <param name="dt">A System.DateTime structure that specifies the date and time.</param>
	public override DateTime NextOccurrence(DateTime dt)
	{
		DateTime dtRound = new DateTime(2004, m_lBeginMonth, base.BeginDay, base.BeginHour, base.BeginMinute, base.BeginSecond);
		dt = RoundToMonth(dt, dtRound);
		if (IsFixed)
		{
			return dt;
		}
		dtRound = new DateTime(2004, m_lEndMonth, base.EndDay, base.EndHour, base.EndMinute, base.EndSecond);
		DateTime dtEnd = RoundToMonth(dt, dtRound);
		return RandomizeOccurrence(dt, dtEnd);
	}

	internal string FormatMonth(int lMonth)
	{
		for (int i = 0; i < SPSchedule.s_arrTokenMap.Length; i++)
		{
			if (SPSchedule.s_arrTokenMap[i].token == RecurToken.Jan)
			{
				return SPSchedule.s_arrTokenMap[i + lMonth - 1].strToken;
			}
		}
		return null;
	}
}
