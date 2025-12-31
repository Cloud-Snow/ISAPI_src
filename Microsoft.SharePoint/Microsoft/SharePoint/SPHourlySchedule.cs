using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an hourly schedule for a job definition.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPHourlySchedule : SPSchedule
{
	private int m_lBeginMin;

	private int m_lEndMin;

	/// <summary>Gets or sets the minute at which the schedule begins.</summary>
	/// <returns>A 32-bit integer that specifies the begin minute.</returns>
	public int BeginMinute
	{
		get
		{
			return m_lBeginMin;
		}
		set
		{
			if (value < 0 || value > 59)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_lBeginMin = value;
		}
	}

	/// <summary>Gets or sets the minute at which the schedule ends.</summary>
	/// <returns>A 32-bit integer that specifies the end minute.</returns>
	public int EndMinute
	{
		get
		{
			return m_lEndMin;
		}
		set
		{
			if (value < 0 || value > 59)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_lEndMin = value;
		}
	}

	public override string Description => SPResource.GetString("TimerJobDescHourly");

	internal bool IsFixed
	{
		get
		{
			if (base.WasFixed)
			{
				return m_lBeginMin == m_lEndMin;
			}
			return false;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPHourlySchedule" /> class.</summary>
	public SPHourlySchedule()
	{
		m_lBeginMin = 0;
		m_lEndMin = 0;
	}

	/// <summary>Returns the recurrence string of the schedule.</summary>
	/// <returns>A string that expresses the recurrence.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = "hourly ";
		if (IsFixed)
		{
			return text + string.Format(CultureInfo.InvariantCulture, "at {0}", new object[1] { m_lBeginMin });
		}
		return text + string.Format(CultureInfo.InvariantCulture, "between {0} and {1}", new object[2] { m_lBeginMin, m_lEndMin });
	}

	/// <summary>Returns the next occurrence of the schedule based on the specified date and time.</summary>
	/// <returns>A System.DateTime value that represents the next occurrence.</returns>
	/// <param name="dt">A System.DateTime structure that specifies the date and time.</param>
	public override DateTime NextOccurrence(DateTime dt)
	{
		DateTime dtRound = new DateTime(2004, 1, 1, 0, m_lBeginMin, 0);
		dt = RoundToMinute(dt, dtRound);
		if (IsFixed)
		{
			return dt;
		}
		dtRound = new DateTime(2004, 1, 1, 0, m_lEndMin, 0);
		DateTime dtEnd = RoundToMinute(dt, dtRound);
		return RandomizeOccurrence(dt, dtEnd);
	}
}
