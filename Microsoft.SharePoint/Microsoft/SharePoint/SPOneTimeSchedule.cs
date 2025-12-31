using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary> Represents a schedule that specifies the time range during which the job will run.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPOneTimeSchedule : SPSchedule
{
	private DateTime m_dt;

	/// <summary>Gets or sets the starting and ending times for the schedule.</summary>
	/// <returns>A System.DateTime structure that specifies the starting and ending times.</returns>
	public DateTime Time
	{
		get
		{
			return m_dt;
		}
		set
		{
			m_dt = value;
		}
	}

	public override string Description => SPResource.GetString("TimerJobDescOneTime");

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPOneTimeSchedule" /> class.</summary>
	public SPOneTimeSchedule()
	{
		m_dt = DateTime.MinValue;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPOneTimeSchedule" /> class based on the specified DateTime value.</summary>
	/// <param name="dt">A System.DateTime structure that specifies the starting and ending times for the schedule.</param>
	public SPOneTimeSchedule(DateTime dt)
	{
		m_dt = dt;
	}

	/// <summary>Returns the next occurrence of the schedule based on the specified date and time.</summary>
	/// <returns>A System.DateTime value that represents the next occurrence.</returns>
	/// <param name="dt">A System.DateTime structure that specifies the date and time.</param>
	public override DateTime NextOccurrence(DateTime dt)
	{
		return m_dt;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return null;
	}
}
