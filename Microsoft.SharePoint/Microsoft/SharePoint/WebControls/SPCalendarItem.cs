using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a calendar item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPCalendarItem : ISPCalendarItem, IComparable
{
	private int m_calendarType = 1;

	private DateTime m_startDate = DateTime.UtcNow;

	private DateTime m_endDate = DateTime.UtcNow;

	private bool m_bEndDate = true;

	private bool m_bAllDayEvent;

	private bool m_bRecurrence;

	private bool m_bRecurrenceException;

	private string m_title = string.Empty;

	private string m_itemID = string.Empty;

	private string m_desc = string.Empty;

	private string m_location = string.Empty;

	private string m_workspaceLink = string.Empty;

	private string m_dispFormUrl = string.Empty;

	private string m_direction = string.Empty;

	private string m_bgcolor = "ms-cal-defaultbgcolor";

	/// <summary>Sets or returns the class name for the background color  of the item.</summary>
	public string BackgroundColorClassName
	{
		get
		{
			return m_bgcolor;
		}
		set
		{
			m_bgcolor = value;
		}
	}

	/// <summary>Sets or returns the calendar type. </summary>
	public int CalendarType
	{
		get
		{
			return m_calendarType;
		}
		set
		{
			m_calendarType = value;
		}
	}

	/// <summary>Sets or returns the date and time for the start date of the calendar item.</summary>
	/// <returns>
	///   <see cref="T:System.DateTime" />
	/// </returns>
	public DateTime StartDate
	{
		get
		{
			return m_startDate;
		}
		set
		{
			m_startDate = value;
		}
	}

	/// <summary>Sets or returns the date and time for the end date of the calendar item.</summary>
	/// <returns>
	///   <see cref="T:System.DateTime" />
	/// </returns>
	public DateTime EndDate
	{
		get
		{
			return m_endDate;
		}
		set
		{
			m_endDate = value;
		}
	}

	/// <summary>Sets or returns a Boolean that indicates whether the calendar item has an end date.</summary>
	public bool hasEndDate
	{
		get
		{
			return m_bEndDate;
		}
		set
		{
			m_bEndDate = value;
		}
	}

	/// <summary>Sets or returns a Boolean that indicates whether the calendar item is an all-day event.</summary>
	/// <returns>
	///   <see cref="T:System.Boolean" />
	/// </returns>
	public bool IsAllDayEvent
	{
		get
		{
			return m_bAllDayEvent;
		}
		set
		{
			m_bAllDayEvent = value;
		}
	}

	/// <summary>Gets or sets the Boolean value that indicates the recurrence of the calendar item.</summary>
	public bool IsRecurrence
	{
		get
		{
			return m_bRecurrence;
		}
		set
		{
			m_bRecurrence = value;
		}
	}

	/// <summary>Gets or sets the Boolean that indicates whether this is an exception to a recurring calendar event.</summary>
	public bool IsRecurrenceException
	{
		get
		{
			return m_bRecurrenceException;
		}
		set
		{
			m_bRecurrenceException = value;
		}
	}

	/// <summary>Sets or returns a String that contains the title of the calendar item.</summary>
	/// <returns>
	///   <see cref="T:System.String" />
	/// </returns>
	public string Title
	{
		get
		{
			if (!string.IsNullOrEmpty(m_title))
			{
				return m_title;
			}
			return SPResource.GetString("NoTitle");
		}
		set
		{
			m_title = value;
		}
	}

	/// <summary>Sets or returns a String that contains the ID of the calendar item.</summary>
	public string ItemID
	{
		get
		{
			return m_itemID;
		}
		set
		{
			m_itemID = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the location of the calendar item.</summary>
	public string Location
	{
		get
		{
			return m_location;
		}
		set
		{
			m_location = value;
		}
	}

	/// <summary>Returns or sets a string that represents the descriptive text for the calendar item.</summary>
	public string Description
	{
		get
		{
			return m_desc;
		}
		set
		{
			m_desc = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the workspace link.</summary>
	public string WorkSpaceLink
	{
		get
		{
			return m_workspaceLink;
		}
		set
		{
			m_workspaceLink = SPHttpUtility.UrlPathEncode(value, allowHashParameter: true);
		}
	}

	/// <summary>Sets or returns a String that contains the URL for the display form of the calendar item.</summary>
	/// <returns>
	///   <see cref="T:System.String" />
	/// </returns>
	public string DisplayFormUrl
	{
		get
		{
			return m_dispFormUrl;
		}
		set
		{
			if (SPUrlUtility.IsUrlRelative(value))
			{
				m_dispFormUrl = SPHttpUtility.UrlPathEncode(value, allowHashParameter: true);
				return;
			}
			throw new ArgumentException(SPResource.GetString("UrlIsNotSafe"));
		}
	}

	/// <summary>Returns or sets the string value that represents the reading direction of the calendar item.</summary>
	public string Direction
	{
		get
		{
			return m_direction;
		}
		set
		{
			m_direction = value;
		}
	}

	internal string Permissions { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPCalendarItem" /> class.</summary>
	public SPCalendarItem()
	{
	}

	public SPCalendarItem(int calendarType, DateTime startDate, DateTime endDate, bool hasEndDate, bool bAllDayEvent, string title, string itemID, string desc, string location, bool bRecurrence, bool bRecurrenceExc, string workspaceLink, string dispFormUrl, string direction)
	{
		m_calendarType = calendarType;
		m_startDate = startDate;
		m_endDate = endDate;
		m_bEndDate = hasEndDate;
		m_bAllDayEvent = bAllDayEvent;
		m_title = title;
		m_itemID = itemID;
		m_desc = desc;
		m_location = location;
		m_bRecurrence = bRecurrence;
		m_bRecurrenceException = bRecurrenceExc;
		m_workspaceLink = SPHttpUtility.UrlPathEncode(workspaceLink, allowHashParameter: true);
		if (dispFormUrl != null && SPUrlUtility.IsUrlRelative(dispFormUrl))
		{
			m_dispFormUrl = SPHttpUtility.UrlPathEncode(dispFormUrl, allowHashParameter: true);
		}
		m_direction = direction;
	}

	/// <summary>Compares this instance to a specified object and returns an indication of their relative values.</summary>
	/// <returns>A signed number indicating the relative values of this instance and value.ParameterDescriptionLess than zero This instance is less than value. ZeroThis instance is equal to value.Greater than zeroThis instance is greater than value, or value is a null reference (Nothing in Visual Basic).</returns>
	/// <param name="obj">Object</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public int CompareTo(object obj)
	{
		SPCalendarItem sPCalendarItem = (SPCalendarItem)obj;
		if (sPCalendarItem != null)
		{
			if (StartDate > sPCalendarItem.StartDate)
			{
				return 1;
			}
			if (StartDate == sPCalendarItem.StartDate)
			{
				return 0;
			}
			return -1;
		}
		throw new ArgumentException("object is not a SPCalendarItem");
	}

	/// <summary>Returns a value indicating whether this instance is equal to the specified system object.</summary>
	/// <returns>Returns true if the object is equal; otherwise, false.</returns>
	/// <param name="obj">Object</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object obj)
	{
		if (!(obj is SPCalendarItem))
		{
			return false;
		}
		return CompareTo(obj) == 0;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return StartDate.Year + StartDate.Month + StartDate.Day;
	}

	/// <summary>Determines whether the first calendar item is less than the second calendar item.</summary>
	/// <returns>Returns true if <paramref name="obj1" /> is less than <paramref name="obj2" />; otherwise, false.</returns>
	/// <param name="obj1">First object</param>
	/// <param name="obj2">Second object</param>
	public static bool operator <(SPCalendarItem obj1, SPCalendarItem obj2)
	{
		if (obj1 == null)
		{
			throw new ArgumentException(SPResource.GetString("SPCalendarItemExceptionText"));
		}
		return obj1.CompareTo(obj2) < 0;
	}

	/// <summary>Determines whether the first calendar item is greater than the second calendar item.</summary>
	/// <returns>Returns true if <paramref name="obj1" /> is less than <paramref name="obj2" />; otherwise, false.</returns>
	/// <param name="obj1">First object</param>
	/// <param name="obj2">Second object</param>
	public static bool operator >(SPCalendarItem obj1, SPCalendarItem obj2)
	{
		if (obj1 == null)
		{
			throw new ArgumentException(SPResource.GetString("SPCalendarItemExceptionText"));
		}
		return obj1.CompareTo(obj2) > 0;
	}

	/// <summary>Determines whether two calendar objects are equal.</summary>
	/// <returns>Returns true if <paramref name="obj1" /> is equal to <paramref name="obj2" />; otherwise, false.</returns>
	/// <param name="obj1">First object</param>
	/// <param name="obj2">Second object</param>
	public static bool operator ==(SPCalendarItem obj1, SPCalendarItem obj2)
	{
		if (obj1 == null)
		{
			throw new ArgumentException(SPResource.GetString("SPCalendarItemExceptionText"));
		}
		return obj1.CompareTo(obj2) == 0;
	}

	/// <summary>Determines whether two calendar objects are unequal.</summary>
	/// <returns>Returns true if <paramref name="obj1" /> is not equal to <paramref name="obj2" />; otherwise, false.</returns>
	/// <param name="obj1">First object</param>
	/// <param name="obj2">Second object</param>
	public static bool operator !=(SPCalendarItem obj1, SPCalendarItem obj2)
	{
		if (obj1 == null)
		{
			throw new ArgumentException(SPResource.GetString("SPCalendarItemExceptionText"));
		}
		return obj1.CompareTo(obj2) != 0;
	}
}
