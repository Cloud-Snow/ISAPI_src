using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a day, week, or month view style for a calendar.  </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPCalendarViewStyle : IComparable<SPCalendarViewStyle>
{
	private const string strDefault = "Default";

	private const string strSequence = "Sequence";

	private const string strAccessKey = "AccessKey";

	private const string strImageName = "ImageName";

	private const string strImageWidth = "ImageWidth";

	private const string strImageHeight = "ImageHeight";

	private SPCalendarViewStyleCollection m_CalViewStyles;

	private XmlNode m_node;

	private string m_strDisplayName;

	private string m_strTemplate;

	private string m_strType;

	private bool m_bDefault;

	private bool m_bInitDefault;

	private int m_iSequence;

	private string m_strAccessKey;

	private string m_strImageName;

	private int m_iImageWidth;

	private int m_iImageHeight;

	internal SPCalendarViewStyleCollection ViewStyles => m_CalViewStyles;

	/// <summary>Gets the name of the view style that is displayed in the calendar user interface. </summary>
	/// <returns>A string that contains the display name of the calendar view style. The default values are Day, Week, and Month.</returns>
	public string Title
	{
		get
		{
			if (m_strDisplayName == null && m_node != null)
			{
				m_strDisplayName = SPGlobal.GetNamedStringItem(m_node, "Title");
			}
			return m_strDisplayName;
		}
	}

	/// <summary>Gets the name of the template that defines the view style. </summary>
	/// <returns>A string that contains the name of the template that defines the view style. The default values are CalendarViewdayChrome, CalendarViewweekChrome, and CalendarViewmonthChrome.</returns>
	public string Template
	{
		get
		{
			if (m_strTemplate == null && m_node != null)
			{
				m_strTemplate = SPGlobal.GetNamedStringItem(m_node, "Template");
			}
			return m_strTemplate;
		}
	}

	/// <summary>Gets the type of the calendar view style.  </summary>
	/// <returns>A string that indicates the type of calendar view style. The default values are day, week, and month.</returns>
	public string Type
	{
		get
		{
			if (m_strType == null && m_node != null)
			{
				m_strTemplate = SPGlobal.GetNamedStringItem(m_node, "Type");
			}
			return m_strType;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the view style is the default view style that is displayed for the calendar.  </summary>
	/// <returns>true if the calendar view style is the default view style; otherwise, false. The default value is false for day and week view styles, but true for the month view style.</returns>
	public bool Default
	{
		get
		{
			if (!m_bInitDefault && m_node != null)
			{
				m_bDefault = SPGlobal.GetNamedBoolItem(m_node, "Default");
				m_bInitDefault = true;
			}
			return m_bDefault;
		}
		set
		{
			m_bDefault = value;
			m_bInitDefault = true;
		}
	}

	/// <summary>Gets the order of the calendar view style link as it is displayed above the calendar.</summary>
	/// <returns>A 32-bit integer that indicates the sequence. The default values are 1 for day, 2 for week, and 3 for month.</returns>
	public int Sequence
	{
		get
		{
			if (m_iSequence == 0 && m_node != null)
			{
				SPGlobal.GetNamedIntItem(m_node, "Sequence", out m_iSequence);
			}
			return m_iSequence;
		}
	}

	/// <summary>Gets or sets the keyboard shortcut to activate or place focus on the Day, Week, or Month view link in the calendar user interface.</summary>
	/// <returns>A string that specifies the keyboard shortcut for a view link in the calendar view style. The default values are period (".") for day, hyphen ("-") for week, and equal sign ("=") for month. Press the following key combinations to implement these shortcuts in the user interface:ALT + .ALT + -ALT +  =</returns>
	public string AccessKey
	{
		get
		{
			if (m_strAccessKey == null && m_node != null)
			{
				m_strAccessKey = SPGlobal.GetNamedStringItem(m_node, "AccessKey");
			}
			return m_strAccessKey;
		}
		set
		{
			m_strAccessKey = value;
		}
	}

	/// <summary>Gets or sets the file name of the image that is associated with the Day, Week, or Month view link in the calendar user interface.</summary>
	/// <returns>A string that contains the name of the image file. The default values are day.gif, week.gif, and month.gif. </returns>
	public string ImageName
	{
		get
		{
			if (m_strImageName == null && m_node != null)
			{
				m_strImageName = SPGlobal.GetNamedStringItem(m_node, "ImageName");
			}
			return m_strImageName;
		}
		set
		{
			m_strImageName = value;
		}
	}

	/// <summary>Gets or sets the height in pixels of the image that is associated with the Day, Week, or Month view link in the calendar user interface.</summary>
	/// <returns>A 32-bit integer that specifies the height of the image in pixels. The default value is 15.</returns>
	public int ImageHeight
	{
		get
		{
			if (m_iImageHeight == 0 && m_node != null)
			{
				SPGlobal.GetNamedIntItem(m_node, "ImageHeight", out m_iImageHeight);
			}
			if (m_iImageHeight != -1)
			{
				return m_iImageHeight;
			}
			return 0;
		}
		set
		{
			m_iImageHeight = value;
		}
	}

	/// <summary>Gets or sets the width in pixels of the image that is associated with the Day, Week, or View link in the calendar user interface.</summary>
	/// <returns>A 32-bit integer that specifies the height of the image in pixels. The default value is 16.</returns>
	public int ImageWidth
	{
		get
		{
			if (m_iImageWidth == 0 && m_node != null)
			{
				SPGlobal.GetNamedIntItem(m_node, "ImageWidth", out m_iImageWidth);
			}
			if (m_iImageWidth != -1)
			{
				return m_iImageWidth;
			}
			return 0;
		}
		set
		{
			m_iImageWidth = value;
		}
	}

	internal SPCalendarViewStyle(SPCalendarViewStyleCollection viewstyles, int iIndex)
	{
		m_CalViewStyles = viewstyles;
		m_node = m_CalViewStyles.CalendarViewStyleXmlNode.ChildNodes.Item(iIndex);
	}

	internal SPCalendarViewStyle(SPCalendarViewStyleCollection viewstyles, string strDisplayName, string strType, string strTemplate, bool bDefault, int iSequence, string strAccessKey, string strImageName, int iImageWidth, int iImageHeight)
	{
		m_CalViewStyles = viewstyles;
		m_strDisplayName = strDisplayName;
		m_strTemplate = strTemplate;
		m_strType = strType;
		m_bDefault = bDefault;
		m_iSequence = iSequence;
		m_strAccessKey = strAccessKey;
		m_strImageName = strImageName;
		m_iImageWidth = iImageWidth;
		m_iImageHeight = iImageHeight;
	}

	/// <summary>Compares the calendar view style with another calendar view style.  </summary>
	/// <param name="otherViewStyle">An <see cref="T:Microsoft.SharePoint.SPCalendarViewStyle" /> object that represents the other calendar view style with which to compare this calendar view style.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public int CompareTo(SPCalendarViewStyle otherViewStyle)
	{
		if (otherViewStyle == null)
		{
			return -1;
		}
		return Sequence - otherViewStyle.Sequence;
	}
}
