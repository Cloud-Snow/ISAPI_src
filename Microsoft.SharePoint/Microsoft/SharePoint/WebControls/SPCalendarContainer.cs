using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the calendar container.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPCalendarContainer : RenderingTemplateContainer, ISPCalendarSettings
{
	private SPWeb m_Web;

	private object m_Obj;

	private string m_SelectedDate;

	private string m_ViewTypeString;

	private string m_ViewGuid;

	private string m_ListName;

	private DateOptions m_DateOptions;

	private DateOptions m_AlternateDateOptions;

	private SPContext m_spContext;

	private string m_strNewItemFormUrl;

	private string m_strDisplayItemFormUrl;

	private string m_strEditItemFormUrl;

	private string m_chromeWidth;

	private string m_chromeHeight;

	private string m_qualifier;

	private SPCalendarNavigationProperty m_navigation;

	/// <summary>Gets the value representing the data item object.</summary>
	public new object DataItem
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_Obj;
		}
	}

	/// <summary>Gets or sets the string representing the list name.</summary>
	public string ListName
	{
		get
		{
			return m_ListName;
		}
		set
		{
			m_ListName = value;
		}
	}

	/// <summary>Gets or sets the value representing the view name.</summary>
	public string ViewName
	{
		get
		{
			return m_ViewGuid;
		}
		set
		{
			m_ViewGuid = value;
		}
	}

	/// <summary>Gets the value of the URL.</summary>
	public string Url => SPAlternateUrl.ContextUri.ToString();

	/// <summary>Gets or sets the string representing the URL of the new-item form.</summary>
	public string NewItemFormUrl
	{
		get
		{
			return m_strNewItemFormUrl;
		}
		set
		{
			m_strNewItemFormUrl = value;
		}
	}

	/// <summary>Gets or sets the string representing the URL of the edit form for the item.</summary>
	public string EditItemFormUrl
	{
		get
		{
			return m_strEditItemFormUrl;
		}
		set
		{
			m_strEditItemFormUrl = value;
		}
	}

	/// <summary>Gets or sets the string representing the URL of the display form for the item.</summary>
	public string DisplayItemFormUrl
	{
		get
		{
			return m_strDisplayItemFormUrl;
		}
		set
		{
			m_strDisplayItemFormUrl = value;
		}
	}

	/// <summary>Gets or sets the string representing the selected date.</summary>
	public string SelectedDate
	{
		get
		{
			return m_SelectedDate;
		}
		set
		{
			m_SelectedDate = value;
		}
	}

	/// <summary>Gets or sets the value representing the view type.</summary>
	public string ViewType
	{
		get
		{
			return m_ViewTypeString;
		}
		set
		{
			m_ViewTypeString = value;
		}
	}

	/// <summary>Gets the value representing the reading direction.</summary>
	public string Direction => SPResource.GetString("DirectionDirValue");

	/// <summary>Gets or sets the integer representing the locale ID.</summary>
	public int LocaleId
	{
		get
		{
			if (m_spContext != null)
			{
				return (int)m_spContext.RegionalSettings.LocaleId;
			}
			return 1033;
		}
	}

	/// <summary>Gets the time zone span.</summary>
	public TimeSpan TimeZoneSpan
	{
		get
		{
			if (m_spContext != null)
			{
				return SPUtility.GetTimeSpanFromTimeZone(m_spContext.RegionalSettings.TimeZone);
			}
			return default(TimeSpan);
		}
	}

	/// <summary>Gets the value that represents the calendar type.</summary>
	public SPCalendarType CalendarType
	{
		get
		{
			if (m_spContext != null)
			{
				return (SPCalendarType)m_spContext.RegionalSettings.CalendarType;
			}
			return SPCalendarType.None;
		}
	}

	public SPCalendarType AlternateCalendarType
	{
		get
		{
			if (m_spContext != null)
			{
				return (SPCalendarType)m_spContext.RegionalSettings.AlternateCalendarType;
			}
			return SPCalendarType.None;
		}
	}

	public bool Time24
	{
		get
		{
			if (m_spContext != null)
			{
				return m_spContext.RegionalSettings.Time24;
			}
			return false;
		}
	}

	/// <summary>Gets the integer value representing the first day of the week.</summary>
	public int FirstDayOfWeek
	{
		get
		{
			if (m_spContext != null)
			{
				return (int)m_spContext.RegionalSettings.FirstDayOfWeek;
			}
			return 0;
		}
	}

	/// <summary>Gets the value representing the ending hour of the work week.</summary>
	public string WorkWeek
	{
		get
		{
			if (m_spContext != null)
			{
				return SPUtility.BitsToString(m_spContext.RegionalSettings.WorkDays, 7);
			}
			return "0111110";
		}
	}

	/// <summary>Gets the value representing the starting hour of the work day.</summary>
	public short WorkDayStartHour => (short)((m_spContext == null) ? 8 : (m_spContext.RegionalSettings.WorkDayStartHour / 60));

	/// <summary>Gets the value representing the ending hour of the work day.</summary>
	public short WorkDayEndHour => (short)((m_spContext == null) ? 17 : (m_spContext.RegionalSettings.WorkDayEndHour / 60));

	/// <summary>Gets or sets the integer value representing the Hijri adjustment.</summary>
	public int HijriAdjustment
	{
		get
		{
			if (m_spContext != null)
			{
				return m_spContext.RegionalSettings.AdjustHijriDays;
			}
			return 0;
		}
	}

	/// <summary>Gets the value that represents the expanded weeks property.</summary>
	public string ExpandedWeeks
	{
		get
		{
			string text = SPUtility.GetExpandedWeeks(Context.Request);
			if (string.IsNullOrEmpty(text))
			{
				text = (string)Context.Items["ExpandedWeeks"];
			}
			return text;
		}
	}

	private SPCalendarNavigationProperty NavigationProperty
	{
		get
		{
			if (m_navigation == null)
			{
				m_navigation = new SPCalendarNavigationProperty(getDateOptions(), getAlternateDateOptions(), CalendarType, AlternateCalendarType, Direction, ViewType, SelectedDate);
			}
			return m_navigation;
		}
	}

	/// <summary>Gets the string representing the header date.</summary>
	public string HeaderDate => NavigationProperty.HeaderDate;

	/// <summary>Gets the string representing the previous date.</summary>
	public string PreviousDate => SPHttpUtility.EcmaScriptStringLiteralEncode(NavigationProperty.PreviousDate);

	/// <summary>Gets the string representing the previous visible date.</summary>
	public string PreviousDateVisible
	{
		get
		{
			if (!string.IsNullOrEmpty(PreviousDate))
			{
				return "visible";
			}
			return "hidden";
		}
	}

	/// <summary>Gets the string representing the next date.</summary>
	public string NextDate => SPHttpUtility.EcmaScriptStringLiteralEncode(NavigationProperty.NextDate);

	/// <summary>Gets the string representing the next visible date.</summary>
	public string NextDateVisible
	{
		get
		{
			if (!string.IsNullOrEmpty(NextDate))
			{
				return "visible";
			}
			return "hidden";
		}
	}

	/// <summary>Gets or sets the value representing the chrome width.</summary>
	public string ChromeWidth
	{
		get
		{
			return m_chromeWidth;
		}
		set
		{
			m_chromeWidth = value;
		}
	}

	/// <summary>Gets or sets the value representing the chrome height.</summary>
	public string ChromeHeight
	{
		get
		{
			return m_chromeHeight;
		}
		set
		{
			m_chromeHeight = value;
		}
	}

	public string Qualifier
	{
		get
		{
			return m_qualifier;
		}
		set
		{
			m_qualifier = value;
		}
	}

	private DateOptions getDateOptions()
	{
		if (m_DateOptions == null)
		{
			m_DateOptions = new DateOptions(LocaleId.ToString(), CalendarType, WorkWeek, FirstDayOfWeek.ToString(), HijriAdjustment.ToString(), TimeZoneSpan.ToString(), SelectedDate);
		}
		return m_DateOptions;
	}

	private DateOptions getAlternateDateOptions()
	{
		if (m_AlternateDateOptions == null)
		{
			m_AlternateDateOptions = new DateOptions(LocaleId.ToString(CultureInfo.InvariantCulture), AlternateCalendarType, WorkWeek, FirstDayOfWeek.ToString(CultureInfo.InvariantCulture), HijriAdjustment.ToString(CultureInfo.InvariantCulture), TimeZoneSpan.ToString(), SelectedDate);
		}
		return m_AlternateDateOptions;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.SPCalendarContainer" /> class.</summary>
	/// <param name="obj"></param>
	public SPCalendarContainer(object obj)
	{
		if (obj is SPWeb)
		{
			m_Web = (SPWeb)obj;
		}
		m_Obj = obj;
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		m_spContext = SPContext.GetContext(Context);
	}
}
