using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents a DateTime control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[DefaultProperty("Text")]
[Designer(typeof(SPControlDesigner))]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:DateTimeControl runat=server></{0}:DateTimeControl>")]
public class DateTimeControl : SPCompositeControl, IValidator, IPostBackDataHandler, IDesignerEventAccessor
{
	private static readonly object EventDateChanged = new object();

	private bool m_bChangesByUserProccessed;

	private DateOptions m_dateOptions;

	private SPTimeZone m_timeZone;

	private TimeSpan m_timespan;

	private bool m_bTimeSpanInit;

	private bool m_bHasSelectedDate;

	private bool m_bUseTimeZoneAdjustment;

	private GregorianCalendar defaultCalendar = new GregorianCalendar();

	private string m_calendarImageUrl = "/" + SPUtility.ContextLayoutsFolder + CalendarGifPath;

	private string m_urlDatePickerFrame = "/" + SPUtility.ContextLayoutsFolder + "/iframe.aspx";

	private string m_urlDatePickerJavaScript = "/" + SPUtility.ContextLayoutsFolder + "/datepicker.js";

	private uint m_langId = (uint)Thread.CurrentThread.CurrentUICulture.LCID;

	private string m_labelText_format = SPResource.GetString("EnterDateFormat");

	private string m_datepickerFrameID = "DatePickerFrame";

	private string m_datepickerImageID = "DatePickerImage";

	private BrowserType m_currentBrowser = BrowserType.Type3;

	private string m_errorMessage_validatorRequired = SPResource.GetString("MissingRequiredField");

	private string m_errorMessage_validatorRange = SPResource.GetString("ErrorMessageValidatorRange");

	private string m_calendariconAltText = SPResource.GetString("CalendariconAltText");

	private string m_calendargreyiconAltText = SPResource.GetString("CalendarGreyiconAltText");

	private string m_dateTextBoxLabel = SPResource.GetString("DateLabel");

	private string m_hoursDropDownLabel = SPResource.GetString("HoursLabel");

	private string m_minutesDropDownLabel = SPResource.GetString("MinutesLabel");

	private string m_PageDirection = SPResource.GetString("DirectionDirValue");

	private string m_ToolTip;

	private TextBox m_dateTextBox;

	private DropDownList m_hoursDropDown;

	private DropDownList m_minutesDropDown;

	private TextBox m_secsTextBox;

	private TextBox m_msecsTextBox;

	/// <summary>This type or member supports Windows SharePoint Services and is not intended to be used directly from your code.</summary>
	protected RequiredFieldValidator m_validatorRequired;

	private string m_cssClassDescription = "ms-formdescription";

	private string m_cssClassTextBox = "ms-input";

	private string[] m_minutes = new string[12]
	{
		"00", "05", "10", "15", "20", "25", "30", "35", "40", "45",
		"50", "55"
	};

	private string[] m_minutesExt = new string[13]
	{
		"00", "05", "10", "15", "20", "25", "30", "35", "40", "45",
		"50", "55", ""
	};

	private DateTime m_selectedDate = DateTime.MinValue;

	private DateTime m_minDate = DateTime.MinValue;

	private DateTime m_maxDate = DateTime.MaxValue;

	private bool m_hoursMode24;

	private bool? m_bnullInitHoursMode24;

	private bool? m_bnullHonorSecsMSecs;

	private bool m_requiredField;

	private bool m_dateOnly;

	private bool m_enabled = true;

	private bool m_timeOnly;

	private int m_localeId = -1;

	private int m_firstDayOfWeek = -1;

	private short m_firstWeekOfYear;

	private string m_workWeek = "0111110";

	private int m_timeZoneID = -1;

	private SPCalendarType m_calendar = SPCalendarType.Gregorian;

	private int m_hijriAdjustment;

	private bool m_bDateValid = true;

	private bool m_bShowWeekNumber;

	private short m_tabIndex = -1;

	private string m_minDateString;

	private string m_maxDateString;

	private bool autoPostBack;

	private bool requireInput;

	private string onValueChangeClientScript;

	private int m_minJDay;

	private int m_maxJDay;

	private bool m_fIsValid = true;

	private string m_errorMessage;

	private static string CalendarGifPath
	{
		get
		{
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				return "/images/calendar.gif";
			}
			return "/images/calendar_25.gif";
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether the control posts back to the server each time a user interacts with the control.</summary>
	/// <returns>true if the control posts back to the server each time a user interacts with the control; otherwise, false. The default is false. </returns>
	public bool AutoPostBack
	{
		get
		{
			return autoPostBack;
		}
		set
		{
			autoPostBack = value;
		}
	}

	public bool RequireInput
	{
		get
		{
			if (SPFarm.CheckFlag(ServerDebugFlags.DisableOfficeMain2517855Fix))
			{
				return false;
			}
			return requireInput;
		}
		set
		{
			requireInput = value;
		}
	}

	/// <summary>Sets or retrieves the text of an OnValueChange script.</summary>
	/// <returns>A string that represents the script text. </returns>
	public string OnValueChangeClientScript
	{
		get
		{
			return onValueChangeClientScript;
		}
		set
		{
			onValueChangeClientScript = value;
		}
	}

	internal bool HasSelectedDate => m_bHasSelectedDate;

	/// <summary>Sets or retrieves the currently selected date in the control.</summary>
	/// <returns>Returns a <see cref="T:System.DateTime" /> value that indicates the currently selected date.</returns>
	[Bindable(false)]
	[Category("Data")]
	[DefaultValue("")]
	public DateTime SelectedDate
	{
		get
		{
			SetSelectedDate(validating: false);
			if (!m_bHasSelectedDate)
			{
				if (!m_bUseTimeZoneAdjustment)
				{
					return DateTime.Now;
				}
				return DateTime.UtcNow;
			}
			return m_selectedDate;
		}
		set
		{
			m_bHasSelectedDate = true;
			m_selectedDate = value;
		}
	}

	/// <summary>Sets or retrieves the minimum date and time that can be selected in the control.</summary>
	/// <returns>Returns a <see cref="T:System.DateTime" /> value that indicates the minimum date and time that can be selected. The default is 1/1/0001 12:00:00 AM. </returns>
	[Bindable(false)]
	[Category("Data")]
	[DefaultValue("")]
	public DateTime MinDate
	{
		get
		{
			return m_minDate;
		}
		set
		{
			m_minDate = value;
			m_minJDay = SPSharedDateUtils.LocalDateToJulianDay(m_minDate);
		}
	}

	/// <summary>Sets or retrieves the maximum date and time that can be selected in the control.</summary>
	/// <returns>Returns a <see cref="T:System.DateTime" /> value that indicates the maximum date and time that can be selected. The default is 12/31/9999 11:59:59 PM. </returns>
	[Bindable(false)]
	[Category("Data")]
	[DefaultValue("")]
	public DateTime MaxDate
	{
		get
		{
			return m_maxDate;
		}
		set
		{
			m_maxDate = value;
			m_maxJDay = SPSharedDateUtils.LocalDateToJulianDay(m_maxDate);
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not a date value is displayed in the control.</summary>
	/// <returns>true if a date value is displayed; otherwise, false. The default is true.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("true")]
	public bool IsDateEmpty
	{
		get
		{
			EnsureChildControls();
			if (m_dateTextBox != null)
			{
				return string.IsNullOrEmpty(m_dateTextBox.Text);
			}
			return true;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not the control is enabled.</summary>
	/// <returns>true if the control is enabled; otherwise, false. The default is true.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("true")]
	public bool Enabled
	{
		get
		{
			return m_enabled;
		}
		set
		{
			m_enabled = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not the time is displayed using a 24-hour clock.</summary>
	/// <returns>Returns true if the time is displayed using a 24-hour clock; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool HoursMode24
	{
		get
		{
			if (!m_bnullInitHoursMode24.HasValue)
			{
				m_hoursMode24 = SPRegionalSettings.GetDefaultTime24Static((uint)LocaleId);
				m_bnullInitHoursMode24 = false;
			}
			return m_hoursMode24;
		}
		set
		{
			m_hoursMode24 = value;
			m_bnullInitHoursMode24 = true;
		}
	}

	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool HonorSecondsAndMilliseconds
	{
		get
		{
			if (!m_bnullHonorSecsMSecs.HasValue)
			{
				m_bnullHonorSecsMSecs = false;
			}
			return m_bnullHonorSecsMSecs.Value;
		}
		set
		{
			m_bnullHonorSecsMSecs = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not the control's DateTime field is a required field.</summary>
	/// <returns>true if the field is a required field; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool IsRequiredField
	{
		get
		{
			return m_requiredField;
		}
		set
		{
			m_requiredField = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not the control displays only date values and not time values.</summary>
	/// <returns>true if the control displays only date values; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool DateOnly
	{
		get
		{
			return m_dateOnly;
		}
		set
		{
			if (!TimeOnly || !value)
			{
				m_dateOnly = value;
			}
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether the control displays only time values and not date values.</summary>
	/// <returns>Returns true if the control displays only time values; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool TimeOnly
	{
		get
		{
			return m_timeOnly;
		}
		set
		{
			if (!DateOnly || !value)
			{
				m_timeOnly = value;
			}
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether the time values in the control are automatically adjusted for daylight savings time.</summary>
	/// <returns>true if time values are automatically adjusted for daylight savings time; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("false")]
	public bool UseTimeZoneAdjustment
	{
		get
		{
			return m_bUseTimeZoneAdjustment;
		}
		set
		{
			m_bUseTimeZoneAdjustment = value;
		}
	}

	/// <summary>Sets or retrieves the control's locale identifier.</summary>
	/// <returns>An integer that indicates the control's locale identifier. The default is 1033, which is the locale identifier for English.</returns>
	[Bindable(true)]
	[Category("Data")]
	public int LocaleId
	{
		get
		{
			if (m_localeId == -1)
			{
				return SPGlobal.ServerCulture.LCID;
			}
			return m_localeId;
		}
		set
		{
			m_localeId = value;
			if (m_bnullInitHoursMode24 != true)
			{
				m_bnullInitHoursMode24 = null;
			}
		}
	}

	/// <summary>Sets or retrieves a value that indicates the first day of the week displayed in the calendar.</summary>
	/// <returns>Returns an integer in the range 0 to 6 that indicates the first day of the week displayed in the DatePicker; where 0 indicates Sunday, 1 indicates Monday, and so on. The default is 0 (Sunday). </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("-1")]
	public int FirstDayOfWeek
	{
		get
		{
			return m_firstDayOfWeek;
		}
		set
		{
			m_firstDayOfWeek = value;
		}
	}

	/// <summary>Sets or retrieves a seven-character string that indicates the work days in a week.</summary>
	/// <returns>Returns a seven-character string that indicates the work days of the week, where 1 is a work day and 0 is not a work day. The default is "0111110," which represents a Monday-Friday work week for a week whose first day is Sunday. </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("0111110")]
	public string WorkWeek
	{
		get
		{
			return m_workWeek;
		}
		set
		{
			m_workWeek = value;
		}
	}

	/// <summary>Sets or retrieves the identifier for the time zone used to display time values.</summary>
	/// <returns>Returns an integer that indicates the control's time zone identifier. The default is -1. </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("-1")]
	public int TimeZoneID
	{
		get
		{
			return m_timeZoneID;
		}
		set
		{
			DropTimeZone();
			m_timeZoneID = value;
		}
	}

	/// <summary>Sets or retrieves the calendar type for the control.</summary>
	/// <returns>Returns <see cref="T:Microsoft.SharePoint.WebControls.SPCalendarType" /> that indicates the calendar type used by the control.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("1")]
	public SPCalendarType Calendar
	{
		get
		{
			return m_calendar;
		}
		set
		{
			m_calendar = value;
		}
	}

	/// <summary>Sets or retrieves the number of days to add or subtract from the calendar to accommodate the variances in the start and the end of Ramadan and to accommodate the date difference between countries/regions.</summary>
	/// <returns>Returns an integer that indicates the number of days to add or subtract from the calendar. The default is 0. </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("0")]
	public int HijriAdjustment
	{
		get
		{
			return m_hijriAdjustment;
		}
		set
		{
			m_hijriAdjustment = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates the first week of the year displayed in the calendar.</summary>
	/// <returns>Returns a short that indicates the first week of the year displayed in the DatePicker; either 0 (the week in which January 1 occurs), 1 (the first week that has at least four days in the new year), or 2 (the first full week of the year). The default is 0 (the week in which January 1 occurs). </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("0")]
	public short FirstWeekOfYear
	{
		get
		{
			return m_firstWeekOfYear;
		}
		set
		{
			m_firstWeekOfYear = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether to display the week number in the calendar.</summary>
	/// <returns>Returns true if the control displays the week number; otherwise, false. The default is false.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("true")]
	public bool ShowWeekNumber
	{
		get
		{
			return m_bShowWeekNumber;
		}
		set
		{
			m_bShowWeekNumber = value;
		}
	}

	/// <summary>Sets or retrieves the tab index of the control.</summary>
	/// <returns>A short that indicates the tab index. The default is -1.</returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("-1")]
	public short TabIndex
	{
		get
		{
			return m_tabIndex;
		}
		set
		{
			m_tabIndex = value;
		}
	}

	/// <summary>Sets or retrieves the control's tooltip text.</summary>
	/// <returns>A string that represents the tooltip text. </returns>
	[Bindable(true)]
	[Category("Data")]
	[DefaultValue("")]
	public string ToolTip
	{
		get
		{
			return m_ToolTip;
		}
		set
		{
			m_ToolTip = value;
		}
	}

	/// <summary>Sets or retrieves the URL of the calendar image used by the control.</summary>
	/// <returns>A string that represents the URL of the calendar image. </returns>
	[Bindable(false)]
	[Category("Links")]
	[DefaultValue("calendar.gif")]
	public string CalendarImageUrl
	{
		get
		{
			return getUrlString(m_calendarImageUrl, null, null);
		}
		set
		{
			m_calendarImageUrl = value;
		}
	}

	/// <summary>Sets or retrieves the URL of the DatePicker frame .aspx file.</summary>
	/// <returns>A string that represents the URL. </returns>
	[Bindable(false)]
	[Category("Links")]
	[DefaultValue("iframe.aspx")]
	public string DatePickerFrameUrl
	{
		get
		{
			return m_urlDatePickerFrame;
		}
		set
		{
			m_urlDatePickerFrame = value;
		}
	}

	/// <summary>Sets or retrieves the URL of the control's ECMAScript (JScript, JavaScript) file.</summary>
	/// <returns>A string that represents the URL. </returns>
	[Bindable(false)]
	[Category("Links")]
	[DefaultValue("DatePicker.js")]
	public string DatePickerJavaScriptUrl
	{
		get
		{
			return m_urlDatePickerJavaScript;
		}
		set
		{
			m_urlDatePickerJavaScript = value;
		}
	}

	/// <summary>Sets or retrieves the cascading style sheet (CSS) class used for the control's description.</summary>
	/// <returns>A string that represents the name of the CSS class. </returns>
	[Bindable(false)]
	[Category("Appearance")]
	[DefaultValue("ms-formdescription")]
	public string CssClassDescription
	{
		get
		{
			return m_cssClassDescription;
		}
		set
		{
			m_cssClassDescription = value;
		}
	}

	/// <summary>Sets or retrieves the cascading style sheet (CSS) class used for the control's input text box.</summary>
	/// <returns>A string that represents the name of the CSS class.</returns>
	[Bindable(false)]
	[Category("Appearance")]
	[DefaultValue("ms-formbody")]
	public string CssClassTextBox
	{
		get
		{
			return m_cssClassTextBox;
		}
		set
		{
			m_cssClassTextBox = value;
		}
	}

	/// <summary>Sets or retrieves a value that indicates whether or not the user-entered content in the control passes validation.</summary>
	/// <returns>Returns true if the content passes validation; otherwise, false. The default is true.</returns>
	public bool IsValid
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_fIsValid;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			m_fIsValid = value;
		}
	}

	/// <summary>Sets or retrieves the error message text generated when control validation fails.</summary>
	/// <returns>A string that represents the error message text. </returns>
	public string ErrorMessage
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_errorMessage;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			m_errorMessage = value;
		}
	}

	/// <summary>Occurs when the date selected in the control changes.</summary>
	public event EventHandler DateChanged
	{
		add
		{
			base.Events.AddHandler(EventDateChanged, value);
		}
		remove
		{
			base.Events.RemoveHandler(EventDateChanged, value);
		}
	}

	/// <summary>Loads the posted content of the control, if it is different from the last posting.</summary>
	/// <returns>true if the posted content is different from the last posting; otherwise, false.</returns>
	/// <param name="postDataKey">The key identifier for the control, used to index the postCollection.</param>
	/// <param name="postCollection">A <see cref="T:" /><see cref="System.Collections.Specialized.NameValueCollection" /> object that contains value information indexed by control identifiers.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	bool IPostBackDataHandler.LoadPostData(string postDataKey, NameValueCollection postCollection)
	{
		return false;
	}

	/// <summary>Signals the server control to notify Windows SharePoint Services that the state of the control has changed.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IPostBackDataHandler.RaisePostDataChangedEvent()
	{
		OnDateChanged(EventArgs.Empty);
	}

	/// <summary>Raises an event when the control designer loads.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerLoad(EventArgs e)
	{
		OnLoad(e);
	}

	/// <summary>Raises an event after the control designer is loaded but prior to rendering.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerPreRender(EventArgs e)
	{
		EnsureChildControls();
		OnPreRender(e);
	}

	/// <summary>Raises an event when the date displayed in the control has changed.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected virtual void OnDateChanged(EventArgs e)
	{
		((EventHandler)base.Events[EventDateChanged])?.Invoke(this, e);
	}

	private bool ValidateDateTimeRange(DateTime dt)
	{
		EnsureErrorStrings();
		if (dt >= MinDate && (dt.Year < MaxDate.Year || (dt.Year == MaxDate.Year && (dt.Month < MaxDate.Month || (dt.Month == MaxDate.Month && dt.Day <= MaxDate.Day)))))
		{
			return true;
		}
		m_errorMessage = string.Format(CultureInfo.InvariantCulture, m_errorMessage_validatorRange, new object[2] { m_minDateString, m_maxDateString });
		return false;
	}

	private DateTime GetDateTimeFromTextBox()
	{
		if (m_dateOptions.ParseShortDate(m_dateTextBox.Text, out var selectedDate) && SPIntlCal.IsLocalDateValid(m_dateOptions.CalendarType, ref selectedDate, HijriAdjustment))
		{
			if (m_dateOptions.CalendarType != SPCalendarType.Gregorian)
			{
				int jDay = SPIntlCal.LocalToJulianDay(m_dateOptions.CalendarType, ref selectedDate, HijriAdjustment);
				SPIntlCal.JulianDayToLocal(SPCalendarType.Gregorian, jDay, ref selectedDate);
			}
			int hour = 0;
			int minute = 0;
			int result = 0;
			int result2 = 0;
			if (!DateOnly)
			{
				hour = m_hoursDropDown.SelectedIndex;
				minute = ((m_minutesDropDown.SelectedItem != null) ? int.Parse(m_minutesDropDown.SelectedItem.Value, CultureInfo.InvariantCulture) : 0);
				if (HonorSecondsAndMilliseconds)
				{
					if (!int.TryParse(m_secsTextBox.Text, NumberStyles.None, CultureInfo.InvariantCulture, out result))
					{
						result = 0;
					}
					if (!int.TryParse(m_msecsTextBox.Text, NumberStyles.None, CultureInfo.InvariantCulture, out result2))
					{
						result2 = 0;
					}
				}
			}
			DateTime dateTime = new DateTime(selectedDate.Year, selectedDate.Month, selectedDate.Day, hour, minute, result, result2, defaultCalendar);
			if (ValidateDateTimeRange(dateTime))
			{
				return dateTime;
			}
		}
		return DateTime.MaxValue;
	}

	private void ChangesByUser(object sender, EventArgs e)
	{
		if (m_bChangesByUserProccessed)
		{
			return;
		}
		if (IsDateEmpty && !RequireInput)
		{
			if (m_selectedDate == DateTime.MinValue)
			{
				m_bHasSelectedDate = false;
			}
			m_bChangesByUserProccessed = true;
			return;
		}
		EnsureDateOptions();
		DateTime dateTimeFromTextBox = GetDateTimeFromTextBox();
		if (dateTimeFromTextBox != DateTime.MaxValue)
		{
			dateTimeFromTextBox = GetSelectedDate(dateTimeFromTextBox);
			if (SelectedDate.Equals(dateTimeFromTextBox))
			{
				OnDateChanged(EventArgs.Empty);
			}
			SelectedDate = dateTimeFromTextBox;
			m_bDateValid = true;
		}
		else
		{
			EnsureErrorStrings();
			m_errorMessage = string.Format(CultureInfo.InvariantCulture, m_errorMessage_validatorRange, new object[2] { m_minDateString, m_maxDateString });
			SelectedDate = DateTime.MaxValue;
			m_bDateValid = false;
		}
		m_bChangesByUserProccessed = true;
	}

	/// <summary>Validates the control data.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Validate()
	{
		SetSelectedDate(validating: true);
		IsValid = m_bDateValid;
	}

	private void DropTimeZone()
	{
		m_timeZone = null;
		m_bTimeSpanInit = false;
	}

	private SPTimeZone GetTimeZone()
	{
		if (m_timeZone == null && m_bUseTimeZoneAdjustment)
		{
			if (TimeZoneID == -1)
			{
				m_timeZone = SPContext.GetContext(Context).RegionalSettings.TimeZone;
			}
			else
			{
				m_timeZone = new SPTimeZone((ushort)TimeZoneID);
			}
		}
		return m_timeZone;
	}

	private TimeSpan GetTimeSpanFromTimeZone()
	{
		if (m_bTimeSpanInit)
		{
			return m_timespan;
		}
		if (m_bUseTimeZoneAdjustment)
		{
			SPTimeZone timeZone = GetTimeZone();
			DateTime utcNow = DateTime.UtcNow;
			m_timespan = timeZone.UTCToLocalTime(utcNow).Subtract(utcNow);
			m_bTimeSpanInit = true;
		}
		else
		{
			m_timespan = new TimeSpan(0L);
			m_bTimeSpanInit = true;
		}
		return m_timespan;
	}

	private DateTime GetLocalDate()
	{
		if (m_bUseTimeZoneAdjustment)
		{
			SPTimeZone timeZone = GetTimeZone();
			return timeZone.UTCToLocalTime(SelectedDate);
		}
		return SelectedDate;
	}

	private DateTime GetSelectedDate(DateTime someLocalDate)
	{
		if (m_bUseTimeZoneAdjustment)
		{
			SPTimeZone timeZone = GetTimeZone();
			return timeZone.LocalTimeToUTC(someLocalDate);
		}
		return someLocalDate;
	}

	private string BuildQueryString()
	{
		string text = null;
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		stringWriter.Write("\"");
		SPHttpUtility.EcmaScriptStringLiteralEncode(m_urlDatePickerFrame, stringWriter);
		stringWriter.Write("?&amp;cal=");
		stringWriter.Write((int)Calendar);
		stringWriter.Write("&amp;lcid=");
		stringWriter.Write(LocaleId.ToString(CultureInfo.InvariantCulture));
		stringWriter.Write("&amp;langid=");
		stringWriter.Write(Thread.CurrentThread.CurrentUICulture.LCID);
		if (UseTimeZoneAdjustment)
		{
			stringWriter.Write("&amp;tz=");
			stringWriter.Write(GetTimeSpanFromTimeZone().ToString());
		}
		stringWriter.Write("&amp;ww=");
		stringWriter.Write(WorkWeek);
		stringWriter.Write("&amp;fdow=");
		stringWriter.Write((FirstDayOfWeek >= 0) ? FirstDayOfWeek : m_dateOptions.FirstDayOfWeek);
		stringWriter.Write("&amp;fwoy=");
		stringWriter.Write(FirstWeekOfYear);
		stringWriter.Write("&amp;hj=");
		stringWriter.Write(HijriAdjustment);
		stringWriter.Write("&amp;swn=");
		stringWriter.Write(ShowWeekNumber);
		stringWriter.Write("&amp;minjday=");
		stringWriter.Write(m_minJDay.ToString(CultureInfo.InvariantCulture));
		stringWriter.Write("&amp;maxjday=");
		stringWriter.Write(m_maxJDay.ToString(CultureInfo.InvariantCulture));
		stringWriter.Write("&amp;date=\"");
		return stringWriter.ToString();
	}

	private void EnsureDateOptions()
	{
		if (m_dateOptions == null)
		{
			m_dateOptions = new DateOptions(LocaleId.ToString(CultureInfo.InvariantCulture), Calendar, WorkWeek, (FirstDayOfWeek >= 0) ? FirstDayOfWeek.ToString(CultureInfo.InvariantCulture) : null, HijriAdjustment.ToString(CultureInfo.InvariantCulture), (TimeZoneID >= 0) ? GetTimeSpanFromTimeZone().ToString() : null, null);
		}
	}

	private string getUrlString(string strMember, string strFormat, string strData)
	{
		if (strMember == null && strFormat != null && strData != null)
		{
			return string.Format(strFormat, strData);
		}
		if (strMember != null)
		{
			return strMember;
		}
		return string.Empty;
	}

	/// <summary>Raises an event when the server control is initialized.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Page.Validators.Add(this);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
	}

	/// <summary>Raises an event after the control is loaded but before it renders.</summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> object that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(DateTimeControl), "_DATETIMECONTROLID_", "var g_strDateTimeControlIDs = new Array();");
		string text = null;
		text = ((!(Parent.Parent is DateTimeField)) ? ID : ("SP" + ((DateTimeField)Parent.Parent).Field.InternalName));
		SPPageContentManager.RegisterStartupScript(DeltaPage.FilterControl(this), typeof(DateTimeControl), ClientID, "g_strDateTimeControlIDs[\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(text) + "\"] = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(m_dateTextBox.ClientID) + "\";");
		EnsureErrorStrings();
		m_validatorRequired.Visible = IsRequiredField && !m_timeOnly;
		m_validatorRequired.EnableClientScript = IsRequiredField && !m_timeOnly;
		if (m_urlDatePickerJavaScript.Equals("/" + SPUtility.ContextLayoutsFolder + "/datepicker.js", StringComparison.OrdinalIgnoreCase))
		{
			ScriptLink.Register(this, Page, "datepicker.js", localizable: false, defer: false);
		}
		else
		{
			ScriptManager.RegisterClientScriptBlock(Page, typeof(DateTimeControl), "datepicker_js", "<script type=\"text/javascript\" src='" + SPHttpUtility.HtmlUrlAttributeEncode(m_urlDatePickerJavaScript) + "'></script>", addScriptTags: false);
		}
		m_validatorRequired.Enabled = m_enabled;
		m_dateTextBox.Enabled = m_enabled;
		if (m_dateTextBox.Enabled)
		{
			m_dateTextBox.ToolTip = m_ToolTip;
		}
		m_dateTextBox.Visible = !m_timeOnly;
		m_hoursDropDown.Enabled = m_enabled;
		m_minutesDropDown.Enabled = m_enabled;
		m_secsTextBox.Enabled = m_enabled;
		m_msecsTextBox.Enabled = m_enabled;
		m_secsTextBox.Visible = false;
		m_msecsTextBox.Visible = false;
		((IControlDesignerAccessor)m_hoursDropDown).GetDesignModeState()["EnableDesignTimeDataBinding"] = true;
		((IControlDesignerAccessor)m_minutesDropDown).GetDesignModeState()["EnableDesignTimeDataBinding"] = true;
		m_hoursDropDown.DataSource = m_dateOptions.GetHoursString(HoursMode24, hasMinutes: false);
		m_hoursDropDown.DataBind();
		if (SelectedDate != DateTime.MaxValue)
		{
			DateTime localDate = GetLocalDate();
			SimpleDate di = new SimpleDate(localDate.Year, localDate.Month, localDate.Day);
			if (m_dateOptions.CalendarType != SPCalendarType.Gregorian)
			{
				try
				{
					int jDay = SPIntlCal.LocalToJulianDay(SPCalendarType.Gregorian, ref di);
					SPIntlCal.JulianDayToLocal(m_dateOptions.CalendarType, jDay, ref di, HijriAdjustment);
				}
				catch (ArgumentException)
				{
					m_bHasSelectedDate = false;
				}
			}
			string text2 = string.Empty;
			try
			{
				if ((m_bHasSelectedDate && m_bDateValid) || m_timeOnly)
				{
					text2 = m_dateOptions.GetShortDateString(di);
				}
			}
			catch
			{
			}
			m_dateTextBox.Text = text2;
			if (m_bHasSelectedDate)
			{
				m_secsTextBox.Text = SelectedDate.Second.ToString(CultureInfo.InvariantCulture);
				m_msecsTextBox.Text = SelectedDate.Millisecond.ToString(CultureInfo.InvariantCulture);
			}
			else
			{
				m_secsTextBox.Text = "0";
				m_msecsTextBox.Text = "0";
			}
			m_hoursDropDown.SelectedIndex = ((m_bHasSelectedDate && m_bDateValid) ? localDate.Hour : 0);
			int num = 0;
			if (m_bHasSelectedDate && m_bDateValid)
			{
				if (localDate.Minute % 5 > 0)
				{
					num = 12;
					m_minutesExt.SetValue((localDate.Minute < 10) ? ("0" + localDate.Minute.ToString(CultureInfo.InvariantCulture)) : localDate.Minute.ToString(CultureInfo.InvariantCulture), num);
					m_minutes = m_minutesExt;
				}
				else
				{
					num = localDate.Minute / 5;
				}
			}
			m_minutesDropDown.DataSource = m_minutes;
			m_minutesDropDown.DataBind();
			m_minutesDropDown.SelectedIndex = num;
		}
		SimpleDate di2 = new SimpleDate(2005, 10, 22);
		if (m_dateOptions.CalendarType != SPCalendarType.Gregorian)
		{
			try
			{
				int jDay2 = SPIntlCal.LocalToJulianDay(SPCalendarType.Gregorian, ref di2);
				SPIntlCal.JulianDayToLocal(m_dateOptions.CalendarType, jDay2, ref di2, HijriAdjustment);
			}
			catch (ArgumentException)
			{
			}
		}
		m_dateTextBox.AutoPostBack = autoPostBack;
		if (!string.IsNullOrEmpty(OnValueChangeClientScript))
		{
			m_dateTextBox.Attributes.Add("onchange", OnValueChangeClientScript);
			m_dateTextBox.Attributes.Add("onvaluesetfrompicker", OnValueChangeClientScript);
		}
		m_dateTextBox.Attributes.Add("AutoPostBack", autoPostBack ? "1" : "0");
		base.OnPreRender(e);
	}

	/// <summary>Sends the content of the control to the specified <see cref="T:System.Web.UI.HtmlTextWriter" /> object, which writes the content that is rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the server control content. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (base.DesignMode && !base.ChildControlsCreated)
		{
			OnPreRender(EventArgs.Empty);
		}
		if (Page != null)
		{
			Page.VerifyRenderingInServerForm(this);
		}
		EnsureDateOptions();
		string format = "iframe id=\"{0}\" src=\"/" + SPUtility.ContextLayoutsFolder + "/images/blank.gif\" frameborder=\"0\" scrolling=\"no\" style=\"DISPLAY:none;POSITION:absolute; width:200px; Z-INDEX:101;\" title=\"{1}\"";
		string text = "a href=\"#\" onclick='clickDatePicker(\"{0}\", {1}, \"{2}\", event);return false;' ";
		if (TabIndex > 0)
		{
			object obj = text;
			text = string.Concat(obj, " tabindex=\"", TabIndex, "\"");
		}
		string format2 = "img id=\"{0}\" src=\"{1}\" border=\"0\" alt=\"{2}\"";
		string scriptLiteralToEncode = string.Empty;
		if (m_dateOptions.ParseShortDate(m_dateTextBox.Text, out var selectedDate) && SPIntlCal.IsLocalDateValid(m_dateOptions.CalendarType, ref selectedDate, HijriAdjustment))
		{
			scriptLiteralToEncode = m_dateOptions.GetISO8601DateString(selectedDate);
		}
		output.WriteLine("<table border=\"0\" cellpadding=\"0\" cellspacing=\"0\"><tr>");
		if (m_dateTextBox.Visible)
		{
			output.WriteLine("<td class=\"ms-dtinput\" >");
			output.WriteLine(string.Format(CultureInfo.InvariantCulture, "<label for=\"{0}\" style=\"display:none\">{1}</label>", new object[2]
			{
				m_dateTextBox.ClientID,
				SPHttpUtility.HtmlEncode(m_ToolTip + " " + m_dateTextBoxLabel)
			}));
			m_dateTextBox.RenderControl(output);
			output.WriteLine("</td>");
		}
		m_currentBrowser = Utility.GetBrowserType(Context);
		Control control;
		for (control = Parent; control != null; control = control.Parent)
		{
			if (control is XsltListViewWebPart xsltListViewWebPart)
			{
				if (!xsltListViewWebPart.AutoMode)
				{
					control = null;
				}
				break;
			}
		}
		if (!m_timeOnly && control == null)
		{
			output.WriteLine("<td class=\"ms-dtinput\" >");
			output.WriteFullBeginTag(string.Format(text, m_dateTextBox.ClientID, BuildQueryString(), SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode)));
			output.WriteFullBeginTag(string.Format(format2, m_dateTextBox.ClientID + m_datepickerImageID, SPHttpUtility.HtmlUrlAttributeEncode(getUrlString(m_calendarImageUrl, null, null)), SPHttpUtility.HtmlEncode(m_calendariconAltText)));
			output.WriteEndTag("img");
			output.WriteEndTag("a");
			output.WriteLine("</td>");
			output.WriteLine("<td>");
			output.WriteFullBeginTag(string.Format(format, m_dateTextBox.ClientID + m_datepickerFrameID, SPHttpUtility.HtmlEncode(m_calendariconAltText)));
			output.WriteEndTag("iframe");
			output.WriteLine("</td>");
		}
		if (!DateOnly)
		{
			output.WriteLine("<td class=\"ms-dttimeinput\" nowrap=\"nowrap\">");
			output.WriteLine(string.Format(CultureInfo.InvariantCulture, "<label for=\"{0}\" style=\"display:none\">{1}</label>", new object[2]
			{
				m_hoursDropDown.ClientID,
				SPHttpUtility.HtmlEncode(m_ToolTip + " " + m_hoursDropDownLabel)
			}));
			if (!m_hoursMode24)
			{
				m_hoursDropDown.Attributes["dir"] = m_PageDirection;
			}
			m_hoursDropDown.RenderControl(output);
			output.WriteLine("&nbsp;");
			output.WriteLine(string.Format(CultureInfo.InvariantCulture, "<label for=\"{0}\" style=\"display:none\">{1}</label>", new object[2]
			{
				m_minutesDropDown.ClientID,
				SPHttpUtility.HtmlEncode(m_ToolTip + " " + m_minutesDropDownLabel)
			}));
			if (!m_hoursMode24)
			{
				m_minutesDropDown.Attributes["dir"] = m_PageDirection;
			}
			m_minutesDropDown.RenderControl(output);
			output.WriteLine("</td>");
		}
		output.WriteLine("</tr></table>");
		if (!IsValid)
		{
			output.Write("<span id=\"" + ID + "ErrorMessage\" class=\"ms-formvalidation\">");
			if (m_errorMessage != null)
			{
				SPHttpUtility.HtmlEncode(ErrorMessage, output);
			}
			else
			{
				output.Write(string.Format(CultureInfo.InvariantCulture, SPHttpUtility.HtmlEncode(m_errorMessage_validatorRange), new object[2]
				{
					"<nobr>" + SPHttpUtility.HtmlEncode(m_minDateString) + "</nobr>",
					"<nobr>" + SPHttpUtility.HtmlEncode(m_maxDateString) + "</nobr>"
				}));
			}
			output.Write("</span><br/>");
		}
		if (IsRequiredField && !TimeOnly)
		{
			m_validatorRequired.RenderControl(output);
		}
	}

	private void SetSelectedDate(bool validating)
	{
		if (m_bChangesByUserProccessed)
		{
			return;
		}
		if (IsDateEmpty && (!RequireInput || !Enabled || !validating))
		{
			if (m_selectedDate == DateTime.MinValue)
			{
				m_bHasSelectedDate = false;
			}
		}
		else if (Page == null || Page.IsPostBack)
		{
			EnsureChildControls();
			EnsureDateOptions();
			DateTime dateTimeFromTextBox = GetDateTimeFromTextBox();
			if (dateTimeFromTextBox != DateTime.MaxValue)
			{
				SelectedDate = GetSelectedDate(dateTimeFromTextBox);
				m_bDateValid = true;
			}
			else
			{
				EnsureErrorStrings();
				m_errorMessage = string.Format(CultureInfo.InvariantCulture, m_errorMessage_validatorRange, new object[2] { m_minDateString, m_maxDateString });
				SelectedDate = DateTime.MaxValue;
				m_bDateValid = false;
			}
			m_bChangesByUserProccessed = true;
		}
	}

	internal DateTime GetSelectedTime()
	{
		EnsureChildControls();
		EnsureDateOptions();
		DateTime localDate = GetLocalDate();
		return new DateTime(localDate.Year, localDate.Month, localDate.Day, (m_hoursDropDown.SelectedIndex < 0) ? localDate.Hour : m_hoursDropDown.SelectedIndex, (m_minutesDropDown.SelectedIndex < 0) ? localDate.Minute : int.Parse(m_minutesDropDown.SelectedItem.Value, CultureInfo.InvariantCulture), 0, 0, defaultCalendar);
	}

	/// <summary>Clears the current selection in the control.</summary>
	public void ClearSelection()
	{
		EnsureChildControls();
		m_dateTextBox.Text = string.Empty;
		m_selectedDate = DateTime.MinValue;
		m_bHasSelectedDate = false;
	}

	/// <summary>Notifies the server control to create any child controls it contains in preparation for posting back or rendering.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Clear();
		m_dateTextBox = new TextBox();
		m_dateTextBox.ID = ID + "Date";
		m_dateTextBox.MaxLength = 45;
		m_dateTextBox.CssClass = CssClassTextBox;
		if (TabIndex > 0)
		{
			m_dateTextBox.TabIndex = TabIndex;
		}
		m_hoursDropDown = new DropDownList();
		m_hoursDropDown.ID = ID + "DateHours";
		if (TabIndex > 0)
		{
			m_hoursDropDown.TabIndex = TabIndex;
		}
		m_minutesDropDown = new DropDownList();
		m_minutesDropDown.ID = ID + "DateMinutes";
		if (TabIndex > 0)
		{
			m_minutesDropDown.TabIndex = TabIndex;
		}
		m_secsTextBox = new TextBox();
		m_secsTextBox.ID = ID + "Secs";
		m_msecsTextBox = new TextBox();
		m_msecsTextBox.ID = ID + "MSecs";
		Controls.Add(m_dateTextBox);
		Controls.Add(m_hoursDropDown);
		Controls.Add(m_minutesDropDown);
		Controls.Add(m_secsTextBox);
		Controls.Add(m_msecsTextBox);
		m_validatorRequired = new RequiredFieldValidator();
		m_validatorRequired.Display = ValidatorDisplay.Dynamic;
		m_validatorRequired.ErrorMessage = m_errorMessage_validatorRequired;
		m_validatorRequired.ControlToValidate = m_dateTextBox.ID;
		m_validatorRequired.Visible = IsRequiredField && !m_timeOnly;
		m_validatorRequired.EnableClientScript = IsRequiredField && !m_timeOnly;
		Controls.Add(m_validatorRequired);
		m_dateTextBox.TextChanged += ChangesByUser;
		m_hoursDropDown.SelectedIndexChanged += ChangesByUser;
		m_minutesDropDown.SelectedIndexChanged += ChangesByUser;
	}

	/// <summary>Sets input focus to the control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		EnsureChildControls();
		m_dateTextBox.Focus();
	}

	private void EnsureErrorStrings()
	{
		EnsureDateOptions();
		DateTime minDate = MinDate;
		DateTime maxDate = MaxDate;
		SPSharedDateUtils.ComputeMinMaxDateTime(ref minDate, ref maxDate, Calendar);
		MinDate = minDate;
		MaxDate = maxDate;
		m_minDateString = SPSharedDateUtils.ComputeDateRangeString(m_dateOptions, MinDate);
		m_maxDateString = SPSharedDateUtils.ComputeDateRangeString(m_dateOptions, MaxDate);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.DateTimeControl" /> class.</summary>
	public DateTimeControl()
	{
	}
}
