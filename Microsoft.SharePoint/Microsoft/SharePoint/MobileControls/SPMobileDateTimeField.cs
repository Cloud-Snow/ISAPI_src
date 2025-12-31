using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Applications.GroupBoard.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders on a mobile page a field for a date time value in a manner that is appropriate for the type of page, such as New, Edit, or Display.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileDateTimeField : SPMobileBaseTextField
{
	private SPMobileDateTimeFieldValidator m_FieldValidator;

	private SPMobileTimePicker m_TimePickerControl;

	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDateTimeField" /> control is rendering. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> that represents the field that is being rendered. </returns>
	protected virtual SPFieldDateTime DateTimeField => Field as SPFieldDateTime;

	/// <summary>Gets an object that defines the kind of calendar used by the <see cref="T:System.DateTime" /> value of the field that is rendered by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDateTimeField" />.</summary>
	/// <returns>A <see cref="T:System.Globalization.CultureInfo" /> that identifies the type of calendar in use, such as Gregorian or Hijri. </returns>
	public virtual CultureInfo CalendarCulture
	{
		get
		{
			if (RegionalSettings != null)
			{
				return SPMobileDateTimeCommon.GetCalendarCulture(RegionalSettings);
			}
			return null;
		}
	}

	/// <summary>Gets a <see cref="T:System.String" /> that defines the date and time format for the local culture.</summary>
	/// <returns>A <see cref="T:System.String" /> that defines the date and time format for the local culture.</returns>
	public virtual string DateFormatPattern
	{
		get
		{
			if (CalendarCulture == null)
			{
				return string.Empty;
			}
			DateTimeFormatInfo dateTimeFormat = CalendarCulture.DateTimeFormat;
			return SPMobileDateTimeCommon.GetDateFormatPattern(dateTimeFormat);
		}
	}

	/// <summary>Gets the value in the UI of the control. </summary>
	/// <returns>A <see cref="T:System.Object" />, specifically, a <see cref="T:System.DateTime" />, that represents the value of the field in the UI. If a user has changed this value but not saved the change, then it will not be the same as the actual value of the underlying <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> object that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDateTimeField" /> is rendering. <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.ItemFieldValue" /> represents the actual current value of the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> object.</returns>
	public override object Value
	{
		get
		{
			string text = TextBoxControl.Text;
			if (string.IsNullOrEmpty(text))
			{
				return null;
			}
			object obj = SPMobileDateTimeCommon.ParseNumbers(text, (int)RegionalSettings.LocaleId, CurrentCalendarType);
			if (obj is DateTime && TimePickerControl != null)
			{
				obj = ((DateTime)obj).AddHours(TimePickerControl.Hour);
				obj = ((DateTime)obj).AddMinutes(TimePickerControl.Minute);
			}
			return obj;
		}
	}

	/// <summary>Gets a value indicating whether the field is read only. </summary>
	/// <returns>true if the field is read only; otherwise, false. </returns>
	public override bool ReadOnly
	{
		get
		{
			SPRecurrenceEventType recurrenceEventType = SPMobileUtility.GetRecurrenceEventType(Item);
			if (recurrenceEventType == SPRecurrenceEventType.Event_Excp_Delete || recurrenceEventType == SPRecurrenceEventType.Event_Recurring || SPMobileUtility.NeedRecurrenceId(Item, SharePointContext))
			{
				return true;
			}
			return base.ReadOnly;
		}
	}

	/// <summary>Gets the validator control for the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldValidator" /> that verifies the value of the field.</returns>
	protected override SPMobileFieldValidator FieldValidatorControl
	{
		get
		{
			if (m_FieldValidator == null && !ReadOnly && (PageType == PAGETYPE.PAGE_NEWFORM || PageType == PAGETYPE.PAGE_EDITFORM))
			{
				m_FieldValidator = new SPMobileDateTimeFieldValidator();
				m_FieldValidator.FieldControl = this;
				m_FieldValidator.ControlToValidate = TextBoxControl.ID;
			}
			return m_FieldValidator;
		}
	}

	internal SPCalendarType CurrentCalendarType => SPMobileDateTimeCommon.GetCalendarType(DateTimeField);

	/// <summary>Gets a value that indicats whether the current list item refers to an all-day event. </summary>
	/// <returns>true if the current list item represents an all day event; otherwise, false. </returns>
	protected virtual bool AllDayEvent
	{
		get
		{
			string fieldName = "fAllDayEvent";
			if (SPMobileUtility.IsValidField(Item, fieldName))
			{
				CultureInfo invariantCulture = CultureInfo.InvariantCulture;
				return Convert.ToBoolean(ListItem[fieldName], invariantCulture);
			}
			return false;
		}
	}

	internal virtual SPMobileTimePicker TimePickerControl
	{
		get
		{
			if (m_TimePickerControl == null && DateTimeField.DisplayFormat == SPDateTimeFieldFormatType.DateTime && !AllDayEvent)
			{
				m_TimePickerControl = new SPMobileTimePicker();
				m_TimePickerControl.FieldControl = this;
				m_TimePickerControl.Field = Field as SPFieldDateTime;
				m_TimePickerControl.BreakAfter = false;
				m_TimePickerControl.PageType = PageType;
			}
			return m_TimePickerControl;
		}
	}

	/// <summary>Creates a control for rendering the field on a form for creating new items. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> that renders the field as a set of date and time selection controls on a New form.</returns>
	protected override MobileControl CreateControlForNew()
	{
		if (Field == null)
		{
			return null;
		}
		if (ReadOnly)
		{
			return CreateControlForDisplay();
		}
		if (!Page.IsPostBack)
		{
			object obj = ItemFieldValue;
			if (PageType == PAGETYPE.PAGE_NEWFORM)
			{
				if (SPRequestParameterUtility.HasParameter(HttpContext.Current.Request, "Date"))
				{
					obj = GroupBoardMobileUtility.GetCurrentDate();
				}
				if (Field.Id == SPBuiltInFieldId.EndDate && obj is DateTime && ItemFieldValue is DateTime)
				{
					DateTime dateTime = (DateTime)ItemFieldValue;
					DateTime dateTime2 = dateTime.AddHours(1.0);
					if (!dateTime.Date.Equals(dateTime2.Date))
					{
						obj = ((DateTime)obj).AddDays(1.0);
					}
				}
			}
			string text = SPMobileDateTimeCommon.FormatDate(obj, Web, dateOnly: true, CurrentCalendarType);
			string value = "#VALUE!";
			if (!string.IsNullOrEmpty(text) && !text.Equals(value) && obj is DateTime)
			{
				TextBoxControl.Text = SPMobileDateTimeCommon.FormatDateForEdit((DateTime)obj, RegionalSettings, CurrentCalendarType);
			}
			else if (TimePickerControl != null)
			{
				TimePickerControl.InvalidDateTime = true;
			}
		}
		TextBoxControl.Numeric = true;
		TextBoxControl.BreakAfter = true;
		string format = SPResource.GetString("MobileDateFormat");
		LabelControl.Text = string.Format(CalendarCulture, format, new object[1] { DateFormatPattern });
		LabelControl.BreakAfter = true;
		Panel panel = new Panel();
		panel.BreakAfter = BreakAfter;
		panel.Controls.Add(TextBoxControl);
		panel.Controls.Add(LabelControl);
		if (TimePickerControl != null)
		{
			TimePickerControl.HourBreakAfter = false;
			TimePickerControl.MinuteBreakAfter = false;
			panel.Controls.Add(TimePickerControl);
		}
		return panel;
	}

	/// <summary>Creates a control for rendering the field on an Edit item form. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> that renders the field on an Edit form.</returns>
	protected override MobileControl CreateControlForEdit()
	{
		MobileControl result = null;
		if (Item != null)
		{
			result = CreateControlForNew();
		}
		return result;
	}

	/// <summary>Creates a label control that has the value of the field as its text.</summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> that renders the value of the field as a label control.</returns>
	protected override MobileControl CreateControlAsLabel()
	{
		bool dateOnly = DateTimeField.DisplayFormat == SPDateTimeFieldFormatType.DateOnly;
		string text = SPMobileDateTimeCommon.FormatDate(ItemFieldValue, Web, dateOnly, CurrentCalendarType);
		LabelControl.Text = (NeedEllipsisRendering ? SPMobileUtility.GetEllipsisString(text, TextLengthLimit) : text);
		LabelControl.BreakAfter = BreakAfter;
		return LabelControl;
	}

	protected override MobileControl CreateControlForSimpleView()
	{
		bool dateOnly = DateTimeField.DisplayFormat == SPDateTimeFieldFormatType.DateOnly;
		string text = SPMobileDateTimeCommon.FormatDate(ItemFieldValue, Web, dateOnly, CurrentCalendarType);
		if (NeedEllipsisRendering)
		{
			text = GetEllipsisString(text);
		}
		if (string.IsNullOrEmpty(text))
		{
			text = SPResource.GetString("MobileListItemNoTitle");
		}
		string dispFormUrl = SPMobileUtility.GetDispFormUrl(View, Item, SharePointContext);
		LinkControl.Text = text;
		LinkControl.NavigateUrl = SPMobileUtility.TryAppendFilterQueryStringsFromCurrentUrl(dispFormUrl);
		return LinkControl;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileDateTimeField" /> class. </summary>
	public SPMobileDateTimeField()
	{
	}
}
