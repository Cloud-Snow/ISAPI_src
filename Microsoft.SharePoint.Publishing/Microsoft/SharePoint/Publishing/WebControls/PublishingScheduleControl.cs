using System;
using System.Drawing;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the control used to edit the ScheduledItem.StartDate or ScheduledItem.EndDate property of a ScheduledItem object.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxBitmap(typeof(Calendar))]
public class PublishingScheduleControl : TemplateBasedControl
{
	internal const string InputFormToggle = "\r\n                function InputFormToggle(obj, disabledStatus)\r\n                {\r\n                    try\r\n                    {\r\n                        if (obj.setAttribute)\r\n                            obj.setAttribute('disabled', disabledStatus);\r\n                        if (!disabledStatus && obj.removeAttribute)\r\n                            obj.removeAttribute('disabled');\r\n                    } catch(e) { }\r\n                    var objChildren = obj.childNodes;\r\n                    for(var i=0; objChildren.length > i; i++)\r\n                    {\r\n                        InputFormToggle(objChildren.item(i), disabledStatus);\r\n                    }\r\n                }\r\n                function InputFormToggleChildren(obj, disabledStatus)\r\n                {\r\n                    var objChildren = obj.childNodes;\r\n                    for(var i=0; i < objChildren.length; i++)\r\n                    {\r\n                        InputFormToggle(objChildren.item(i), disabledStatus);\r\n                    }\r\n                }";

	/// <summary>Specifies starting the appropriate action immediately on radio button selection. </summary>
	protected RadioButton startImmediateRadioButton;

	/// <summary>Specifies start on following radio button on this date.</summary>
	protected RadioButton startOnFollowingRadioButton;

	/// <summary>Specifies the radio button indicating the start date.</summary>
	protected Control startOnFollowingRadioButtonChild;

	private bool useAsEndDate;

	/// <summary>Specifies the date time picker for start date.</summary>
	protected DateTimeControl dateTimeControl;

	/// <summary>Gets the default template name for this control.</summary>
	protected override string DefaultTemplateName
	{
		get
		{
			if (!UseAsEndDate)
			{
				return "PublishingScheduleStartDateField";
			}
			return "PublishingScheduleEndDateField";
		}
	}

	private DateTime SpecialDate
	{
		get
		{
			if (!UseAsEndDate)
			{
				return ScheduledItem.ImmediateDate;
			}
			return ScheduledItem.NeverEndDate;
		}
	}

	/// <summary>Gets and sets whether this control should be used to edit a ScheduledItem.EndDate object. (It can also be used to edit a ScheduledItem.StartDate object.)</summary>
	public bool UseAsEndDate
	{
		get
		{
			return useAsEndDate;
		}
		set
		{
			useAsEndDate = value;
		}
	}

	/// <summary>Get and sets the <paramref name="DateTime" /> value for this control.</summary>
	public DateTime Value
	{
		get
		{
			EnsureChildControls();
			if (startImmediateRadioButton.Checked)
			{
				dateTimeControl.ClearSelection();
				return SpecialDate;
			}
			return dateTimeControl.SelectedDate;
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			EnsureChildControls();
			DateTime selectedDate = value;
			if (selectedDate.CompareTo(SpecialDate) == 0)
			{
				startImmediateRadioButton.Checked = true;
				dateTimeControl.Enabled = false;
			}
			else
			{
				startOnFollowingRadioButton.Checked = true;
				dateTimeControl.SelectedDate = selectedDate;
			}
		}
	}

	/// <summary>Gets a value that indicates whether the <paramref name="Immediate" /> or <paramref name="Never" /> date has been selected for the ScheduledItem.StartDate property or ScheduledItem.EndDate property, respectively.</summary>
	public bool IsSpecialDateSelected => startImmediateRadioButton.Checked;

	internal PublishingScheduleControl()
	{
	}

	/// <summary>Overrides the TemplateBasedControl.Focus method to set focus appropriately for this control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		EnsureChildControls();
		startImmediateRadioButton.Focus();
	}

	/// <summary>Creates the hierarchical child controls to be rendered.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		startImmediateRadioButton = TemplateContainer.FindControl("startTokenRadioButton") as RadioButton;
		startImmediateRadioButton.Checked = true;
		startOnFollowingRadioButton = TemplateContainer.FindControl("startOnFollowingRadioButton") as RadioButton;
		dateTimeControl = TemplateContainer.FindControl("startDateTimeControl") as DateTimeControl;
		startOnFollowingRadioButtonChild = TemplateContainer.FindControl("startOnFollowingRadioButton_Child");
		SPContext context = SPContext.GetContext(Context);
		InitializeCalendarControl(context, dateTimeControl, UseAsEndDate);
	}

	protected override void OnLoad(EventArgs e)
	{
		if (dateTimeControl != null && startOnFollowingRadioButton != null)
		{
			dateTimeControl.Enabled = startOnFollowingRadioButton.Checked;
		}
		base.OnLoad(e);
	}

	/// <summary>Raises the PreRender event that occurs immediately before the component is rendered to its containing page.</summary>
	/// <param name="e">A System.EventArgs object that contains the information about the event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (!startImmediateRadioButton.Checked && !startOnFollowingRadioButton.Checked)
		{
			startImmediateRadioButton.Checked = true;
		}
		if (base.RenderContext.FormContext.FormMode != SPControlMode.Display)
		{
			if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "__INPUT_FORM_TOGGLE__"))
			{
				SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "__INPUT_FORM_TOGGLE__", "\r\n                function InputFormToggle(obj, disabledStatus)\r\n                {\r\n                    try\r\n                    {\r\n                        if (obj.setAttribute)\r\n                            obj.setAttribute('disabled', disabledStatus);\r\n                        if (!disabledStatus && obj.removeAttribute)\r\n                            obj.removeAttribute('disabled');\r\n                    } catch(e) { }\r\n                    var objChildren = obj.childNodes;\r\n                    for(var i=0; objChildren.length > i; i++)\r\n                    {\r\n                        InputFormToggle(objChildren.item(i), disabledStatus);\r\n                    }\r\n                }\r\n                function InputFormToggleChildren(obj, disabledStatus)\r\n                {\r\n                    var objChildren = obj.childNodes;\r\n                    for(var i=0; i < objChildren.length; i++)\r\n                    {\r\n                        InputFormToggle(objChildren.item(i), disabledStatus);\r\n                    }\r\n                }");
			}
			string key = "__INIT_SCHEDULE_CONTROL" + startOnFollowingRadioButtonChild.ClientID;
			SPPageContentManager.RegisterStartupScript(Page, GetType(), key, "InputFormToggleChildren(document.getElementById('" + startOnFollowingRadioButtonChild.ClientID + "'), document.getElementById('" + startImmediateRadioButton.ClientID + "').checked);");
			if (!startImmediateRadioButton.AutoPostBack)
			{
				startImmediateRadioButton.Attributes.Add("onclick", "javascript:InputFormToggleChildren(document.getElementById('" + startOnFollowingRadioButtonChild.ClientID + "'), document.getElementById('" + startImmediateRadioButton.ClientID + "').checked);");
			}
			if (!startOnFollowingRadioButton.AutoPostBack)
			{
				startOnFollowingRadioButton.Attributes.Add("onclick", "javascript:InputFormToggleChildren(document.getElementById('" + startOnFollowingRadioButtonChild.ClientID + "'), !document.getElementById('" + startOnFollowingRadioButton.ClientID + "').checked);");
			}
		}
		base.OnPreRender(e);
	}

	internal static void InitializeCalendarControl(SPContext context, DateTimeControl dateTime, bool useAsEndDate)
	{
		CommonUtilities.InitializeDatePickerControl(context, dateTime, dateOnly: false, isRequiredField: false, useAsEndDate, useTimeZoneAdjustment: false);
		dateTime.Visible = true;
	}
}
