using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SPSJobScheduler : Control, INamingContainer
{
	public enum ScheduleType
	{
		None,
		Daily,
		Weekly,
		Monthly
	}

	internal enum WeekDay
	{
		Monday,
		Tuesday,
		Wednesday,
		Thursday,
		Friday,
		Saturday,
		Sunday
	}

	protected const short TABINDEDX_NOTINITIALIZED = -1;

	public const string ID_Enable = "Enable";

	protected const string ID_HourofDay = "Hour";

	protected const string ID_DayofMonth = "DayofMonth";

	protected const string ID_DaysofWeek = "DaysofWeek";

	protected const string ID_Daily = "Daily";

	protected const string ID_Weekly = "Weekly";

	protected const string ID_Monthly = "Monthly";

	private const string js_EnableChildControls = "EnableChildControls";

	protected InputFormCheckBox chkboxEnable;

	protected InputFormDropDownList drpHourofDay;

	protected InputFormRadioButton rbtnDaily;

	protected InputFormRadioButton rbtnWeekly;

	protected InputFormRadioButton rbtnMonthly;

	protected RadioButtonList rblDaysofWeek;

	protected InputFormDropDownList drpDayofmonth;

	protected InputFormCustomValidator vdtDOW;

	protected InputFormCustomValidator vdtScheduler;

	protected short m_TabIndex;

	protected bool m_fEnabled;

	internal UserProfileApplicationJob theJob;

	private bool m_fFirstLoad;

	private string m_GuidID = Guid.NewGuid().ToString().Replace('-', '_');

	public bool Enabled
	{
		get
		{
			return m_fEnabled;
		}
		set
		{
			m_fEnabled = value;
		}
	}

	public bool TaskEnable
	{
		get
		{
			EnsureChildControls();
			return chkboxEnable.Checked;
		}
		set
		{
			EnsureChildControls();
			chkboxEnable.Checked = value;
		}
	}

	public ScheduleType Type
	{
		get
		{
			EnsureChildControls();
			if (rbtnDaily.Checked)
			{
				return ScheduleType.Daily;
			}
			if (rbtnWeekly.Checked)
			{
				return ScheduleType.Weekly;
			}
			rbtnMonthly.Checked = true;
			return ScheduleType.Monthly;
		}
	}

	public string DaysofWeek
	{
		get
		{
			EnsureChildControls();
			return _GetSelectedDaysOfWeek();
		}
	}

	public int DayOfMonth
	{
		get
		{
			EnsureChildControls();
			return drpDayofmonth.SelectedIndex;
		}
	}

	public LocStringId EnableTextLocId
	{
		get
		{
			EnsureChildControls();
			return chkboxEnable.TextLocId;
		}
		set
		{
			EnsureChildControls();
			chkboxEnable.TextLocId = value;
		}
	}

	public string EnableText
	{
		get
		{
			EnsureChildControls();
			return chkboxEnable.Text;
		}
		set
		{
			EnsureChildControls();
			chkboxEnable.Text = value;
		}
	}

	public LocStringId AccessKeyLocId
	{
		get
		{
			EnsureChildControls();
			return chkboxEnable.AccessKeyLocId;
		}
		set
		{
			EnsureChildControls();
			chkboxEnable.AccessKeyLocId = value;
		}
	}

	public string AccessKey
	{
		get
		{
			EnsureChildControls();
			return chkboxEnable.AccessKey;
		}
		set
		{
			EnsureChildControls();
			chkboxEnable.AccessKey = value;
		}
	}

	public short TABINDEX
	{
		set
		{
			EnsureChildControls();
			m_TabIndex = value;
			_SetTabIndex();
		}
	}

	internal UserProfileApplicationJob Job
	{
		get
		{
			return theJob;
		}
		set
		{
			if (null == value)
			{
				throw new ArgumentNullException("Job");
			}
			theJob = value;
		}
	}

	public string EnableJavascript => "Enable_" + m_GuidID;

	public bool FirstLoad
	{
		get
		{
			return m_fFirstLoad;
		}
		set
		{
			m_fFirstLoad = value;
		}
	}

	public SPSJobScheduler()
	{
		m_TabIndex = -1;
		m_fEnabled = true;
	}

	internal SPSJobScheduler(UserProfileApplicationJob job)
		: this()
	{
		Job = job;
	}

	public void Run()
	{
		theJob.RunNow();
	}

	public void Save()
	{
		EnsureChildControls();
		try
		{
			using (ServerApplication.BeginSecurityContext())
			{
				theJob.IsDisabled = !chkboxEnable.Checked;
				if (chkboxEnable.Checked)
				{
					SPSchedule sPSchedule = null;
					if (rbtnDaily.Checked)
					{
						sPSchedule = ScheduledJobHelper.GetScheduleDaily(drpHourofDay.SelectedIndex);
					}
					else if (rbtnWeekly.Checked)
					{
						DayOfWeek dayOfWeek = DayOfWeek.Saturday;
						if (rblDaysofWeek.SelectedItem == null)
						{
							if (chkboxEnable.Checked)
							{
								vdtDOW.IsValid = false;
								vdtDOW.ErrorMessageLocId = LocStringId.ProfileAdmin_Schedule_DaysofWeekRequired_Text;
								throw new SchedulerInputException(StringResourceManager.GetString(LocStringId.ProfileAdmin_Schedule_DaysofWeekRequired_Text));
							}
						}
						else
						{
							dayOfWeek = (DayOfWeek)Convert.ToInt32(rblDaysofWeek.SelectedItem.Value, CultureInfo.InvariantCulture);
						}
						sPSchedule = ScheduledJobHelper.GetScheduleWeekly(dayOfWeek, drpHourofDay.SelectedIndex);
					}
					else
					{
						if (!rbtnMonthly.Checked)
						{
							vdtScheduler.ErrorMessageLocId = LocStringId.ProfileAdmin_Schedule_TypeNotSelected_Text;
							throw new Exception("Error: Schedule type not supported");
						}
						sPSchedule = ScheduledJobHelper.GetScheduleMonthly(checked(drpDayofmonth.SelectedIndex + 1), drpHourofDay.SelectedIndex);
					}
					theJob.Schedule = sPSchedule;
				}
				theJob.Update(ensure: true);
			}
		}
		catch (SchedulerInputException ex)
		{
			throw new SchedulerException(ex.Message, ex);
		}
		catch (Exception ex2)
		{
			vdtScheduler.IsValid = false;
			if (vdtScheduler.ErrorMessage == null || vdtScheduler.ErrorMessage.Length == 0)
			{
				vdtScheduler.ErrorMessageLocId = LocStringId.ProfileAdmin_Scheduler_Commit_Error_Text;
			}
			ULS.SendTraceTag(929640557u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPSJobScheduler.Save(): {0}.", ex2);
			throw new SchedulerException(ex2.Message, ex2);
		}
	}

	protected override void CreateChildControls()
	{
		checked
		{
			try
			{
				chkboxEnable = new InputFormCheckBox();
				chkboxEnable.IndentedControl = false;
				chkboxEnable.TextLocId = LocStringId.ProfileAdmin_Schedule_DefaultEnable_Label_Text;
				if (-1 != m_TabIndex)
				{
					chkboxEnable.TabIndex = (short)(m_TabIndex + 1);
				}
				chkboxEnable.ID = "Enable";
				drpHourofDay = new InputFormDropDownList();
				drpHourofDay.ID = "Hour";
				drpHourofDay.LabelTextLocId = LocStringId.AudienceSchedule_StartAt_Text;
				if (-1 != m_TabIndex)
				{
					drpHourofDay.TabIndex = (short)(m_TabIndex + 2);
				}
				drpHourofDay.IndentedControl = false;
				SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
				DateTime date = contextWeb.RegionalSettings.TimeZone.LocalTimeToUTC(DateTime.Today);
				for (int i = 0; i < 24; i++)
				{
					ListItem item = new ListItem(SPHttpUtility.HtmlEncode(SPUtility.FormatDate(contextWeb, date, SPDateFormat.TimeOnly)), HttpEncodingUtility.HtmlAttributeEncode(i.ToString(NumberFormatInfo.CurrentInfo)));
					drpHourofDay.Items.Add(item);
					date = date.AddHours(1.0);
				}
				rbtnDaily = new InputFormRadioButton();
				rbtnDaily.ID = "Daily";
				rbtnDaily.TextLocId = LocStringId.AudienceSchedule_Day_Text;
				if (-1 != m_TabIndex)
				{
					rbtnDaily.TabIndex = (short)(m_TabIndex + 3);
				}
				rbtnDaily.IndentedControl = false;
				rbtnDaily.SpacerRowEnabled = false;
				rbtnDaily.GroupName = "Type_" + UniqueID;
				rbtnWeekly = new InputFormRadioButton();
				rbtnWeekly.ID = "Weekly";
				rbtnWeekly.TextLocId = LocStringId.AudienceSchedule_Week_Text;
				if (-1 != m_TabIndex)
				{
					rbtnWeekly.TabIndex = (short)(m_TabIndex + 4);
				}
				rbtnWeekly.IndentedControl = false;
				rbtnWeekly.SpacerRowEnabled = false;
				rbtnWeekly.GroupName = "Type_" + UniqueID;
				rbtnMonthly = new InputFormRadioButton();
				rbtnMonthly.ID = "Monthly";
				rbtnMonthly.TextLocId = LocStringId.AudienceSchedule_Month_Text;
				if (-1 != m_TabIndex)
				{
					rbtnMonthly.TabIndex = (short)(m_TabIndex + 6);
				}
				rbtnMonthly.IndentedControl = false;
				rbtnMonthly.SpacerRowEnabled = false;
				rbtnMonthly.GroupName = "Type_" + UniqueID;
				rblDaysofWeek = new InputFormRadioButtonList();
				rblDaysofWeek.ID = "DaysofWeek";
				if (-1 != m_TabIndex)
				{
					rblDaysofWeek.TabIndex = (short)(m_TabIndex + 5);
				}
				rblDaysofWeek.RepeatDirection = RepeatDirection.Vertical;
				rblDaysofWeek.RepeatColumns = 2;
				rblDaysofWeek.RepeatLayout = RepeatLayout.Table;
				for (int j = 0; j < 7; j++)
				{
					ListItem listItem = new ListItem();
					unchecked
					{
						listItem.Text = StringResourceManager.GetString((LocStringId)checked(2957 + j));
						listItem.Value = (checked(j + 1) % 7).ToString(CultureInfo.InvariantCulture);
						rblDaysofWeek.Items.Add(listItem);
					}
				}
				drpDayofmonth = new InputFormDropDownList();
				drpDayofmonth.ID = "DayofMonth";
				drpDayofmonth.Width = Unit.Pixel(60);
				drpDayofmonth.ToolTip = StringResourceManager.GetString(LocStringId.AudienceSchedule_Month_Text);
				if (-1 != m_TabIndex)
				{
					drpDayofmonth.TabIndex = (short)(m_TabIndex + 7);
				}
				for (int k = 1; k <= 31; k++)
				{
					ListItem item2 = new ListItem(k.ToString(NumberFormatInfo.CurrentInfo));
					drpDayofmonth.Items.Add(item2);
				}
				vdtDOW = new InputFormCustomValidator();
				vdtScheduler = new InputFormCustomValidator();
				Controls.Add(vdtScheduler);
				Controls.Add(chkboxEnable);
				Controls.Add(drpHourofDay);
				Controls.Add(rbtnDaily);
				Controls.Add(rbtnWeekly);
				Controls.Add(rblDaysofWeek);
				Controls.Add(vdtDOW);
				Controls.Add(rbtnMonthly);
				Controls.Add(drpDayofmonth);
			}
			catch (Exception ex)
			{
				vdtScheduler.IsValid = false;
				vdtScheduler.ErrorMessageLocId = LocStringId.ProfileAdmin_Scheduler_Render_Error_Text;
				ULS.SendTraceTag(929640558u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPSJobScheduler.CreateChildControls(): {0}.", ex);
				throw new SchedulerException(ex.Message, ex);
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		string text = "new Array('" + SPHttpUtility.EcmaScriptStringLiteralEncode(chkboxEnable.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(drpHourofDay.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtnDaily.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtnWeekly.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(rbtnMonthly.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(rblDaysofWeek.ClientID) + "', '" + SPHttpUtility.EcmaScriptStringLiteralEncode(drpDayofmonth.ClientID) + "')";
		chkboxEnable.Attributes.Add("onclick", "javascript:EnableChildControls(" + text + ")");
		rbtnDaily.Attributes.Add("onclick", "javascript:EnableChildControls(" + text + ")");
		rbtnWeekly.Attributes.Add("onclick", "javascript:EnableChildControls(" + text + ")");
		rbtnMonthly.Attributes.Add("onclick", "javascript:EnableChildControls(" + text + ")");
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "EnableChildControls"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "EnableChildControls", _js_EnableChildControls());
		}
		string key = "__" + EnableJavascript;
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, key))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), key, _js_Enable(text));
		}
		string key2 = "Init_EnableChildControls_" + ID;
		if (!SPPageContentManager.IsStartupScriptRegistered(Page, key2))
		{
			SPPageContentManager.RegisterStartupScript(Page, GetType(), key2, _js_InitControlStatus(text));
		}
		base.OnPreRender(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			if (FirstLoad || !Page.IsPostBack || Page.IsCrossPagePostBack)
			{
				using (ServerApplication.BeginSecurityContext())
				{
					_LoadSchedule();
				}
			}
			base.OnLoad(e);
		}
		catch (Exception ex)
		{
			vdtScheduler.IsValid = false;
			vdtScheduler.ErrorMessageLocId = LocStringId.ProfileAdmin_Scheduler_Render_Error_Text;
			ULS.SendTraceTag(929640559u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPSJobScheduler.OnLoad(): {0}.", ex);
		}
	}

	private string _GetSelectedDaysOfWeek()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (ListItem item in rblDaysofWeek.Items)
		{
			if (item.Selected)
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(",");
				}
				stringBuilder.Append(item.Value);
			}
		}
		return stringBuilder.ToString();
	}

	private void _SetDefaultValue()
	{
		rbtnWeekly.Checked = true;
		rblDaysofWeek.Items[5].Selected = true;
		chkboxEnable.Checked = false;
		drpHourofDay.SelectedIndex = 22;
	}

	private void _LoadSchedule()
	{
		if (Job.Schedule is SPMonthlySchedule)
		{
			rbtnDaily.Checked = false;
			rbtnWeekly.Checked = false;
			rbtnMonthly.Checked = true;
			SPMonthlySchedule sPMonthlySchedule = Job.Schedule as SPMonthlySchedule;
			DateTime dateTimeForSchedule = ScheduledJobHelper.GetDateTimeForSchedule(sPMonthlySchedule.BeginDay, sPMonthlySchedule.BeginHour);
			drpHourofDay.SelectedIndex = dateTimeForSchedule.Hour;
			drpDayofmonth.SelectedIndex = checked(dateTimeForSchedule.Day - 1);
		}
		else if (Job.Schedule is SPWeeklySchedule)
		{
			rbtnDaily.Checked = false;
			rbtnWeekly.Checked = true;
			rbtnMonthly.Checked = false;
			SPWeeklySchedule sPWeeklySchedule = Job.Schedule as SPWeeklySchedule;
			DateTime dateTimeForSchedule2 = ScheduledJobHelper.GetDateTimeForSchedule(sPWeeklySchedule.BeginDayOfWeek, sPWeeklySchedule.BeginHour);
			drpHourofDay.SelectedIndex = dateTimeForSchedule2.Hour;
			rblDaysofWeek.SelectedIndex = (int)checked(dateTimeForSchedule2.DayOfWeek + 6) % 7;
		}
		else if (Job.Schedule is SPDailySchedule)
		{
			rbtnDaily.Checked = true;
			rbtnWeekly.Checked = false;
			rbtnMonthly.Checked = false;
			SPDailySchedule sPDailySchedule = Job.Schedule as SPDailySchedule;
			DateTime dateTimeForSchedule3 = ScheduledJobHelper.GetDateTimeForSchedule(sPDailySchedule.BeginHour);
			drpHourofDay.SelectedIndex = dateTimeForSchedule3.Hour;
		}
		else
		{
			_SetDefaultValue();
		}
		chkboxEnable.Checked = !Job.IsDisabled;
	}

	private void _SetTabIndex()
	{
		checked
		{
			if (-1 != m_TabIndex)
			{
				chkboxEnable.TabIndex = (short)(m_TabIndex + 1);
				drpHourofDay.TabIndex = (short)(m_TabIndex + 2);
				rbtnDaily.TabIndex = (short)(m_TabIndex + 3);
				rbtnWeekly.TabIndex = (short)(m_TabIndex + 4);
				rblDaysofWeek.TabIndex = (short)(m_TabIndex + 5);
				rbtnMonthly.TabIndex = (short)(m_TabIndex + 6);
				drpDayofmonth.TabIndex = (short)(m_TabIndex + 7);
			}
		}
	}

	private static string _js_EnableChildControls()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                    function EnableChildControls(IDs)\r\n                    {\r\n                        Enable = document.getElementById(IDs[0]);\r\n                        Hour = document.getElementById(IDs[1]);\r\n                        Daily = document.getElementById(IDs[2]);\r\n                        Weekly = document.getElementById(IDs[3]);\r\n                        Monthly = document.getElementById(IDs[4]);\r\n                        DaysofWeek = document.getElementById(IDs[5]);\r\n                        DayofMonth = document.getElementById(IDs[6]);                        \r\n                        if (!Enable.disabled)    \r\n                        {\r\n                            fScheduleEnabled = Enable.checked;\r\n                            fWeeklyChecked = Weekly.checked;\r\n                            fMonthlyChecked = Monthly.checked;\r\n                            Hour.disabled = !fScheduleEnabled;\r\n                            Daily.disabled = !fScheduleEnabled;\r\n                            Weekly.disabled = !fScheduleEnabled;\r\n                            Monthly.disabled = !fScheduleEnabled;\r\n                            for(var i=0; i<7; i++)\r\n                            {\r\n                                objItem = document.getElementById(IDs[5] + '_' + i);\r\n                                if (objItem != null)\r\n                                    objItem.disabled = !(fScheduleEnabled & fWeeklyChecked);\r\n                            }\r\n                            DayofMonth.disabled = !(fScheduleEnabled & fMonthlyChecked);\r\n                        }\r\n                    }\r\n                ");
		return stringBuilder.ToString();
	}

	private string _js_Enable(string strIDArrays)
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                    function " + EnableJavascript + "(IsEnabled)\r\n                    {\r\n                        var IDs = " + strIDArrays + ";\r\n                        \r\n                        Enable = document.getElementById(IDs[0]);\r\n                        if (!IsEnabled)\r\n                        {\r\n                            Enable.checked = false;\r\n                            EnableChildControls(IDs);\r\n                        }\r\n                            \r\n                        Enable.disabled = !IsEnabled;\r\n                    }\r\n                ");
		return stringBuilder.ToString();
	}

	private static string _js_InitControlStatus(string id)
	{
		StringBuilder stringBuilder = new StringBuilder(256);
		stringBuilder.Append("EnableChildControls(" + id + ");\r\n            ");
		return stringBuilder.ToString();
	}
}
