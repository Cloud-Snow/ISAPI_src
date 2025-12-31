using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditScheduleControl : UserControl
{
	internal const string DailyScheduleLabel = "daily";

	internal const string WeeklyScheduleLabel = "weekly";

	internal const string MonthlyScheduleLabel = "monthly";

	internal const string CheckBoxCheckedLabel = "checked";

	protected PageLevelError pageLevelError;

	protected InputFormDynamicSection dailyIntervalValidator;

	protected InputFormDynamicSection dailyTaskIntervalValidator;

	protected InputFormDynamicSection dailyTaskDurationValidator;

	protected InputFormDynamicSection weeklyIntervalValidator;

	protected InputFormDynamicSection weeklyTaskIntervalValidator;

	protected InputFormDynamicSection weeklyTaskDurationValidator;

	protected InputFormDynamicSection weeklyDayValidator;

	protected InputFormDynamicSection monthlyMonthValidator;

	protected InputFormDynamicSection monthlyTaskIntervalValidator;

	protected InputFormDynamicSection monthlyTaskDurationValidator;

	protected InputFormRadioButton scheduleDaily;

	protected InputFormRadioButton scheduleWeekly;

	protected InputFormRadioButton scheduleMonthly;

	protected TextBoxLoc dailyIntervalText;

	protected InputFormDropDownList dailyStartTimeList;

	protected InputFormCheckBox dailyRepeatTaskCheck;

	protected TextBoxLoc dailyTaskIntervalText;

	protected TextBoxLoc dailyTaskDurationText;

	protected InputFormCustomValidator dailyValidator;

	protected TextBoxLoc weeklyIntervalText;

	protected CheckBoxLoc weeklyDayMonday;

	protected CheckBoxLoc weeklyDayTuesday;

	protected CheckBoxLoc weeklyDayWednesday;

	protected CheckBoxLoc weeklyDayThursday;

	protected CheckBoxLoc weeklyDayFriday;

	protected CheckBoxLoc weeklyDaySaturday;

	protected CheckBoxLoc weeklyDaySunday;

	protected InputFormDropDownList weeklyStartTimeList;

	protected InputFormCheckBox weeklyRepeatTaskCheck;

	protected TextBoxLoc weeklyTaskIntervalText;

	protected TextBoxLoc weeklyTaskDurationText;

	protected InputFormDropDownList monthlyDayList;

	protected CheckBoxLoc monthlyJanuaryCheck;

	protected CheckBoxLoc monthlyFebruaryCheck;

	protected CheckBoxLoc monthlyMarchCheck;

	protected CheckBoxLoc monthlyAprilCheck;

	protected CheckBoxLoc monthlyMayCheck;

	protected CheckBoxLoc monthlyJuneCheck;

	protected CheckBoxLoc monthlyJulyCheck;

	protected CheckBoxLoc monthlyAugustCheck;

	protected CheckBoxLoc monthlySeptemberCheck;

	protected CheckBoxLoc monthlyOctoberCheck;

	protected CheckBoxLoc monthlyNovemberCheck;

	protected CheckBoxLoc monthlyDecemberCheck;

	protected InputFormDropDownList monthlyStartTimeList;

	protected InputFormCheckBox monthlyRepeatTaskCheck;

	protected TextBoxLoc monthlyTaskIntervalText;

	protected TextBoxLoc monthlyTaskDurationText;

	private SearchServiceApplication searchApp;

	private SearchUserControlMode userControlMode;

	internal SearchServiceApplication SearchApp
	{
		get
		{
			return searchApp;
		}
		set
		{
			searchApp = value;
		}
	}

	public SearchUserControlMode UserControlMode
	{
		get
		{
			return userControlMode;
		}
		set
		{
			userControlMode = value;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		RegisterScripts();
		if (base.IsPostBack)
		{
			return;
		}
		scheduleDaily.Focus();
		SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
		DateOptions dateOptions = new DateOptions(web.Locale.LCID.ToString(CultureInfo.InvariantCulture), (SPCalendarType)web.RegionalSettings.CalendarType, null, null, null, null, null);
		dailyStartTimeList.DataSource = dateOptions.GetHoursString(web.RegionalSettings.Time24, hasMinutes: true);
		dailyStartTimeList.DataBind();
		weeklyStartTimeList.DataSource = dateOptions.GetHoursString(web.RegionalSettings.Time24, hasMinutes: true);
		weeklyStartTimeList.DataBind();
		monthlyStartTimeList.DataSource = dateOptions.GetHoursString(web.RegionalSettings.Time24, hasMinutes: true);
		monthlyStartTimeList.DataBind();
		for (int i = 1; i < 32; i++)
		{
			monthlyDayList.Items.Add(i.ToString(NumberFormatInfo.CurrentInfo));
		}
		if (base.Request.QueryString["scheduleDescription"] != null)
		{
			string desc = base.Request.QueryString["scheduleDescription"];
			Schedule schedule = FindSchedule(desc);
			if (schedule == null)
			{
				pageLevelError.ErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditSchedule_DoesNotExist_Error);
			}
			else if (schedule is DailySchedule)
			{
				DailySchedule dailySchedule = schedule as DailySchedule;
				scheduleDaily.Checked = true;
				dailyIntervalText.Text = dailySchedule.DaysInterval.ToString(NumberFormatInfo.CurrentInfo);
				dailyStartTimeList.SelectedIndex = schedule.StartHour;
				if (dailySchedule.RepeatInterval == 0 && dailySchedule.RepeatDuration == 0)
				{
					dailyRepeatTaskCheck.Checked = false;
					dailyTaskIntervalText.Text = "5";
					dailyTaskDurationText.Text = "1440";
				}
				else
				{
					dailyRepeatTaskCheck.Checked = true;
					dailyTaskIntervalText.Text = dailySchedule.RepeatInterval.ToString(NumberFormatInfo.CurrentInfo);
					dailyTaskDurationText.Text = dailySchedule.RepeatDuration.ToString(NumberFormatInfo.CurrentInfo);
				}
			}
			else if (schedule is WeeklySchedule)
			{
				WeeklySchedule weeklySchedule = schedule as WeeklySchedule;
				scheduleWeekly.Checked = true;
				weeklyIntervalText.Text = weeklySchedule.WeeksInterval.ToString(NumberFormatInfo.CurrentInfo);
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Monday) != 0)
				{
					weeklyDayMonday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Tuesday) != 0)
				{
					weeklyDayTuesday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Wednesday) != 0)
				{
					weeklyDayWednesday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Thursday) != 0)
				{
					weeklyDayThursday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Friday) != 0)
				{
					weeklyDayFriday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Saturday) != 0)
				{
					weeklyDaySaturday.Checked = true;
				}
				if ((weeklySchedule.DaysOfWeek & DaysOfWeek.Sunday) != 0)
				{
					weeklyDaySunday.Checked = true;
				}
				weeklyStartTimeList.SelectedIndex = schedule.StartHour;
				if (weeklySchedule.RepeatInterval == 0 && weeklySchedule.RepeatDuration == 0)
				{
					weeklyRepeatTaskCheck.Checked = false;
					weeklyTaskIntervalText.Text = "5";
					weeklyTaskDurationText.Text = "1440";
				}
				else
				{
					weeklyRepeatTaskCheck.Checked = true;
					weeklyTaskIntervalText.Text = weeklySchedule.RepeatInterval.ToString(NumberFormatInfo.CurrentInfo);
					weeklyTaskDurationText.Text = weeklySchedule.RepeatDuration.ToString(NumberFormatInfo.CurrentInfo);
				}
			}
			else if (schedule is MonthlyDateSchedule)
			{
				MonthlyDateSchedule monthlyDateSchedule = schedule as MonthlyDateSchedule;
				scheduleMonthly.Checked = true;
				monthlyDayList.SelectedIndex = (int)Math.Log((double)monthlyDateSchedule.DaysOfMonth, 2.0);
				monthlyJanuaryCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.January) > (MonthsOfYear)0;
				monthlyFebruaryCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.February) > (MonthsOfYear)0;
				monthlyMarchCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.March) > (MonthsOfYear)0;
				monthlyAprilCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.April) > (MonthsOfYear)0;
				monthlyMayCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.May) > (MonthsOfYear)0;
				monthlyJuneCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.June) > (MonthsOfYear)0;
				monthlyJulyCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.July) > (MonthsOfYear)0;
				monthlyAugustCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.August) > (MonthsOfYear)0;
				monthlySeptemberCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.September) > (MonthsOfYear)0;
				monthlyOctoberCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.October) > (MonthsOfYear)0;
				monthlyNovemberCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.November) > (MonthsOfYear)0;
				monthlyDecemberCheck.Checked = (monthlyDateSchedule.MonthsOfYear & MonthsOfYear.December) > (MonthsOfYear)0;
				monthlyStartTimeList.SelectedIndex = schedule.StartHour;
				if (monthlyDateSchedule.RepeatInterval == 0 && monthlyDateSchedule.RepeatDuration == 0)
				{
					monthlyRepeatTaskCheck.Checked = false;
					monthlyTaskIntervalText.Text = "5";
					monthlyTaskDurationText.Text = "1440";
				}
				else
				{
					monthlyRepeatTaskCheck.Checked = true;
					monthlyTaskIntervalText.Text = monthlyDateSchedule.RepeatInterval.ToString(NumberFormatInfo.CurrentInfo);
					monthlyTaskDurationText.Text = monthlyDateSchedule.RepeatDuration.ToString(NumberFormatInfo.CurrentInfo);
				}
			}
		}
		else
		{
			if (base.Request.QueryString["params"] == null)
			{
				return;
			}
			string text = ";";
			string[] array = base.Request.QueryString["params"].Split(text.ToCharArray());
			if (array[0] == "daily")
			{
				scheduleDaily.Checked = true;
				scheduleWeekly.Checked = false;
				scheduleMonthly.Checked = false;
				dailyIntervalText.Text = array[1];
				dailyStartTimeList.SelectedIndex = int.Parse(array[2], NumberFormatInfo.CurrentInfo);
				if (array[3] == "checked")
				{
					dailyRepeatTaskCheck.Checked = true;
					dailyTaskIntervalText.Text = array[4];
					dailyTaskDurationText.Text = array[5];
				}
				else
				{
					dailyRepeatTaskCheck.Checked = false;
					dailyTaskIntervalText.Text = "5";
					dailyTaskDurationText.Text = "1440";
				}
			}
			else if (array[0] == "weekly")
			{
				scheduleDaily.Checked = false;
				scheduleWeekly.Checked = true;
				scheduleMonthly.Checked = false;
				weeklyIntervalText.Text = array[1];
				weeklyDayMonday.Checked = array[2] == "checked";
				weeklyDayTuesday.Checked = array[3] == "checked";
				weeklyDayWednesday.Checked = array[4] == "checked";
				weeklyDayThursday.Checked = array[5] == "checked";
				weeklyDayFriday.Checked = array[6] == "checked";
				weeklyDaySaturday.Checked = array[7] == "checked";
				weeklyDaySunday.Checked = array[8] == "checked";
				weeklyStartTimeList.SelectedIndex = int.Parse(array[9], NumberFormatInfo.CurrentInfo);
				if (array[10] == "checked")
				{
					weeklyRepeatTaskCheck.Checked = true;
					weeklyTaskIntervalText.Text = array[11];
					weeklyTaskDurationText.Text = array[12];
				}
				else
				{
					weeklyRepeatTaskCheck.Checked = false;
					weeklyTaskIntervalText.Text = "5";
					weeklyTaskDurationText.Text = "1440";
				}
			}
			else if (array[0] == "monthly")
			{
				scheduleDaily.Checked = false;
				scheduleWeekly.Checked = false;
				scheduleMonthly.Checked = true;
				monthlyDayList.SelectedIndex = int.Parse(array[1], NumberFormatInfo.CurrentInfo) - 1;
				monthlyJanuaryCheck.Checked = array[2] == "checked";
				monthlyFebruaryCheck.Checked = array[3] == "checked";
				monthlyMarchCheck.Checked = array[4] == "checked";
				monthlyAprilCheck.Checked = array[5] == "checked";
				monthlyMayCheck.Checked = array[6] == "checked";
				monthlyJuneCheck.Checked = array[7] == "checked";
				monthlyJulyCheck.Checked = array[8] == "checked";
				monthlyAugustCheck.Checked = array[9] == "checked";
				monthlySeptemberCheck.Checked = array[10] == "checked";
				monthlyOctoberCheck.Checked = array[11] == "checked";
				monthlyNovemberCheck.Checked = array[12] == "checked";
				monthlyDecemberCheck.Checked = array[13] == "checked";
				monthlyStartTimeList.SelectedIndex = int.Parse(array[14], NumberFormatInfo.CurrentInfo);
				if (array[15] == "checked")
				{
					monthlyRepeatTaskCheck.Checked = true;
					monthlyTaskIntervalText.Text = array[16];
					monthlyTaskDurationText.Text = array[17];
				}
				else
				{
					monthlyRepeatTaskCheck.Checked = false;
					monthlyTaskIntervalText.Text = "5";
					monthlyTaskDurationText.Text = "1440";
				}
			}
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		Schedule schedule = null;
		if (scheduleDaily.Checked)
		{
			schedule = MakeDailySchedule();
		}
		else if (scheduleWeekly.Checked)
		{
			schedule = MakeWeeklySchedule();
		}
		else
		{
			if (!scheduleMonthly.Checked)
			{
				return;
			}
			schedule = MakeMonthlySchedule();
		}
		string text = "[";
		string empty = string.Empty;
		try
		{
			empty = schedule.Description;
		}
		catch (Exception ex)
		{
			pageLevelError.ErrorText = ex.Message;
			return;
		}
		empty = empty.Replace("'", "\\'");
		text = text + "'" + empty + "', ";
		if (scheduleDaily.Checked)
		{
			text += BuildStringForDaily();
		}
		else if (scheduleWeekly.Checked)
		{
			text += BuildStringForWeekly();
		}
		else
		{
			if (!scheduleMonthly.Checked)
			{
				return;
			}
			text += BuildStringForMonthly();
		}
		text += "]";
		string script = "<script language='javascript'>\r\n                var returnValue = " + text + ";\r\n                window.frameElement.commonModalDialogClose(1, returnValue);\r\n                </script>";
		Page.ClientScript.RegisterStartupScript(GetType(), "__CloseWindow__", script);
	}

	private string BuildStringForMonthly()
	{
		string format = "\"{0};{1};{2};{3};{4};{5};{6};{7};{8};{9};{10};{11};{12};{13};{14};{15};{16};{17};\"";
		return string.Format(CultureInfo.CurrentCulture, format, "monthly", (monthlyDayList.SelectedIndex + 1).ToString(CultureInfo.CurrentCulture), monthlyJanuaryCheck.Checked ? "checked" : "unchecked", monthlyFebruaryCheck.Checked ? "checked" : "unchecked", monthlyMarchCheck.Checked ? "checked" : "unchecked", monthlyAprilCheck.Checked ? "checked" : "unchecked", monthlyMayCheck.Checked ? "checked" : "unchecked", monthlyJuneCheck.Checked ? "checked" : "unchecked", monthlyJulyCheck.Checked ? "checked" : "unchecked", monthlyAugustCheck.Checked ? "checked" : "unchecked", monthlySeptemberCheck.Checked ? "checked" : "unchecked", monthlyOctoberCheck.Checked ? "checked" : "unchecked", monthlyNovemberCheck.Checked ? "checked" : "unchecked", monthlyDecemberCheck.Checked ? "checked" : "unchecked", monthlyStartTimeList.SelectedIndex.ToString(CultureInfo.CurrentCulture), monthlyRepeatTaskCheck.Checked ? "checked" : "unchecked", monthlyTaskIntervalText.Text, monthlyTaskDurationText.Text);
	}

	private string BuildStringForWeekly()
	{
		string format = "\"{0};{1};{2};{3};{4};{5};{6};{7};{8};{9};{10};{11};{12};\"";
		return string.Format(CultureInfo.CurrentCulture, format, "weekly", weeklyIntervalText.Text, weeklyDayMonday.Checked ? "checked" : "unchecked", weeklyDayTuesday.Checked ? "checked" : "unchecked", weeklyDayWednesday.Checked ? "checked" : "unchecked", weeklyDayThursday.Checked ? "checked" : "unchecked", weeklyDayFriday.Checked ? "checked" : "unchecked", weeklyDaySaturday.Checked ? "checked" : "unchecked", weeklyDaySunday.Checked ? "checked" : "unchecked", weeklyStartTimeList.SelectedIndex.ToString(CultureInfo.CurrentCulture), weeklyRepeatTaskCheck.Checked ? "checked" : "unchecked", weeklyTaskIntervalText.Text, weeklyTaskDurationText.Text);
	}

	private string BuildStringForDaily()
	{
		string format = "\"{0};{1};{2};{3};{4};{5};\"";
		return string.Format(CultureInfo.CurrentCulture, format, "daily", dailyIntervalText.Text, dailyStartTimeList.SelectedIndex.ToString(CultureInfo.CurrentCulture), dailyRepeatTaskCheck.Checked ? "checked" : "unchecked", dailyTaskIntervalText.Text, dailyTaskDurationText.Text);
	}

	private Schedule MakeMonthlySchedule()
	{
		Schedule schedule = new MonthlyDateSchedule(SearchApp);
		MonthlyDateSchedule monthlyDateSchedule = schedule as MonthlyDateSchedule;
		monthlyDateSchedule.DaysOfMonth = (DaysOfMonth)Math.Pow(2.0, monthlyDayList.SelectedIndex);
		MonthsOfYear monthsOfYear = (MonthsOfYear)0;
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyJanuaryCheck.Checked ? 1 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyFebruaryCheck.Checked ? 2 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyMarchCheck.Checked ? 4 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyAprilCheck.Checked ? 8 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyMayCheck.Checked ? 16 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyJuneCheck.Checked ? 32 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyJulyCheck.Checked ? 64 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyAugustCheck.Checked ? 128 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlySeptemberCheck.Checked ? 256 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyOctoberCheck.Checked ? 512 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyNovemberCheck.Checked ? 1024 : 0));
		monthsOfYear = (MonthsOfYear)((int)monthsOfYear | (monthlyDecemberCheck.Checked ? 2048 : 0));
		monthlyDateSchedule.MonthsOfYear = monthsOfYear;
		monthlyDateSchedule.StartHour = monthlyStartTimeList.SelectedIndex;
		if (monthlyRepeatTaskCheck.Checked)
		{
			monthlyDateSchedule.RepeatInterval = int.Parse(monthlyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			monthlyDateSchedule.RepeatDuration = int.Parse(monthlyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		return schedule;
	}

	private Schedule MakeWeeklySchedule()
	{
		Schedule schedule = new WeeklySchedule(SearchApp);
		WeeklySchedule weeklySchedule = schedule as WeeklySchedule;
		DaysOfWeek daysOfWeek = (DaysOfWeek)0;
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDayMonday.Checked ? 2 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDayTuesday.Checked ? 4 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDayWednesday.Checked ? 8 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDayThursday.Checked ? 16 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDayFriday.Checked ? 32 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDaySaturday.Checked ? 64 : 0));
		daysOfWeek = (DaysOfWeek)((int)daysOfWeek | (weeklyDaySunday.Checked ? 1 : 0));
		weeklySchedule.DaysOfWeek = daysOfWeek;
		weeklySchedule.WeeksInterval = int.Parse(weeklyIntervalText.Text, NumberFormatInfo.CurrentInfo);
		weeklySchedule.StartHour = weeklyStartTimeList.SelectedIndex;
		if (weeklyRepeatTaskCheck.Checked)
		{
			weeklySchedule.RepeatInterval = int.Parse(weeklyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			weeklySchedule.RepeatDuration = int.Parse(weeklyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		return schedule;
	}

	private Schedule MakeDailySchedule()
	{
		Schedule schedule = new DailySchedule(SearchApp);
		DailySchedule dailySchedule = schedule as DailySchedule;
		dailySchedule.DaysInterval = int.Parse(dailyIntervalText.Text, NumberFormatInfo.CurrentInfo);
		dailySchedule.StartHour = dailyStartTimeList.SelectedIndex;
		if (dailyRepeatTaskCheck.Checked)
		{
			dailySchedule.RepeatInterval = int.Parse(dailyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			dailySchedule.RepeatDuration = int.Parse(dailyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		return schedule;
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		Page.ClientScript.RegisterStartupScript(GetType(), "__CloseWindow__", "<script type='text/javascript'>window.frameElement.commonModalDialogClose(0, null);</script>");
	}

	protected Schedule FindSchedule(string desc)
	{
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(SearchApp);
		foreach (ContentSource contentSource in content.ContentSources)
		{
			if (contentSource.FullCrawlSchedule != null && string.Compare(desc, contentSource.FullCrawlSchedule.Description, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return contentSource.FullCrawlSchedule;
			}
			if (contentSource.IncrementalCrawlSchedule != null && string.Compare(desc, contentSource.IncrementalCrawlSchedule.Description, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return contentSource.IncrementalCrawlSchedule;
			}
		}
		Schedule schedule = SharePointContentSource.CreateDefaultIncScheduleForContinuousCrawl(SearchApp);
		if (string.Compare(desc, schedule.Description, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return schedule;
		}
		return null;
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                if (_spBodyOnLoadFunctionNames == null)\r\n                { \r\n                    _spBodyOnLoadFunctionNames = new Array();\r\n                }\r\n                _spBodyOnLoadFunctionNames.push('SetScheduleSection');\r\n            ");
		stringBuilder.Append("\r\n                function SetCheckboxBindings(checkbox)\r\n                {\r\n                    if(checkbox.checked)\r\n                    {\r\n                        for(var i = 0; i < checkbox.controlBindings.length; ++i)\r\n                        {\r\n                            document.getElementById(checkbox.controlBindings[i]).disabled = false;\r\n                        }\r\n                    }\r\n                    else\r\n                    {\r\n                        for(var i = 0; i < checkbox.controlBindings.length; ++i)\r\n                        {\r\n                            document.getElementById(checkbox.controlBindings[i]).disabled = true;\r\n                        }\r\n                    }\r\n                }\r\n             ");
		stringBuilder.Append("\r\n                 function Schedule_ShowSection(sectionName)\r\n                 {        \r\n                     // hide everyone\r\n                     document.getElementById('dailySection').style.display = 'none';\r\n                     document.getElementById('weeklySection').style.display = 'none';\r\n                     document.getElementById('monthlySection').style.display = 'none';\r\n             \r\n                     // if we didn't specify a name, check who's checked\r\n                     if(sectionName == '')\r\n                     {                  \r\n                         if(document.getElementById('" + scheduleDaily.ClientID + "').checked)\r\n                         {\r\n                             sectionName = 'dailySection';\r\n                         }\r\n                         else if(document.getElementById('" + scheduleWeekly.ClientID + "').checked)\r\n                         {\r\n                             sectionName = 'weeklySection';\r\n                         }\r\n                         else if(document.getElementById('" + scheduleMonthly.ClientID + "').checked)\r\n                         {\r\n                             sectionName = 'monthlySection';\r\n                         }\r\n                     }\r\n             \r\n                     // show the section in question\r\n                     document.getElementById(sectionName).style.display = 'block';\r\n                 }");
		stringBuilder.Append("\r\n                function SetScheduleSection()\r\n                {\r\n                    // show the correct section\r\n                    Schedule_ShowSection('');\r\n                    \r\n                    // setup checkbox bindings\r\n                    var elem1= document.getElementById('" + dailyRepeatTaskCheck.ClientID + "');\r\n                    if(elem1 != null)\r\n                    {\r\n                        elem1.controlBindings = ['" + dailyTaskIntervalText.ClientID + "', '" + dailyTaskDurationText.ClientID + "'];\r\n                    }\r\n                    elem1= document.getElementById('" + weeklyRepeatTaskCheck.ClientID + "');\r\n                    if(elem1 != null)\r\n                    {\r\n                        elem1.controlBindings = ['" + weeklyTaskIntervalText.ClientID + "', '" + weeklyTaskDurationText.ClientID + "'];\r\n                    }\r\n                    elem1= document.getElementById('" + monthlyRepeatTaskCheck.ClientID + "');\r\n                    if(elem1 != null)\r\n                    {\r\n                        elem1.controlBindings = ['" + monthlyTaskIntervalText.ClientID + "', '" + monthlyTaskDurationText.ClientID + "'];\r\n                    }\r\n\r\n                    // enable/disable appropriately\r\n                    SetCheckboxBindings(document.getElementById('" + dailyRepeatTaskCheck.ClientID + "'));\r\n                    SetCheckboxBindings(document.getElementById('" + weeklyRepeatTaskCheck.ClientID + "'));\r\n                    SetCheckboxBindings(document.getElementById('" + monthlyRepeatTaskCheck.ClientID + "'));\r\n                }\r\n            ");
		stringBuilder.Append("\r\n                function ResetSections()\r\n                {\r\n                    // reset the daily section\r\n                    document.getElementById('" + dailyIntervalText.ClientID + "').value = '1';\r\n                    document.getElementById('" + dailyStartTimeList.ClientID + "').selectedIndex = 0;\r\n                    document.getElementById('" + dailyRepeatTaskCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + dailyTaskIntervalText.ClientID + "').value = '5';\r\n                    document.getElementById('" + dailyTaskDurationText.ClientID + "').value = '1440';\r\n                    \r\n                    // reset the weekly section\r\n                    document.getElementById('" + weeklyIntervalText.ClientID + "').value = '1';\r\n                    document.getElementById('" + weeklyDayMonday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDayTuesday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDayWednesday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDayThursday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDayFriday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDaySaturday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyDaySunday.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyStartTimeList.ClientID + "').selectedIndex = 0;\r\n                    document.getElementById('" + weeklyRepeatTaskCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + weeklyTaskIntervalText.ClientID + "').value = '5';\r\n                    document.getElementById('" + weeklyTaskDurationText.ClientID + "').value = '1440';\r\n                    \r\n                    // reset the monthly section\r\n                    document.getElementById('" + monthlyDayList.ClientID + "').selectedIndex = 0;\r\n                    document.getElementById('" + monthlyJanuaryCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyFebruaryCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyMarchCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyAprilCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyMayCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyJuneCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyJulyCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyAugustCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlySeptemberCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyOctoberCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyNovemberCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyDecemberCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyStartTimeList.ClientID + "').selectedIndex = 0;\r\n                    document.getElementById('" + monthlyRepeatTaskCheck.ClientID + "').checked = false;\r\n                    document.getElementById('" + monthlyTaskIntervalText.ClientID + "').value = '5';\r\n                    document.getElementById('" + monthlyTaskDurationText.ClientID + "').value = '1440';\r\n                    \r\n                    // hide the error messages\r\n                    HideSettingsValidators();\r\n                }");
		stringBuilder.Append("\r\n                function HideSettingsValidators()\r\n                {\r\n                    if(document.getElementById('pageLevelError') != null) document.getElementById('" + pageLevelError.ClientID + "').style.display = 'none';\r\n                    \r\n                    document.getElementById('dailyIntervalValidator').style.display = 'none';\r\n                    document.getElementById('dailyTaskIntervalValidator').style.display = 'none';\r\n                    document.getElementById('dailyTaskDurationValidator').style.display = 'none';\r\n                    \r\n                    document.getElementById('weeklyIntervalValidator').style.display = 'none';\r\n                    document.getElementById('weeklyTaskIntervalValidator').style.display = 'none';\r\n                    document.getElementById('weeklyTaskDurationValidator').style.display = 'none';\r\n                    document.getElementById('weeklyDayValidator').style.display = 'none';\r\n                    \r\n                    document.getElementById('monthlyMonthValidator').style.display = 'none';\r\n                    document.getElementById('monthlyTaskIntervalValidator').style.display = 'none';\r\n                    document.getElementById('monthlyTaskDurationValidator').style.display = 'none';\r\n                }");
		stringBuilder.Append("\r\n                function CheckKeyIsNumber()\r\n                {\r\n                    var key = String.fromCharCode(window.event.keyCode);\r\n                    if(!key.match(/\\d/))\r\n                    {\r\n                        return false;\r\n                    }\r\n                }\r\n            ");
		Page.ClientScript.RegisterClientScriptBlock(GetType(), "__EditScheduleScripts__", stringBuilder.ToString(), addScriptTags: true);
	}

	public void DailyIntervalValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (!scheduleDaily.Checked)
		{
			return;
		}
		int result = 0;
		if (int.TryParse(dailyIntervalText.Text, out result))
		{
			if (result < 1 || result > 999)
			{
				args.IsValid = false;
			}
		}
		else
		{
			args.IsValid = false;
		}
	}

	public void WeeklyIntervalValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (!scheduleWeekly.Checked)
		{
			return;
		}
		int result = 0;
		if (int.TryParse(weeklyIntervalText.Text, out result))
		{
			if (result < 1 || result > 999)
			{
				args.IsValid = false;
			}
		}
		else
		{
			args.IsValid = false;
		}
	}

	public void RepeatTaskValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		int num = 0;
		int num2 = 0;
		if (scheduleDaily.Checked)
		{
			num = int.Parse(dailyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			num2 = int.Parse(dailyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		else if (scheduleWeekly.Checked)
		{
			num = int.Parse(weeklyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			num2 = int.Parse(weeklyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		else
		{
			if (!scheduleMonthly.Checked)
			{
				return;
			}
			num = int.Parse(monthlyTaskIntervalText.Text, NumberFormatInfo.CurrentInfo);
			num2 = int.Parse(monthlyTaskDurationText.Text, NumberFormatInfo.CurrentInfo);
		}
		if (num >= num2)
		{
			args.IsValid = false;
		}
	}

	public void DaysOfWeekValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (scheduleWeekly.Checked && !weeklyDayMonday.Checked && !weeklyDayTuesday.Checked && !weeklyDayWednesday.Checked && !weeklyDayThursday.Checked && !weeklyDayFriday.Checked && !weeklyDaySaturday.Checked && !weeklyDaySunday.Checked)
		{
			args.IsValid = false;
		}
	}

	public void MonthsOfYearValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (scheduleMonthly.Checked && !monthlyJanuaryCheck.Checked && !monthlyFebruaryCheck.Checked && !monthlyMarchCheck.Checked && !monthlyAprilCheck.Checked && !monthlyMayCheck.Checked && !monthlyJuneCheck.Checked && !monthlyJulyCheck.Checked && !monthlyAugustCheck.Checked && !monthlySeptemberCheck.Checked && !monthlyOctoberCheck.Checked && !monthlyNovemberCheck.Checked && !monthlyDecemberCheck.Checked)
		{
			args.IsValid = false;
		}
	}

	public void DayOfMonthValidation(object source, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (!scheduleMonthly.Checked)
		{
			return;
		}
		if (monthlyFebruaryCheck.Checked)
		{
			if (monthlyDayList.SelectedIndex >= 28)
			{
				args.IsValid = false;
			}
		}
		else if (monthlyAprilCheck.Checked || monthlyJuneCheck.Checked || monthlySeptemberCheck.Checked || monthlyNovemberCheck.Checked)
		{
			if (monthlyDayList.SelectedIndex >= 30)
			{
				args.IsValid = false;
			}
		}
		else if (monthlyJanuaryCheck.Checked || monthlyMarchCheck.Checked || monthlyMayCheck.Checked || monthlyJulyCheck.Checked || monthlyAugustCheck.Checked || monthlyOctoberCheck.Checked || monthlyDecemberCheck.Checked)
		{
			args.IsValid = true;
		}
	}
}
