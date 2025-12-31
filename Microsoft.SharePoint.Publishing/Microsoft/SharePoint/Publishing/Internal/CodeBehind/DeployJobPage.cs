using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class DeployJobPage : ContentDeploymentPageBase
{
	public enum PageMode
	{
		Create,
		Edit
	}

	protected internal const int MaxSelectedWebsToDisplay = 25;

	protected const string DeployManagePage = "/_admin/Deployment.aspx";

	private const string QueryStringGuidParam = "Id";

	private const string BaseUrl = "/_admin/DeploymentJob.aspx";

	internal const string JobIdQueryStringKey = "Id";

	internal const string PathIdQueryStringKey = "PathId";

	private const string EditUrlFormat = "/_admin/DeploymentJob.aspx?{0}";

	private const string CreateUrlFormat = "/_admin/DeploymentJob.aspx?{0}";

	protected const char SnapshotSupportedSeparator = ';';

	protected const string SnapshotSupportYes = "t";

	protected const string SnapshotSupportNo = "f";

	protected const string QuickDeployJobYes = "true";

	private const int SixtyMinute = 60;

	internal static string selectedWebsListDelimiter = ";";

	protected Literal jobTitleInTitle;

	protected Literal jobPageDescription;

	protected Literal jobPageTitle;

	protected InputFormSection deployNameDescriptionInputFormSection;

	protected TextBox jobName;

	protected TextBox jobDescription;

	protected InputFormSection quickDeployEnableJobSection;

	protected CheckBox quickDeployEnableJobBox;

	protected HtmlInputHidden quickDeployJob;

	protected ListBox selectedWebsListBox;

	protected HtmlInputHidden selectedWebsHidden;

	protected InputFormSection pathInputFormSection;

	protected DropDownList deployPathDropDown;

	protected InputFormSection sqlSnapshotInputFormSection;

	protected RadioButton sqlSnapshotOptionNone;

	protected RadioButton sqlSnapshotOptionCreateNew;

	protected HtmlInputHidden sqlSnapshotSupportedHidden;

	protected InputFormSection scopeInputFormSection;

	protected RadioButton completeScopeRadioButton;

	protected RadioButton partialScopeRadioButton;

	protected HtmlGenericControl selectedWebsDiv;

	protected InputFormSection regularScheduleInputFormSection;

	protected InputFormSection quickScheduleInputFormSection;

	protected DropDownList quickDeployDropDown;

	protected HyperLink quickDeployConfigureUsersLink;

	protected InputFormSection incrementalInputFormSection;

	protected RadioButton incrementalDeployRadioButton;

	protected RadioButton fullDeployRadioButton;

	protected InputFormSection usersInputFormSection;

	protected CheckBox deploySuccessEmail;

	protected CheckBox deployFailureEmail;

	protected TextBox deployJobEmail;

	protected Label deployJobEmailLabel;

	private ContentDeploymentJob currentJob;

	protected Literal scheduleDescription;

	protected CheckBox runJobScheduleBox;

	protected CheckBox replaceScheduleBox;

	protected RadioButton onceDeployRadioButton;

	protected DateTimeControl onceDateTimeControl;

	protected RadioButton minutelyDeployRadioButton;

	protected DropDownList minutelyIntervalDropDown;

	protected RadioButton hourlyDeployRadioButton;

	protected TextBox hourlyMinuteTextBox;

	protected RadioButton dailyDeployRadioButton;

	protected DateTimeControl dailyDateTimeControl;

	protected RadioButton weeklyDeployRadioButton;

	protected DropDownList weeklyDayDropDown;

	protected DateTimeControl weeklyDateTimeControl;

	protected RadioButton monthlyDeployRadioButton;

	protected DropDownList monthlyDateDropDown;

	protected DateTimeControl monthlyDateTimeControl;

	public override string PageToRedirectOnOK => "/_admin/Deployment.aspx";

	private PageMode Mode
	{
		get
		{
			if (currentJob == null)
			{
				string text = HttpContext.Current.Request.QueryString["Id"];
				if (text == null)
				{
					return PageMode.Create;
				}
				Guid guid = new Guid(text);
				currentJob = ContentDeploymentJob.GetInstance(guid);
				if (currentJob == null)
				{
					throw new ContentDeploymentException(Resources.GetFormattedString("DeployNoSuchJob", guid));
				}
			}
			return PageMode.Edit;
		}
	}

	private ContentDeploymentSqlSnapshotSetting JobSqlSnapshotSetting
	{
		get
		{
			if (!sqlSnapshotOptionCreateNew.Checked)
			{
				return ContentDeploymentSqlSnapshotSetting.None;
			}
			return ContentDeploymentSqlSnapshotSetting.CreateNew;
		}
		set
		{
			if (value == ContentDeploymentSqlSnapshotSetting.CreateNew)
			{
				sqlSnapshotOptionNone.Checked = false;
				sqlSnapshotOptionCreateNew.Checked = true;
			}
			else
			{
				sqlSnapshotOptionNone.Checked = true;
				sqlSnapshotOptionCreateNew.Checked = false;
			}
		}
	}

	public static string GetUrl()
	{
		return "/_admin/DeploymentJob.aspx";
	}

	public static string GetUrl(Guid jobId)
	{
		return string.Format(CultureInfo.InvariantCulture, "/_admin/DeploymentJob.aspx?{0}", new object[1] { SPHttpUtility.UrlKeyValueEncode("Id", jobId.ToString()) });
	}

	public static string GetCreateUrl(Guid pathId)
	{
		return string.Format(CultureInfo.InvariantCulture, "/_admin/DeploymentJob.aspx?{0}", new object[1] { SPHttpUtility.UrlKeyValueEncode("PathId", pathId.ToString()) });
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		InitializeCalendarControl(onceDateTimeControl);
		InitializeCalendarControl(dailyDateTimeControl);
		InitializeCalendarControl(weeklyDateTimeControl);
		InitializeCalendarControl(monthlyDateTimeControl);
		InitializeDefaultDateTimes();
		if (!Page.IsPostBack)
		{
			LoadValues();
		}
	}

	protected void LoadValues()
	{
		if (Mode != PageMode.Edit)
		{
			LoadCreateValues();
			return;
		}
		ContentDeploymentJob job = currentJob;
		LoadEditValues(job);
	}

	protected void DeployJobOkButton_Click(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(862616115u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "DeployJobPage.DeployJobOkButton_Click:  Page.IsValid == false");
			return;
		}
		ContentDeploymentJob contentDeploymentJob = null;
		if (Mode != PageMode.Edit)
		{
			ContentDeploymentJobCollection allJobs = ContentDeploymentJob.GetAllJobs();
			contentDeploymentJob = allJobs.Add();
			if (string.Compare(deployPathDropDown.SelectedValue, Resources.GetString("DeployPathDropDownDefault"), StringComparison.OrdinalIgnoreCase) == 0)
			{
				throw new ContentDeploymentException(Resources.GetString("DeployJobPathNotSpecified"));
			}
			ListItem selectedItem = deployPathDropDown.SelectedItem;
			ContentDeploymentPath instance = ContentDeploymentPath.GetInstance(selectedItem.Text);
			contentDeploymentJob.Path = instance;
		}
		else
		{
			contentDeploymentJob = currentJob;
		}
		SubmitValues(contentDeploymentJob);
		RedirectOnOK();
	}

	protected void DeployJobCancelButton_Click(object sender, EventArgs e)
	{
		RedirectOnOK();
	}

	protected void DeployPathDropDown_Changed(object sender, EventArgs e)
	{
	}

	protected void DeployEmailNotify_Changed(object sender, EventArgs e)
	{
		if (deploySuccessEmail.Checked || deployFailureEmail.Checked)
		{
			deployJobEmail.Enabled = true;
			deployJobEmailLabel.Enabled = true;
		}
		else
		{
			deployJobEmail.Enabled = false;
			deployJobEmailLabel.Enabled = false;
			deployJobEmail.Text = string.Empty;
		}
	}

	protected void DeployEmailNotify_ServerValidate(object sender, ServerValidateEventArgs e)
	{
		bool isValid = true;
		if (deploySuccessEmail.Checked || deployFailureEmail.Checked)
		{
			if (string.IsNullOrEmpty(deployJobEmail.Text))
			{
				isValid = false;
			}
			else
			{
				CommonUtilities.ValidateEmailAddresses(deployJobEmail.Text);
			}
		}
		e.IsValid = isValid;
	}

	protected void OnValidateDeployScopeSelect(object sender, ServerValidateEventArgs e)
	{
		e.IsValid = completeScopeRadioButton.Checked || selectedWebsHidden.Value.Length > 0;
	}

	protected void OnValidateSqlSnapshotSetting(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			return;
		}
		e.IsValid = sqlSnapshotOptionNone.Checked;
		if (!e.IsValid && !string.IsNullOrEmpty(sqlSnapshotSupportedHidden.Value))
		{
			int num = -1;
			num = ((string.CompareOrdinal(quickDeployJob.Value, "true") != 0) ? deployPathDropDown.SelectedIndex : 0);
			string[] array = sqlSnapshotSupportedHidden.Value.Split(';');
			if (num >= 0 && num < array.Length)
			{
				e.IsValid = string.CompareOrdinal(array[num], "t") == 0;
			}
		}
	}

	private void LoadCreateValues()
	{
		jobTitleInTitle.Text = Resources.GetString("DeployJobCreatePageTitle");
		jobPageTitle.Text = Resources.GetString("DeployJobCreatePageTitle");
		deployPathDropDown.Items.Add(new ListItem(Resources.GetString("DeployPathDropDownDefault"), ""));
		StringBuilder stringBuilder = new StringBuilder();
		Dictionary<Guid, bool> snapshotSupportByDatabase = new Dictionary<Guid, bool>();
		foreach (ContentDeploymentPath allPath in ContentDeploymentPath.GetAllPaths())
		{
			deployPathDropDown.Items.Add(new ListItem(allPath.Name, allPath.Id.ToString()));
			stringBuilder.AppendFormat(";{0}", IsSnapshotSupported(allPath, snapshotSupportByDatabase) ? "t" : "f");
		}
		sqlSnapshotSupportedHidden.Value = stringBuilder.ToString();
		if (base.Request.QueryString["PathId"] != null)
		{
			try
			{
				deployPathDropDown.SelectedValue = base.Request.QueryString["PathId"];
			}
			catch (ArgumentOutOfRangeException ex)
			{
				ULS.SendExceptionTag(946759729u, ULSCat.msoulscat_CMS_ContentPropagation, ex, "Failed to select path with Id '{0}'", base.Request.QueryString["PathId"]);
			}
		}
		JobSqlSnapshotSetting = ContentDeploymentSqlSnapshotSetting.None;
		quickDeployJob.Value = string.Empty;
		completeScopeRadioButton.Checked = true;
		selectedWebsHidden.Value = "";
		selectedWebsDiv.Disabled = true;
		incrementalDeployRadioButton.Checked = true;
		quickDeployEnableJobSection.Visible = false;
		quickScheduleInputFormSection.Visible = false;
		usersInputFormSection.Visible = false;
		CommonUtilities.SaveToUserProfileStorage(DeployUtilities.GetSelectedWebsPropertyKey(null), string.Empty);
	}

	private void LoadEditValues(ContentDeploymentJob job)
	{
		checked
		{
			if (job.IsQuickDeployJob)
			{
				jobTitleInTitle.Text = Resources.GetFormattedString("DeployJobEditQuickDeployPageTitle", job.Path.Name);
				jobPageTitle.Text = Resources.GetFormattedString("DeployJobEditQuickDeployPageTitle", job.Path.Name);
				jobPageDescription.Text = Resources.GetString("DeployJobQuickDeployPageDescription");
				quickDeployJob.Value = "true";
				deployNameDescriptionInputFormSection.Visible = false;
				pathInputFormSection.Visible = false;
				scopeInputFormSection.Visible = false;
				regularScheduleInputFormSection.Visible = false;
				incrementalInputFormSection.Visible = false;
				JobSqlSnapshotSetting = job.SqlSnapshotSetting;
				sqlSnapshotSupportedHidden.Value = (IsSnapshotSupported(job.Path, null) ? "t" : "f");
				quickDeployEnableJobSection.Visible = true;
				quickScheduleInputFormSection.Visible = true;
				usersInputFormSection.Visible = true;
				quickDeployEnableJobBox.Checked = job.IsEnabled;
				Type type = job.TimerJobDefinition.Schedule.GetType();
				int num = ((!type.Equals(typeof(SPMinuteSchedule))) ? 60 : ((SPMinuteSchedule)job.TimerJobDefinition.Schedule).Interval);
				quickDeployDropDown.SelectedValue = num.ToString(CultureInfo.InvariantCulture);
				string text = null;
				string text2 = string.Empty;
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					try
					{
						using SPSite sPSite = new SPSite(job.Path.SourceSiteUrl);
						CultureInfo culture = new CultureInfo((int)sPSite.RootWeb.Language);
						string stringEx = Resources.GetStringEx("GroupNameQuickDeployUsers", culture);
						ULS.SendTraceTag(1714779187u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "DeployJobPage.LoadEditValues() : looking up quick deploy users group, named '{0}'", stringEx);
						text = sPSite.RootWeb.SiteGroups[stringEx].ID.ToString(CultureInfo.InvariantCulture);
						text2 = SPUtility.GetLayoutsFolder(sPSite);
					}
					catch (UnauthorizedAccessException ex)
					{
						ULS.SendTraceTag(1698063471u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "DeployJobPage.LoadEditValues(): UnauthorizedAccessException when getting Quick Deploy Users group Id. The link will not be shown. Exception :'{0}'.", ex.ToString());
					}
				}
				if (!string.IsNullOrEmpty(text))
				{
					string text3 = CommonUtilities.ConcatUrls(HttpEncodingUtility.UrlPathEncode(job.Path.SourceSiteUrl), "/" + text2 + "/people.aspx?MembershipGroupId=") + SPHttpUtility.UrlKeyValueEncode(text);
					string value = "javascript:window.open('" + text3 + "')";
					quickDeployConfigureUsersLink.Attributes.Add("OnClick", value);
					quickDeployConfigureUsersLink.NavigateUrl = "#";
					quickDeployConfigureUsersLink.Visible = true;
				}
				else
				{
					quickDeployConfigureUsersLink.Visible = false;
				}
			}
			else
			{
				jobName.Text = job.Name;
				jobDescription.Text = job.Description;
				ContentDeploymentPath path = job.Path;
				if (path == null)
				{
					throw new ContentDeploymentException(Resources.GetFormattedString("DeployNoSuchPath", job.Path.Id));
				}
				deployPathDropDown.Items.Add(new ListItem(path.Name, path.Id.ToString()));
				deployPathDropDown.Enabled = false;
				JobSqlSnapshotSetting = job.SqlSnapshotSetting;
				sqlSnapshotSupportedHidden.Value = (IsSnapshotSupported(job.Path, null) ? "t" : "f");
				jobTitleInTitle.Text = Resources.GetString("DeployJobEditPageTitle");
				jobPageTitle.Text = Resources.GetString("DeployJobEditPageTitle");
				quickDeployEnableJobSection.Visible = false;
				quickScheduleInputFormSection.Visible = false;
				usersInputFormSection.Visible = false;
				quickDeployJob.Value = string.Empty;
				Collection<SPExportObject> exportObjects = job.ExportObjects;
				if (exportObjects == null || exportObjects.Count == 0 || (exportObjects.Count == 1 && exportObjects[0].Type == SPDeploymentObjectType.Site))
				{
					completeScopeRadioButton.Checked = true;
					selectedWebsDiv.Disabled = true;
				}
				else
				{
					partialScopeRadioButton.Checked = true;
					selectedWebsDiv.Disabled = false;
					StringBuilder stringBuilder = new StringBuilder(512);
					int num2 = 0;
					foreach (SPExportObject item in exportObjects)
					{
						if (num2 > 0)
						{
							stringBuilder.Append(selectedWebsListDelimiter);
						}
						stringBuilder.Append(item.Url);
						if (num2++ >= 25)
						{
							break;
						}
					}
					selectedWebsHidden.Value = stringBuilder.ToString();
					CommonUtilities.SaveToUserProfileStorage(DeployUtilities.GetSelectedWebsPropertyKey(job.Id.ToString()), CommonUtilities.ConvertSPExportObjectCollectionToString(exportObjects));
				}
				if (job.TimerJobDefinition == null)
				{
					runJobScheduleBox.Checked = false;
				}
				else
				{
					runJobScheduleBox.Checked = job.IsEnabled;
					PopulateRecurrenceControl(job.TimerJobDefinition.Schedule, job.IsEnabled);
				}
				if (job.ExportMethod == SPExportMethodType.ExportChanges)
				{
					incrementalDeployRadioButton.Checked = true;
				}
				else if (job.ExportMethod == SPExportMethodType.ExportAll)
				{
					fullDeployRadioButton.Checked = true;
				}
			}
			deployJobEmail.Enabled = false;
			if ((job.NotificationSettings & ContentDeploymentNotificationSettings.SendEmailOnSuccess) != ContentDeploymentNotificationSettings.None)
			{
				deploySuccessEmail.Checked = true;
				deployJobEmail.Enabled = true;
			}
			if ((job.NotificationSettings & ContentDeploymentNotificationSettings.SendEmailOnFailure) != ContentDeploymentNotificationSettings.None)
			{
				deployFailureEmail.Checked = true;
				deployJobEmail.Enabled = true;
			}
			if (deployJobEmail.Enabled)
			{
				deployJobEmail.Text = job.NotificationEmailAddresses;
			}
		}
	}

	private void SubmitValues(ContentDeploymentJob job)
	{
		job.JobType = ContentDeploymentJobType.ServerToServer;
		job.SqlSnapshotSetting = JobSqlSnapshotSetting;
		if (quickDeployJob.Value.Length == 0)
		{
			job.IsQuickDeployJob = false;
			job.Name = jobName.Text.Trim();
			job.Description = jobDescription.Text.Trim();
			if (partialScopeRadioButton.Checked)
			{
				job.ExportObjects.Clear();
				string key = ((Mode != PageMode.Edit) ? DeployUtilities.GetSelectedWebsPropertyKey(null) : DeployUtilities.GetSelectedWebsPropertyKey(job.Id.ToString()));
				string fromUserProfileStorage = CommonUtilities.GetFromUserProfileStorage<string>(key);
				Collection<SPExportObject> collection = CommonUtilities.ConvertToSPExportObjectCollection(fromUserProfileStorage);
				foreach (SPExportObject item in collection)
				{
					job.ExportObjects.Add(item);
				}
			}
			else
			{
				job.ExportObjects.Clear();
				using SPSite sPSite = new SPSite(job.Path.SourceSiteUrl);
				SPExportObject sPExportObject = new SPExportObject();
				sPExportObject.Type = SPDeploymentObjectType.Site;
				sPExportObject.Id = sPSite.ID;
				sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
				sPExportObject.Url = "/";
				job.ExportObjects.Add(sPExportObject);
			}
			if (incrementalDeployRadioButton.Checked)
			{
				job.ExportMethod = SPExportMethodType.ExportChanges;
			}
			else
			{
				job.ExportMethod = SPExportMethodType.ExportAll;
			}
			job.IsEnabled = runJobScheduleBox.Checked;
			if (Mode == PageMode.Create)
			{
				job.Update();
			}
			if (runJobScheduleBox.Checked && (replaceScheduleBox.Checked || onceDeployRadioButton.Checked))
			{
				if (onceDeployRadioButton.Checked)
				{
					if (job.TimerJobDefinition == null)
					{
						job.EnsureOneTimeTimerJob();
					}
					else if (!(job.TimerJobDefinition.Schedule is SPOneTimeSchedule))
					{
						try
						{
							job.TimerJobDefinition.Delete();
						}
						catch (Exception ex)
						{
							ULSEvent.eventCmsCDDeleteTimerJobFailed_ss.Send(job.Name, ex.ToString());
						}
						job.EnsureOneTimeTimerJob();
					}
				}
				else if (job.TimerJobDefinition == null)
				{
					job.EnsureTimerJob();
				}
				else if (job.TimerJobDefinition.Schedule is SPOneTimeSchedule)
				{
					try
					{
						job.TimerJobDefinition.Delete();
					}
					catch (Exception ex2)
					{
						ULSEvent.eventCmsCDDeleteTimerJobFailed_ss.Send(job.Name, ex2.ToString());
					}
					job.EnsureTimerJob();
				}
				job.TimerJobDefinition.Schedule = GetSchedule();
			}
		}
		else
		{
			job.IsQuickDeployJob = true;
			job.IsEnabled = quickDeployEnableJobBox.Checked;
			int num = Convert.ToInt32(quickDeployDropDown.SelectedValue, CultureInfo.InvariantCulture);
			if (num < 60)
			{
				SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
				sPMinuteSchedule.Interval = num;
				sPMinuteSchedule.EndSecond = 59;
				job.TimerJobDefinition.Schedule = SPSchedule.FromString(sPMinuteSchedule.ToString());
			}
			else
			{
				SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
				sPHourlySchedule.BeginMinute = 0;
				sPHourlySchedule.EndMinute = 0;
				job.TimerJobDefinition.Schedule = SPSchedule.FromString(sPHourlySchedule.ToString());
			}
		}
		job.NotificationSettings = ContentDeploymentNotificationSettings.None;
		job.NotificationEmailAddresses = string.Empty;
		if (deploySuccessEmail.Checked)
		{
			job.NotificationSettings |= ContentDeploymentNotificationSettings.SendEmailOnSuccess;
		}
		if (deployFailureEmail.Checked)
		{
			job.NotificationSettings |= ContentDeploymentNotificationSettings.SendEmailOnFailure;
		}
		if (!string.IsNullOrEmpty(deployJobEmail.Text))
		{
			job.NotificationEmailAddresses = deployJobEmail.Text;
		}
		job.Update();
	}

	private static bool IsSnapshotSupported(ContentDeploymentPath path, Dictionary<Guid, bool> snapshotSupportByDatabase)
	{
		bool value = false;
		if (path != null && !string.IsNullOrEmpty(path.SourceSiteUrl))
		{
			SPContentDatabase sPContentDatabase = null;
			Uri uri = null;
			try
			{
				uri = new Uri(path.SourceSiteUrl);
			}
			catch (UriFormatException ex)
			{
				uri = null;
				ULS.SendTraceTag(1698063472u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "DeployJobPage.IsSnapshotSupported(): Path.SourceSiteUrl seems invalid. Exception was: '{0}'", ex.ToString());
			}
			if (uri != null && SPSite.Exists(uri))
			{
				using SPSite sPSite = new SPSite(path.SourceSiteUrl);
				sPContentDatabase = sPSite.ContentDatabase;
				if (sPContentDatabase != null && (snapshotSupportByDatabase == null || !snapshotSupportByDatabase.TryGetValue(sPContentDatabase.Id, out value)))
				{
					value = ContentDeploymentJobUtils.DoesDatabaseSupportSnapshots(sPContentDatabase);
					if (snapshotSupportByDatabase != null)
					{
						snapshotSupportByDatabase[sPContentDatabase.Id] = value;
					}
				}
			}
		}
		return value;
	}

	private SPSchedule GetSchedule()
	{
		if (onceDeployRadioButton.Checked)
		{
			return new SPOneTimeSchedule(onceDateTimeControl.SelectedDate);
		}
		if (minutelyDeployRadioButton.Checked)
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			string selectedValue = minutelyIntervalDropDown.SelectedValue;
			sPMinuteSchedule.Interval = Convert.ToInt32(selectedValue, CultureInfo.InvariantCulture);
			sPMinuteSchedule.EndSecond = 59;
			return sPMinuteSchedule;
		}
		if (hourlyDeployRadioButton.Checked)
		{
			SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
			int endMinute = (sPHourlySchedule.BeginMinute = Convert.ToInt32(hourlyMinuteTextBox.Text.Trim(), CultureInfo.InvariantCulture));
			sPHourlySchedule.EndMinute = endMinute;
			return sPHourlySchedule;
		}
		if (dailyDeployRadioButton.Checked)
		{
			DateTime selectedDate = dailyDateTimeControl.SelectedDate;
			SPDailySchedule sPDailySchedule = new SPDailySchedule();
			sPDailySchedule.BeginHour = selectedDate.Hour;
			sPDailySchedule.EndHour = selectedDate.Hour;
			sPDailySchedule.BeginMinute = selectedDate.Minute;
			sPDailySchedule.EndMinute = selectedDate.Minute;
			return sPDailySchedule;
		}
		if (weeklyDeployRadioButton.Checked)
		{
			DateTime selectedDate2 = weeklyDateTimeControl.SelectedDate;
			SPWeeklySchedule sPWeeklySchedule = new SPWeeklySchedule();
			sPWeeklySchedule.BeginHour = selectedDate2.Hour;
			sPWeeklySchedule.EndHour = selectedDate2.Hour;
			sPWeeklySchedule.BeginMinute = selectedDate2.Minute;
			sPWeeklySchedule.EndMinute = selectedDate2.Minute;
			DayOfWeek endDayOfWeek = (sPWeeklySchedule.BeginDayOfWeek = (DayOfWeek)weeklyDayDropDown.SelectedIndex);
			sPWeeklySchedule.EndDayOfWeek = endDayOfWeek;
			return sPWeeklySchedule;
		}
		if (monthlyDeployRadioButton.Checked)
		{
			DateTime selectedDate3 = monthlyDateTimeControl.SelectedDate;
			SPMonthlySchedule sPMonthlySchedule = new SPMonthlySchedule();
			sPMonthlySchedule.BeginHour = selectedDate3.Hour;
			sPMonthlySchedule.EndHour = selectedDate3.Hour;
			sPMonthlySchedule.BeginMinute = selectedDate3.Minute;
			sPMonthlySchedule.EndMinute = selectedDate3.Minute;
			int endDay = (sPMonthlySchedule.BeginDay = Convert.ToInt32(monthlyDateDropDown.SelectedValue, CultureInfo.InvariantCulture));
			sPMonthlySchedule.EndDay = endDay;
			return sPMonthlySchedule;
		}
		return null;
	}

	private void PopulateRecurrenceControl(SPSchedule schObject, bool enable)
	{
		Type type = schObject.GetType();
		if (type.Equals(typeof(SPOneTimeSchedule)))
		{
			onceDeployRadioButton.Checked = true;
			onceDateTimeControl.SelectedDate = ((SPOneTimeSchedule)schObject).Time;
		}
		else if (type.Equals(typeof(SPMinuteSchedule)))
		{
			minutelyDeployRadioButton.Checked = true;
			int interval = ((SPMinuteSchedule)schObject).Interval;
			if (minutelyIntervalDropDown.Items.FindByValue(interval.ToString(CultureInfo.InvariantCulture)) != null)
			{
				minutelyIntervalDropDown.SelectedValue = interval.ToString(CultureInfo.InvariantCulture);
				return;
			}
			minutelyDeployRadioButton.Checked = false;
			replaceScheduleBox.Checked = false;
			replaceScheduleBox.Visible = true;
			scheduleDescription.Visible = true;
		}
		else if (type.Equals(typeof(SPHourlySchedule)))
		{
			hourlyDeployRadioButton.Checked = true;
			hourlyMinuteTextBox.Text = ((SPHourlySchedule)schObject).BeginMinute.ToString(CultureInfo.InvariantCulture);
		}
		else if (type.Equals(typeof(SPDailySchedule)))
		{
			dailyDeployRadioButton.Checked = true;
			SPDailySchedule sPDailySchedule = schObject as SPDailySchedule;
			DateTime selectedDate = new DateTime(2000, 1, 1, sPDailySchedule.BeginHour, sPDailySchedule.BeginMinute, 0);
			dailyDateTimeControl.SelectedDate = selectedDate;
		}
		else if (type.Equals(typeof(SPWeeklySchedule)))
		{
			weeklyDeployRadioButton.Checked = true;
			SPWeeklySchedule sPWeeklySchedule = schObject as SPWeeklySchedule;
			weeklyDayDropDown.SelectedIndex = (int)sPWeeklySchedule.BeginDayOfWeek;
			DateTime selectedDate2 = new DateTime(2000, 1, 1, sPWeeklySchedule.BeginHour, sPWeeklySchedule.BeginMinute, 0);
			weeklyDateTimeControl.SelectedDate = selectedDate2;
		}
		else if (type.Equals(typeof(SPMonthlySchedule)))
		{
			monthlyDeployRadioButton.Checked = true;
			SPMonthlySchedule sPMonthlySchedule = schObject as SPMonthlySchedule;
			monthlyDateDropDown.SelectedIndex = checked(sPMonthlySchedule.BeginDay - 1);
			monthlyDateTimeControl.SelectedDate = new DateTime(2000, 1, 1, sPMonthlySchedule.BeginHour, sPMonthlySchedule.BeginMinute, 0);
		}
		else if (enable)
		{
			replaceScheduleBox.Checked = false;
			replaceScheduleBox.Visible = true;
			scheduleDescription.Visible = true;
		}
	}

	private void InitializeDefaultDateTimes()
	{
		onceDateTimeControl.MinDate = DateTime.Today;
		onceDateTimeControl.SelectedDate = DateTime.Now;
		DateTime selectedDate = new DateTime(2000, 1, 1, 3, 0, 0);
		dailyDateTimeControl.SelectedDate = selectedDate;
		weeklyDateTimeControl.SelectedDate = selectedDate;
		monthlyDateTimeControl.SelectedDate = selectedDate;
	}

	private void InitializeCalendarControl(DateTimeControl dateTime)
	{
		SPContext context = SPContext.GetContext(Context);
		CommonUtilities.InitializeDatePickerControl(context, dateTime, dateOnly: false, isRequiredField: false, useAsEndDate: false, useTimeZoneAdjustment: false);
	}
}
