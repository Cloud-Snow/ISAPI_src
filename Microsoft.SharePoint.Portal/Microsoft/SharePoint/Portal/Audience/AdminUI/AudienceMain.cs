using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.UserProfiles.AdminUI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AudienceMain : ProfileAdminPage
{
	internal const string QueryString_Error = "ErrorText";

	internal const string ID_ACTION = "__PAGEACTION__";

	internal const string ACTION_START = "START";

	internal const string ACTION_STOP = "STOP";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkStart;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelHyperLink lnkStop;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seNumAud;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seNumUncompiled;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCompStatus;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCompTime;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCompSche;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ControlPanelStatusRow seCompErr;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public AudienceMain()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		try
		{
			lnkStart.NavigateUrl = "javascript:PostWithAction('" + SPHttpUtility.NoEncode("Audience_Sched.aspx") + "','" + SPHttpUtility.NoEncode("START") + "');";
			lnkStop.NavigateUrl = "javascript:PostWithAction(null,'" + SPHttpUtility.NoEncode("STOP") + "');";
			string value = SPRequestParameterUtility.GetValue<string>(base.Request, "ErrorText");
			if (value != null && value.Length > 0)
			{
				PageLevelError1.ErrorText = value;
			}
			_ProcessRequestForm();
			_LoadStatusAndSettings();
			base.OnLoad(e);
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.Search_AccessDenied_Text;
		}
		catch (Exception ex2)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593443u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceMain.OnLoad(): {0}.", ex2);
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPPageContentManager.RegisterHiddenField(this, "__PAGEACTION__", "");
		string key = "_POSTLINKJS_";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key))
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key, _GeneratePostLinkJS());
		}
		base.OnPreRender(e);
	}

	private string _GeneratePostLinkJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
		string text = "?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", valueCheckType);
		stringBuilder.Append("\r\n\t\t\tfunction PostWithAction(target, action)\r\n\t\t\t{\t\r\n\t\t\t\tif (target == null) \r\n                                {\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__PAGEACTION__") + "\"].value = action; \r\n                                     document.forms[0].submit();\r\n                                }\r\n                                else\r\n                                {\r\n\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__PAGEACTION__") + "\"].value = action; \r\n                                     " + Page.ClientScript.GetPostBackEventReference(new PostBackOptions(this, string.Empty, "Audience_Sched.aspx" + text, autoPostBack: false, requiresJavaScriptProtocol: false, trackFocus: false, clientSubmit: true, performValidation: false, string.Empty)) + ";\r\n                                }\r\n\t\t\t}\r\n            ");
		return stringBuilder.ToString();
	}

	private void _ProcessRequestForm()
	{
		string value = SPRequestParameterUtility.GetValue<string>(base.Request, "__PAGEACTION__", SPRequestParameterSource.Form);
		string text;
		if (value != null && (text = value.Trim()) != null && text == "STOP")
		{
			Stop();
		}
	}

	private void Stop()
	{
		if (!(ProfileAdminPage.CurrentApplicationProxy != null))
		{
			return;
		}
		try
		{
			SPUtility.ValidateFormDigest();
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = ProfileAdminPage.CurrentApplicationProxy.GetProfileDatabaseSqlSession(ProfileAdminPage.CurrentPartitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "orgle_job_stop");
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.AudienceAdmin_Error_General_Text;
			ULS.SendTraceTag(929593444u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AudienceMain.Stop(): {0}.", ex);
		}
	}

	private void _LoadStatusAndSettings()
	{
		AudienceManager currentAudienceManager = ProfileAdminPage.CurrentAudienceManager;
		AudienceCollection audiences = currentAudienceManager.Audiences;
		bool compileInProgress = audiences.CompileInProgress;
		SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
		Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus scheduleTaskStatus = Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus.Unknown;
		uint num = 0u;
		seNumAud.Value1 = Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ToStringWithNumberFormat(audiences.Count, currentSiteContext, 0);
		seNumUncompiled.Value1 = Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ToStringWithNumberFormat(AudienceUIGlobal.GetUnCompiledCount(audiences), currentSiteContext, 0);
		seCompTime.Value1 = _GetCompileTime(compileInProgress, audiences);
		AudienceCompilationJob job = ProfileAdminPage.CurrentApplication.GetJob<AudienceCompilationJob>();
		seCompSche.Value1 = Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetScheduleString(job);
		seCompStatus.Value1 = _GetCompileStatus(compileInProgress, Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus.Ready);
		seCompSche.Value1NavigateUrl = "Audience_Sched.aspx";
		if (num != 0)
		{
			seCompErr.Value1LocId = LocStringId.AudienceAdmin_Compilation_FailToStart_Error_Text;
			seCompErr.Value1Color = "red";
		}
		else if (audiences.LastCompileError == null || audiences.LastCompileError.Trim().Length == 0)
		{
			seCompErr.Value1 = StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_Status_Errors_NoError_Text);
		}
		else
		{
			seCompErr.Value1 = audiences.LastCompileError;
			seCompErr.Value1Color = "red";
		}
		lnkStart.Visible = scheduleTaskStatus != Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus.Running && !compileInProgress;
		lnkStop.Visible = !lnkStart.Visible;
	}

	private string _GetCompileStatus(bool fIsCompileInProgress, Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus status)
	{
		if (fIsCompileInProgress)
		{
			return StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_Status_Compiling_Text);
		}
		if (Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.ScheduleTaskStatus.Running == status)
		{
			return StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_Status_Stopping_Text);
		}
		return StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_Status_Idle_Text);
	}

	private string _GetCompileTime(bool fIsCompileInProgress, AudienceCollection AudColl)
	{
		string text = null;
		if (fIsCompileInProgress)
		{
			DateTime lastCompileStartTime = AudColl.LastCompileStartTime;
			text = _DateTimeDisplay(lastCompileStartTime);
			if (!Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.IsDateTimeValid(lastCompileStartTime))
			{
				return text;
			}
			return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_CompTime_Started_Text), new object[1] { text });
		}
		DateTime lastCompileFinishTime = AudColl.LastCompileFinishTime;
		text = _DateTimeDisplay(lastCompileFinishTime);
		if (!Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.IsDateTimeValid(lastCompileFinishTime))
		{
			return text;
		}
		return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_CompTime_Ended_Text), new object[1] { text });
	}

	private string _DateTimeDisplay(DateTime dtInUTC)
	{
		if (Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.IsDateTimeValid(dtInUTC))
		{
			SiteInfo siteInfo = SiteInfo.GetSiteInfo();
			return siteInfo.FormatShortDateAndTimeFromUniversalTime(dtInUTC);
		}
		return StringResourceManager.GetString(LocStringId.AudienceAdminMain_AudSetting_CompTime_NA_Text);
	}
}
