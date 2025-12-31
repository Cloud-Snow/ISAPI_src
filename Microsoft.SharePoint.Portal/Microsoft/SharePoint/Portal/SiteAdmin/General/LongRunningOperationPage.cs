using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.SiteAdmin.General;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("This class is obsolete.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class LongRunningOperationPage : SiteAdminPage
{
	private const string m_strJobIdParameterName = "JobId";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageHeadTags PageHeadTags;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc WaitMessage;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Literal pageTitle;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Literal pageTitleInTitleArea;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Label StatusDescription;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl AllOperationsStatus;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl ProgressTable;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl CompletedCell;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl UncompletedCell;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl WaitMessageTable;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected HtmlContainerControl StatusDescriptionMessageTable;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm InputForm;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormClientButtonAtBottom RetryButton;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormClientButtonAtBottom OkButton;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string JobIdParameterName => "JobId";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Guid JobId
	{
		get
		{
			string text = (string)ViewState["JobId"];
			if (text != null && text.Length > 0)
			{
				return new Guid(text);
			}
			return Guid.Empty;
		}
		set
		{
			ViewState["JobId"] = value.ToString();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LongRunningOperationPage()
	{
		base.Load += OnLoadHandler;
	}

	private void OnLoadHandler(object sender, EventArgs e)
	{
		if (!base.IsPostBack)
		{
			try
			{
				Guid? value = SPRequestParameterUtility.GetValue<Guid?>(base.Request, JobIdParameterName);
				if (value.HasValue)
				{
					JobId = value.Value;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(930115174u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.High, "LongRunningOperation: Exception thrown converting job ID string into a Guid. {0}", ex);
				PageLevelError.ErrorTextLocId = LocStringId.LongRunningOper_EmptyOrInvalidJobId_Error;
				JobId = Guid.Empty;
				return;
			}
		}
		OkButton.ClientOnClickScript = "STSNavigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.SiteAdminPageUrl("default.aspx")) + "');";
		SPSite site = SiteInfo.CurrentWeb().Site;
		_ = site.RootWeb;
		if (JobId == Guid.Empty)
		{
			LongRunningOperationStatusBucket[] allJobs = LongRunningOperationStatusBucket.GetAllJobs(site, PortalContext.Current);
			if (allJobs == null || allJobs.Length <= 0)
			{
				WaitMessage.TextLocId = LocStringId.LongRunningOper_NoActiveJobs_Text;
				return;
			}
			StringBuilder stringBuilder = new StringBuilder(1024);
			pageTitle.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.LR_AllJobsTitle));
			pageTitleInTitleArea.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.LR_AllJobsTitle));
			LongRunningOperationStatusBucket[] array = allJobs;
			foreach (LongRunningOperationStatusBucket longRunningOperationStatusBucket in array)
			{
				stringBuilder.Append("<div><br><a href=\"");
				stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(SPAlternateUrl.ContextUri.ToString() + "?" + JobIdParameterName + "=" + longRunningOperationStatusBucket.JobId.ToString())));
				stringBuilder.Append("\">");
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_JobId_Text), new object[1] { SPHttpUtility.HtmlEncode(longRunningOperationStatusBucket.JobId.ToString()) }));
				stringBuilder.Append("</a></div><div>");
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_Started_Text), new object[1] { SPHttpUtility.HtmlEncode(SiteInfo.GetSiteInfo().FormatShortDateAndTimeFromUniversalTime(longRunningOperationStatusBucket.Started)) }));
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.LongRunningOper_FieldSeparator_Text));
				stringBuilder.Append(' ');
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_LastUpdated_Text), new object[1] { SPHttpUtility.HtmlEncode(SiteInfo.GetSiteInfo().FormatShortDateAndTimeFromUniversalTime(longRunningOperationStatusBucket.LastUpdated)) }));
				stringBuilder.Append("</div><div style=\"padding-left: 20px;\">");
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_Status_Text), new object[1] { SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(longRunningOperationStatusBucket.StatusAsString) }));
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.LongRunningOper_FieldSeparator_Text));
				stringBuilder.Append(' ');
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_UserName_Text), new object[1] { SPHttpUtility.HtmlEncode(longRunningOperationStatusBucket.UserName) }));
				stringBuilder.Append(StringResourceManager.GetString(LocStringId.LongRunningOper_FieldSeparator_Text));
				stringBuilder.Append(' ');
				stringBuilder.Append(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LongRunningOper_Progress_Text), new object[2] { longRunningOperationStatusBucket.OperationsPerformed, longRunningOperationStatusBucket.TotalOperationsToBePerformed }));
				stringBuilder.Append("</div>");
			}
			AllOperationsStatus.Visible = true;
			AllOperationsStatus.InnerHtml = stringBuilder.ToString();
			return;
		}
		LongRunningOperationStatusBucket longRunningOperationStatusBucket2 = null;
		try
		{
			longRunningOperationStatusBucket2 = LongRunningOperationJob.GetJobStatus(site, PortalContext.Current, JobId);
			if (longRunningOperationStatusBucket2 == null)
			{
				PageLevelError.ErrorTextLocId = LocStringId.LongRunningOper_InvalidJobId_Error;
				JobId = Guid.Empty;
				return;
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(930115175u, ULSCat.msoulscat_SPS_Administration, ULSTraceLevel.High, "LongRunningOperation: Exception thrown converting job ID string into a Guid. {0}", ex2);
			PageLevelError.ErrorTextLocId = LocStringId.LongRunningOper_InvalidJobId_Error;
			JobId = Guid.Empty;
			return;
		}
		bool flag = false;
		pageTitle.Text = SPHttpUtility.HtmlEncode(longRunningOperationStatusBucket2.JobTitle);
		pageTitleInTitleArea.Text = SPHttpUtility.HtmlEncode(longRunningOperationStatusBucket2.JobTitle);
		if (longRunningOperationStatusBucket2.Status == LongRunningOperationStatus.Failed)
		{
			flag = true;
			WaitMessage.TextLocId = LocStringId.LongRunningOper_JobFailed_Error;
		}
		else if (longRunningOperationStatusBucket2.Status == LongRunningOperationStatus.Running && longRunningOperationStatusBucket2.HasTimedOut)
		{
			flag = true;
			WaitMessage.TextLocId = LocStringId.LongRunningOper_JobDidNotComplete_Error;
		}
		if (flag || longRunningOperationStatusBucket2.Status == LongRunningOperationStatus.Successful)
		{
			StatusDescription.Text = SPHttpUtility.NoEncode(longRunningOperationStatusBucket2.StatusDescription);
			ProgressTable.Visible = false;
			WaitMessageTable.Visible = false;
			InputForm.Visible = true;
			OkButton.ClientOnClickScript = "STSNavigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(longRunningOperationStatusBucket2.NavigateWhenDoneUrl) + "');";
			if (longRunningOperationStatusBucket2.RetryNavigateUrl != null && longRunningOperationStatusBucket2.RetryNavigateUrl.Length > 0)
			{
				RetryButton.Visible = true;
				RetryButton.ClientOnClickScript = "STSNavigate('" + SPHttpUtility.EcmaScriptStringLiteralEncode(longRunningOperationStatusBucket2.RetryNavigateUrl) + "');";
			}
			return;
		}
		PageHeadTags.RefreshInterval = 4;
		ProgressTable.Visible = true;
		InputForm.Visible = false;
		if (longRunningOperationStatusBucket2.Status == LongRunningOperationStatus.NotStarted)
		{
			WaitMessage.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.LongRunningOper_StartingStatusMessage_Text));
		}
		else
		{
			WaitMessage.Text = SPHttpUtility.NoEncode(longRunningOperationStatusBucket2.WaitMessage);
			StatusDescription.Text = SPHttpUtility.NoEncode(longRunningOperationStatusBucket2.StatusDescription);
		}
		int num = 0;
		if (longRunningOperationStatusBucket2.OperationsPerformed > 0 && longRunningOperationStatusBucket2.TotalOperationsToBePerformed > 0)
		{
			num = ((longRunningOperationStatusBucket2.OperationsPerformed >= longRunningOperationStatusBucket2.TotalOperationsToBePerformed) ? 99 : (checked(longRunningOperationStatusBucket2.OperationsPerformed * 100) / longRunningOperationStatusBucket2.TotalOperationsToBePerformed));
		}
		CompletedCell.Attributes["width"] = string.Format(CultureInfo.CurrentCulture, "{0}%", new object[1] { num });
		UncompletedCell.Attributes["width"] = string.Format(CultureInfo.CurrentCulture, "{0}%", new object[1] { checked(100 - num) });
	}
}
