using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchConfigWizardFinish : SearchConfigWizardBase
{
	private const string SearchAppName = "Search Application";

	private const string ContentApplicationPoolName = "SharePoint - 80";

	private const string thisRegularPageUrl = "/_admin/search/SearchConfigWizardFinish.aspx";

	private const string thisDialogPageUrl = "/_admin/search/TopologyConfigFinish.aspx";

	private const string COMPLETE_SUCCESS_RESOURCE_ID = "SearchServerWizard_Completed_Success_Description";

	private const string COMPLETENOSC_SUCCESS_RESOURCE_ID = "SearchServerWizard_CompletedNoSC_Success_Description";

	protected Label TextInPlaceHolderMain;

	protected Label mainMessage;

	protected Button CancelButton;

	private Guid searchAppGuid = Guid.Empty;

	private Microsoft.Office.Server.Search.Internal.UI.SearchConfigWizardFinishMessage messageHelper;

	private bool isPopUI;

	private DateTime startTime;

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId currentStage;

	private bool isFirstProgressText;

	private bool MissionComplete
	{
		get
		{
			if (base.Request == null || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(base.Request.QueryString["result"]))
			{
				return false;
			}
			return true;
		}
	}

	private Microsoft.Office.Server.Search.Internal.UI.SearchConfigWizardFinishMessage MessageHelper
	{
		get
		{
			if (messageHelper == null)
			{
				Interlocked.CompareExchange(ref messageHelper, new Microsoft.Office.Server.Search.Internal.UI.SearchConfigWizardFinishMessage(base.CurrentSearchConfigWizard), null);
			}
			return messageHelper;
		}
	}

	private string SuccessPageUrl
	{
		get
		{
			if (isPopUI)
			{
				return "/_admin/search/TopologyConfigFinish.aspx";
			}
			return "/_admin/search/SearchConfigWizardFinish.aspx";
		}
	}

	private string FailurePageUrl => SuccessPageUrl;

	private DateTime StartTime
	{
		get
		{
			return startTime;
		}
		set
		{
			startTime = value;
		}
	}

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId CurrentStage
	{
		get
		{
			return currentStage;
		}
		set
		{
			currentStage = value;
		}
	}

	internal override string PageToRedirectOnCancel
	{
		get
		{
			string text = "/searchadministration.aspx";
			if (isPopUI)
			{
				text += "&IsDlg=1";
			}
			return text;
		}
	}

	private string SuccessRedirectPage
	{
		get
		{
			string text = (base.IsNewSSA ? "new" : "edit");
			return SuccessPageUrl + "?result=success&mode=" + text + "&appid=" + searchAppGuid.ToString();
		}
	}

	private string FailureRedirectPage
	{
		get
		{
			string text = (base.IsNewSSA ? "new" : "edit");
			return FailurePageUrl + "?result=failure&mode=" + text + "&appid=" + searchAppGuid.ToString();
		}
	}

	protected override void OnInit()
	{
		base.OnInit();
		pageDescriptiveText.Visible = false;
		TextInPlaceHolderMain.Visible = false;
		if (CancelButton != null)
		{
			CancelButton.Visible = false;
		}
		isPopUI = SPContext.Current.IsPopUI;
		if (isPopUI)
		{
			((DialogMaster)Page.Master).OkButton.Click += BtnOk_Click;
		}
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardSearchApi.InSearchConfigWizardHttpContext = false;
		string text = base.Request.QueryString["result"];
		if (!MissionComplete)
		{
			return;
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(text))
		{
			ULS.SendTraceTag(1684891957u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page: '{0}' in QueryString is null.", text);
			throw new ArgumentNullException("result");
		}
		string text2 = base.Request.QueryString["mode"];
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(text2))
		{
			ULS.SendTraceTag(1684891958u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page: 'mode' in QueryString is null.");
			throw new ArgumentNullException("id");
		}
		if (text != "success" && text != "failure")
		{
			ULS.SendTraceTag(1684891959u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page: 'result' in QueryString is out of range.");
			throw new ArgumentOutOfRangeException("result", text, string.Empty);
		}
		if ((text == "success" || text2 != "new") && base.CurrentSearchApplication == null)
		{
			ULS.SendTraceTag(1684891960u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page: on success or edit mode, CurrentSearchApplication cannot be null.");
			throw new ArgumentNullException("CurrentSearchApplication");
		}
		if (text == "failure")
		{
			pageDescriptiveText.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyConfigFinish_Failure_DescriptiveText);
			mainMessage.Text = pageDescriptiveText.Text;
			TextInPlaceHolderMain.Visible = true;
			Microsoft.Office.Server.Search.Administration.SearchConfigWizard searchConfigWizard = ((text2 == "new") ? Microsoft.Office.Server.Search.Administration.SearchConfigWizard.FarmSearchConfigWizard : base.CurrentSearchConfigWizard);
			searchConfigWizard.RefreshContext();
			TextInPlaceHolderMain.Text = searchConfigWizard.TimerJobFailureMessage + "<br>" + DateTime.Now.ToString(CultureInfo.CurrentUICulture);
		}
		switch (text2)
		{
		case "new":
			if (text == "success")
			{
				if (base.CurrentSearchApplication.DefaultSearchProvider != SearchProvider.FASTSearch)
				{
					pageDescriptiveText.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyConfigFinish_NewSSA_Successe_DescriptiveText), new object[1] { base.CurrentSearchApplication.Name });
				}
				else
				{
					pageDescriptiveText.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyConfigFinish_NewFASTSSA_Success_DescriptiveText), new object[1] { base.CurrentSearchApplication.Name });
				}
				mainMessage.Text = pageDescriptiveText.Text;
			}
			break;
		case "edit":
			if (text == "success")
			{
				if (isPopUI)
				{
					pageDescriptiveText.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyConfigFinish_EditSSA_Successe_DescriptiveText), new object[1] { base.CurrentSearchApplication.Name });
					mainMessage.Text = pageDescriptiveText.Text;
				}
				else
				{
					pageDescriptiveText.Text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_Finish_PageDescriptive_Text), new object[1] { base.CurrentSearchApplication.Name });
					mainMessage.Text = pageDescriptiveText.Text;
				}
			}
			break;
		default:
			ULS.SendTraceTag(1684891961u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page: 'mode' in QueryString is out of range.");
			throw new ArgumentOutOfRangeException("id", text2, string.Empty);
		}
		if (!isPopUI)
		{
			BtnOkBottom.Text = SearchConfigWizardBase.OKButtonText;
			BtnCancelBottom.Visible = false;
			BtnOkBottom.Focus();
		}
	}

	protected override void OnGetPage()
	{
		base.OnGetPage();
		if (MissionComplete)
		{
			return;
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			throw new ArgumentNullException("web");
		}
		bool allowUnsafeUpdates = contextWeb.AllowUnsafeUpdates;
		try
		{
			if (!contextWeb.AllowUnsafeUpdates)
			{
				contextWeb.AllowUnsafeUpdates = true;
			}
			Commit();
		}
		finally
		{
			if (contextWeb.AllowUnsafeUpdates != allowUnsafeUpdates)
			{
				contextWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	protected override string GetNextPageUrl()
	{
		return nextScenarioPageUrl;
	}

	protected override void BtnOk_Click(object sender, EventArgs args)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     if(null!=window.frameElement) \r\n                         window.frameElement.commonModalDialogClose(1, null);\r\n                     </script>", addScriptTags: false);
			return;
		}
		string url = ((!(base.CurrentSearchApplicationGuid == Guid.Empty)) ? string.Format(CultureInfo.InvariantCulture, "{0}?{1}={2}", new object[3]
		{
			"/searchadministration.aspx",
			SearchConfigWizardBase.AppIdQueryKey,
			base.CurrentSearchApplicationGuid.ToString()
		}) : "/searchfarmdashboard.aspx");
		SPUtility.Redirect(url, SPRedirectFlags.Static, HttpContext.Current);
	}

	protected override void OnOkButtonClicked()
	{
		Commit();
	}

	protected void BtnCancel_FinishPage_Click(object sender, EventArgs args)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">if(null!=window.frameElement) window.frameElement.cancelPopUp();</script>", addScriptTags: false);
			return;
		}
		string text = "/searchadministration.aspx";
		if (base.Request.QueryString["fwd"] != null)
		{
			text = "/searchfarmdashboard.aspx";
		}
		else
		{
			Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition job = Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.GetJob(base.CurrentSearchConfigWizard);
			text = "/searchadministration.aspx";
			Guid guid = ((job == null) ? searchAppGuid : job.SearchAppGuid);
			if (guid != Guid.Empty)
			{
				text = string.Format(CultureInfo.InvariantCulture, "{0}?appid={1}", new object[2]
				{
					"/searchadministration.aspx",
					guid.ToString()
				});
			}
		}
		SPUtility.Redirect(text, SPRedirectFlags.Static, HttpContext.Current);
	}

	private void EnterStage(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stage)
	{
		base.CurrentSearchConfigWizard.RefreshContext();
		StartTime = base.CurrentSearchConfigWizard.GetProvisionStartingTime(stage);
		CurrentStage = stage;
	}

	private void Commit()
	{
		if (base.CurrentSearchConfigWizard.SearchAppGuid != Guid.Empty)
		{
			ULS.SendTraceTag(1684892208u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish.Commit() sets searchAppGuid to {0}.", base.CurrentSearchConfigWizard.SearchAppGuid);
			searchAppGuid = base.CurrentSearchConfigWizard.SearchAppGuid;
		}
		string strRedirectPage = FailureRedirectPage;
		string text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizardFinish_LongOperation_LeadingHTML), new object[1] { base.CurrentSearchConfigWizard.SearchAppName });
		string text2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.multipages_direction_left_align_value);
		text = string.Format(CultureInfo.InvariantCulture, "<div align=\"{0}\">&nbsp;&nbsp;&nbsp;{1}</div>", new object[2] { text2, text });
		string progressSpanText = Microsoft.Office.Server.Search.Internal.UI.SearchConfigWizardFinishMessage.GetProgressSpanText();
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageInProgress = base.CurrentSearchConfigWizard.GetSearchConfigurationActionList()[0];
		progressSpanText += MessageHelper.GetProgressText(stageInProgress, DateTime.Now);
		isFirstProgressText = true;
		CurrentStage = Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.FirstStage;
		CultureInfo currentUICulture = CultureInfo.CurrentUICulture;
		SPStatefulLongOperation.Begin(text, progressSpanText, delegate(SPStatefulLongOperation longOperation)
		{
			try
			{
				longOperation.Run(delegate(SPLongOperationState longOperationState)
				{
					Thread.CurrentThread.CurrentUICulture = currentUICulture;
					if (SPServer.LocalServerRole == SPServerRole.SingleServer)
					{
						ULS.SendTraceTag(7905476u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
						ConfigureSearchApplication(longOperationState, ref strRedirectPage);
					}
					else
					{
						ExecuteConfigurationTimerJob(longOperationState, ref strRedirectPage);
					}
				});
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(1684892469u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchConfigWizardFinish page failed with exception.");
			}
			finally
			{
				longOperation.End(strRedirectPage, SPRedirectFlags.Static, Context, null);
				ULS.SendTraceTag(1684892470u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchConfigWizardFinish.Commit(...). Redirection is complete: {0}.", strRedirectPage);
			}
		});
	}

	private void ExecuteConfigurationTimerJob(SPLongOperationState longOperationState, ref string strRedirectPage)
	{
		ULS.SendTraceTag(1684892209u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish.Commit(): try to GetJob first.");
		Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition searchConfigurationJobDefinition = Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.GetJob(base.CurrentSearchConfigWizard);
		if (searchConfigurationJobDefinition == null || searchConfigurationJobDefinition.JobStatus != Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Running)
		{
			if (searchConfigurationJobDefinition == null)
			{
				ULS.SendTraceTag(1684892210u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish.Commit(): there is no existing job. Create a new one.");
			}
			else
			{
				ULS.SendTraceTag(1684892211u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish.Commit(): there is an existing job with status: {0}", searchConfigurationJobDefinition.JobStatus.ToString());
			}
			searchConfigurationJobDefinition = Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.Create(base.CurrentSearchConfigWizard);
		}
		else
		{
			ULS.SendTraceTag(1684892212u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish.Commit(): there is a running job. Hook up to it.");
		}
		Guid id = searchConfigurationJobDefinition.Id;
		ULS.SendTraceTag(1684892213u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob Id is {0}.", id);
		ULS.SendTraceTag(1684892214u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page searchAppGuid = {0} before starting the timer job. ", searchAppGuid.ToString());
		while (true)
		{
			for (int i = 0; i < 3; i++)
			{
				UpdateProgressText(longOperationState);
				Thread.Sleep(1000);
			}
			searchConfigurationJobDefinition = Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.GetJob(base.CurrentSearchConfigWizard);
			if (searchConfigurationJobDefinition == null)
			{
				if (searchAppGuid == Guid.Empty)
				{
					ULS.SendTraceTag(1684892215u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish failed to retrieve the new SearchAppGuid from SearchConfigurationTimerJob.");
				}
				base.CurrentSearchConfigWizard.RefreshContext();
				if (base.CurrentSearchConfigWizard.TimerJobExitStatus == Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Pass)
				{
					if (base.IsNewSSA)
					{
						searchAppGuid = base.CurrentSearchConfigWizard.NewCreatedSearchAppGuid;
						ULS.SendTraceTag(1684892216u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page loads the new SearchGuid: {0}.", searchAppGuid);
					}
					ULS.SendTraceTag(1684892217u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob running job succeeded.");
					strRedirectPage = SuccessRedirectPage;
				}
				else
				{
					ULS.SendTraceTag(1684892464u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob running job failed.");
					strRedirectPage = FailureRedirectPage;
				}
				return;
			}
			if (searchConfigurationJobDefinition.SearchAppGuid != Guid.Empty && searchConfigurationJobDefinition.SearchAppGuid != searchAppGuid)
			{
				ULS.SendTraceTag(1684892465u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizardFinish page searchAppGuid changed from {0} to {1}.", searchAppGuid.ToString(), searchConfigurationJobDefinition.SearchAppGuid.ToString());
				searchAppGuid = searchConfigurationJobDefinition.SearchAppGuid;
			}
			if (searchConfigurationJobDefinition.JobStatus != Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Running)
			{
				break;
			}
			if (CurrentStage != searchConfigurationJobDefinition.CurrentStageId)
			{
				EnterStage(searchConfigurationJobDefinition.CurrentStageId);
			}
		}
		switch (searchConfigurationJobDefinition.JobStatus)
		{
		case Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Pass:
			ULS.SendTraceTag(1684892466u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob passed.");
			strRedirectPage = SuccessRedirectPage;
			break;
		case Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus.Fail:
		{
			ULS.SendTraceTag(1684892467u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationTimerJob failed at stage: {0}.", searchConfigurationJobDefinition.CurrentStageId.ToString());
			strRedirectPage = strRedirectPage + "&text=" + searchConfigurationJobDefinition.CurrentStageId;
			Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId searchConfigWizardFinishStageId = CurrentStage;
			if (searchConfigWizardFinishStageId == Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchService)
			{
				strRedirectPage += string.Format(CultureInfo.InvariantCulture, "&id={0}", new object[1] { SPServer.Local.Id });
			}
			break;
		}
		}
	}

	private void ConfigureSearchApplication(SPLongOperationState longOperationState, ref string strRedirectPage)
	{
		try
		{
			List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> searchConfigurationActionList = base.CurrentSearchConfigWizard.GetSearchConfigurationActionList();
			foreach (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId item in searchConfigurationActionList)
			{
				base.CurrentSearchConfigWizard.SetProvisionStartingTime(item, DateTime.Now);
				EnterStage(item);
				UpdateProgressText(longOperationState);
				switch (item)
				{
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchService:
					base.FarmSearchConfigWizard.UpdateSearchService();
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchServiceApplication:
				{
					SearchServiceApplication searchServiceApplication = base.CurrentSearchConfigWizard.ProvisionSearchServiceApplication();
					if (searchServiceApplication == null)
					{
						ULS.SendTraceTag(1718891824u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ProvisionSearchServiceApplication returns a null SSA.");
						throw new ArgumentNullException("ssa");
					}
					if (searchAppGuid != searchServiceApplication.Id)
					{
						ULS.SendTraceTag(1718891825u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Guid of the newly creted SearchService Application: {0}.", searchAppGuid.ToString());
						searchAppGuid = searchServiceApplication.Id;
					}
					break;
				}
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.UpdateProperty:
					base.CurrentSearchConfigWizard.UpdateProperties();
					break;
				}
				base.CurrentSearchConfigWizard.SetProvisionTime(CurrentStage, DateTime.Now - base.CurrentSearchConfigWizard.GetProvisionStartingTime(CurrentStage));
			}
			ULS.SendTraceTag(1718891826u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigurationJobDefinition.ExecuteTimerJob passed.");
			Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.ResetWelcomePage();
			strRedirectPage = SuccessRedirectPage;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1718891827u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchCongiWizardFinish.ConfigureSearchApplication failed with exception at stage: {0}.", CurrentStage.ToString());
			strRedirectPage = strRedirectPage + "&text=" + CurrentStage;
			throw;
		}
		finally
		{
			base.CurrentSearchConfigWizard.ClearTopologySettings();
		}
	}

	private void UpdateProgressText(SPLongOperationState state)
	{
		if (CurrentStage == Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.FirstStage)
		{
			state.Status = string.Empty;
			return;
		}
		string progressText = MessageHelper.GetProgressText(CurrentStage, StartTime);
		if (isFirstProgressText)
		{
			progressText = "<span id='lroProgressText'></span>\r\n                               <script>\r\n                                lroMarkerSpan = document.getElementById('lroProgressText');\r\n                                if (lroMarkerSpan != null)\r\n                                {\r\n                                    lroProgressSpan = lroMarkerSpan.parentNode;\r\n                                    if (lroProgressSpan != null)\r\n                                    {\r\n                                        lroProgressSpan.innerHTML = '" + SPEncode.ScriptEncode("<br /><br />" + progressText) + "'\r\n                                    }\r\n                                }\r\n                            </script>";
			isFirstProgressText = false;
		}
		else
		{
			progressText = "\r\n                                    <script>\r\n                                        if (lroProgressSpan != null)\r\n                                        {\r\n                                            lroProgressSpan.innerHTML = '" + SPEncode.ScriptEncode("<br /><br />" + progressText) + "'\r\n                                        }\r\n                                    </script>";
		}
		state.Status = progressText;
	}
}
