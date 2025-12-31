using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.SiteDirectory;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.SiteAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class LinksCheckerJobSettings : GlobalAdminPageBase
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormTextBox ViewUrlsTextBox;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormCheckBox UpdateSitePropertiesCheckBox;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator ViewUrlsValidator;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		string script = "\r\n\t\t        AttachEvent('submit', Sharepoint_CheckForExistingPost, document.forms[0]);\r\n\t\t        var PostInProgress = false;\r\n\t\t        function Sharepoint_CheckForExistingPost()\r\n\t\t        {\r\n                    if (PostInProgress) \r\n\t\t\t        {\r\n\t\t\t\t        event.returnValue = false;\r\n\t\t\t\t        window.status = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_PostInProgress)) + "';\r\n\t\t\t        }\r\n\t\t\t        else \r\n\t\t\t        {\r\n\t\t\t\t        PostInProgress = true;\r\n\t\t\t        }\r\n\t\t        }\r\n";
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "PageBaseCheckPostCheck", script);
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			PopulateViewUrls();
			string urlReferer = PageInfo.GetPageInfo().UrlReferer;
			if (urlReferer != null && urlReferer.Length > 0 && SPUrlUtility.IsProtocolAllowed(urlReferer))
			{
				ViewState["Referrer"] = urlReferer;
			}
			else
			{
				ViewState["Referrer"] = "/";
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnSave_Click(object sender, EventArgs e)
	{
		if (Page.IsValid)
		{
			SaveViewUrls();
			RedirectToReferrer();
		}
	}

	private void RedirectToReferrer()
	{
		if (ViewState["Referrer"] != null)
		{
			SPUtility.Redirect(ViewState["Referrer"].ToString(), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	private void PopulateViewUrls()
	{
		SPTimerService timerService = SPFarm.Local.TimerService;
		if (null != timerService)
		{
			LinksCheckerJob value = timerService.JobDefinitions.GetValue<LinksCheckerJob>("SPS-SiteDirectoryLinksChecker");
			if (null != value)
			{
				ViewUrlsTextBox.Text = value.SiteDirectoryConfig;
				UpdateSitePropertiesCheckBox.Checked = value.IsMetaDataSyncEnabled;
			}
			return;
		}
		throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksChecker_TimerServiceNotFound));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void ValidateViewUrls(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		string text = ViewUrlsTextBox.Text;
		if (text == null || string.IsNullOrEmpty(text.Trim()))
		{
			return;
		}
		string[] array = text.Split(',');
		if (array.Length == 0)
		{
			e.IsValid = false;
			ViewUrlsValidator.ErrorMessage = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.LinksCheckerJob_InvalidViewData));
			return;
		}
		string[] array2 = array;
		foreach (string text2 in array2)
		{
			if (string.IsNullOrEmpty(text2) || string.IsNullOrEmpty(text2.Trim()))
			{
				continue;
			}
			SPWeb currentWeb = null;
			SPList list = null;
			SPView sPView = null;
			try
			{
				sPView = SiteDirectoryUtil.GetViewHierarchy(text2, out currentWeb, out list);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947352371u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "An exception occurred in LinksCheckerJobSettings.ValidateViewUrls(): {0}", ex.ToString());
				e.IsValid = false;
				ViewUrlsValidator.ErrorMessage = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LinksCheckerJob_InvalidView), new object[1] { text2.Trim() }));
				break;
			}
			finally
			{
				SPSite sPSite = null;
				if (currentWeb != null)
				{
					sPSite = currentWeb.Site;
					currentWeb.Close();
				}
				sPSite?.Close();
			}
			if (sPView == null)
			{
				e.IsValid = false;
				ViewUrlsValidator.ErrorMessage = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LinksCheckerJob_InvalidView), new object[1] { text2.Trim() }));
				break;
			}
		}
	}

	private void SaveViewUrls()
	{
		string text = ViewUrlsTextBox.Text;
		SPTimerService timerService = SPFarm.Local.TimerService;
		if (null != timerService)
		{
			LinksCheckerJob linksCheckerJob = timerService.JobDefinitions.GetValue<LinksCheckerJob>("SPS-SiteDirectoryLinksChecker");
			if (null == linksCheckerJob)
			{
				linksCheckerJob = new LinksCheckerJob(timerService);
				linksCheckerJob.SetDefaults();
			}
			linksCheckerJob.SiteDirectoryConfig = text;
			linksCheckerJob.IsMetaDataSyncEnabled = UpdateSitePropertiesCheckBox.Checked;
			linksCheckerJob.Update();
			return;
		}
		throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksChecker_TimerServiceNotFound));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LinksCheckerJobSettings()
	{
	}
}
