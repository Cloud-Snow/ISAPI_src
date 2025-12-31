using System;
using System.Drawing;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.UserProfiles.ADImport;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ManageUserProfileServiceApplicationBase : ProfileAdminPage
{
	internal const string ID_ACTION = "__PAGEACTION__";

	internal const string ACTION_START = "START";

	internal const string ACTION_STOP = "STOP";

	internal const string JobIdQueryString = "JobId";

	protected LabelLoc lblProxyError;

	private string m_applicationId = string.Empty;

	internal string ApplicationId
	{
		get
		{
			if (string.IsNullOrEmpty(m_applicationId) && null != ProfileAdminPage.CurrentApplication)
			{
				m_applicationId = ProfileAdminPage.CurrentApplication.Id.ToString();
			}
			return m_applicationId;
		}
		set
		{
			m_applicationId = value;
		}
	}

	public ManageUserProfileServiceApplicationBase()
	{
	}

	protected void SetPageStrings()
	{
		ApplicationId = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ApplicationID");
		string valueToEncode = ((ProfileAdminPage.CurrentApplication != null) ? ProfileAdminPage.CurrentApplication.Name : string.Empty);
		PageTitle1.EncodedText += SPHttpUtility.HtmlEncode(valueToEncode);
		PageHeader1.EncodedText += SPHttpUtility.HtmlEncode(valueToEncode);
	}

	protected override void OnPreRender(EventArgs e)
	{
		string key = "__appendapplicationidandnavigate__";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key))
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key, _AppendApplicationIdAndNavigateJS());
		}
		if (!ProfileAdminPage.IsTenantAdmin && !ProfileAdminPage.CurrentApplicationProxy.IsUpscaleILMUsed)
		{
			string key2 = "___appendjobidandnavigatetojobscheduler__";
			if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key2))
			{
				SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key2, _AppendJobIdAndNavigateToJobSchedulerJS());
			}
		}
		string key3 = "__appendapplicationidandsetpermissions__";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key3))
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key3, _AppendApplicationIdAndOpenPermissionsDialogJS());
		}
		SPPageContentManager.RegisterHiddenField(this, "__PAGEACTION__", "");
		string key4 = "_POSTLINKJS_";
		if (!SPPageContentManager.IsClientScriptBlockRegistered(this, key4))
		{
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), key4, _GeneratePostLinkJS());
		}
		base.OnPreRender(e);
	}

	protected void TestProxyConnection()
	{
		if ((!ProfileAdminPage.IsTenantAdmin && UserProfileApplicationProxy.GetProxy(ProfileAdminPage.CurrentApplication) == null) || ProfileAdminPage.CurrentApplicationProxy == null)
		{
			lblProxyError.TextLocId = LocStringId.UserProfileApp_NoConnectionError;
			lblProxyError.ForeColor = Color.Red;
		}
	}

	private string _GeneratePostLinkJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		string text = "?" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", ApplicationId);
		stringBuilder.Append("\r\n\t\t\tfunction PostWithAction(target, action)\r\n\t\t\t{\t\r\n\t\t\t\tif (target == null) \r\n                                {\r\n                                     document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__PAGEACTION__") + "\"].value = action; \r\n                                     document.forms[0].submit();\r\n                                }\r\n                                else\r\n                                {\r\n                                    document.forms[0].elements[\"" + SPHttpUtility.NoEncode("__PAGEACTION__") + "\"].value = action; \r\n                                     " + Page.ClientScript.GetPostBackEventReference(new PostBackOptions(this, string.Empty, "Audience_Sched.aspx" + text, autoPostBack: false, requiresJavaScriptProtocol: false, trackFocus: false, clientSubmit: true, performValidation: false, string.Empty)) + ";\r\n                                }\r\n\t\t\t}\r\n            ");
		return stringBuilder.ToString();
	}

	private string _AppendApplicationIdAndNavigateJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n\t\t\tfunction AppendApplicationIdAndNavigate(url)\r\n\t\t\t{\r\n                            window.location = url + \"" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", ApplicationId) + "\";\r\n\t\t\t}\r\n            ");
		return stringBuilder.ToString();
	}

	private static string _AppendJobIdAndNavigateToJobSchedulerJS()
	{
		UserProfileApplicationProxy currentApplicationProxy = ProfileAdminPage.CurrentApplicationProxy;
		if (currentApplicationProxy.IsUpscaleILMUsed)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder(1024);
		Guid guid = Guid.Empty;
		if (!currentApplicationProxy.NoILMUsed)
		{
			UserProfileImportJob job = ProfileAdminPage.CurrentApplication.GetJob<UserProfileImportJob>();
			if (job != null)
			{
				guid = job.Id;
			}
		}
		else
		{
			UserProfileADImportJob job2 = ProfileAdminPage.CurrentApplication.GetJob<UserProfileADImportJob>();
			if (job2 != null)
			{
				guid = job2.Id;
			}
		}
		stringBuilder.Append("\r\n\t\t\tfunction AppendJobIdAndNavigateToJobScheduler(url)\r\n\t\t\t{\r\n                            window.location = url + \"" + SPHttpUtility.UrlKeyValueEncode("JobId", guid.ToString()) + "\";\r\n\t\t\t}\r\n            ");
		return stringBuilder.ToString();
	}

	private string _AppendApplicationIdAndOpenPermissionsDialogJS()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("\r\n                        function DoSetPermissions(url)\r\n                        {\r\n                            EnsureScriptFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog', function () {\r\n                                var permissionDialogOptions = {width:550, height:450};\r\n                                SP.UI.ModalDialog.commonModalDialogOpen(url + \"" + SPHttpUtility.UrlKeyValueEncode("ApplicationID", ApplicationId) + "\", \r\n                                    permissionDialogOptions, \r\n                                    DialogCallback, \r\n                                    null);\r\n                            });\r\n                        }\r\n\r\n                        function DialogCallback(dialogResult, returnValue)\r\n                        {       \r\n                        }\r\n\r\n            ");
		return stringBuilder.ToString();
	}

	private void RegisterLinkJavascript(Guid siteId, Guid listId, string functionName)
	{
		if (siteId == Guid.Empty || listId == Guid.Empty)
		{
			return;
		}
		try
		{
			using SPSite sPSite = new SPSite(siteId);
			SPWeb rootWeb = sPSite.RootWeb;
			SPList sPList = rootWeb.Lists[listId];
			string scriptLiteralToEncode = rootWeb.Url + sPList.DefaultViewUrl;
			string script = "function " + functionName + "() { window.location.href = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'; }";
			SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "__" + functionName + "__", script);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(964128119u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ManageUserProfileServiceApplication: Failed to load Links list location ({0}), may not exist: {1}.", listId.ToString(), ex);
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(964128120u, ULSCat.msoulscat_SPS_UserProfiles, ex2, "ManageUserProfileServiceApplication: Failed to load Links list location ({0}).", listId.ToString());
		}
	}
}
