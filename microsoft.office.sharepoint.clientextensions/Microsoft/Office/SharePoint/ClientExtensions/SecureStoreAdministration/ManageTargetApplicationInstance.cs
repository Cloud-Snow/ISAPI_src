using System;
using System.Globalization;
using System.ServiceModel.Security;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class ManageTargetApplicationInstance : SSSAdminBasePage
{
	protected EncodedLiteral TargetAppPageTitle;

	protected EncodedLiteral TargetAppPageTitleInTitleArea;

	protected EncodedLiteral TargetAppPageTopLegend;

	protected EncodedLiteral TicketTimeoutDescription;

	protected PageLevelError pageLevelError;

	protected Button BtnOK;

	protected TargetAppGeneralSettingsSection GeneralSettingsSection;

	public override string PageToRedirectOnCancel => "ManageSSSvcApplication.aspx?AppId=" + SPHttpUtility.UrlKeyValueEncode(base.ServiceAppId);

	private AdminMode PageMode
	{
		get
		{
			if (string.IsNullOrEmpty(base.TargetAppId))
			{
				return AdminMode.Create;
			}
			return AdminMode.Edit;
		}
	}

	protected override bool AccessibleByDelegatedAdminGroup => true;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context != null)
		{
			BtnOK.Text = Resources.ResourceManager.GetString("SSSAdmin_WizardPage_NextButtonNext_Text", CultureInfo.CurrentUICulture);
			if (null == base.CurrentProxy)
			{
				BtnOK.Enabled = false;
				return;
			}
			GeneralSettingsSection.CurrentProxy = base.CurrentProxy;
			if (Page.IsPostBack)
			{
				return;
			}
			if (SSSAdminHelper.EnsurePrerequisite(base.CurrentProxy, out var errorText) != PrerequisiteStatus.fine)
			{
				BtnOK.Enabled = false;
				pageLevelError.ErrorText = errorText;
				return;
			}
			context.PersistDataToSessionState("AppId", base.ServiceAppId);
			if (PageMode == AdminMode.Edit)
			{
				if (string.IsNullOrEmpty(base.TargetAppId))
				{
					pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_NoTargetAppId", CultureInfo.CurrentUICulture);
					BtnOK.Enabled = false;
					return;
				}
				TargetApplication application = base.CurrentProxy.GetApplication(base.TargetAppId);
				if (application == null)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot find Secure Store Target Application: {0}", base.TargetAppId);
					pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { base.TargetAppId });
					return;
				}
				TargetAppPageTitle.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture);
				TargetAppPageTitleInTitleArea.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture);
				TargetAppPageTopLegend.Text = Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTopLegend", CultureInfo.CurrentUICulture);
				GeneralSettingsSection.CurrentTargetApplication = application;
				GeneralSettingsSection.ControlMode = AdminMode.Edit;
				context.PersistDataToSessionState("TargetApplicationFields", base.CurrentProxy.GetApplicationFields(base.TargetAppId));
				context.PersistDataToSessionState("Claims", base.CurrentProxy.GetApplicationClaims(base.TargetAppId));
				context.PersistDataToSessionState("TargetAppId", base.TargetAppId);
			}
			else
			{
				GeneralSettingsSection.ControlMode = AdminMode.Create;
			}
			context.PersistDataToSessionState("Mode", PageMode);
		}
		else
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
		}
	}

	protected void BtnOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (!Page.IsValid || !SPUtility.ValidateFormDigest())
			{
				return;
			}
			SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
			if (context != null)
			{
				string errorText;
				TargetApplication targetApplication = GeneralSettingsSection.GetTargetApplication(out errorText);
				if (targetApplication != null)
				{
					context.PersistDataToSessionState("ApplicationType", targetApplication.Type);
					context.PersistDataToSessionState("TargetApplication", targetApplication);
					string text = context.TransitionToNextPage(redirect: false);
					SPUtility.Redirect(text + "&appid=" + base.ServiceAppId, SPRedirectFlags.Static, HttpContext.Current);
				}
				else
				{
					pageLevelError.ErrorText = errorText;
				}
			}
			else
			{
				SSSAdminHelper.ScenarioIdErrorHandler(this, "BtnOK_Click");
			}
		}
		catch (SecurityNegotiationException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "The current user does not have the corresponding access right for secure store service application {0}.", new object[1] { base.ServiceAppId }));
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	public ManageTargetApplicationInstance()
	{
	}
}
