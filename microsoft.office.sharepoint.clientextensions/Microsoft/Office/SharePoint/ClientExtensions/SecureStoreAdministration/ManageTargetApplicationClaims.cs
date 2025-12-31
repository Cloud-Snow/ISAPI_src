using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Principal;
using System.ServiceModel;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class ManageTargetApplicationClaims : GlobalAdminPageBase
{
	protected EncodedLiteral TargetAppPageTitle;

	protected EncodedLiteral TargetAppPageTitleInTitleArea;

	protected EncodedLiteral TargetAppPageNote1;

	protected PageLevelError pageLevelError;

	protected Button BtnOK;

	protected AdministratorSettingsSection AdministratorSettingsSection;

	private string pageToRedirectOnCancel;

	public override string PageToRedirectOnCancel
	{
		get
		{
			if (string.IsNullOrEmpty(pageToRedirectOnCancel))
			{
				pageToRedirectOnCancel = "ManageSSSvcApplication.aspx?AppId=";
			}
			return pageToRedirectOnCancel;
		}
	}

	private AdminMode PageMode
	{
		get
		{
			return (AdminMode)ViewState["Mode"];
		}
		set
		{
			ViewState["Mode"] = value;
		}
	}

	private string ServiceAppId => Page.Request["AppId"];

	private string TargetAppId => Page.Request["TargetAppId"];

	private bool IsSettingPermission
	{
		get
		{
			if (string.IsNullOrEmpty(ServiceAppId) || string.IsNullOrEmpty(TargetAppId))
			{
				return false;
			}
			return true;
		}
	}

	protected override bool AccessibleByDelegatedAdminGroup => true;

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.OnLoad(e);
			pageToRedirectOnCancel = "ManageSSSvcApplication.aspx?AppId=";
			SPScenarioContext sPScenarioContext = null;
			if (IsSettingPermission)
			{
				AdministratorSettingsSection.IsSettingPermission = true;
				pageToRedirectOnCancel += ServiceAppId;
			}
			else
			{
				sPScenarioContext = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
				AdministratorSettingsSection.IsSettingPermission = false;
				pageToRedirectOnCancel += sPScenarioContext.RetrieveDataFromSessionState("AppId") as string;
				if (sPScenarioContext == null)
				{
					SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
				}
			}
			if (Page.IsPostBack)
			{
				return;
			}
			if (IsSettingPermission)
			{
				SetPageTitleAndNoteForEditMode();
				string errorMessage = string.Empty;
				SecureStoreServiceApplicationProxy applicationProxy = SSSAdminHelper.GetApplicationProxy(ServiceAppId, out errorMessage);
				if (applicationProxy == null)
				{
					pageLevelError.ErrorText = errorMessage;
					BtnOK.Enabled = false;
					return;
				}
				IList<SecureStoreServiceClaim> applicationAdministratorClaims = applicationProxy.GetApplicationAdministratorClaims(TargetAppId);
				if (applicationAdministratorClaims == null)
				{
					pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_NoClaimInContext", CultureInfo.CurrentUICulture);
					BtnOK.Enabled = false;
				}
				else
				{
					AdministratorSettingsSection.AdminClaims = applicationAdministratorClaims;
				}
				return;
			}
			TargetApplicationType currentApplicationType = (TargetApplicationType)sPScenarioContext.RetrieveDataFromSessionState("ApplicationType");
			AdministratorSettingsSection.CurrentApplicationType = currentApplicationType;
			PageMode = (AdminMode)sPScenarioContext.RetrieveDataFromSessionState("Mode");
			AdministratorSettingsSection.ControlMode = PageMode;
			if (PageMode == AdminMode.Edit)
			{
				SetPageTitleAndNoteForEditMode();
				if (!(sPScenarioContext.RetrieveDataFromSessionState("Claims") is TargetApplicationClaims currentApplicationClaims))
				{
					pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_NoClaimInContext", CultureInfo.CurrentUICulture);
					BtnOK.Enabled = false;
				}
				else
				{
					AdministratorSettingsSection.CurrentApplicationClaims = currentApplicationClaims;
				}
			}
		}
		catch (CommunicationException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application {0}. Error message: {1}.", ServiceAppId, ex.ToString());
			pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			((DialogMaster)Page.Master).OkButton.Enabled = false;
		}
	}

	private void SetPageTitleAndNoteForEditMode()
	{
		TargetAppPageNote1.Visible = false;
		TargetAppPageTitle.Text = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture));
		TargetAppPageTitleInTitleArea.Text = SPHttpUtility.NoEncode(Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture));
	}

	protected void BtnOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (!Page.IsValid)
			{
				return;
			}
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			if (IsSettingPermission)
			{
				string errorMessage = string.Empty;
				SecureStoreServiceApplicationProxy applicationProxy = SSSAdminHelper.GetApplicationProxy(ServiceAppId, out errorMessage);
				if (null == applicationProxy)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot find Secure Store Service Application Proxy");
					pageLevelError.ErrorText = errorMessage;
					BtnOK.Enabled = false;
					return;
				}
				TargetApplication application = applicationProxy.GetApplication(TargetAppId);
				if (application == null)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot find Secure Store Target Application: {0}", TargetAppId);
					pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId });
					BtnOK.Enabled = false;
					return;
				}
				try
				{
					TargetApplicationClaims applicationClaims = applicationProxy.GetApplicationClaims(TargetAppId);
					List<SecureStoreServiceClaim> groupClaims = ConvertToList(applicationClaims.GroupClaims);
					List<SecureStoreServiceClaim> ticketRedeemerClaims = ConvertToList(applicationClaims.TicketRedeemerClaims);
					List<SecureStoreServiceClaim> administratorClaims = ConvertToList(AdministratorSettingsSection.GetApplicationClaims().AdministratorClaims);
					TargetApplicationClaims applicationClaims2 = new TargetApplicationClaims(administratorClaims, groupClaims, ticketRedeemerClaims);
					List<TargetApplicationField> applicationFields = new List<TargetApplicationField>(applicationProxy.GetApplicationFields(TargetAppId));
					applicationProxy.UpdateApplication(application, applicationFields, applicationClaims2);
				}
				catch (CommunicationException ex)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured in Secure Store Application {0}. Error message: {1}.", ServiceAppId, ex.ToString());
					SPUtility.TransferToErrorPage(Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding", CultureInfo.CurrentUICulture));
				}
				catch (SecureStoreException ex2)
				{
					SPUtility.TransferToErrorPage(ex2.Message);
				}
				sPLongOperation.End("ManageSSSvcApplication.aspx?AppId=" + ServiceAppId);
				return;
			}
			SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
			if (context != null)
			{
				string text = context.RetrieveDataFromSessionState("AppId") as string;
				if (ManageTargetApplication(context))
				{
					sPLongOperation.End("ManageSSSvcApplication.aspx?AppId=" + text);
					return;
				}
				string text2 = context.TransitionToNextPage(redirect: false);
				sPLongOperation.End(text2 + "&appid=" + text);
			}
		}
		catch (CommunicationException ex3)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while managing Secure Store Application {0}. Error message: {1}.", ServiceAppId, ex3.ToString());
			SPUtility.TransferToErrorPage(Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding", CultureInfo.CurrentUICulture));
		}
	}

	private static List<SecureStoreServiceClaim> ConvertToList(IList<SecureStoreServiceClaim> claimList)
	{
		return new List<SecureStoreServiceClaim>(claimList);
	}

	private bool ManageTargetApplication(SPScenarioContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		bool result = true;
		if (!(context.RetrieveDataFromSessionState("FieldDataTable") is DataTable fieldTable))
		{
			context.PersistDataToSessionState("StateInfo", Resources.ResourceManager.GetString("SSSAdmin_NoFieldRetrieved", CultureInfo.CurrentUICulture));
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "No Field is retrieved from the context.");
			return false;
		}
		List<TargetApplicationField> list = SSSAdminHelper.ConstructCredentialFields(fieldTable);
		if (list == null)
		{
			context.PersistDataToSessionState("StateInfo", Resources.ResourceManager.GetString("SSSAdmin_NoFieldRetrieved", CultureInfo.CurrentUICulture));
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "No Target Application field is created.");
			return false;
		}
		string value = string.Empty;
		try
		{
			TargetApplicationClaims applicationClaims = AdministratorSettingsSection.GetApplicationClaims();
			string errorMessage = string.Empty;
			SecureStoreServiceApplicationProxy applicationProxy = SSSAdminHelper.GetApplicationProxy(context.RetrieveDataFromSessionState("AppId") as string, out errorMessage);
			if (null == applicationProxy)
			{
				context.PersistDataToSessionState("StateInfo", Resources.ResourceManager.GetString("SSSAdmin_NoServiceAppProxyFound", CultureInfo.CurrentUICulture));
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot retrieve Secure Store Service Application proxy.");
				return false;
			}
			if (!(context.RetrieveDataFromSessionState("TargetApplication") is TargetApplication application))
			{
				context.PersistDataToSessionState("StateInfo", Resources.ResourceManager.GetString("SSSAdmin_NoTargetApplicationRetrieved", CultureInfo.CurrentUICulture));
				ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Cannot retrieve target application instance from the scenario context");
				return false;
			}
			if (PageMode == AdminMode.Edit)
			{
				applicationProxy.UpdateApplication(application, list, applicationClaims);
			}
			else
			{
				applicationProxy.CreateApplication(application, list, applicationClaims);
			}
		}
		catch (IdentityNotMappedException ex)
		{
			value = WrapUpFailureMessage(ex.Message, PageMode);
		}
		catch (ArgumentException ex2)
		{
			value = WrapUpFailureMessage(ex2.Message, PageMode);
		}
		catch (SecureStoreException ex3)
		{
			value = WrapUpFailureMessage(ex3.Message, PageMode);
		}
		catch (InvalidOperationException ex4)
		{
			value = WrapUpFailureMessage(ex4.Message, PageMode);
		}
		catch (CommunicationException)
		{
			value = WrapUpFailureMessage(Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding"), PageMode);
		}
		finally
		{
			if (!string.IsNullOrEmpty(value))
			{
				context.PersistDataToSessionState("StateInfo", value);
				result = false;
			}
		}
		return result;
	}

	private static string WrapUpFailureMessage(string message, AdminMode pageMode)
	{
		if (pageMode == AdminMode.Create)
		{
			return string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_FailedToCreateTargetApplication", CultureInfo.CurrentUICulture), new object[1] { message });
		}
		return string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_FailedToUpdateTargetApplication", CultureInfo.CurrentUICulture), new object[1] { message });
	}

	public ManageTargetApplicationClaims()
	{
	}
}
