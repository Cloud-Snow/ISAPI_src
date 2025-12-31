using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;

public class CreateSSSApplication : GlobalAdminPageBase
{
	protected TextBox TextBoxSSSAppName;

	protected TextBox TextBoxAuditLogDays;

	protected CheckBox CheckBoxEnableAudit;

	protected PageLevelError pageLevelError;

	protected ContentDatabaseSection SSSvcDBSection;

	protected EncodedLiteral pageTitle;

	protected IisWebServiceApplicationPoolSection ApplicationPoolSection;

	protected Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator ReqValAuditLogDays;

	protected Button OkButton;

	private string serviceAppId;

	public override string PageToRedirectOnCancel => "/Applications.aspx";

	protected AdminMode PageMode
	{
		get
		{
			if (string.IsNullOrEmpty(ServiceAppId))
			{
				return AdminMode.Create;
			}
			return AdminMode.Edit;
		}
	}

	protected string ServiceAppId
	{
		get
		{
			if (string.IsNullOrEmpty(serviceAppId))
			{
				serviceAppId = Page.Request["AppId"];
				if (!string.IsNullOrEmpty(serviceAppId))
				{
					serviceAppId = serviceAppId.Trim();
				}
			}
			return serviceAppId;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context == null)
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "OnLoad");
		}
		if (!Page.IsPostBack)
		{
			string errorMessage = string.Empty;
			Microsoft.Office.SecureStoreService.Server.SecureStoreService secureStoreService = SSSAdminHelper.CheckSecureStoreServiceContext(out errorMessage);
			if (null == secureStoreService)
			{
				pageLevelError.ErrorText = errorMessage;
				OkButton.Enabled = false;
				return;
			}
			context.PersistDataToSessionState("Mode", PageMode);
			if (PageMode == AdminMode.Edit)
			{
				PreparePageForEditMode(context, secureStoreService);
			}
			else
			{
				PreparePageForCreateMode();
			}
		}
		else if (!CheckBoxEnableAudit.Checked)
		{
			ReqValAuditLogDays.Enabled = false;
		}
	}

	private void PreparePageForCreateMode()
	{
		SSSvcDBSection.DatabaseName = "Secure_Store_Service_DB_" + Guid.NewGuid().ToString();
		CheckBoxEnableAudit.Checked = true;
		TextBoxAuditLogDays.Text = 30.ToString(CultureInfo.InvariantCulture);
	}

	private void PreparePageForEditMode(SPScenarioContext context, Microsoft.Office.SecureStoreService.Server.SecureStoreService service)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (null == service)
		{
			throw new ArgumentNullException("service");
		}
		pageTitle.Text = SPHttpUtility.HtmlEncode(Resources.ResourceManager.GetString("SSSAdmin_EditSSSvcAppPageTitle", CultureInfo.CurrentUICulture));
		Guid appId;
		try
		{
			appId = new Guid(ServiceAppId);
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "SecureStoreServiceApplication {0} is invalid.", new object[1] { ServiceAppId }));
			pageLevelError.ErrorText = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_ServiceAppNotFound", CultureInfo.CurrentUICulture), new object[1] { ServiceAppId }));
			ConfigureAllControls(enabled: false);
			return;
		}
		SecureStoreServiceApplication applicationById = SSSAdminHelper.GetApplicationById(appId);
		if (null == applicationById)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "SecureStoreServiceApplication {0} is not found.", new object[1] { ServiceAppId }));
			pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_ServiceAppNotFound", CultureInfo.CurrentUICulture), new object[1] { ServiceAppId });
			ConfigureAllControls(enabled: false);
			return;
		}
		TextBoxSSSAppName.Text = applicationById.Name;
		TextBoxSSSAppName.Enabled = false;
		SecureStoreServiceDatabase database = applicationById.Database;
		if (database != null)
		{
			SSSvcDBSection.DatabaseServer = database.NormalizedDataSource;
			SSSvcDBSection.DatabaseName = database.Name;
			if (database.Password == null)
			{
				SSSvcDBSection.UseWindowsAuthentication = true;
			}
			else
			{
				SSSvcDBSection.DatabaseUserName = database.Username;
				SSSvcDBSection.UseWindowsAuthentication = false;
			}
			if (database.FailoverServiceInstance != null)
			{
				SSSvcDBSection.FailoverDatabaseServer = database.FailoverServiceInstance.NormalizedDataSource;
			}
			if (SecureStoreServiceApplication.IsMinDBEnabledForSecureStore)
			{
				SSSvcDBSection.IncludeContentDatabase = false;
				SSSvcDBSection.IncludeFailoverDatabaseServer = false;
			}
		}
		if (applicationById.AuditEnabled)
		{
			CheckBoxEnableAudit.Checked = true;
			TextBoxAuditLogDays.Text = applicationById.AuditPurgeDays.ToString(CultureInfo.CurrentUICulture);
			ReqValAuditLogDays.Enabled = true;
		}
		else
		{
			TextBoxAuditLogDays.Enabled = false;
			TextBoxAuditLogDays.Text = 30.ToString(CultureInfo.InvariantCulture);
			ReqValAuditLogDays.Enabled = false;
		}
		ApplicationPoolSection.SetSelectedApplicationPool(applicationById.ApplicationPool);
	}

	private void ConfigureAllControls(bool enabled)
	{
		TextBoxSSSAppName.Enabled = enabled;
		SSSvcDBSection.ReadOnly = !enabled;
		TextBoxAuditLogDays.Enabled = enabled;
		CheckBoxEnableAudit.Enabled = enabled;
		OkButton.Enabled = false;
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (!Page.IsValid || !SPUtility.ValidateFormDigest())
		{
			return;
		}
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentUICulture);
		if (context == null)
		{
			SSSAdminHelper.ScenarioIdErrorHandler(this, "BtnOK_Click");
		}
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.Begin();
		string value = string.Empty;
		try
		{
			int? auditPurgeDays = null;
			if (CheckBoxEnableAudit.Checked)
			{
				auditPurgeDays = int.Parse(TextBoxAuditLogDays.Text.Trim(), CultureInfo.InvariantCulture);
			}
			if (PageMode == AdminMode.Create)
			{
				SecureStoreServiceApplication secureStoreServiceApplication = null;
				secureStoreServiceApplication = SecureStoreServiceApplication.Create(TextBoxSSSAppName.Text.Trim(), SSSAdminHelper.GetService(), SSSvcDBSection.DatabaseServer.Trim(), SSSvcDBSection.DatabaseName.Trim(), SSSvcDBSection.UseWindowsAuthentication ? null : SSSvcDBSection.DatabaseUserName, SSSvcDBSection.UseWindowsAuthentication ? null : SSSvcDBSection.DatabasePassword, SSSvcDBSection.FailoverDatabaseServer.Trim(), ApplicationPoolSection.GetOrCreateApplicationPool(), CheckBoxEnableAudit.Checked, auditPurgeDays);
				if (secureStoreServiceApplication != null)
				{
					IAsyncResult asyncResult = secureStoreServiceApplication.BeginProvision(null, null);
					secureStoreServiceApplication.EndProvision(asyncResult);
					ProvisionProxyForApplication(secureStoreServiceApplication.Name);
				}
			}
			else
			{
				SecureStoreServiceApplication applicationById = SSSAdminHelper.GetApplicationById(new Guid(ServiceAppId));
				if (null != applicationById)
				{
					applicationById.Update(SSSvcDBSection.DatabaseServer.Trim(), SSSvcDBSection.DatabaseName.Trim(), SSSvcDBSection.UseWindowsAuthentication ? null : SSSvcDBSection.DatabaseUserName, SSSvcDBSection.UseWindowsAuthentication ? null : SSSvcDBSection.DatabasePassword, SSSvcDBSection.FailoverDatabaseServer.Trim(), ApplicationPoolSection.GetOrCreateApplicationPool(), CheckBoxEnableAudit.Checked, auditPurgeDays);
					IAsyncResult asyncResult2 = applicationById.BeginProvision(null, null);
					applicationById.EndProvision(asyncResult2);
					ProvisionProxyForApplication(applicationById.Name);
				}
			}
		}
		catch (SecureStoreServiceException ex)
		{
			value = LogException(ex.Message);
		}
		catch (SqlException ex2)
		{
			value = LogException(ex2.Message);
		}
		catch (SPDuplicateObjectException ex3)
		{
			value = LogException(ex3.Message);
		}
		catch (InvalidOperationException ex4)
		{
			value = LogException(ex4.Message);
		}
		catch (KeyNotFoundException ex5)
		{
			value = LogException(ex5.Message);
		}
		catch (SPException ex6)
		{
			value = LogException(ex6.Message);
		}
		if (string.IsNullOrEmpty(value))
		{
			value = ((PageMode != AdminMode.Create) ? string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_SuccessfulToUpdate", CultureInfo.CurrentUICulture), new object[1] { TextBoxSSSAppName.Text.Trim() }) : string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_SuccessfulToCreate", CultureInfo.CurrentUICulture), new object[1] { TextBoxSSSAppName.Text.Trim() }));
		}
		context.PersistDataToSessionState("StateInfo", value);
		string strRedirectPage = context.TransitionToNextPage(redirect: false);
		sPLongOperation.End(strRedirectPage);
	}

	protected void CusValAuditLogDays_ServerValidate(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		if (!CheckBoxEnableAudit.Checked)
		{
			e.IsValid = true;
			return;
		}
		string text = TextBoxAuditLogDays.Text.Trim();
		if (string.IsNullOrEmpty(text))
		{
			e.IsValid = false;
			return;
		}
		try
		{
			int num = int.Parse(text, CultureInfo.InvariantCulture);
			if (num < 1 || num > 365)
			{
				e.IsValid = false;
			}
			else
			{
				e.IsValid = true;
			}
		}
		catch (FormatException)
		{
			e.IsValid = false;
		}
		catch (OverflowException)
		{
			e.IsValid = false;
		}
	}

	private static void ProvisionProxyForApplication(string serviceApplicationName)
	{
		string errorMessage = string.Empty;
		SecureStoreServiceApplicationProxy applicationProxyByName = SSSAdminHelper.GetApplicationProxyByName(serviceApplicationName, out errorMessage);
		if (null != applicationProxyByName)
		{
			applicationProxyByName.Provision();
			return;
		}
		throw new InvalidOperationException(errorMessage);
	}

	private string LogException(string message)
	{
		ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Creation of Secure Store Service Application {0} failed due to the following errors: {1}.", new object[2]
		{
			TextBoxSSSAppName.Text.Trim(),
			message
		}));
		return string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_FailToCreate", CultureInfo.CurrentUICulture), new object[2] { TextBoxSSSAppName.Text, message });
	}

	public CreateSSSApplication()
	{
	}
}
