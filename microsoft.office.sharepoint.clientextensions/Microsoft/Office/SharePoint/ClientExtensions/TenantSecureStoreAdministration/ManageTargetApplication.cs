using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.ServiceModel;
using System.ServiceModel.Security;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.TenantSecureStoreAdministration;

public class ManageTargetApplication : SSSAdminBasePage, IPostBackEventHandler
{
	protected EncodedLiteral TargetAppPageTitle;

	protected EncodedLiteral TargetAppPageTitleInTitleArea;

	protected EncodedLiteral TargetAppPageDescription;

	protected EncodedLiteral CredentialFieldSectionDescription;

	protected EncodedLiteral CredentialFieldSectionDescriptionForEdit;

	protected PageLevelError pageLevelError;

	protected Label pageLevelErrorLabel;

	protected Button BtnOK;

	protected TargetAppGeneralSettingsSection GeneralSettingsSection;

	protected CredentialFieldSettingsSection CredentialFieldSettingsSection;

	protected AdministratorSettingsSection AdministratorSettingsSection;

	public override string PageToRedirectOnCancel => "TA_ManageSSSvcApplication.aspx";

	private AdminMode PageMode
	{
		get
		{
			if (string.IsNullOrEmpty(TargetAppId))
			{
				return AdminMode.Create;
			}
			return AdminMode.Edit;
		}
	}

	private string TargetAppId => Page.Request["TargetAppId"];

	protected override void OnLoad(EventArgs e)
	{
		try
		{
			base.DefaultControlName = BtnOK.UniqueID;
			base.OnLoad(e);
			if (!Page.IsPostBack)
			{
				if (SSSAdminHelper.EnsurePrerequisite(base.CurrentProxy, out var errorMessage) != PrerequisiteStatus.fine)
				{
					if (SPUtility.ContextCompatibilityLevel == 14)
					{
						pageLevelError.ErrorText = errorMessage;
					}
					else
					{
						pageLevelErrorLabel.Text = errorMessage;
					}
					BtnOK.Enabled = false;
					return;
				}
				AdministratorSettingsSection.IsSettingPermission = false;
				AdministratorSettingsSection.IsPartitioned = true;
				if (PageMode == AdminMode.Edit)
				{
					InitializeForEditMode();
				}
				else
				{
					InitializeForCreateMode();
				}
			}
			else
			{
				AdministratorSettingsSection.CurrentApplicationType = GeneralSettingsSection.CurrentApplicationType;
			}
			GeneralSettingsSection.CurrentProxy = base.CurrentProxy;
		}
		catch (CommunicationException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured in Secure Store. Error message: {0}.", ex.ToString());
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			BtnOK.Enabled = false;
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
			string errorMessage;
			TargetApplication targetApplication = GeneralSettingsSection.GetTargetApplication(out errorMessage);
			if (targetApplication == null)
			{
				if (SPUtility.ContextCompatibilityLevel == 14)
				{
					pageLevelError.ErrorText = errorMessage;
				}
				else
				{
					pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(errorMessage);
				}
				return;
			}
			DataTable fieldsInDataTable = CredentialFieldSettingsSection.GetFieldsInDataTable(out errorMessage);
			if (fieldsInDataTable == null)
			{
				if (SPUtility.ContextCompatibilityLevel == 14)
				{
					pageLevelError.ErrorText = errorMessage;
				}
				else
				{
					pageLevelErrorLabel.Text = errorMessage;
				}
				return;
			}
			List<TargetApplicationField> list = SSSAdminHelper.ConstructCredentialFields(fieldsInDataTable);
			if (list == null)
			{
				if (SPUtility.ContextCompatibilityLevel == 14)
				{
					pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_SpecifyOneOrMoreFields");
				}
				else
				{
					pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_SpecifyOneOrMoreFields");
				}
				return;
			}
			TargetApplicationClaims applicationClaims = AdministratorSettingsSection.GetApplicationClaims();
			if (PageMode == AdminMode.Create)
			{
				base.CurrentProxy.CreateApplication(targetApplication, list, applicationClaims);
			}
			else
			{
				base.CurrentProxy.UpdateApplication(targetApplication, list, applicationClaims);
			}
			SPUtility.Redirect("sssvc/TA_ManageSSSvcApplication.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
		}
		catch (SecurityNegotiationException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "The current user does not have the corresponding access right for secure store service application.");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		catch (SecureStoreException ex2)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Cannot create/update Secure Store Target Application with errors: {0}", ex2.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex2.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex2.Message;
			}
			BtnOK.Enabled = false;
		}
		catch (InvalidOperationException ex3)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Cannot create/update Secure Store Target Application with errors: {0}", ex3.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex3.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex3.Message;
			}
			BtnOK.Enabled = false;
		}
		catch (FormatException ex4)
		{
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = ex4.Message;
			}
			else
			{
				pageLevelErrorLabel.Text = ex4.Message;
			}
		}
		catch (CommunicationException ex5)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while create / update Secure store target application in Secure Store. Error message: {0}.", ex5.ToString());
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			BtnOK.Enabled = false;
		}
	}

	private void InitializeForCreateMode()
	{
		CredentialFieldSectionDescriptionForEdit.Visible = false;
		CredentialFieldSectionDescription.Visible = true;
		GeneralSettingsSection.ControlMode = AdminMode.Create;
		AdministratorSettingsSection.ControlMode = AdminMode.Create;
		bool? flag = SPFarm.Local.Properties["DisableMultiTargetAppTypeInSSS"] as bool?;
		if (!flag.HasValue)
		{
			flag = false;
		}
		if (flag == true)
		{
			AdministratorSettingsSection.CurrentApplicationType = TargetApplicationType.RestrictedGroup;
		}
		else
		{
			AdministratorSettingsSection.CurrentApplicationType = TargetApplicationType.Individual;
		}
		CredentialFieldSettingsSection.ControlMode = AdminMode.Create;
	}

	private void InitializeForEditMode()
	{
		try
		{
			TargetApplication application = base.CurrentProxy.GetApplication(TargetAppId);
			if (application == null)
			{
				if (SPUtility.ContextCompatibilityLevel == 14)
				{
					pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId });
				}
				else
				{
					pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId }));
				}
				return;
			}
			GeneralSettingsSection.CurrentTargetApplication = application;
			GeneralSettingsSection.ControlMode = AdminMode.Edit;
			AdministratorSettingsSection.CurrentApplicationType = application.Type;
			AdministratorSettingsSection.ControlMode = AdminMode.Edit;
			CredentialFieldSettingsSection.ControlMode = AdminMode.Edit;
			TargetAppPageTitle.Text = SPHttpUtility.HtmlEncode(Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture));
			TargetAppPageTitleInTitleArea.Text = SPHttpUtility.HtmlEncode(Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTitle", CultureInfo.CurrentUICulture));
			TargetAppPageDescription.Text = SPHttpUtility.HtmlEncode(Resources.ResourceManager.GetString("SSSAdmin_EditTargetAppPageTopLegend", CultureInfo.CurrentUICulture));
			CredentialFieldSectionDescriptionForEdit.Visible = true;
			CredentialFieldSectionDescription.Visible = false;
			TargetApplicationClaims applicationClaims = base.CurrentProxy.GetApplicationClaims(TargetAppId);
			AdministratorSettingsSection.CurrentApplicationClaims = applicationClaims;
			IList<TargetApplicationField> applicationFields = base.CurrentProxy.GetApplicationFields(TargetAppId);
			CredentialFieldSettingsSection.TargetApplicationFields = applicationFields;
		}
		catch (SecureStoreException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Cannot retrieve Secure Store Target Application - {0}. Errors: {1}", TargetAppId, ex.Message);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId });
			}
			else
			{
				pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId }));
			}
		}
		catch (FaultException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to retrieve Target Application " + TargetAppId);
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId });
			}
			else
			{
				pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_TargetAppNotFound", CultureInfo.CurrentUICulture), new object[1] { TargetAppId }));
			}
		}
		catch (SecurityNegotiationException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "The current user does not have rights to access secure store target application " + TargetAppId);
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		catch (CommunicationException ex4)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured in Secure Store. Error message: {0}.", ex4.ToString());
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			BtnOK.Enabled = false;
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (string.IsNullOrEmpty(eventArgument))
		{
			throw new ArgumentNullException("eventArgument");
		}
		try
		{
			CredentialFieldSettingsSection.RaisePostBackEvent(eventArgument);
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Monitorable, "Field Id is in an invalid format.");
		}
	}

	public ManageTargetApplication()
	{
	}
}
