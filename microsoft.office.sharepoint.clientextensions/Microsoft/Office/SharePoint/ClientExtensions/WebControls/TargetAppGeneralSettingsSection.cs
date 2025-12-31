using System;
using System.Globalization;
using System.Security.Permissions;
using System.ServiceModel;
using System.ServiceModel.Security;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public class TargetAppGeneralSettingsSection : UserControl
{
	protected EncodedLiteral TicketTimeoutDescription;

	protected TextBox TextBoxSSSAppId;

	protected TextBox TextBoxDisplayName;

	protected TextBox TextBoxContactEmail;

	protected TextBox TextBoxPageUrl;

	protected DropDownList DropDownTargetAppType;

	protected TextBox TextBoxTimeoutValue;

	protected CustomValidator cusValUrlValidator;

	protected InputFormControl TimeoutSection;

	protected InputFormRadioButton RadCredentialPageDefault;

	protected InputFormRadioButton RadCredentialPageCustom;

	protected InputFormRadioButton RadCredentialPageNone;

	private SecureStoreServiceApplicationProxy currentProxy;

	private TargetApplication currentApplication;

	private OneTargetApplicationType[] applicationTypes;

	public SecureStoreServiceApplicationProxy CurrentProxy
	{
		get
		{
			return currentProxy;
		}
		set
		{
			currentProxy = value;
		}
	}

	public AdminMode ControlMode
	{
		get
		{
			return (AdminMode)ViewState["ControlMode"];
		}
		set
		{
			ViewState["ControlMode"] = value;
		}
	}

	public TargetApplication CurrentTargetApplication
	{
		get
		{
			return currentApplication;
		}
		set
		{
			currentApplication = value;
		}
	}

	public TargetApplicationType CurrentApplicationType => (TargetApplicationType)Enum.Parse(typeof(TargetApplicationType), DropDownTargetAppType.SelectedValue);

	private OneTargetApplicationType[] ApplicationTypes
	{
		get
		{
			if (applicationTypes == null)
			{
				if (LobiServerUtils.IsMultiTargetAppTypeDisabledInSSS())
				{
					applicationTypes = new OneTargetApplicationType[1]
					{
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupRestrictedType", CultureInfo.CurrentUICulture), TargetApplicationType.RestrictedGroup)
					};
				}
				else
				{
					applicationTypes = new OneTargetApplicationType[6]
					{
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualTicketType", CultureInfo.CurrentUICulture), TargetApplicationType.IndividualWithTicketing),
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualRestrictedType", CultureInfo.CurrentUICulture), TargetApplicationType.RestrictedIndividual),
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_IndividualType", CultureInfo.CurrentUICulture), TargetApplicationType.Individual),
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupTicketType", CultureInfo.CurrentUICulture), TargetApplicationType.GroupWithTicketing),
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupRestrictedType", CultureInfo.CurrentUICulture), TargetApplicationType.RestrictedGroup),
						new OneTargetApplicationType(Resources.ResourceManager.GetString("SSSAdmin_GroupType", CultureInfo.CurrentUICulture), TargetApplicationType.Group)
					};
				}
			}
			return applicationTypes;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (LobiServerUtils.IsCustomPageForCredDisabledInSSS())
		{
			RadCredentialPageDefault.Visible = false;
			RadCredentialPageCustom.Visible = false;
			RadCredentialPageNone.Visible = false;
		}
		if (!Page.IsPostBack)
		{
			Page.Form.DefaultFocus = TextBoxSSSAppId.UniqueID;
			if (ControlMode != AdminMode.Create)
			{
				TextBoxSSSAppId.Enabled = false;
				TextBoxDisplayName.Focus();
				DropDownTargetAppType.Enabled = false;
				try
				{
					TextBoxSSSAppId.Text = CurrentTargetApplication.ApplicationId;
					TextBoxDisplayName.Text = CurrentTargetApplication.FriendlyName;
					TextBoxContactEmail.Text = CurrentTargetApplication.ContactEmail;
					if (SSSAdminHelper.IsIndividualType(CurrentTargetApplication.Type))
					{
						if (CurrentTargetApplication.CredentialManagementUrl != null)
						{
							if (SSSAdminHelper.IsDefaultCredentialPage(CurrentTargetApplication.CredentialManagementUrl, CurrentTargetApplication.ApplicationId))
							{
								RadCredentialPageDefault.Checked = true;
							}
							else
							{
								RadCredentialPageCustom.Checked = true;
								TextBoxPageUrl.Text = CurrentTargetApplication.CredentialManagementUrl.ToString();
							}
						}
						else
						{
							RadCredentialPageNone.Checked = true;
						}
					}
					else
					{
						RadCredentialPageDefault.Enabled = false;
						RadCredentialPageDefault.Checked = false;
						if (CurrentTargetApplication.CredentialManagementUrl != null)
						{
							RadCredentialPageCustom.Checked = true;
							TextBoxPageUrl.Text = CurrentTargetApplication.CredentialManagementUrl.ToString();
						}
						else
						{
							RadCredentialPageNone.Checked = true;
						}
					}
					OneTargetApplicationType applicationTypeForUI = SSSAdminHelper.GetApplicationTypeForUI(CurrentTargetApplication.Type);
					if (applicationTypeForUI == null)
					{
						throw new InvalidOperationException(Resources.ResourceManager.GetString("SSSAdmin_InvalidTargetApplicationType", CultureInfo.CurrentUICulture));
					}
					DropDownTargetAppType.Items.Add(new ListItem(applicationTypeForUI.displayName, applicationTypeForUI.appType.ToString()));
					if (CurrentTargetApplication.IsTicketingEnabled())
					{
						TextBoxTimeoutValue.Text = CurrentTargetApplication.TicketTimeout.ToString(CultureInfo.InvariantCulture);
						return;
					}
					TimeoutSection.Visible = false;
					TicketTimeoutDescription.Visible = false;
					return;
				}
				catch (FaultException)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to retrieve Target Application " + CurrentTargetApplication.ApplicationId);
					throw;
				}
				catch (SecurityNegotiationException)
				{
					ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "The current user does not have rights to access secure store target application " + CurrentTargetApplication.ApplicationId);
					SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
					return;
				}
			}
			OneTargetApplicationType[] array = ApplicationTypes;
			foreach (OneTargetApplicationType oneTargetApplicationType in array)
			{
				DropDownTargetAppType.Items.Add(new ListItem(oneTargetApplicationType.displayName, oneTargetApplicationType.appType.ToString()));
			}
			if (!LobiServerUtils.IsMultiTargetAppTypeDisabledInSSS())
			{
				DropDownTargetAppType.SelectedValue = TargetApplicationType.Individual.ToString();
			}
			else
			{
				DropDownTargetAppType.SelectedValue = TargetApplicationType.RestrictedGroup.ToString();
				DropDownTargetAppType.Enabled = false;
			}
			RadCredentialPageDefault.Checked = true;
			cusValUrlValidator.Enabled = RadCredentialPageCustom.Checked;
			TimeoutSection.Visible = false;
			TicketTimeoutDescription.Visible = false;
			TextBoxSSSAppId.Focus();
		}
		else
		{
			cusValUrlValidator.Enabled = RadCredentialPageCustom.Checked;
		}
	}

	public TargetApplication GetTargetApplication(out string errorMessage)
	{
		errorMessage = string.Empty;
		try
		{
			if (ControlMode == AdminMode.Create)
			{
				string text = TextBoxSSSAppId.Text.Trim();
				try
				{
					TargetApplication application = CurrentProxy.GetApplication(text);
					if (application != null)
					{
						errorMessage = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_DuplicateTargetApplicateId", CultureInfo.CurrentUICulture), new object[1] { text });
						return null;
					}
				}
				catch (SecureStoreTargetApplicationNotFoundException)
				{
				}
				catch (SecureStoreException)
				{
					SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
					if (null != local && local.CurrentUserIsDelegatedAdministrator())
					{
						errorMessage = string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("SSSAdmin_DuplicateTargetApplicateId", CultureInfo.CurrentUICulture), new object[1] { text });
						return null;
					}
					throw;
				}
			}
			TargetApplicationType targetApplicationType = (TargetApplicationType)Enum.Parse(typeof(TargetApplicationType), DropDownTargetAppType.SelectedValue, ignoreCase: true);
			bool flag = SSSAdminHelper.IsTicketingType(targetApplicationType);
			int ticketTimeoutInMinutes = 0;
			if (flag)
			{
				ticketTimeoutInMinutes = int.Parse(TextBoxTimeoutValue.Text, CultureInfo.InvariantCulture);
			}
			Uri credentialManagementUrl = null;
			if (RadCredentialPageDefault.Checked)
			{
				credentialManagementUrl = SSSAdminHelper.GenerateDefaultCredentialPageUrl(TextBoxSSSAppId.Text.Trim());
			}
			else if (RadCredentialPageCustom.Checked)
			{
				credentialManagementUrl = new Uri(TextBoxPageUrl.Text.Trim(), UriKind.RelativeOrAbsolute);
			}
			return new TargetApplication(TextBoxSSSAppId.Text.Trim(), TextBoxDisplayName.Text.Trim(), TextBoxContactEmail.Text.Trim(), ticketTimeoutInMinutes, targetApplicationType, credentialManagementUrl);
		}
		catch (ArgumentException ex3)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.High, "Failed to create a Target Application.");
			errorMessage = ex3.Message;
		}
		catch (SecurityNegotiationException)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "The current user does not have the corresponding access right for secure store service application."));
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		return null;
	}

	protected void OnApplicationTypeChange(object sender, EventArgs e)
	{
		TargetApplicationType targetApplicationType = (TargetApplicationType)Enum.Parse(typeof(TargetApplicationType), DropDownTargetAppType.SelectedValue);
		if (targetApplicationType != TargetApplicationType.IndividualWithTicketing && targetApplicationType != TargetApplicationType.GroupWithTicketing)
		{
			TimeoutSection.Visible = false;
			TicketTimeoutDescription.Visible = false;
		}
		else
		{
			TimeoutSection.Visible = true;
			TicketTimeoutDescription.Visible = true;
			if (string.IsNullOrEmpty(TextBoxTimeoutValue.Text))
			{
				TextBoxTimeoutValue.Text = SPHttpUtility.NoEncode("2");
			}
		}
		bool flag = SSSAdminHelper.IsIndividualType(targetApplicationType);
		RadCredentialPageDefault.Enabled = flag;
		if (flag)
		{
			RadCredentialPageDefault.Checked = true;
			RadCredentialPageCustom.Checked = false;
			RadCredentialPageNone.Checked = false;
		}
		else
		{
			RadCredentialPageDefault.Checked = false;
			RadCredentialPageCustom.Checked = false;
			RadCredentialPageNone.Checked = true;
		}
	}

	protected void CusVal_ContactEmail(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		try
		{
			TargetApplication.ValidateContactEmail(TextBoxContactEmail.Text.Trim(), isNullable: false);
		}
		catch (ArgumentException)
		{
			e.IsValid = false;
		}
	}

	protected void CusVal_UrlValidator(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		if (string.IsNullOrEmpty(TextBoxPageUrl.Text))
		{
			e.IsValid = false;
			return;
		}
		string url = TextBoxPageUrl.Text.Trim();
		e.IsValid = SPUrlUtility.IsUrlFull(url) || SPUrlUtility.IsUrlRelative(url);
	}

	public static bool IsMultiTargetAppTypeDisabledInSSS()
	{
		return LobiServerUtils.IsMultiTargetAppTypeDisabledInSSS();
	}

	public static bool IsCustomPageForCredDisabledInSSS()
	{
		return LobiServerUtils.IsCustomPageForCredDisabledInSSS();
	}

	public TargetAppGeneralSettingsSection()
	{
	}
}
