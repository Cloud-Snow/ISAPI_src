using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SetHostUrlDialog : LayoutsPageBase
{
	private static string ProfileHostUrlPropertyId = "Profile_HostURL";

	protected Microsoft.SharePoint.WebControls.InputFormSection ProfilePageHostFormSection;

	protected Label DescriptionLabel;

	protected TextBox TxtProfilePageHostUrl;

	protected Microsoft.SharePoint.WebControls.InputFormCheckBox ChkBoxEnableProfileCreation;

	protected Button OkButton;

	protected Microsoft.SharePoint.WebControls.InputFormRequiredFieldValidator ReqProfileHostUrl;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator HostUrlValidator;

	private string serviceAppId;

	public string Description
	{
		get
		{
			return DescriptionLabel.Text.Trim();
		}
		set
		{
			DescriptionLabel.Text = SPHttpUtility.HtmlEncode(value);
		}
	}

	public string ProfilePageHostUrl
	{
		get
		{
			return TxtProfilePageHostUrl.Text.Trim();
		}
		set
		{
			TxtProfilePageHostUrl.Text = value;
		}
	}

	public bool ProvideUrl
	{
		get
		{
			return ChkBoxEnableProfileCreation.Checked;
		}
		set
		{
			ChkBoxEnableProfileCreation.Checked = !value;
			ChkBoxEnableProfileCreation.Checked = value;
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

	protected void ValidateHostUrl(object sender, ServerValidateEventArgs e)
	{
		Microsoft.SharePoint.WebControls.InputFormCustomValidator inputFormCustomValidator = (Microsoft.SharePoint.WebControls.InputFormCustomValidator)sender;
		string errorMessage = string.Empty;
		if (e != null)
		{
			string value = e.Value;
			value = value.Trim();
			ProfileProvisioner profileProvisioner = new ProfileProvisioner(ServiceAppId);
			try
			{
				e.IsValid = profileProvisioner.ValidateHost(value);
			}
			catch (ProfileProvisionException ex)
			{
				e.IsValid = false;
				errorMessage = ex.Message;
			}
			if (inputFormCustomValidator != null)
			{
				inputFormCustomValidator.ErrorMessage = errorMessage;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		TxtProfilePageHostUrl.Focus();
		AdministrationMetadataCatalog administrationMetadataCatalogByAppID = ProfilePagesBdcAccessor.GetAdministrationMetadataCatalogByAppID(ServiceAppId);
		if (!administrationMetadataCatalogByAppID.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
		if (!base.IsPostBack)
		{
			ChkBoxEnableProfileCreation.Attributes["OnClick"] = "javascript:ChangeDecisionOnProvidingHostUrl()";
			if (administrationMetadataCatalogByAppID != null)
			{
				foreach (Property property in administrationMetadataCatalogByAppID.Properties)
				{
					if (property.Name.Equals(ProfileHostUrlPropertyId, StringComparison.Ordinal))
					{
						ProfilePageHostUrl = (string)property.Value;
						break;
					}
				}
				return;
			}
			ErrorUtils.RedirectToStandardErrorPage(StringResourceManager.GetString(LocStringId.BDC_CouldNotFindAdminCatalog));
		}
		else
		{
			bool provideUrl = ProvideUrl;
			TxtProfilePageHostUrl.Enabled = provideUrl;
			ReqProfileHostUrl.Enabled = provideUrl;
			HostUrlValidator.Enabled = provideUrl;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		OkButton.Click += OkButton_Click;
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (SPUtility.ValidateFormDigest() && Page.IsValid)
		{
			string profilePageHostUrl = ProfilePageHostUrl;
			if (!string.IsNullOrEmpty(profilePageHostUrl) && ProvideUrl)
			{
				BdcServiceApplicationProxy bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetBdcServiceApplicationProxy(ServiceAppId);
				ProfilePagesBdcAccessor.SetHostUrl(profilePageHostUrl, bdcServiceApplicationProxy);
			}
			else if (!ProvideUrl)
			{
				BdcServiceApplicationProxy bdcServiceApplicationProxy = ProfilePagesBdcAccessor.GetBdcServiceApplicationProxy(ServiceAppId);
				ProfilePagesBdcAccessor.SetHostUrl(string.Empty, bdcServiceApplicationProxy);
			}
			SPPageContentManager.RegisterStartupScript(this, GetType(), "SetHostCloseDialogScript", "commonModalDialogClose(1, null);");
		}
	}

	public SetHostUrlDialog()
	{
	}
}
