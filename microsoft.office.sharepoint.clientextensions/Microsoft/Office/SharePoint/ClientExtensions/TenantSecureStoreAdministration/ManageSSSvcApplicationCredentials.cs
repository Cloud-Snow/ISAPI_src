using System;
using System.ServiceModel;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.SharePoint.ClientExtensions.SecureStoreAdministration;
using Microsoft.Office.SharePoint.ClientExtensions.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.TenantSecureStoreAdministration;

public class ManageSSSvcApplicationCredentials : SSSAdminBasePage
{
	protected PageLevelError pageLevelError;

	protected Label pageLevelErrorLabel;

	protected CredentialPageSection CredentialPageSection;

	protected Button OkButton;

	protected string ApplicationTypeForTitle => CredentialPageSection.ApplicationTypeForTitle;

	public override string PageToRedirectOnCancel => "ManageSSSvcApplication.aspx?AppId=";

	protected string TargetAppId
	{
		get
		{
			string para = Page.Request["TargetAppId"];
			if (SSSAdminHelper.ValidateStringParameter(ref para))
			{
				return para;
			}
			return string.Empty;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (SPUtility.ContextCompatibilityLevel == 14)
		{
			((DialogMaster)Page.Master).OkButton.Click += OkButton_Click;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		bool flag = SPUtility.ContextCompatibilityLevel == 14;
		try
		{
			if (!flag)
			{
				base.DefaultControlName = OkButton.UniqueID;
			}
			base.OnLoad(e);
			if (TargetAppId.Length == 0)
			{
				if (flag)
				{
					pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_NoTargetAppId");
				}
				else
				{
					pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_NoTargetAppId");
				}
				return;
			}
			CredentialPageSection.CurrentProxy = base.CurrentProxy;
			if (Page.IsPostBack)
			{
				return;
			}
			CredentialPageSection.TargetAppId = TargetAppId;
			if (flag)
			{
				Page.Form.DefaultButton = ((DialogMaster)Page.Master).OkButton.UniqueID;
			}
			if (!CredentialPageSection.InitializePage(out var errorMessage))
			{
				if (flag)
				{
					((DialogMaster)Page.Master).OkButton.Enabled = false;
					pageLevelError.ErrorText = errorMessage;
				}
				else
				{
					pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(errorMessage);
					OkButton.Enabled = false;
				}
			}
		}
		catch (CommunicationException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured in Secure Store. Error message: {0}.", ex.ToString());
			if (flag)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
				((DialogMaster)Page.Master).OkButton.Enabled = false;
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
				OkButton.Enabled = false;
			}
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		try
		{
			if (Page.IsValid && SPUtility.ValidateFormDigest())
			{
				if (CredentialPageSection.SetCredentails(out var errorMessage))
				{
					if (SPContext.Current.IsPopUI)
					{
						SSSAdminHelper.RegisterScriptToCloseDialog(Page);
					}
					else
					{
						SPUtility.Redirect("ManageSSSvcApplication.aspx?AppId=", SPRedirectFlags.Static, HttpContext.Current);
					}
				}
				else if (SPUtility.ContextCompatibilityLevel == 14)
				{
					((DialogMaster)Page.Master).OkButton.Enabled = false;
					pageLevelError.ErrorText = errorMessage;
				}
				else
				{
					pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(errorMessage);
					OkButton.Enabled = false;
				}
			}
			else
			{
				InitializePage();
			}
		}
		catch (CommunicationException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_SPS_SecureStoreService, ULSTraceLevel.Unexpected, "Error occured while setting credentials in Secure Store. Error message: {0}.", ex.ToString());
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			else
			{
				pageLevelErrorLabel.Text = Resources.ResourceManager.GetString("SSSAdmin_ServiceInstanceNotResponding");
			}
			OkButton.Enabled = false;
		}
	}

	private void InitializePage()
	{
		if (!CredentialPageSection.InitializePage(out var errorMessage))
		{
			if (SPUtility.ContextCompatibilityLevel == 14)
			{
				pageLevelError.ErrorText = errorMessage;
			}
			else
			{
				pageLevelErrorLabel.Text = SPHttpUtility.HtmlEncode(errorMessage);
			}
			OkButton.Enabled = false;
		}
	}

	public ManageSSSvcApplicationCredentials()
	{
	}
}
