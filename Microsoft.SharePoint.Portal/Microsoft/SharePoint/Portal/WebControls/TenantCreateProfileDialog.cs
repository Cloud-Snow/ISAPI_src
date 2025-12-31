using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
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
public class TenantCreateProfileDialog : LayoutsPageBase
{
	private const string ProfileDialogRelativeUrl = "_layouts/bdc/TA_CreateProfileDialog.aspx";

	protected MultiView multiView;

	protected System.Web.UI.WebControls.View viewResults;

	protected Button okButton;

	protected Button cancelButton;

	private string serviceAppId;

	private IList<string> entityNameList;

	private IList<string> entityNameSpaceList;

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

	public TenantCreateProfileDialog()
	{
		entityNameList = new List<string>();
		entityNameSpaceList = new List<string>();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		okButton.Click += OkButton_Click;
		okButton.Focus();
		ProfileProvisioner profileProvisioner = new ProfileProvisioner(SPServiceContext.Current);
		Uri hostSiteUri = profileProvisioner.GetHostSiteUri();
		bool flag = false;
		if (hostSiteUri == null)
		{
			throw new ProfileProvisionHostSiteException(StringResourceManager.GetString(LocStringId.BDC_ProfileProvisionErrMissingHostUrl));
		}
		string text = hostSiteUri.ToString();
		profileProvisioner.ValidateHost(text);
		using (SPSite sPSite = new SPSite(text))
		{
			using SPWeb sPWeb = sPSite.OpenWeb();
			if (sPWeb.ID != SPContext.Current.Web.ID)
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append(SPUrlUtility.CombineUrl(text, "_layouts/bdc/TA_CreateProfileDialog.aspx"));
				stringBuilder.Append(SPAlternateUrl.ContextUri.Query);
				SPUtility.Redirect(stringBuilder.ToString(), SPRedirectFlags.Static, Context);
			}
		}
		if (!flag)
		{
			CreateProfileDialogHelper.InitializePage(this, entityNameList, entityNameSpaceList, multiView, viewResults, okButton, cancelButton, ServiceAppId);
		}
	}

	private void OkButton_Click(object sender, EventArgs e)
	{
		CreateProfileDialogHelper.HandlePageSubmit(this, entityNameList, entityNameSpaceList, ServiceAppId);
	}
}
