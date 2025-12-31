using System;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class NewProfileServiceCreatedPage : Page
{
	protected StringValue PageTitle1;

	protected StringValue PageHeader1;

	protected StringValue PageDesc;

	private PageEditMode PageMode
	{
		get
		{
			if (string.IsNullOrEmpty(Page.Request["EditPage"]))
			{
				return PageEditMode.Create;
			}
			return PageEditMode.Edit;
		}
	}

	public NewProfileServiceCreatedPage()
	{
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		((DialogMaster)Page.Master).OkButton.Visible = false;
		if (PageMode == PageEditMode.Edit)
		{
			PageTitle1.LocId = LocStringId.UpdateProfileService_PageTitle_Text;
			PageHeader1.LocId = LocStringId.UpdateProfileService_PageDescription_Completed;
			PageDesc.LocId = LocStringId.UpdateProfileService_Text_Complete;
		}
	}
}
