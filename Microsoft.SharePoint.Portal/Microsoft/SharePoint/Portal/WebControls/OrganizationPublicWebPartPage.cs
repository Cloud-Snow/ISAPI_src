using System;
using System.Security.Permissions;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class OrganizationPublicWebPartPage : Microsoft.SharePoint.WebPartPages.WebPartPage
{
	public OrganizationPublicWebPartPage()
	{
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.CommandUIVisible = false;
		}
	}
}
