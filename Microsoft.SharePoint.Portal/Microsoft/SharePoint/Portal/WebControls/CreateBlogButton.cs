using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control has been integrated into the Sharing Center Web Part.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CreateBlogButton : SPLinkButton
{
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (!(Page is IPersonalPage))
		{
			Visible = false;
			return;
		}
		SPSite personalSite = ((IPersonalPage)Page).PersonalSite;
		if (personalSite == null)
		{
			Visible = false;
			return;
		}
		string value = personalSite.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
		_ = Guid.Empty;
		if (!string.IsNullOrEmpty(value))
		{
			Visible = false;
		}
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.Text = StringResourceManager.GetString(LocStringId.CreateBlog_Text);
		base.NavigateUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWeb, "MySite.aspx") + "?Blog=1";
		base.OnPreRender(e);
	}
}
