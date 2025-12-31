using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides a container that holds mobile controls added by Web Part mobile adapters.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WebPartMobileContentPanel : Panel
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobileContentPanel" /> class. </summary>
	public WebPartMobileContentPanel()
	{
		ID = WebPartMobileUtility.WebPartMobileContentPanelId;
		Paginate = true;
	}
}
