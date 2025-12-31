using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a View All Site Content console action, which displays all site content. </summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ViewAllSiteContentAction : ConsoleAction
{
	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ViewFormPages;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.ViewLists);

	/// <summary>Initializes this specific console action. </summary>
	public ViewAllSiteContentAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ViewAllSiteContent"));
	}
}
