using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ManageSiteAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ManageSiteAction : ConsoleAction
{
	/// <summary>Gets the SPBasePermissions required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.BrowseDirectories;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.SiteManager) + "?Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery));

	/// <summary>Initializes this specific console action. </summary>
	public ManageSiteAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ManageSite"));
	}
}
