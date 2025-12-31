using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SiteSettingsAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SiteSettingsAction : ConsoleAction
{
	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ManageLists | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManageWeb;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.SiteSettings);

	/// <summary>Initializes this specific console action.</summary>
	public SiteSettingsAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ModifySettings"));
	}
}
