using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Create New Site console action, which creates a new Web site.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CreateNewSiteAction : ConsoleAction
{
	/// <summary>Gets the states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ManageSubwebs;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.CreateSite);

	/// <summary>Initializes this specific console action.</summary>
	public CreateNewSiteAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CreateNewSite"));
	}
}
