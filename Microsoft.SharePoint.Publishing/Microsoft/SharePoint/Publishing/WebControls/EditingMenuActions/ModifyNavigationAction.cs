using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Modify Navigation Action console action, which enables configuration of site navigation settings.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ModifyNavigationAction : ConsoleAction
{
	/// <summary>Gets the states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsPublishingSiteTrue;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.AddAndCustomizePages;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.NavigationSettings);

	/// <summary>Initializes this specific console action. </summary>
	public ModifyNavigationAction()
	{
	}
}
