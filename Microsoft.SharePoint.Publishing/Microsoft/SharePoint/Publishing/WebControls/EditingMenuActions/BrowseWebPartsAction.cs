using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Browse Web Parts console action, which enables browsing of available Web Parts to add to a Web page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class BrowseWebPartsAction : ConsoleAction
{
	/// <summary>Gets built-in permissions from the  <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:MSOTlPn_ShowToolPane2('Catalog');";

	/// <summary>Initializes this specific console action.</summary>
	public BrowseWebPartsAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("BrowseWebParts"));
	}
}
