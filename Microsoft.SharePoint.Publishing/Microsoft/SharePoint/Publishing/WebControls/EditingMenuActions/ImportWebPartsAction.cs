using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required to import Web Parts.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ImportWebPartsAction : ConsoleAction
{
	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:MSOTlPn_ShowToolPane2('Import');";

	/// <summary>Initializes an <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ImportWebPartsAction" /> object.</summary>
	public ImportWebPartsAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ImportWebParts"));
	}
}
