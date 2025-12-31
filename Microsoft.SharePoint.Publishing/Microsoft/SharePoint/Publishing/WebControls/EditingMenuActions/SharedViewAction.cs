using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Shared View console action, which indicates whether the view is shared. </summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SharedViewAction : ConsoleAction
{
	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the authoring states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InPersonalView;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => ConsoleUtilities.AddQueryStringParameterToUrl(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.OriginalString), "PageView", "Shared");

	/// <summary>Initializes this specific console action. </summary>
	public SharedViewAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PageViewShared"));
	}
}
