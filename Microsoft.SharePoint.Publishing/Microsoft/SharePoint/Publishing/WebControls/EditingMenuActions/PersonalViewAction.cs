using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Personal View console action, which indicates whether the view is personalized.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PersonalViewAction : ConsoleAction
{
	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the authoring states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InSharedView | AuthoringStates.PageHasPersonalizableZonesTrue;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => ConsoleUtilities.AddQueryStringParameterToUrl(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.OriginalString), "PageView", "Personal");

	/// <summary>Initializes an instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.PersonalViewAction" /> object.</summary>
	public PersonalViewAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PageViewPersonal"));
	}
}
