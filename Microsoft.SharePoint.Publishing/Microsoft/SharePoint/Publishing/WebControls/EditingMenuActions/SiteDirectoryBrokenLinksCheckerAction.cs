using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SiteDirectoryBrokenLinksCheckerAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SiteDirectoryBrokenLinksCheckerAction : ConsoleAction
{
	private const int SiteDirTemplateId = 34;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetLayoutsDirUrl(localized: false, relativeToCurrentWeb: true) + "LinksCheckerWiz.aspx";

	/// <summary>Initializes this specific console action. </summary>
	public SiteDirectoryBrokenLinksCheckerAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("BrokenLinksScan"));
	}

	/// <summary>Determines whether to allow the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SwitchToAuthoringModeAction" /> object to specify whether it can be enabled or disabled independently of what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SiteDirectoryBrokenLinksCheckerAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			return false;
		}
		if (contextWeb.WebTemplateId != 34)
		{
			return false;
		}
		return contextWeb.CurrentUser.IsSiteAdmin;
	}
}
