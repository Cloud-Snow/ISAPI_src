using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Forces Publishing page actions to be saved.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ForceSavePublishingPageAction : ConsoleAction
{
	private const string ForceSavePagePostBackEventArgument = "forceSavePage";

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeTrue | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.SaveConflictExistsFalse;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "forceSavePage");

	/// <summary>Initializes this specific console action. </summary>
	public ForceSavePublishingPageAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SavePageAnyway"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "forceSavePage")
		{
			EnsureItemSavedIfEditMode(forceSave: true);
		}
	}
}
