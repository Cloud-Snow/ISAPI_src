using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Save Publishing Page console action, which saves the publishing page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SavePublishingPageAction : ConsoleAction
{
	private const string CallbackSuccess = "save succeeded";

	private const string CallbackFailure = "save failed";

	private const string OverlappedSave = "overlapped save";

	private const string SavePagePostBackEventArgument = "savePage";

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeTrue | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.SaveConflictExistsFalse;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "savePage");

	/// <summary>Initializes this specific console action. </summary>
	public SavePublishingPageAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SavePage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "savePage")
		{
			EnsureItemSavedIfEditMode(forceSave: false);
		}
	}
}
