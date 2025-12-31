using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Switch To Published Mode console action, which changes the mode of an item to Published. </summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SwitchToPublishedModeAction : ConsoleAction
{
	private const string SwitchToPublishedPostBackEventArgument = "switchToPublished";

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeTrue | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.IsFormPageFalse;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "switchToPublished");

	/// <summary>Initializes this specific console action. </summary>
	public SwitchToPublishedModeAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SwitchToPublishedMode"));
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration. </summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActionsSwitchToPublishedModeAction" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		if (ConsoleNode.IsValidStateForNode(AuthoringStates.SaveConflictExistsFalse | AuthoringStates.InWebPartDesignModeTrue, currentState2))
		{
			return true;
		}
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}

	/// <summary>Raises a postback event for this console action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "switchToPublished"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				ULS.SendTraceTag(929459577u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page saved: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ULS.SendTraceTag(929459578u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Switched to page Review mode: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459760u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to save page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "savePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
