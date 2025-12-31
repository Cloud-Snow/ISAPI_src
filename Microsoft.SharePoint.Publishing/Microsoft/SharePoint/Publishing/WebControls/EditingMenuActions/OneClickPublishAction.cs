using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Makes the page go live and publishes it with one click.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class OneClickPublishAction : ConsoleAction
{
	private const string OneClickPublishPostBackEventArgument = "oneClickPublishPage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => ApproveAction.ApproveActionRequiredStates | AuthoringStates.IsPendingApprovalFalse;

	/// <summary>Gets the SPBasePermissions required to perform this action.</summary>
	public override SPBasePermissions UserRights => ApproveAction.NonWorkflowApproveActionUserRights | SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "oneClickPublishPage");

	/// <summary>Initializes this specific console action. </summary>
	public OneClickPublishAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishContentApprovalDisabled"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (eventArgument == "oneClickPublishPage")
		{
			ApproveAction.ExecuteRaisedPostBackEvent(this);
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	/// <summary>Determines whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.OneClickPublishAction" /> object can specify whether it is enabled or disabled independently from what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.OneClickPublishAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		if ((ConsoleNode.IsValidStateForNode(AuthoringStates.InEditModeTrue | AuthoringStates.IsCheckedOutToOtherUserFalse, currentState2) || ConsoleNode.IsValidStateForNode(AuthoringStates.IsCheckedOutToCurrentUserTrue, currentState2)) && ConsoleNode.IsValidStateForNode(AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.ContentApprovalEnabledTrue | AuthoringStates.IsApprovalWorkflowConfiguredFalse, currentState2))
		{
			return true;
		}
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}
}
