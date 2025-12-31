using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Cancels workflow page submissions.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CancelApprovalWorkflowRequestAction : ConsoleAction
{
	private const string CancelApprovalWorkflowRequestPostBackEventArgument = "cancelPageApprovalWorkflowRequest";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsApprovalWorkflowCancelEnabledTrue;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "cancelPageApprovalWorkflowRequest");

	/// <summary>Initializes this specific console action. </summary>
	public CancelApprovalWorkflowRequestAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CancelPageApprovalRequest"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "cancelPageApprovalWorkflowRequest"))
		{
			return;
		}
		try
		{
			if (ConsoleUtilities.ContextualListItem.ModerationInformation != null && ConsoleUtilities.ContextualListItem.ModerationInformation.Status == SPModerationStatusType.Pending)
			{
				ConsoleUtilities.ContextualFile.UnPublish(string.Empty);
			}
			SPWorkflow runningDefaultApprovalWorkflow = WorkflowUtilities.GetRunningDefaultApprovalWorkflow(ConsoleUtilities.ContextualListItem);
			if (runningDefaultApprovalWorkflow != null)
			{
				ConsoleUtilities.CancelWorkflowAppropriately(runningDefaultApprovalWorkflow, ConsoleUtilities.ContextualSite);
			}
			ULS.SendTraceTag(947549288u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Canceled approval workflow request of current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(947549289u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to cancel approval workflow request for page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "declinePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
	}
}
