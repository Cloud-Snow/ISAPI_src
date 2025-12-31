using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.WorkflowDeclineAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WorkflowDeclineAction : BaseDeclineAction
{
	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => WorkflowApproveAction.WorkflowApproveActionRequiredStates;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => WorkflowApproveAction.WorkflowApproveActionUserRights;

	/// <summary>Initializes this specific console action. </summary>
	public WorkflowDeclineAction()
	{
	}

	/// <summary>Specifies the postback behavior when the URL for this control is clicked.</summary>
	/// <param name="eventArgument">A string containing the argument required to trigger a postback event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "declinePage"))
		{
			return;
		}
		try
		{
			ICachedWorkflowTask currentUserApprovalTask = WorkflowUtilities.GetCurrentUserApprovalTask(ConsoleUtilities.ContextualListItemCached);
			ConsoleUtilities.CleanRedirect(WorkflowUtilities.GetTaskNavigationUrl(currentUserApprovalTask));
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(930035833u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to decline page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "declinePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
