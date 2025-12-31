using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.WorkflowApproveAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WorkflowApproveAction : BaseApproveAction
{
	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => WorkflowApproveActionRequiredStates;

	/// <summary>Gets the SPBasePermissions object required to perform this action.</summary>
	public override SPBasePermissions UserRights => WorkflowApproveActionUserRights;

	internal static SPBasePermissions WorkflowApproveActionUserRights => SPBasePermissions.ViewListItems;

	internal static AuthoringStates WorkflowApproveActionRequiredStates => AuthoringStates.IsApprovalWorkflowConfiguredTrue | AuthoringStates.IsApprovalWorkflowTaskActiveForUserTrue;

	/// <summary>Initializes this specific console action. </summary>
	public WorkflowApproveAction()
	{
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "approvePage") || !ConsoleUtilities.GetIsSchedulingInformationValid())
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
			ULS.SendTraceTag(930035828u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to approve page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "approvePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
