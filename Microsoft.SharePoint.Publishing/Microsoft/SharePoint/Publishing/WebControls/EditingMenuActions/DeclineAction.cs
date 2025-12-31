using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the Decline Action console action available to the Editing menu.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DeclineAction : BaseDeclineAction
{
	/// <summary>Gets the states that are required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.PageIsExpiredFalse | AuthoringStates.CheckedOutVersionExistsFalse | AuthoringStates.InEditModeFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.IsMajorVersionFalse | AuthoringStates.IsPendingApprovalTrue | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.IsApprovalWorkflowConfiguredFalse;

	/// <summary>Gets the SPBasePermissions object required to perform this console action.</summary>
	public override SPBasePermissions UserRights => ApproveAction.NonWorkflowApproveActionUserRights;

	/// <summary>Initializes this console action. </summary>
	public DeclineAction()
	{
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "declinePage"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				if (ConsoleContext.VersionConflictExists)
				{
					ULS.SendTraceTag(930035834u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page not declined due to version conflict: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
					ConsoleNode consoleNode = new ConsoleNode();
					ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
					consoleNode2.Action = new ExitWithoutSavingAction();
					consoleNode2.Action.ID = "declinePageErrorActionExitNoSave";
					consoleNode.ChildConsoleNodes.Add(consoleNode2);
					ShowError(new SPException(), new ConsoleError(Resources.GetString("ErrorFileVersionConflictApproveOrReject"), consoleNode));
				}
				else
				{
					ConsoleUtilities.ContextualListItem.ModerationInformation.Status = SPModerationStatusType.Denied;
					ConsoleUtilities.ContextualListItem.Update();
					ULS.SendTraceTag(930036016u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Rejected current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
					ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459563u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to decline page: {0}", ex.Message);
			ConsoleNode consoleNode3 = new ConsoleNode();
			ConsoleNode consoleNode4 = new ConsoleNode(consoleNode3);
			consoleNode4.Action = new ExitWithoutSavingAction();
			consoleNode4.Action.ID = "declinePageErrorActionExitNoSave";
			consoleNode3.ChildConsoleNodes.Add(consoleNode4);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode3));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
