using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents an Approval Request console action, which cancels page submissions that are not associated with a workflow.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CancelApprovalRequestAction : ConsoleAction
{
	private const string CancelApprovalRequestPostBackEventArgument = "cancelPageApprovalRequest";

	/// <summary>Gets the states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.IsItemWaitingForApprovalTrue | AuthoringStates.MinorVersionsEnabledTrue | AuthoringStates.IsApprovalWorkflowConfiguredFalse;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "cancelPageApprovalRequest");

	/// <summary>Initializes this specific console action. </summary>
	public CancelApprovalRequestAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CancelPageApprovalRequest"));
	}

	/// <summary>Raises a postback event for this console action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "cancelPageApprovalRequest"))
		{
			return;
		}
		try
		{
			if (ConsoleUtilities.ContextualListItem.ModerationInformation != null && ConsoleUtilities.ContextualListItem.ModerationInformation.Status == SPModerationStatusType.Pending)
			{
				ConsoleUtilities.ContextualFile.UnPublish(string.Empty);
			}
			ULS.SendTraceTag(930036018u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Canceled approval request of current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459567u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to cancel approval request for page: {0}", ex.Message);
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
