using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a cancel of a scheduling action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CancelSchedulingAction : ConsoleAction
{
	private const string CancelSchedulingPostBackEventArgument = "cancelSchedulingRequest";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.IsScheduledStatusTrue | AuthoringStates.MinorVersionsEnabledTrue;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "cancelSchedulingRequest");

	/// <summary>Initializes this specific console action. </summary>
	public CancelSchedulingAction()
	{
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "cancelSchedulingRequest"))
		{
			return;
		}
		try
		{
			if (ConsoleUtilities.ContextualListItem.ModerationInformation.Status == SPModerationStatusType.Scheduled)
			{
				ConsoleUtilities.ContextualFile.UnPublish(string.Empty);
				ULS.SendTraceTag(929459568u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Canceled scheduling current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			else
			{
				ULS.SendTraceTag(929459569u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Skipped cancelling since page was not in scheduling state for current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459570u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to cancel scheduling request for page: {0}. Error: {1}", CommonUtilities.CurrentUri.AbsoluteUri, ex.Message);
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
