using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a check-in action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CheckInAction : ConsoleAction
{
	private const string CheckInPostBackEventArgument = "checkInPage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => CheckInRequiredStates;

	internal static AuthoringStates CheckInRequiredStates => AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsCheckedOutToCurrentUserTrue | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => CheckInUserRights;

	internal static SPBasePermissions CheckInUserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "checkInPage");

	/// <summary>Gets the display text for this action.</summary>
	public override string DisplayText
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.EnableMinorVersions)
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsoleCheckInPageMinorVersionsEnabled"));
			}
			if (contextualList != null && contextualList.EnableModeration)
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsolePublishContentApprovalEnabled"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsoleCheckInPageMinorVersionsDisabled"));
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public CheckInAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CheckIn"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "checkInPage"))
		{
			return;
		}
		try
		{
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (!EnsureItemSavedIfEditMode(forceSave: false))
			{
				return;
			}
			if (!ConsoleUtilities.IsCheckedOutByOtherUser(ConsoleUtilities.ContextualFile))
			{
				if (EnsureAllRequiredFieldsPopulated())
				{
					ConsoleUtilities.ContextualFile.CheckIn(string.Empty, SPCheckinType.MinorCheckIn);
					ULS.SendTraceTag(929459322u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checked in current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
					ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
				}
				return;
			}
			ULS.SendTraceTag(929459504u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Failed to check in page: {0}, because it is checked out to another user", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode();
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "checkOutPageErrorActionExitNoSave";
			ConsoleNode consoleNode3 = new ConsoleNode();
			consoleNode3.Action = new CheckOutOverrideAction();
			consoleNode3.Action.ID = "checkOutPageErrorActionOverrideCheckout";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			consoleNode.ChildConsoleNodes.Add(consoleNode3);
			ConsoleError consoleError = new ConsoleError(ConsoleUtilities.GetPageCheckedOutMessage(ConsoleUtilities.ContextualFile), consoleNode);
			consoleError.AlreadyEncoded = true;
			ShowError(new Exception(), consoleError);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459505u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to check in page: {0}", ex.Message);
			ConsoleNode consoleNode4 = new ConsoleNode();
			ConsoleNode consoleNode5 = new ConsoleNode(consoleNode4);
			consoleNode5.Action = new ExitWithoutSavingAction();
			consoleNode5.Action.ID = "checkInPageErrorActionExitNoSave";
			consoleNode4.ChildConsoleNodes.Add(consoleNode5);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode4));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
