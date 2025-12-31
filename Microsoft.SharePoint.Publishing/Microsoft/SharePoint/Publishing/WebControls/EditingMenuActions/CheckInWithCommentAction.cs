using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents the action of checking in with a comment.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CheckInWithCommentAction : ConsoleAction
{
	private const string CheckInWithCommentPostBackEventArgument = "checkInPageWithComment";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => CheckInAction.CheckInRequiredStates;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => CheckInAction.CheckInUserRights;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "checkInPageWithComment");

	/// <summary>Gets the display text for this action.</summary>
	public override string DisplayText
	{
		get
		{
			SPList contextualList = ConsoleUtilities.ContextualList;
			if (contextualList != null && contextualList.EnableMinorVersions)
			{
				return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsoleCheckInPageWithCommentMinorVersionsEnabled"));
			}
			return string.Format(CultureInfo.CurrentUICulture, Resources.GetString("ConsoleCheckInPageWithCommentMinorVersionsDisabled"));
		}
	}

	/// <summary>Initializes this specific console action.</summary>
	public CheckInWithCommentAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CheckIn"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "checkInPageWithComment"))
		{
			return;
		}
		try
		{
			SPFile contextualFile = ConsoleUtilities.ContextualFile;
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				if (!ConsoleUtilities.IsCheckedOutByOtherUser(contextualFile))
				{
					string url = SiteAdminUrls.GetUrl(SiteAdminPages.CheckIn) + "?FileName=" + SPHttpUtility.UrlKeyValueEncode(contextualFile.ServerRelativeUrl) + "&List=" + ConsoleUtilities.ContextualList.ID.ToString() + "&Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery));
					ULS.SendTraceTag(930035826u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page being checked in: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
					ConsoleUtilities.CleanRedirect(url);
				}
				else
				{
					ULS.SendTraceTag(929459507u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Failed to check in page: {0}, because it is checked out to another user", CommonUtilities.CurrentUri.AbsoluteUri);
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
					ShowError(new SPException(), consoleError);
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459508u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to check in page: {0}", ex.Message);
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
