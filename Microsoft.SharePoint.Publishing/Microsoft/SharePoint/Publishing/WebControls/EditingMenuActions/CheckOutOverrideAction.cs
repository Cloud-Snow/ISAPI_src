using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Allows a checkout by another user to be undone so that the file can be checked out by the current user.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CheckOutOverrideAction : ConsoleAction
{
	private const string OverrideCheckOutPostBackEventArgument = "overrideCheckout";

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems | SPBasePermissions.CancelCheckout;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.CheckedOutVersionExistsTrue | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsCheckedOutToCurrentUserFalse;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("UndoCheckoutConfirmation"))) + "')) {" + Page.ClientScript.GetPostBackEventReference(this, "overrideCheckout") + "}";

	/// <summary>Initializes this specific console action.</summary>
	public CheckOutOverrideAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CheckOutOverride"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "overrideCheckout"))
		{
			return;
		}
		try
		{
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (ConsoleContext.OwnerConflictExists)
			{
				ULS.SendTraceTag(930035825u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current checkout not overridden due to version conflict: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleNode consoleNode = new ConsoleNode();
				ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
				consoleNode2.Action = new ExitWithoutSavingAction();
				consoleNode2.Action.ID = "overrideCheckoutErrorActionExitNoSave";
				consoleNode.ChildConsoleNodes.Add(consoleNode2);
				ShowError(new SPException(), new ConsoleError(Resources.GetString("ErrorFileVersionConflictOverrideCheckout"), consoleNode));
			}
			else
			{
				SPFile contextualFile = ConsoleUtilities.ContextualFile;
				contextualFile.UndoCheckOut();
				contextualFile.CheckOut();
				ULS.SendTraceTag(929459310u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Successful override of checkout on current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459311u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to override page checkout: {0}", ex.Message);
			ConsoleNode consoleNode3 = new ConsoleNode();
			ConsoleNode consoleNode4 = new ConsoleNode(consoleNode3);
			consoleNode4.Action = new ExitWithoutSavingAction();
			consoleNode4.Action.ID = "checkOutOverrideErrorActionExitNoSave";
			consoleNode3.ChildConsoleNodes.Add(consoleNode4);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode3));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
