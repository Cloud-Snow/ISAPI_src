using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a check out action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CheckOutAction : ConsoleAction
{
	private const string CheckOutPagePostBackEventArgument = "checkOutPage";

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.CheckedOutVersionExistsFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string postBackEventReference = Page.ClientScript.GetPostBackEventReference(this, "checkOutPage");
			string text = "";
			if (ConsoleNode.IsValidStateForNode(AuthoringStates.IsScheduledStatusTrue, ConsoleNode.CurrentState(Page)))
			{
				return "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("OverrideSchedulingOnCheckoutConfirmation"))) + "')) {" + postBackEventReference + "}";
			}
			return "javascript:" + postBackEventReference;
		}
	}

	/// <summary>Initializes this specific console action.</summary>
	public CheckOutAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CheckOut"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "checkOutPage"))
		{
			return;
		}
		try
		{
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			if (!ConsoleUtilities.IsCheckedOutToCurrentUser(ConsoleUtilities.ContextualFile))
			{
				ConsoleUtilities.ContextualFile.CheckOut();
				ConsoleUtilities.ContextualListItem.Update();
				CachedObjectFactoryUtils.FlushCurrentItemCachedState();
				ConsoleContext.AuthoringItemVersion = ConsoleContext.CurrentItemVersion;
				ULS.SendTraceTag(929459307u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checked out current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			else
			{
				ULS.SendTraceTag(929459308u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Console: Current page was already checked out to user: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459309u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to check out page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			if (ConsoleUtilities.IsCheckedOutByOtherUser(ConsoleUtilities.ContextualFile))
			{
				ConsoleNode consoleNode2 = new ConsoleNode();
				consoleNode2.Action = new CheckOutOverrideAction();
				consoleNode2.Action.ID = "checkOutPageErrorActionOverrideCheckout";
				consoleNode.ChildConsoleNodes.Add(consoleNode2);
			}
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
