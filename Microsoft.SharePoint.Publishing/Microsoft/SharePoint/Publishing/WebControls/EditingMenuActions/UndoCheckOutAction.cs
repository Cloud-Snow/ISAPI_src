using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.UndoCheckOutAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UndoCheckOutAction : ConsoleAction
{
	private const string UndoCheckOutPostBackEventArgument = "undoCheckOutPage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsCheckedOutToCurrentUserTrue | AuthoringStates.InSharedView | AuthoringStates.CheckedInVersionExistsTrue;

	/// <summary>Gets the SPBasePermissions required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets or sets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("UndoCheckoutConfirmation"))) + "')) {" + Page.ClientScript.GetPostBackEventReference(this, "undoCheckOutPage") + "}";

	/// <summary>Initializes this specific console action. </summary>
	public UndoCheckOutAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("UndoCheckOut"));
	}

	/// <summary>Specifies the postback behavior when the URL for this control is clicked.</summary>
	/// <param name="eventArgument">A string containing the argument required to trigger a postback event.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "undoCheckOutPage"))
		{
			return;
		}
		try
		{
			ConsoleUtilities.ContextualFile.UndoCheckOut();
			ULS.SendTraceTag(929459312u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Checkout undone for current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459313u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to undo page checkout: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "undoCheckOutErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
