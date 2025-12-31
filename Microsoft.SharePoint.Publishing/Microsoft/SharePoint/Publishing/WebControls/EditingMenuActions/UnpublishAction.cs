using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.UnpublishAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class UnpublishAction : ConsoleAction
{
	private const string UnpublishPostBackEventArgument = "unpublishPage";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.InSharedView | AuthoringStates.IsScheduledStatusTrue | AuthoringStates.MinorVersionsEnabledTrue;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems | SPBasePermissions.ApproveItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(string.Format(CultureInfo.CurrentUICulture, Resources.GetString("UnpublishConfirmation"))) + "')) " + Page.ClientScript.GetPostBackEventReference(this, "unpublishPage");

	/// <summary>Initializes this specific console action. </summary>
	public UnpublishAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("UnpublishPage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "unpublishPage"))
		{
			return;
		}
		try
		{
			ConsoleUtilities.ContextualFile.UnPublish(string.Empty);
			ULS.SendTraceTag(929459571u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Unpublished current page: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459572u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to unpublish page: {0}", ex.Message);
			ConsoleNode actions = new ConsoleNode();
			ShowError(ex, new ConsoleError(ex.Message, actions));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}

	/// <summary>Determines whether to allow the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SwitchToAuthoringModeAction" /> object to specify whether it can be enabled or disabled independently of what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.UnpublishAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringState" />s class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		if (ConsoleNode.IsValidStateForNode(AuthoringStates.MinorVersionsEnabledTrue, currentState2) && (ConsoleNode.IsValidStateForNode(AuthoringStates.IsMajorVersionTrue, currentState2) || ConsoleNode.IsValidStateForNode(AuthoringStates.IsScheduledStatusTrue, currentState2)))
		{
			return true;
		}
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}
}
