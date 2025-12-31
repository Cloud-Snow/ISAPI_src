using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the Delete Action console action that are available from the Editing menu.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DeleteAction : ConsoleAction
{
	private const string DeletePagePostBackEventArgument = "deletePage";

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.DeleteListItems;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => DeletePageRequiredStates;

	internal override AuthoringStatesEx RequiredStatesEx => AuthoringStatesEx.PageAccessedUsingFriendlyUrlFalse;

	internal static AuthoringStates DeletePageRequiredStates => AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.IsDefaultPageFalse;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string scriptLiteralToEncode = ((!ConsoleUtilities.ContextualSite.WebApplication.RecycleBinEnabled) ? string.Format(CultureInfo.CurrentUICulture, Resources.GetString("DeleteConfirmation")) : string.Format(CultureInfo.CurrentUICulture, Resources.GetString("RecycleConfirmation")));
			return "javascript:if (confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "')) " + Page.ClientScript.GetPostBackEventReference(this, "deletePage");
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public DeleteAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("DeletePage"));
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to pass to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "deletePage"))
		{
			return;
		}
		try
		{
			SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
			string defaultPageUrl = ConsoleUtilities.DefaultPageUrl;
			CommonUtilities.DeleteListItem(contextualListItem);
			ConsoleUtilities.CleanRedirect(defaultPageUrl, encodeUrl: true, endResponse: true);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459317u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to delete page: {0}", ex.Message);
			ConsoleNode actions = new ConsoleNode();
			ShowError(ex, new ConsoleError(ex.Message, actions));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
