using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Review Publishing Page console action, which enables review of a Publishing page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ReviewPublishingPageAction : ConsoleAction
{
	private const string ReviewPagePostBackEventArgument = "reviewPage";

	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsMasterPageGalleryFileFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.EditingMenuDisabled | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.IsFormPageFalse;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => ShowConsoleRights;

	internal static SPBasePermissions ShowConsoleRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "reviewPage");

	/// <summary>Initializes this specific console action. </summary>
	public ReviewPublishingPageAction()
	{
		if (SPContext.Current.Web.UIVersion >= 4)
		{
			DisplayText = string.Format(CultureInfo.CurrentCulture, Resources.GetString("SiteActionsShowRibbonDisplayText"));
			Description = string.Format(CultureInfo.CurrentCulture, Resources.GetString("SiteActionsShowRibbonDescription"));
		}
		else
		{
			DisplayText = string.Format(CultureInfo.CurrentCulture, Resources.GetString("SiteActionsShowEditingMenuDisplayText"));
			Description = string.Format(CultureInfo.CurrentCulture, Resources.GetString("SiteActionsShowEditingMenuDescription"));
		}
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "reviewPage"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				ULS.SendTraceTag(929459766u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page saved: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleVisibleUtilities.ToggleConsoleOn();
				ULS.SendTraceTag(929459767u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Console made visible: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459768u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to save page: {0}", ex.Message);
			ConsoleNode consoleNode = new ConsoleNode();
			ConsoleNode consoleNode2 = new ConsoleNode(consoleNode);
			consoleNode2.Action = new ExitWithoutSavingAction();
			consoleNode2.Action.ID = "savePageErrorActionExitNoSave";
			consoleNode.ChildConsoleNodes.Add(consoleNode2);
			ShowError(ex, new ConsoleError(ex.Message, consoleNode));
		}
		finally
		{
			CachedObjectFactoryUtils.FlushCurrentItemCachedState();
		}
	}
}
