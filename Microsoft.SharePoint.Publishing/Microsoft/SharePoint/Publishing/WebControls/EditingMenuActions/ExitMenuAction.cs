using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Implements the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ExitMenuAction" /> console action. </summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ExitMenuAction : ConsoleAction
{
	private const string ExitMenuPostBackEventArgument = "exitMenu";

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsMasterPageGalleryFileFalse | AuthoringStates.InEditModeFalse | AuthoringStates.IsDocLibListItemTrue | AuthoringStates.IsMajorVersionTrue | AuthoringStates.EditingMenuEnabled | AuthoringStates.SaveConflictExistsFalse | AuthoringStates.IsFormPageFalse;

	/// <summary>Gets user rights data that is required to determine whether the user can perform the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ExitMenuAction" /> console action.</summary>
	public override SPBasePermissions UserRights => ReviewPublishingPageAction.ShowConsoleRights;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl => "javascript:" + Page.ClientScript.GetPostBackEventReference(this, "exitMenu");

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ExitMenuAction" /> console action. </summary>
	public ExitMenuAction()
	{
		if (SPContext.Current.Web.UIVersion >= 4)
		{
			DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsHideRibbonDisplayText"));
			Description = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsHideRibbonDescription"));
		}
		else
		{
			DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsHideEditingMenuDisplayText"));
			Description = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsHideEditingMenuDescription"));
		}
	}

	/// <summary>Raises a postback event for this action.</summary>
	/// <param name="eventArgument">A string that represents an event argument to be passed to the event handler.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		if (!(eventArgument == "exitMenu"))
		{
			return;
		}
		try
		{
			if (EnsureItemSavedIfEditMode(forceSave: false))
			{
				ULS.SendTraceTag(929459811u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Current page saved: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleVisibleUtilities.ToggleConsoleOff();
				ULS.SendTraceTag(929459812u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Console: Console hidden: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
				ConsoleUtilities.CleanRedirect(CommonUtilities.CurrentUri.PathAndQuery, encodeUrl: false);
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(929459813u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Console: Failed to save page: {0}", ex.Message);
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
