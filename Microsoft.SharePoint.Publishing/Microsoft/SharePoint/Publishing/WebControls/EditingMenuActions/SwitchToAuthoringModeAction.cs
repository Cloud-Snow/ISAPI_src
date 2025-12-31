using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SwitchToAuthoringModeAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SwitchToAuthoringModeAction : ConsoleAction
{
	private const string OriginalEditMenuItem = "MenuItem_EditPage";

	private readonly bool forceSwitchToEditMode;

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.IsFormPageFalse;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			SPPageStateControl current = SPPageStateControl.GetCurrent(Page);
			string text = "";
			if (current is PublishingPageStateControl publishingPageStateControl && publishingPageStateControl.GetCommandHandler(SPPageStateControl.TransitionCommandHandler.Edit) is PublishingPageEditHandler publishingPageEditHandler)
			{
				text = publishingPageEditHandler.GenerateHandlingCommand(forceSwitchToEditMode);
			}
			if (string.IsNullOrEmpty(text) && current != null)
			{
				text = current.GetClientSideCommandAction(SPPageStateControl.TransitionCommandHandler.Edit);
			}
			if (!string.IsNullOrEmpty(text))
			{
				return "javascript:" + text;
			}
			ToolBarMenuButton menuControl = ToolBarMenuButton.GetMenuControl(this);
			if (menuControl != null)
			{
				MenuItemTemplate menuItem = menuControl.GetMenuItem("MenuItem_EditPage");
				if (menuItem != null && !string.IsNullOrEmpty(menuItem.ClientOnClickNavigateUrl))
				{
					return menuItem.ClientOnClickNavigateUrl.Replace("\\'", "'");
				}
			}
			return "javascript:";
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public SwitchToAuthoringModeAction()
		: this(forceEditMode: false)
	{
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			DisplayText = (string)HttpContext.GetGlobalResourceObject("wss", "siteactions_editpage15", CultureInfo.CurrentUICulture);
		}
		else
		{
			DisplayText = (string)HttpContext.GetGlobalResourceObject("cms", "siteactions_editpage_displaytext", CultureInfo.CurrentUICulture);
		}
		Description = (string)HttpContext.GetGlobalResourceObject("cms", "siteactions_editpage_description", CultureInfo.CurrentUICulture);
	}

	internal SwitchToAuthoringModeAction(bool forceEditMode)
	{
		DisplayText = string.Format(CultureInfo.CurrentCulture, Resources.GetString("SwitchToAuthoringMode"));
		forceSwitchToEditMode = forceEditMode;
	}

	/// <summary>Determines whether to allow the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SwitchToAuthoringModeAction" /> object to specify whether it can be enabled or disabled independently of what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SwitchToAuthoringModeAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">Bitmask of <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (Page is WikiEditPage || ConsoleNode.IsValidStateForNode(AuthoringStates.PageHasCustomizableZonesFalse | AuthoringStates.PageHasFieldControlsFalse, currentState))
		{
			return false;
		}
		return base.IsCurrentlyEnabled(currentState);
	}
}
