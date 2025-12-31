using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Modify Pages Library Settings console action, which enables modification of settings in the pages library.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ModifyPagesLibrarySettingsAction : ConsoleAction
{
	/// <summary>Gets the states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsPublishingSiteTrue;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl
	{
		get
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(SPContext.Current.Web);
			_ = publishingWeb.PagesListId;
			if (publishingWeb.PagesListId == Guid.Empty)
			{
				return ConsoleUtilities.DeadLink;
			}
			return SiteAdminUrls.GetUrl(SiteAdminPages.LibrarySettings) + "?List=" + SPHttpUtility.UrlKeyValueEncode(publishingWeb.PagesListId.ToString());
		}
	}

	/// <summary>Constructs a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyPagesLibrarySettingsAction" /> object.</summary>
	public ModifyPagesLibrarySettingsAction()
	{
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyPagesLibrarySettingsAction" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (base.IsCurrentlyEnabled(currentState))
		{
			return ConsoleUtilities.DoesUserHavePageListPermissions(SPBasePermissions.ManageLists);
		}
		return false;
	}
}
