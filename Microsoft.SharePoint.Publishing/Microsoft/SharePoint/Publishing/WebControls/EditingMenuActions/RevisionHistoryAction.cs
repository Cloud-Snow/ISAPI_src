using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Revision History console action, which displays the version history of a Web page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RevisionHistoryAction : ConsoleAction
{
	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ViewVersions;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl
	{
		get
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null || ConsoleUtilities.ContextualFile == null)
			{
				return ConsoleUtilities.DeadLink;
			}
			ICachedList parentList = contextualListItemCached.ParentList;
			return SiteAdminUrls.GetUrl(SiteAdminPages.Versions) + "?list=" + SPHttpUtility.UrlKeyValueEncode(parentList.ListID.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.ListItemId.ToString(CultureInfo.InvariantCulture)) + "&FileName=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.ContextualFile.ServerRelativeUrl) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(CommonUtilities.CurrentUri.PathAndQuery);
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public RevisionHistoryAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, SPResource.GetString("ButtonTextVersionHistory"));
	}
}
