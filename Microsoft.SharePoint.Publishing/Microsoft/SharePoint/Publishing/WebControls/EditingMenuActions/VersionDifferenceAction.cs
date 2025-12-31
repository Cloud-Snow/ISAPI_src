using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Version Difference  console action, which indicates whether there is a difference in versions.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class VersionDifferenceAction : ConsoleAction
{
	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ViewVersions;

	/// <summary>Gets the states required for the console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsDocLibListItemTrue | AuthoringStates.CheckedInVersionExistsTrue;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl
	{
		get
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null)
			{
				return ConsoleUtilities.DeadLink;
			}
			int num = 0;
			int num2 = 0;
			ICachedObjectWrapper cachedObjectWrapper = CacheManagerFactory.GetManagerForContextSite().ObjectFactory.TryCreateListItemWrapperFromUrl(contextualListItemCached.Url);
			if (cachedObjectWrapper != null)
			{
				if (cachedObjectWrapper.MajorVersion is ICachedListItem cachedListItem)
				{
					num2 = cachedListItem.FileUIVersion;
				}
				ICachedListItem minorVersion = cachedObjectWrapper.MinorVersion;
				if (minorVersion != null)
				{
					num = minorVersion.FileUIVersion;
				}
			}
			int num3 = ((num2 > 0) ? num2 : num);
			ICachedList parentList = contextualListItemCached.ParentList;
			return SiteAdminUrls.GetUrl(SiteAdminPages.VersionDiff) + "?list=" + SPHttpUtility.UrlKeyValueEncode(parentList.UniqueId.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.ListItemId.ToString(CultureInfo.InvariantCulture)) + "&ComparedVersionNo=" + SPHttpUtility.UrlKeyValueEncode(num3.ToString(CultureInfo.InvariantCulture)) + "&VersionNo=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.FileUIVersion.ToString(CultureInfo.InvariantCulture));
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public VersionDifferenceAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("VersionDiffActionDisplayText"));
	}
}
