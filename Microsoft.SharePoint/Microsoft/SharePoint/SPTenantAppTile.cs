using Microsoft.SharePoint.Lifecycle;

namespace Microsoft.SharePoint;

internal class SPTenantAppTile : SPAppTile
{
	internal override AppType AppType => AppType.Tenant;

	internal SPTenantAppTile(TenantAppRecord tenantApp, SPAppTileCollection collection)
	{
		base.Title = tenantApp.Title;
		string value = tenantApp.AbsoluteIconUrl;
		if (string.IsNullOrWhiteSpace(value))
		{
			value = SPAppUtils.GetGenericAppThumbnail(collection.Web);
		}
		base.Thumbnail = value;
		base.Target = SPAppUtils.GetClickTarget(tenantApp, collection.Web);
		base.ChildCount = SPAppTile.InvalidChildCount;
	}
}
