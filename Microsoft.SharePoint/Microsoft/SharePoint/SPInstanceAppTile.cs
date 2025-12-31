using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint;

internal class SPInstanceAppTile : SPAppTile
{
	internal override AppType AppType => AppType.Instance;

	internal SPInstanceAppTile(SPAppInstance instanceApp, SPAppTileCollection collection)
	{
		base.Title = instanceApp.Title;
		string value = SPAppUtils.GetIconUrlForUI(instanceApp, collection.CorporateCatalogAccessor, collection.Web);
		if (string.IsNullOrWhiteSpace(value))
		{
			value = SPAppUtils.GetGenericAppThumbnail(collection.Web);
		}
		base.Thumbnail = value;
		base.Target = SPAppUtils.GetTarget(instanceApp, collection.Web);
		base.ChildCount = SPAppTile.InvalidChildCount;
	}
}
