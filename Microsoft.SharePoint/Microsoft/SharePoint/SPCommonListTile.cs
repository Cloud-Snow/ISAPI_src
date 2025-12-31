namespace Microsoft.SharePoint;

internal class SPCommonListTile : SPAppTile
{
	internal override AppType AppType => AppType.CommonList;

	internal SPCommonListTile(SPList list, SPAppTileCollection collection)
	{
		base.Title = list.Title;
		base.Thumbnail = SPAppUtils.GetListThumbnailAddress(list, collection.Web, collection.AppCatalog);
		base.LastModified = SPAppUtils.GetFriendlyDateTime(list.LastItemModifiedDate, collection.Web);
		base.Target = SPAppUtils.GetTarget(list);
		base.ChildCount = list.ItemCount;
	}
}
