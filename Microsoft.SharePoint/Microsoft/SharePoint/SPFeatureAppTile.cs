using System.Globalization;

namespace Microsoft.SharePoint;

internal class SPFeatureAppTile : SPAppTile
{
	internal override AppType AppType => AppType.Feature;

	internal SPFeatureAppTile(SPFeature featureApp, SPAppTileCollection collection)
	{
		CultureInfo ci = (featureApp.Definition.SupportsLanguage(CultureInfo.CurrentUICulture) ? CultureInfo.CurrentUICulture : SPContext.Current.Web.LanguageCulture);
		base.Title = featureApp.Definition.GetTitleWithDefault(ci);
		string value = SPAppUtils.GetFeatureThumbnail(featureApp, collection.Web);
		if (string.IsNullOrWhiteSpace(value))
		{
			value = SPAppUtils.GetGenericAppThumbnail(collection.Web);
		}
		base.Thumbnail = value;
		base.Target = SPAppUtils.GetTarget(featureApp, collection.Web);
		base.LastModified = SPAppUtils.GetFriendlyDateTime(featureApp.TimeActivated, collection.Web);
		base.ChildCount = SPAppTile.InvalidChildCount;
	}
}
