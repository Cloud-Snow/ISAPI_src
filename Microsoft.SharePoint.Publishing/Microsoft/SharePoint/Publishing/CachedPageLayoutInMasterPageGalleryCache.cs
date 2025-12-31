using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

internal class CachedPageLayoutInMasterPageGalleryCache
{
	private const string PageLayoutCacheKey = "PageLayoutCacheKey";

	private string url = string.Empty;

	private string title = string.Empty;

	private string previewImageUrl = string.Empty;

	private string associatedContentTypeName = string.Empty;

	public string Url => url;

	public string Title => title;

	public string PreviewImageUrl => previewImageUrl;

	public string AssociatedContentTypeName => associatedContentTypeName;

	internal CachedPageLayoutInMasterPageGalleryCache(PageLayout pageLayout)
	{
		url = CachedListItemUtils.GetItemUrl(pageLayout.ListItem);
		title = CachedPageLayoutUtils.DetermineTitle(pageLayout);
		previewImageUrl = pageLayout.PreviewImageUrl;
		try
		{
			if (pageLayout.AssociatedContentType != null)
			{
				associatedContentTypeName = pageLayout.AssociatedContentType.Name;
			}
		}
		catch (ArgumentOutOfRangeException)
		{
			ULS.SendTraceTag(6369441u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "AssociatedContentType for page layout '{0}' is broken. Page layout will be cached using the default associated content type. To change the associated content type, go to the master page gallery and edit this page layout's properties.", pageLayout.ServerRelativeUrl);
			if (pageLayout.ListItem != null && pageLayout.ListItem.Web != null && pageLayout.ListItem.Web.ContentTypes != null)
			{
				SPContentType sPContentType = pageLayout.ListItem.Web.ContentTypes[PageLayout.DefaultAssociatedContentTypeId];
				if (sPContentType != null && sPContentType.Name != null)
				{
					associatedContentTypeName = sPContentType.Name;
				}
			}
		}
	}

	public static CachedPageLayoutInMasterPageGalleryCache GetPageLayout(string layoutUrl)
	{
		CachedPageLayoutInMasterPageGalleryCache value = null;
		Dictionary<string, CachedPageLayoutInMasterPageGalleryCache> dictionary = null;
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ThreadSafeCache<string, object> masterPageGalleryCache = managerForContextSite.MasterPageGalleryCache;
		object value2 = null;
		if (masterPageGalleryCache.TryGetValue("PageLayoutCacheKey", out value2))
		{
			dictionary = value2 as Dictionary<string, CachedPageLayoutInMasterPageGalleryCache>;
		}
		else
		{
			dictionary = new Dictionary<string, CachedPageLayoutInMasterPageGalleryCache>();
			SPWeb sPWeb = null;
			try
			{
				SPWeb sPWeb2 = null;
				if (CacheManagerFactory.ObjectCachePerRequestEnabled())
				{
					sPWeb2 = managerForContextSite.ObjectFactory.OpenWebFromSuperUserSite(SPContext.Current.Web.ID);
				}
				else if (managerForContextSite.ObjectFactory is CachedObjectFactory cachedObjectFactory)
				{
					sPWeb2 = cachedObjectFactory.OpenWebFromSuperReaderSite(SPContext.Current.Web.ID);
				}
				if (sPWeb2 != null)
				{
					sPWeb = sPWeb2.Site.RootWeb;
				}
				if (sPWeb != null)
				{
					PublishingSite publishingSite = new PublishingSite(sPWeb.Site);
					if (publishingSite.PageLayouts.Count == 0)
					{
						ULS.SendTraceTag(6369442u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Page layout cache construction: Empty page layouts list.");
					}
					foreach (PageLayout pageLayout in publishingSite.PageLayouts)
					{
						dictionary[pageLayout.ServerRelativeUrl] = new CachedPageLayoutInMasterPageGalleryCache(pageLayout);
					}
				}
				else
				{
					ULS.SendTraceTag(6369443u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Reader Root Web could not be obtained for: {0}", SPContext.Current.Web.ServerRelativeUrl);
				}
			}
			finally
			{
				if (sPWeb != null)
				{
					SPSite site = sPWeb.Site;
					CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
					CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(site);
				}
			}
			masterPageGalleryCache["PageLayoutCacheKey"] = dictionary;
		}
		if (!dictionary.TryGetValue(layoutUrl, out value))
		{
			value = null;
			ULS.SendTraceTag(6369472u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Page Layout could not be found in cache: {0}", layoutUrl);
		}
		return value;
	}
}
