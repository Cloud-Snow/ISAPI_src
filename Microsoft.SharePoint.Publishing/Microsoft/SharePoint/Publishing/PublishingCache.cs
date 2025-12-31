using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides the static <see cref="M:Microsoft.SharePoint.Publishing.PublishingCache.ListCacheContents" /> method to output the cache contents of an <see cref="T:Microsoft.SharePoint.SPSite" /> object to a Stream object.  </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingCache
{
	private PublishingCache()
	{
	}

	/// <summary>Outputs the cache contents of an <see cref="T:Microsoft.SharePoint.SPSite" /> object to a Stream object. </summary>
	/// <param name="stream">Specifies the stream to which the cache contents of site are output.</param>
	/// <param name="site">Specifies an object of type <see cref="T:Microsoft.SharePoint.SPSite" /> whose cache contents are output to a stream.</param>
	public static void ListCacheContents(Stream stream, SPSite site)
	{
		if (site != null && stream != null && site.RootWeb != null && site.RootWeb.UserIsSiteAdmin)
		{
			ICacheManager manager = CacheManagerFactory.GetManager(site);
			if (manager.ObjectFactory is CachedObjectFactory cachedObjectFactory)
			{
				cachedObjectFactory.ListCacheContents(stream, outputCacheSizeOnly: false);
			}
		}
	}

	public static void ListCacheContents(Stream stream, bool outputCacheSizeOnly, SPSite site)
	{
		if (site != null && stream != null && site.RootWeb != null && site.RootWeb.UserIsSiteAdmin)
		{
			ICacheManager manager = CacheManagerFactory.GetManager(site);
			if (manager.ObjectFactory is CachedObjectFactory cachedObjectFactory)
			{
				cachedObjectFactory.ListCacheContents(stream, outputCacheSizeOnly);
			}
		}
	}

	public static void FlushBlobCache(SPWebApplication webapplication)
	{
		if (webapplication == null)
		{
			throw new ArgumentNullException("webapplication");
		}
		if (!webapplication.Farm.CurrentUserIsAdministrator())
		{
			throw new AccessViolationException();
		}
		string s = "0";
		if (webapplication.Properties.ContainsKey("blobcacheflushcount"))
		{
			s = webapplication.Properties["blobcacheflushcount"] as string;
		}
		int num = int.Parse(s, CultureInfo.InvariantCulture);
		num = checked(num + 1);
		webapplication.Properties["blobcacheflushcount"] = num.ToString(CultureInfo.InvariantCulture);
		webapplication.Update();
	}
}
