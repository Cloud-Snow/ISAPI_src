using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebServices;

internal class SearchUrlsCache : IDisposable
{
	private Dictionary<string, string> cache = new Dictionary<string, string>();

	private Dictionary<string, SPWeb> webCache = new Dictionary<string, SPWeb>(StringComparer.OrdinalIgnoreCase);

	private static char[] urlPathSeparator = new char[1] { '/' };

	public SearchUrlsCache()
	{
		cache = new Dictionary<string, string>();
	}

	public string GetSearchUrl(SPWeb web, string serverRelativeUrl)
	{
		string text = string.Empty;
		if (cache.ContainsKey(serverRelativeUrl))
		{
			text = cache[serverRelativeUrl];
		}
		else
		{
			SPListItem sPListItem = null;
			SPWeb value = null;
			try
			{
				sPListItem = web.GetListItem(serverRelativeUrl);
			}
			catch (Exception ex)
			{
				if (ex is SPException || ex is ArgumentException || ex is FileNotFoundException)
				{
					ULS.SendTraceTag(2431132u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SearchUrlsCache::GetSearchUrl : List item with URL '{0}' is not present in web {1}. Exception: {2}", serverRelativeUrl, web.Url, ex.ToString());
					string listOrFolderPath = GetListOrFolderPath(serverRelativeUrl);
					if (!webCache.TryGetValue(listOrFolderPath, out value))
					{
						ULS.SendTraceTag(2431133u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SearchUrlsCache::GetSearchUrl : Opening parent web for {0}.", listOrFolderPath);
						value = web.Site.OpenWeb(serverRelativeUrl, requireExactUrl: false);
						webCache.Add(listOrFolderPath, value);
					}
					if (value != null)
					{
						sPListItem = value.GetListItem(serverRelativeUrl);
					}
				}
				else
				{
					ULS.SendTraceTag(2431134u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SearchUrlsCache::GetSearchUrl : List item with URL '{0}' is not present in web {1}. Unknown Exception: {2}", serverRelativeUrl, web.Url, ex.ToString());
				}
			}
			if (sPListItem != null)
			{
				SearchUrlBuilder searchUrlBuilder = new SearchUrlBuilder(sPListItem);
				text = searchUrlBuilder.GetSearchUrl();
				cache[serverRelativeUrl] = text;
			}
			else
			{
				ULS.SendTraceTag(1585807u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "SearchUrlsCache::GetSearchUrl : Unable to obtain List item with URL '{0}'", serverRelativeUrl);
			}
		}
		return text;
	}

	public void Dispose()
	{
		if (webCache == null)
		{
			return;
		}
		using (new SPMonitoredScope("TopicPagesConnector.DisposeWebCache"))
		{
			foreach (string key in webCache.Keys)
			{
				try
				{
					SPWeb sPWeb = webCache[key];
					if (sPWeb != null)
					{
						sPWeb.Close();
						sPWeb = null;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(2431135u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "SearchUrlsCache::Dispose : Exception when closing cached web: {0}", ex.ToString());
				}
			}
		}
	}

	private static string GetListOrFolderPath(string serverRelativeUrl)
	{
		return serverRelativeUrl.TrimEnd(urlPathSeparator).Substring(0, serverRelativeUrl.LastIndexOf("/", StringComparison.OrdinalIgnoreCase));
	}
}
