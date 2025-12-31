using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.SharePoint.Publishing.WebServices;

internal class ChangedFriendlyUrlsCalculator
{
	private Guid siteId;

	private Guid webId;

	public ChangedFriendlyUrlsCalculator(Guid spSiteId, Guid spWebId)
	{
		siteId = spSiteId;
		webId = spWebId;
	}

	public List<IPageable> GetChangedFriendlyUrls()
	{
		List<IPageable> allFriendlyUrls = FriendlyUrlCrawlerService.GetAllFriendlyUrls(siteId, webId);
		Dictionary<string, bool> existingUrlsBySearch = GetExistingUrlsBySearch();
		foreach (IPageable item in allFriendlyUrls)
		{
			FriendlyUrlWrapper friendlyUrlWrapper = item as FriendlyUrlWrapper;
			if (existingUrlsBySearch.ContainsKey(friendlyUrlWrapper.FriendlyUrlNode.ServerRelativeUrl))
			{
				friendlyUrlWrapper.FriendlyUrlNode.TypeOfChange = ChangeType.Update;
				existingUrlsBySearch[friendlyUrlWrapper.FriendlyUrlNode.ServerRelativeUrl] = true;
			}
			else
			{
				friendlyUrlWrapper.FriendlyUrlNode.TypeOfChange = ChangeType.Add;
			}
		}
		foreach (KeyValuePair<string, bool> item2 in existingUrlsBySearch)
		{
			if (!item2.Value)
			{
				FriendlyUrlWrapper friendlyUrlWrapper2 = new FriendlyUrlWrapper();
				friendlyUrlWrapper2.FriendlyUrlNode = new FriendlyUrl();
				friendlyUrlWrapper2.FriendlyUrlNode.ServerRelativeUrl = item2.Key;
				friendlyUrlWrapper2.FriendlyUrlNode.TypeOfChange = ChangeType.Delete;
				friendlyUrlWrapper2.TermInternalId = 1;
				friendlyUrlWrapper2.TermSetInternalId = 1;
				allFriendlyUrls.Add(friendlyUrlWrapper2);
			}
		}
		return allFriendlyUrls;
	}

	private static KeywordQuery GetSearchQuery(SPWeb web)
	{
		string text = "WebId:" + FriendlyUrlCrawlerService.GetUniqueIdForFriendlyUrl(web.ID);
		KeywordQuery keywordQuery = new KeywordQuery(web.Site);
		keywordQuery.QueryProperties.TrimDuplicates = false;
		keywordQuery.QueryText = string.Format(CultureInfo.InvariantCulture, "{0} scope:\"All Sites\" Path:\"{1}\"", new object[2] { text, web.Url });
		keywordQuery.ResultTypes = ResultType.RelevantResults;
		keywordQuery.SelectProperties.Clear();
		keywordQuery.SelectProperties.Add("Path");
		return keywordQuery;
	}

	public Dictionary<string, bool> GetExistingUrlsBySearch()
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		using (SPSite sPSite = new SPSite(siteId))
		{
			using SPWeb web = sPSite.OpenWeb(webId);
			KeywordQuery searchQuery = GetSearchQuery(web);
			ResultTableCollection resultTableCollection = searchQuery.Execute();
			if (resultTableCollection.Count > 0)
			{
				ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
				DataRowCollection resultRows = resultTable.ResultRows;
				if (resultRows != null)
				{
					foreach (DataRow item in resultRows)
					{
						string text = (string)item["Path"];
						if (text != null)
						{
							text = CommonUtilities.GetServerRelativeUrlFromFullUrl(text);
							dictionary[text] = false;
						}
					}
				}
			}
		}
		return dictionary;
	}
}
