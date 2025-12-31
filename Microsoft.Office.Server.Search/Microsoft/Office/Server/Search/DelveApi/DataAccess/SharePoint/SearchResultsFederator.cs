using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class SearchResultsFederator
{
	private Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource sharePointSearchDataSource;

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Multinomial Multinominal { get; set; }

	internal static HashSet<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType> SpoEdgesToFederate { get; set; }

	static SearchResultsFederator()
	{
		SpoEdgesToFederate = new HashSet<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType>
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant,
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround
		};
	}

	public SearchResultsFederator(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchDataSource sharePointSearchDataSource)
	{
		this.sharePointSearchDataSource = sharePointSearchDataSource;
		Multinominal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Multinomial();
	}

	public async Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GetFederatedFeed(int skip, int limit = 10, string[] selectProperties = null, IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null)
	{
		Stopwatch sw = new Stopwatch();
		sw.Start();
		try
		{
			ULS.SendTraceTag(8402509u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeed({0}) start.");
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems = await sharePointSearchDataSource.GetFederatedFeedItems(0, 130, selectProperties, excludedItemTypes);
			ULS.SendTraceTag(8402510u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeedItems - Got results from SP - Elapsed time:{0}", sw.ElapsedMilliseconds);
			sw.Restart();
			Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> groupedContentItems = Multinominal.GroupContentItemsPerEdgeType(contentItems);
			ULS.SendTraceTag(8402511u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeed - Parsed results and grouped per edge type - Elapsed time:{0}", sw.ElapsedMilliseconds);
			sw.Restart();
			IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> federatedFeed = GenerateFederatedFeed(groupedContentItems, skip, limit);
			ULS.SendTraceTag(8402512u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeed - Generated federated feed - Elapsed time:{0}", sw.ElapsedMilliseconds);
			sw.Stop();
			return federatedFeed;
		}
		finally
		{
			ULS.SendTraceTag(8402513u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "GetFederatedFeed end.");
		}
	}

	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> GenerateFederatedFeed(IDictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> groupedContentItems, int skip = 0, int limit = 100)
	{
		if (groupedContentItems == null)
		{
			throw new ArgumentNullException("groupedContentItems");
		}
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list = (groupedContentItems.ContainsKey(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments) ? groupedContentItems[Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments].OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item) => Multinominal.GetPropertyFromItem<DateTime>(item, "Time")).Take(20).ToList() : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>());
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list2 = (groupedContentItems.ContainsKey(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround) ? groupedContentItems[Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround].OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item) => Multinominal.GetPropertyFromItem<int>(item, "Weight")).Take(100).ToList() : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>());
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list3 = (groupedContentItems.ContainsKey(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant) ? groupedContentItems[Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant].OrderByDescending((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item) => Multinominal.GetPropertyFromItem<int>(item, "Weight")).Take(10).ToList() : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>());
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list4 = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
		int num = list.Count + list2.Count + list3.Count;
		int count = Math.Min(limit, num - skip);
		Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> dictionary = new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>>();
		dictionary.Add(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround, list2);
		dictionary.Add(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments, list);
		dictionary.Add(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant, list3);
		Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> sourcesToFederate = dictionary;
		Multinominal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Multinomial(0, new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, long>
		{
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.Attachments,
				30L
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.PopularAndDistant,
				30L
			},
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround,
				50L
			}
		});
		Multinominal.SeedRandomizerFromResultSet(sourcesToFederate);
		Multinominal.Normalize();
		return GenerateAdaptiveFeed(sourcesToFederate).Skip(skip).Take(count).ToList();
	}

	private List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> GenerateAdaptiveFeed(IDictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> sourcesToFederate)
	{
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType key in sourcesToFederate.Keys)
		{
			if (sourcesToFederate[key].Count == 0)
			{
				Multinominal.RemoveCategoryAndRenormalize(key);
			}
		}
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>();
		int num = 0;
		while (sourcesToFederate.Sum((KeyValuePair<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> x) => x.Value.Count()) > 0 && Multinominal.CategorySelectionThresholds.Count > 0 && num++ < 200)
		{
			Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType edgeType = Multinominal.Next();
			if (sourcesToFederate.ContainsKey(edgeType) && sourcesToFederate[edgeType].Any())
			{
				Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem = sourcesToFederate[edgeType].First();
				if (contentItem.Properties != null)
				{
					if (!contentItem.Properties.Any((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty x) => x.Name == "SourceRanker" && !string.IsNullOrEmpty(x.Value)))
					{
						contentItem.Properties.Add(new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty("SourceRanker", edgeType.ToString()));
					}
				}
				else
				{
					contentItem.Properties = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty>
					{
						new Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty("SourceRanker", edgeType.ToString())
					};
				}
				list.Add(contentItem);
				sourcesToFederate[edgeType].Remove(contentItem);
			}
			if (sourcesToFederate.ContainsKey(edgeType) && !sourcesToFederate[edgeType].Any())
			{
				Multinominal.RemoveCategoryAndRenormalize(edgeType);
			}
		}
		return list;
	}
}
