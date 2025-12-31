using System;
using System.Collections.Generic;
using System.Linq;
using System.Web.Script.Serialization;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class Multinomial
{
	private Random rand;

	private Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, long> categoryPriorities;

	internal List<Tuple<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, double>> CategorySelectionThresholds;

	public Multinomial(int seed, Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, long> categoryPriorities)
	{
		rand = new Random(seed);
		this.categoryPriorities = categoryPriorities;
	}

	public Multinomial()
	{
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType Next()
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType result = Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType.TrendingAround;
		double num = rand.NextDouble();
		foreach (Tuple<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, double> categorySelectionThreshold in CategorySelectionThresholds)
		{
			if (num <= categorySelectionThreshold.Item2)
			{
				result = categorySelectionThreshold.Item1;
				break;
			}
		}
		return result;
	}

	internal int GetSeedFromResultSet(IDictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> sourcesToFederate, int maxRank = 10)
	{
		int num = 0;
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType item in sourcesToFederate.Keys.OrderBy((Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType r) => (int)r))
		{
			int num2 = 0;
			foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item2 in sourcesToFederate[item])
			{
				num ^= item2.Id.GetHashCode();
				if (num2++ > maxRank)
				{
					break;
				}
			}
		}
		return num;
	}

	internal void SeedRandomizerFromResultSet(IDictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, List<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> sourcesToFederate, int maxRank = 10)
	{
		rand = new Random(GetSeedFromResultSet(sourcesToFederate, maxRank));
	}

	private int NumCategories()
	{
		return categoryPriorities.Count;
	}

	public void RemoveCategoryAndRenormalize(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType category)
	{
		categoryPriorities.Remove(category);
		if (NumCategories() > 0)
		{
			Normalize();
		}
	}

	internal void Normalize()
	{
		long categorySum = 0L;
		if (NumCategories() > 0)
		{
			categorySum = categoryPriorities.Sum((KeyValuePair<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, long> r) => r.Value);
		}
		ComputeThresholds(categorySum);
	}

	private void ComputeThresholds(long categorySum)
	{
		if ((double)categorySum < 0.0001)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InfeedFederationError, "Category priorities are too low.");
		}
		CategorySelectionThresholds = new List<Tuple<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, double>>();
		double num = 0.0;
		foreach (KeyValuePair<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, long> categoryPriority in categoryPriorities)
		{
			num += (double)categoryPriority.Value;
			CategorySelectionThresholds.Add(new Tuple<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, double>(categoryPriority.Key, num / (double)categorySum));
		}
	}

	public Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> GroupContentItemsPerEdgeType(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems)
	{
		GetEdgePropertiesForList(contentItems);
		Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>> dictionary = new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem>>();
		foreach (IGrouping<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType, Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> item in from item in contentItems
			group item by item.InternalActivityData.Edges.First().Action)
		{
			dictionary[item.Key] = item;
		}
		return dictionary;
	}

	public IDictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem, IDictionary<string, object>> GetEdgePropertiesForList(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> contentItems)
	{
		Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem, IDictionary<string, object>> dictionary = new Dictionary<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem, IDictionary<string, object>>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem in contentItems)
		{
			dictionary[contentItem] = GetEdgePropertiesFromItem(contentItem);
		}
		return dictionary;
	}

	public T GetPropertyFromItem<T>(Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem item, string propertyKey)
	{
		return GetPropertyFromEdgeProperties<T>(GetEdgePropertiesFromItem(item), propertyKey);
	}

	public IDictionary<string, object> GetEdgePropertiesFromItem(Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem contentItem)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty contentItemProperty = contentItem.Properties.FirstOrDefault((Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItemProperty contentItemProperty2) => contentItemProperty2.Name == "Edges");
		if (contentItemProperty != null)
		{
			Dictionary<string, object> dictionary = (Dictionary<string, object>)new JavaScriptSerializer().Deserialize<object[]>(contentItemProperty.Value).FirstOrDefault();
			if (dictionary != null)
			{
				KeyValuePair<string, object> keyValuePair = dictionary.FirstOrDefault((KeyValuePair<string, object> item) => item.Key == "Properties");
				if (keyValuePair.Key != null)
				{
					return (Dictionary<string, object>)keyValuePair.Value;
				}
			}
		}
		return new Dictionary<string, object>();
	}

	public T GetPropertyFromEdgeProperties<T>(IDictionary<string, object> properties, string propertyKey)
	{
		KeyValuePair<string, object> keyValuePair = properties.FirstOrDefault((KeyValuePair<string, object> p) => p.Key == propertyKey);
		if (keyValuePair.Key != null)
		{
			if (typeof(T).FullName == "Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.EdgeType")
			{
				return (T)keyValuePair.Value;
			}
			return (T)Convert.ChangeType(keyValuePair.Value, typeof(T));
		}
		return default(T);
	}
}
