using System;
using System.Linq;
using System.Text;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class IndexedSchemaQuery
{
	private const string QueryAllDocuments = "*";

	private const string CrawledPropertiesRefinerSpec = "CrawledProperties";

	private const string ManagedPropertiesRefinerSpec = "ManagedProperties";

	internal const int AllHits = 0;

	private static readonly Guid RetrievalFlow = new Guid("93B3A2B7-2D47-4CD8-86F9-6A63E61FCE3D");

	private readonly string refinerSpec;

	internal IndexedSchemaQuery(string filter, int count, string threshold, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType thresholdType, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget target, Microsoft.Office.Server.Search.Administration.IndexedSchemaSort sorting = Microsoft.Office.Server.Search.Administration.IndexedSchemaSort.None)
	{
		refinerSpec = ((target == Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget.CrawledProperties) ? "CrawledProperties" : "ManagedProperties") + CreateParameterList(CreateFilter3iParam(filter, count), CreateThresholdParam(threshold, thresholdType), CreateSortParam(sorting));
	}

	internal KeywordQuery ToKeywordQuery(IInternalSearchServiceApplication ssa, Guid tenantId)
	{
		SearchServiceApplication searchServiceApplication = ssa as SearchServiceApplication;
		if (searchServiceApplication != null)
		{
			KeywordQuery keywordQuery = new KeywordQuery(searchServiceApplication);
			keywordQuery.QueryText = "*";
			keywordQuery.EnableQueryRules = false;
			keywordQuery.SourceId = RetrievalFlow;
			keywordQuery.PartitionId = ((tenantId != Guid.Empty) ? tenantId : SPServiceApplicationUtilities.DefaultPartitionId);
			KeywordQuery keywordQuery2 = keywordQuery;
			keywordQuery2.QueryProperties["RefinerSpecs"] = refinerSpec;
			return keywordQuery2;
		}
		throw new ArgumentException("Unable to cast provided IInternalSearchServiceApplication to SearchServiceApplication", "ssa");
	}

	public override string ToString()
	{
		return refinerSpec;
	}

	private string CreateParameterList(params string[] parameters)
	{
		string text = string.Join(",", parameters.Where((string x) => !string.IsNullOrEmpty(x)));
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		return $"({text})";
	}

	private string CreateThresholdParam(string threshold, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType type)
	{
		if (string.IsNullOrEmpty(threshold) || type == Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.None)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder("threshold=");
		switch (type)
		{
		case Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.After:
			stringBuilder.Append("after");
			break;
		case Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.AfterWith:
			stringBuilder.Append("afterwith");
			break;
		case Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.Before:
			stringBuilder.Append("before");
			break;
		case Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.BeforeWith:
			stringBuilder.Append("beforewith");
			break;
		}
		stringBuilder.Append("/");
		stringBuilder.Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(threshold)));
		return stringBuilder.ToString();
	}

	private string CreateFilter3iParam(string filter, int count)
	{
		if (string.IsNullOrEmpty(filter))
		{
			if (count == 0)
			{
				return null;
			}
			filter = "*";
		}
		return $"filter3i={((count != 0) ? count : int.MaxValue)}/0/{Convert.ToBase64String(Encoding.UTF8.GetBytes(filter.ToLowerInvariant()))}";
	}

	private string CreateSortParam(Microsoft.Office.Server.Search.Administration.IndexedSchemaSort sorting)
	{
		return sorting switch
		{
			Microsoft.Office.Server.Search.Administration.IndexedSchemaSort.Ascending => "sort=name/ascending", 
			Microsoft.Office.Server.Search.Administration.IndexedSchemaSort.Descending => "sort=name/descending", 
			_ => string.Empty, 
		};
	}
}
