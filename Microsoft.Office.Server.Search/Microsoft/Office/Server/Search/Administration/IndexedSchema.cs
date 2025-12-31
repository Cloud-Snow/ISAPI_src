using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class IndexedSchema : Microsoft.Office.Server.Search.Administration.IIndexedSchema
{
	private const string PropertyNameColumn = "EntryName";

	private readonly IInternalSearchServiceApplication ssa;

	public IndexedSchema(IInternalSearchServiceApplication ssa)
	{
		this.ssa = ssa;
	}

	public bool ContainsManagedProperty(string name, SearchObjectOwner owner)
	{
		Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery query = new Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery(name, 1, null, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.None, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget.ManagedProperties);
		IEnumerable<string> source = ExecuteQuery(query, owner);
		return source.Any();
	}

	public IEnumerable<string> QueryManagedProperties(string filterTerm, string lastPropertyName, int count, bool forward, SearchObjectOwner owner)
	{
		string filterTerm2 = (string.IsNullOrEmpty(filterTerm) ? filterTerm : $"*{filterTerm}*");
		Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery sortedQuery = GetSortedQuery(Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget.ManagedProperties, filterTerm2, lastPropertyName, count, forward);
		return ExecuteQuery(sortedQuery, owner);
	}

	public bool ContainsCrawledProperty(string name, SearchObjectOwner owner)
	{
		Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery query = new Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery(name, 1, null, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.None, Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget.CrawledProperties);
		IEnumerable<string> source = ExecuteQuery(query, owner);
		return source.Any();
	}

	public IEnumerable<string> QueryCrawledProperties(string filterTerm, string lastPropertyName, int count, bool forward, SearchObjectOwner owner)
	{
		Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery sortedQuery = GetSortedQuery(Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget.CrawledProperties, filterTerm, lastPropertyName, count, forward);
		return ExecuteQuery(sortedQuery, owner);
	}

	private Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery GetSortedQuery(Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryTarget target, string filterTerm, string lastPropertyName, int count, bool forward)
	{
		return new Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery(filterTerm, count, lastPropertyName, forward ? Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.After : Microsoft.Office.Server.Search.Administration.IndexedSchemaQueryThresholdType.Before, target, forward ? Microsoft.Office.Server.Search.Administration.IndexedSchemaSort.Ascending : Microsoft.Office.Server.Search.Administration.IndexedSchemaSort.Descending);
	}

	private IEnumerable<string> ExecuteQuery(Microsoft.Office.Server.Search.Administration.IndexedSchemaQuery query, SearchObjectOwner owner)
	{
		List<string> list = new List<string>();
		ResultTableCollection resultTableCollection = null;
		KeywordQuery keywordQuery = null;
		try
		{
			keywordQuery = query.ToKeywordQuery(ssa, owner.SPSiteSubscriptionId);
			resultTableCollection = ssa.Execute(keywordQuery.KeywordQueryProperties);
		}
		catch (Exception arg)
		{
			ULS.SendTraceTag(6370754u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, $"IndexedSchema--Query {query} failed with exception: {arg}");
		}
		finally
		{
			keywordQuery?.Dispose();
		}
		if (resultTableCollection != null)
		{
			ResultTable resultTable = resultTableCollection.Filter("TableType", KnownTableTypes.RefinementResults).FirstOrDefault();
			if (resultTable != null && resultTable.RowCount > 0)
			{
				if (resultTable.ContainsColumn("EntryName"))
				{
					list.AddRange(from DataRow row in resultTable.ResultRows
						select row["EntryName"] as string);
				}
				else
				{
					ULS.SendTraceTag(6370755u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, $"IndexedSchema--Result of query {query} does not contain column with property names.");
				}
			}
			ULS.SendTraceTag(6370756u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, $"IndexedSchema--Query {query} retrieved {list.Count} properties from index for tenant {owner.SPSiteSubscriptionId}.");
		}
		return list;
	}
}
