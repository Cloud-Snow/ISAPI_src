using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using Microsoft.Office.Server.Search.Query;

namespace Microsoft.Office.Server.Search.REST;

internal static class ResultMapper
{
	internal const string RefinementSchemaRefinerName = "RefinerName";

	internal const string RefinementSchemaRefinementName = "RefinementName";

	internal const string RefinementSchemaRefinementValue = "RefinementValue";

	internal const string RefinementSchemaRefinementToken = "RefinementToken";

	internal const string RefinementSchemaRefinementCount = "RefinementCount";

	internal const string RefinementSchemaRefinementScore = "Score";

	internal const string RefinementSchemaRefinementEntropy = "Entropy";

	internal const string RefinementSchemaTenantId = "TenantId";

	internal const string RefinementSchemaUrlZone = "UrlZone";

	internal const string RefinementSchemaRenderTemplateId = "RenderTemplateId";

	internal const string SpecialTermsSchemaTitle = "Title";

	internal const string SpecialTermsSchemaUrl = "Url";

	internal const string SpecialTermsSchemaDescription = "Description";

	internal const string SpecialTermsSchemaIsVisualBestBet = "IsVisualBestBet";

	internal const string SpecialTermsSchemaRenderTemplateId = "RenderTemplateId";

	internal const string SpecialTermsSchemaPiSearchResultId = "piSearchResultId";

	internal static Microsoft.Office.Server.Search.REST.SearchResult Map(ResultTableCollection result)
	{
		Microsoft.Office.Server.Search.REST.SearchResult searchResult = new Microsoft.Office.Server.Search.REST.SearchResult();
		searchResult.ElapsedTime = result.ElapsedTime;
		searchResult.Properties = result.Properties_Client;
		searchResult.TriggeredRules = result.TriggeredRules;
		searchResult.SpellingSuggestion = result.SpellingSuggestion;
		Microsoft.Office.Server.Search.REST.SearchResult searchResult2 = searchResult;
		foreach (ResultTable item in result)
		{
			if (item.QueryId == null)
			{
				throw new Microsoft.Office.Server.Search.REST.ResultMapperException("ResultTable.QueryId is null.");
			}
			if (item.Table == null)
			{
				throw new Microsoft.Office.Server.Search.REST.ResultMapperException($"ResultTable.Table property is null. ResultTable.QueryId: {item.QueryId}. ResultTable.TableType: {item.TableType}");
			}
			Microsoft.Office.Server.Search.REST.QueryResult orCreateQueryResult = GetOrCreateQueryResult(item, result, searchResult2);
			switch (item.TableType.ToLowerInvariant())
			{
			case "relevantresults":
				MapRelevantResults(item, orCreateQueryResult, searchResult2);
				break;
			case "refinementresults":
				MapRefinementResults(item, orCreateQueryResult);
				break;
			case "specialtermresults":
				MapSpecialTermResults(item, orCreateQueryResult);
				break;
			default:
				MapCustomResults(item, orCreateQueryResult);
				break;
			}
		}
		return searchResult2;
	}

	private static void MapRelevantResults(ResultTable table, Microsoft.Office.Server.Search.REST.QueryResult queryResult, Microsoft.Office.Server.Search.REST.SearchResult mappedResult)
	{
		if (queryResult.RelevantResults != null)
		{
			if (mappedResult.SecondaryQueryResults == null)
			{
				mappedResult.SecondaryQueryResults = new List<Microsoft.Office.Server.Search.REST.QueryResult>();
			}
			Microsoft.Office.Server.Search.REST.QueryResult queryResult2 = new Microsoft.Office.Server.Search.REST.QueryResult();
			queryResult2.QueryId = table.QueryId;
			queryResult2.QueryRuleId = table.QueryRuleId;
			Microsoft.Office.Server.Search.REST.QueryResult queryResult3 = queryResult2;
			mappedResult.SecondaryQueryResults.Add(queryResult3);
			queryResult = queryResult3;
		}
		queryResult.RelevantResults = new Microsoft.Office.Server.Search.REST.RelevantResults
		{
			Properties = table.Properties_Client,
			RowCount = table.RowCount,
			TotalRows = table.TotalRows,
			TotalRowsIncludingDuplicates = table.TotalRowsIncludingDuplicates,
			ResultTitle = table.ResultTitle,
			ResultTitleUrl = table.ResultTitleUrl,
			GroupTemplateId = table.GroupTemplateId,
			ItemTemplateId = table.ItemTemplateId,
			Table = table.Table
		};
	}

	private static void MapRefinementResults(ResultTable table, Microsoft.Office.Server.Search.REST.QueryResult queryResult)
	{
		Microsoft.Office.Server.Search.REST.ResultValidator.ValidateRefinementDataTableSchema(table.Table);
		if (queryResult.RefinementResults != null)
		{
			throw new Microsoft.Office.Server.Search.REST.ResultMapperException("Two refinement result tables with same id.");
		}
		queryResult.RefinementResults = new Microsoft.Office.Server.Search.REST.RefinementResults
		{
			Properties = table.Properties_Client,
			ResultTitle = table.ResultTitle,
			ResultTitleUrl = table.ResultTitleUrl,
			GroupTemplateId = table.GroupTemplateId,
			ItemTemplateId = table.ItemTemplateId
		};
		List<Microsoft.Office.Server.Search.REST.Refiner> list = new List<Microsoft.Office.Server.Search.REST.Refiner>(10);
		foreach (DataRow row in table.Table.Rows)
		{
			Func<Microsoft.Office.Server.Search.REST.Refiner, bool> predicate = (Microsoft.Office.Server.Search.REST.Refiner x) => x.Name.Equals(row["RefinerName"]);
			Microsoft.Office.Server.Search.REST.Refiner refiner = list.Where(predicate).SingleOrDefault();
			if (refiner == null)
			{
				Microsoft.Office.Server.Search.REST.Refiner refiner2 = new Microsoft.Office.Server.Search.REST.Refiner();
				refiner2.Name = row["RefinerName"] as string;
				refiner2.Entries = new List<Microsoft.Office.Server.Search.REST.RefinerEntry>(10);
				refiner = refiner2;
				list.Add(refiner);
			}
			Microsoft.Office.Server.Search.REST.RefinerEntry refinerEntry = new Microsoft.Office.Server.Search.REST.RefinerEntry();
			refinerEntry.RefinementName = (string)row["RefinementName"];
			refinerEntry.RefinementValue = (string)row["RefinementValue"];
			refinerEntry.RefinementToken = (string)row["RefinementToken"];
			refinerEntry.RefinementCount = (long)row["RefinementCount"];
			Microsoft.Office.Server.Search.REST.RefinerEntry item = refinerEntry;
			refiner.Entries.Add(item);
		}
		queryResult.RefinementResults.Refiners = list;
	}

	private static void MapSpecialTermResults(ResultTable table, Microsoft.Office.Server.Search.REST.QueryResult queryResult)
	{
		Microsoft.Office.Server.Search.REST.ResultValidator.ValidateSpecialTermsDataTableSchema(table.Table);
		if (queryResult.SpecialTermResults != null)
		{
			throw new Microsoft.Office.Server.Search.REST.ResultMapperException("Two specialterm result tables with same id.");
		}
		queryResult.SpecialTermResults = new Microsoft.Office.Server.Search.REST.SpecialTermResults
		{
			Properties = table.Properties_Client,
			ResultTitle = table.ResultTitle,
			ResultTitleUrl = table.ResultTitleUrl,
			GroupTemplateId = table.GroupTemplateId,
			ItemTemplateId = table.ItemTemplateId
		};
		List<Microsoft.Office.Server.Search.REST.SpecialTermResult> list = new List<Microsoft.Office.Server.Search.REST.SpecialTermResult>(10);
		foreach (DataRow row in table.Table.Rows)
		{
			list.Add(new Microsoft.Office.Server.Search.REST.SpecialTermResult
			{
				Title = (row["Title"] as string),
				Url = (row["Url"] as string),
				Description = (row["Description"] as string),
				IsVisualBestBet = (bool)row["IsVisualBestBet"],
				RenderTemplateId = (row["RenderTemplateId"] as string),
				PiSearchResultId = (table.ContainsColumn("piSearchResultId") ? (row["piSearchResultId"] as string) : null)
			});
		}
		queryResult.SpecialTermResults.Results = list;
	}

	private static void MapCustomResults(ResultTable table, Microsoft.Office.Server.Search.REST.QueryResult queryResult)
	{
		Microsoft.Office.Server.Search.REST.CustomResult customResult = new Microsoft.Office.Server.Search.REST.CustomResult();
		customResult.TableType = table.TableType;
		customResult.Properties = table.Properties_Client;
		customResult.ResultTitle = table.ResultTitle;
		customResult.ResultTitleUrl = table.ResultTitleUrl;
		customResult.GroupTemplateId = table.GroupTemplateId;
		customResult.ItemTemplateId = table.ItemTemplateId;
		customResult.Table = table.Table;
		Microsoft.Office.Server.Search.REST.CustomResult item = customResult;
		if (queryResult.CustomResults == null)
		{
			queryResult.CustomResults = new List<Microsoft.Office.Server.Search.REST.CustomResult>(2);
		}
		queryResult.CustomResults.Add(item);
	}

	private static Microsoft.Office.Server.Search.REST.QueryResult GetOrCreateQueryResult(ResultTable table, ResultTableCollection result, Microsoft.Office.Server.Search.REST.SearchResult mappedResult)
	{
		if (!mappedResult.TryGetQueryResult(table.QueryId, out var result2))
		{
			Microsoft.Office.Server.Search.REST.QueryResult queryResult = new Microsoft.Office.Server.Search.REST.QueryResult();
			queryResult.QueryId = table.QueryId;
			queryResult.QueryRuleId = table.QueryRuleId;
			result2 = queryResult;
			if (result.QueryId == null)
			{
				throw new Microsoft.Office.Server.Search.REST.ResultMapperException("The ResultTableCollection QueryId property is null");
			}
			if (result.QueryId.Equals(table.QueryId, StringComparison.OrdinalIgnoreCase))
			{
				mappedResult.PrimaryQueryResult = result2;
			}
			else
			{
				if (mappedResult.SecondaryQueryResults == null)
				{
					mappedResult.SecondaryQueryResults = new List<Microsoft.Office.Server.Search.REST.QueryResult>(2);
				}
				mappedResult.SecondaryQueryResults.Add(result2);
			}
		}
		return result2;
	}
}
