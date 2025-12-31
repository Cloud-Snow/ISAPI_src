using System;
using System.Data;
using System.Globalization;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.REST;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal class SharePointSearchOm : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ISharePointSearchQueryExecutor
{
	private readonly SearchServiceApplicationProxy ssaProxy;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private readonly SPContext spContext;

	private readonly string videoPlayerUrlTemplate;

	public SharePointSearchOm(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		this.apiContext = apiContext;
		spContext = ((Microsoft.Office.Server.Search.DelveApi.DataAccess.DelveApiContext)apiContext).SPContext;
		ssaProxy = GetSearchServiceApplicationProxy();
		videoPlayerUrlTemplate = GetVideoPlayerUrlTemplate();
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		return ExecuteQueryAsyncCore(query);
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsyncCore(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		if (query is Microsoft.Office.Server.Search.DelveApi.SharePointSearchQueryOm queryOm && spContext != null)
		{
			queryOm.SpSite = spContext.Site;
		}
		SearchExecutor executor = new SearchExecutor();
		if (!(query.InternalGetQuery() is KeywordQuery keywordQuery))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Invalid query type.");
		}
		keywordQuery.QueryProxy = ssaProxy;
		ResultTableCollection searchResults;
		try
		{
			if (query.RunInSeparateThread || !apiContext.IsOriginalRequestThread)
			{
				ULS.SendTraceTag(7123457u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Executing query (separate thread): {0}", query.ToUrlString());
				Guid originalCorrelationId = ULS.CorrelationGet();
				try
				{
					searchResults = await executor.ExecuteQueryAsync(keywordQuery).ConfigureAwait(continueOnCapturedContext: false);
				}
				finally
				{
					ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				}
			}
			else
			{
				ULS.SendTraceTag(7123458u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Executing query: {0}", query.ToUrlString());
				searchResults = executor.ExecuteQuery(keywordQuery);
			}
		}
		catch (ApplicationSpecificException ex)
		{
			ApplicationSpecificException.ExceptionErrorCode errorCode = ex.ErrorCode;
			if (errorCode == ApplicationSpecificException.ExceptionErrorCode.InvalidMeQuery)
			{
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierMeNotInIndexException();
			}
			string message = string.Format(CultureInfo.InvariantCulture, "Search returned an error: {0}", new object[1] { ex.Message });
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SearchFailed, message);
		}
		catch (QueryMalformedException ex2)
		{
			string message2 = string.Format(CultureInfo.InvariantCulture, "Search returned an error: {0}", new object[1] { ex2.Message });
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.MalformedQueryText, message2);
		}
		if (searchResults == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SearchFailedWithNoResults, "No search result returned");
		}
		Microsoft.Office.Server.Search.REST.SearchResult sr = Microsoft.Office.Server.Search.REST.ResultMapper.Map(searchResults);
		if (sr == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SearchFailedWithMappingError, "Search results could not be mapped");
		}
		if (sr.PrimaryQueryResult == null || sr.PrimaryQueryResult.RelevantResults == null)
		{
			if (sr.PrimaryQueryResult == null)
			{
				ULS.SendTraceTag(7123459u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No PrimaryQueryResult returned from search");
			}
			else
			{
				ULS.SendTraceTag(7123460u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "No RelevantResults returned from search");
			}
			return new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.DataTableSearchResult(null);
		}
		Microsoft.Office.Server.Search.REST.RelevantResults relevantResults = sr.PrimaryQueryResult.RelevantResults;
		DataTable table = relevantResults.Table;
		if (table == null || table.Rows == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SearchFailedWithNoResultTable, "No search result table returned");
		}
		ULS.SendTraceTag(7201047u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Query returned {0} results.", table.Rows.Count);
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult result = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.DataTableSearchResult(table);
		result.SetApiContext(apiContext);
		result.AdditionalSelectProperties = query.AdditionalSelectProperties;
		result.GetVideoPlayerUrlTemplate = () => videoPlayerUrlTemplate;
		result.ResultCount = relevantResults.RowCount;
		result.TotalResultCount = relevantResults.TotalRows;
		return result;
	}

	private SearchServiceApplicationProxy GetSearchServiceApplicationProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException("SPServiceContext is null");
		}
		return SearchServiceApplicationProxy.GetProxy(current) as SearchServiceApplicationProxy;
	}

	private static string GetVideoPlayerUrlTemplate()
	{
		return null;
	}
}
