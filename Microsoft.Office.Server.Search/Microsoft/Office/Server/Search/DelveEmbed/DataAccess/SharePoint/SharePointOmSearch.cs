using System;
using System.Data;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.REST;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint;

internal class SharePointOmSearch
{
	private readonly SearchServiceApplicationProxy ssaProxy;

	private readonly Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext;

	private readonly int originalManagedThreadId;

	private readonly SPContext spContext;

	private readonly string videoPlayerUrlTemplate;

	public SharePointOmSearch(Microsoft.Office.Server.Search.DelveEmbed.DataAccess.DelveEmbedContext delveEmbedContext)
	{
		this.delveEmbedContext = delveEmbedContext;
		spContext = delveEmbedContext.SPContext;
		ssaProxy = GetSearchServiceApplicationProxy();
		originalManagedThreadId = Thread.CurrentThread.ManagedThreadId;
		videoPlayerUrlTemplate = GetVideoPlayerUrlTemplate();
	}

	public Task<Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsync(Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		return ExecuteQueryAsyncCore(query);
	}

	private string GetVideoPlayerUrlTemplate()
	{
		return null;
	}

	private async Task<Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsyncCore(Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		if (query != null && spContext != null)
		{
			query.SpWeb = spContext.Web;
		}
		SearchExecutor executor = new SearchExecutor();
		if (!(query.InternalGetQuery() is KeywordQuery keywordQuery))
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.InvalidRequest, "Invalid query type.");
		}
		keywordQuery.QueryProxy = ssaProxy;
		ResultTableCollection searchResults;
		try
		{
			if (originalManagedThreadId != Thread.CurrentThread.ManagedThreadId)
			{
				ULS.SendTraceTag(8409757u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Executing query (separate thread): {0}", keywordQuery.QueryText);
				Guid correlationid = ULS.CorrelationGet();
				searchResults = await executor.ExecuteQueryAsync(keywordQuery).ConfigureAwait(continueOnCapturedContext: true);
				ULS.CorrelationStart(correlationid);
			}
			else
			{
				ULS.SendTraceTag(8409758u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Executing query: {0}", keywordQuery.QueryText);
				searchResults = executor.ExecuteQuery(keywordQuery);
			}
		}
		catch (UnauthorizedAccessException)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.UserIsNotAuthorizedToAccessThisContent, "User doesn't have permission to search for this document");
		}
		catch (ApplicationSpecificException ex2)
		{
			string message = string.Format(CultureInfo.InvariantCulture, "Search returned an error: {0}", new object[1] { ex2.Message });
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailed, message);
		}
		if (searchResults == null)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailedWithNoResults, "No search result returned");
		}
		Microsoft.Office.Server.Search.REST.SearchResult sr = Microsoft.Office.Server.Search.REST.ResultMapper.Map(searchResults);
		if (sr == null)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailedWithMappingError, "Search results could not be mapped");
		}
		if (sr.PrimaryQueryResult == null || sr.PrimaryQueryResult.RelevantResults == null)
		{
			if (sr.PrimaryQueryResult == null)
			{
				ULS.SendTraceTag(8409759u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "No PrimaryQueryResult returned from search");
			}
			else
			{
				ULS.SendTraceTag(8409760u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "No RelevantResults returned from search");
			}
			return new Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult(null);
		}
		Microsoft.Office.Server.Search.REST.RelevantResults relevantResults = sr.PrimaryQueryResult.RelevantResults;
		DataTable table = relevantResults.Table;
		if (table == null || table.Rows == null)
		{
			throw new Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.SearchFailedWithNoResultTable, "No search result table returned");
		}
		ULS.SendTraceTag(8409761u, ULSCat.msoulscat_SEARCH_Events, ULSTraceLevel.Medium, "Query returned {0} results.", table.Rows.Count);
		Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult result = new Microsoft.Office.Server.Search.DelveEmbed.DataAccess.SharePoint.SharePointSearchResult(table);
		result.VideoPlayerUrlTemplate = videoPlayerUrlTemplate;
		result.SetSharePointRootUri(delveEmbedContext);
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
}
