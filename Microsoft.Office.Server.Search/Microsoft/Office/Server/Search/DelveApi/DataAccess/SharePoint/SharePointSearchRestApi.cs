using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal class SharePointSearchRestApi : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.ISharePointSearchQueryExecutor
{
	private const string MeNotInPeopleIndexErrorCode = "1, Microsoft.Office.Server.Search.REST.SearchServiceException";

	private const int MaxHttpGetUrlLength = 1500;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPreviewUrlBuilder previewUrlBuilder;

	private string sharePointServerUrl;

	private string videoPlayerUrlTemplate;

	private string SharePointServerUrl
	{
		get
		{
			if (string.IsNullOrEmpty(sharePointServerUrl))
			{
				sharePointServerUrl = apiContext.SharePointServerUrl.AbsoluteUri;
			}
			return sharePointServerUrl;
		}
	}

	public SharePointSearchRestApi(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPreviewUrlBuilder previewUrlBuilder = null)
	{
		this.apiContext = apiContext;
		this.httpClient = httpClient;
		this.previewUrlBuilder = previewUrlBuilder;
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		Uri queryUrl = new Uri(SharePointServerUrl + "_api/search/query" + query.ToUrlString());
		if (queryUrl.AbsoluteUri.Length > 1500)
		{
			return ExecuteQueryPostAsync(query);
		}
		return ExecuteQueryAsyncCore(queryUrl, HttpMethod.Get, () => new HttpRequestMessage(HttpMethod.Get, queryUrl)
		{
			Headers = { { "Accept", "application/json;odata=verbose;charset=utf-8" } }
		}, query);
	}

	private Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryPostAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		Uri queryUrl = new Uri(SharePointServerUrl + "_api/search/postquery");
		string queryJson = query.ToJsonString();
		return ExecuteQueryAsyncCore(queryUrl, HttpMethod.Post, delegate
		{
			HttpRequestMessage httpRequestMessage = new HttpRequestMessage(HttpMethod.Post, queryUrl);
			httpRequestMessage.Headers.Add("Accept", "application/json;odata=verbose;charset=utf-8");
			httpRequestMessage.Content = new StringContent(queryJson);
			httpRequestMessage.Content.Headers.ContentType = MediaTypeHeaderValue.Parse("application/json;odata=verbose");
			return httpRequestMessage;
		}, query);
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchResult> ExecuteQueryAsyncCore(Uri requestUri, HttpMethod httpMethod, Func<HttpRequestMessage> requestMaker, Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery query)
	{
		Guid originalCorrelationId = ULS.CorrelationGet();
		try
		{
			using HttpResponseMessage response = await Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.BaseHttpClient.SendAsync(httpClient, requestUri, requestMaker).ConfigureAwait(continueOnCapturedContext: false);
			if (response.IsSuccessStatusCode)
			{
				using (Stream stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(continueOnCapturedContext: false))
				{
					Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResult jsonSearchResult = stream.UnwrapResponseStream();
					jsonSearchResult.SetApiContext(apiContext);
					jsonSearchResult.AdditionalSelectProperties = query.AdditionalSelectProperties;
					jsonSearchResult.PreviewUrlBuilder = previewUrlBuilder;
					jsonSearchResult.GetVideoPlayerUrlTemplate = GetVideoPlayerUrlTemplate;
					Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonRelevantResults resultsFromPrimaryQuery = jsonSearchResult.GetResultsFromPrimaryQuery();
					if (resultsFromPrimaryQuery != null)
					{
						jsonSearchResult.TotalResultCount = resultsFromPrimaryQuery.TotalRows;
						jsonSearchResult.ResultCount = ((resultsFromPrimaryQuery.Table != null && resultsFromPrimaryQuery.Table.Rows != null) ? resultsFromPrimaryQuery.Table.Rows.Length : 0);
					}
					return jsonSearchResult;
				}
			}
			if (response.StatusCode == HttpStatusCode.Unauthorized)
			{
				throw new UnauthorizedAccessException("Failed to execute search query.");
			}
			string content = await response.Content.ReadAsStringAsync().ConfigureAwait(continueOnCapturedContext: false);
			if (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonSearchResultUtils.TryParseErrorCodeAndMessageFromJsonError(content, out var errorCode, out var errorMessage))
			{
				if (response.StatusCode == HttpStatusCode.InternalServerError && errorCode == "1, Microsoft.Office.Server.Search.REST.SearchServiceException")
				{
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierMeNotInIndexException();
				}
				content = errorMessage;
			}
			Microsoft.Office.Server.Search.DelveApi.MiddleTierException exception = CreateSearchException(requestUri, httpMethod, response, content);
			throw exception;
		}
		catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
		{
			throw;
		}
		catch (UnauthorizedAccessException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			originalCorrelationId = Guid.Empty;
			ULS.SendTraceTag(7123461u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Search failed with exception: {0}", ex3);
			Microsoft.Office.Server.Search.DelveApi.MiddleTierException ex4 = CreateSearchException(requestUri, httpMethod, null, null, ex3.Message);
			throw ex4;
		}
		finally
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			}
		}
	}

	private string GetVideoPlayerUrlTemplate()
	{
		try
		{
			Task<string> videoPlayerUrlTemplateAsync = GetVideoPlayerUrlTemplateAsync();
			videoPlayerUrlTemplateAsync.Wait();
			return videoPlayerUrlTemplateAsync.Result;
		}
		catch (AggregateException ex)
		{
			throw ex.InnerException;
		}
	}

	private async Task<string> GetVideoPlayerUrlTemplateAsync()
	{
		if (string.IsNullOrEmpty(videoPlayerUrlTemplate))
		{
			using HttpRequestMessage request = new HttpRequestMessage(requestUri: SharePointServerUrl + "_api/VideoService.Discover", method: HttpMethod.Get);
			request.Headers.Add("Accept", "application/json");
			using HttpResponseMessage response = await httpClient.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
			if (response.IsSuccessStatusCode)
			{
				JToken token = JObject.Parse(await response.Content.ReadAsStringAsync()).SelectToken("PlayerUrlTemplate");
				videoPlayerUrlTemplate = token.ToString();
			}
		}
		return videoPlayerUrlTemplate;
	}

	private static Microsoft.Office.Server.Search.DelveApi.MiddleTierException CreateSearchException(Uri requestUri, HttpMethod httpMethod, HttpResponseMessage response = null, string content = null, string exceptionMessage = null)
	{
		string text = "Failed to execute search query.";
		if (!string.IsNullOrEmpty(exceptionMessage))
		{
			text = text + " Exception: " + exceptionMessage;
		}
		if (!string.IsNullOrEmpty(content))
		{
			text = text + " Server returned: " + content;
		}
		Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException ex = new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SearchFailed, text);
		ex.InnerRequestMethod = httpMethod;
		ex.InnerRequestUri = requestUri;
		ex.InnerRequestStatusCode = response?.StatusCode;
		return ex;
	}
}
