using System;
using System.Data.Services.Client;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using System.Web.Http;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal class BaseHttpClient : Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient
{
	private const string UserAgentHeader = "Mozilla/5.0 (compatible; MSIE 9.0; Windows NT 6.1; WOW64; Trident/5.0; Microsoft Office Existence Discovery)";

	private readonly HttpMessageHandler messageHandler;

	private string oauthAccessToken;

	protected Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext ApiContext { get; private set; }

	internal BaseHttpClient()
	{
	}

	internal BaseHttpClient(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, HttpMessageHandler messageHandler)
		: this(apiContext)
	{
		this.messageHandler = messageHandler;
	}

	protected BaseHttpClient(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		if (apiContext == null)
		{
			throw new ArgumentNullException("apiContext");
		}
		ApiContext = apiContext;
	}

	public void SetAuthorizationToken(string token)
	{
		oauthAccessToken = token;
	}

	public virtual async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, bool followRedirects = true)
	{
		using HttpClient client = CreateHttpClient();
		return await client.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
	}

	public virtual async Task<HttpResponseMessage> GetAsync(string requestUrl)
	{
		using HttpClient client = CreateHttpClient();
		return await client.GetAsync(requestUrl).ConfigureAwait(continueOnCapturedContext: false);
	}

	public virtual Task<Stream> SendAsync(string requestMethod, string url, string authenticationRealm, string jsonBody, int maxAttempts)
	{
		throw new NotSupportedException($"{GetType().Name} - not supported");
	}

	public async Task<HttpResponseMessage> SendAsyncAndWrapResponse(HttpRequestMessage requestMessage)
	{
		string[] ifNoneMatchHeaders = ApiContext.RequestHttpHeaders.GetValues("If-None-Match");
		if (ifNoneMatchHeaders != null)
		{
			string[] array = ifNoneMatchHeaders;
			foreach (string tag in array)
			{
				requestMessage.Headers.IfNoneMatch.Add(new EntityTagHeaderValue(tag));
			}
		}
		using HttpResponseMessage outgoingResponseMessage = await SendAsync(requestMessage, followRedirects: false).ConfigureAwait(continueOnCapturedContext: false);
		if (outgoingResponseMessage.IsSuccessStatusCode)
		{
			HttpResponseHeaders headers = outgoingResponseMessage.Headers;
			HttpResponseMessage httpResponseMessage = new HttpResponseMessage(outgoingResponseMessage.StatusCode);
			HttpResponseHeaders headers2 = httpResponseMessage.Headers;
			if (headers.ETag != null)
			{
				headers2.ETag = headers.ETag;
			}
			if (headers.CacheControl != null)
			{
				headers2.CacheControl = headers.CacheControl;
				if (!headers2.CacheControl.MaxAge.HasValue)
				{
					headers2.CacheControl.MaxAge = Microsoft.Office.Server.Search.DelveApi.DelveConstants.CacheControlMaxAgeForImages;
				}
			}
			else
			{
				headers2.CacheControl = new CacheControlHeaderValue
				{
					Private = true,
					MaxAge = Microsoft.Office.Server.Search.DelveApi.DelveConstants.CacheControlMaxAgeForImages
				};
			}
			httpResponseMessage.Content = outgoingResponseMessage.Content;
			outgoingResponseMessage.Content = null;
			return httpResponseMessage;
		}
		HttpStatusCode statusCode = outgoingResponseMessage.StatusCode;
		switch (statusCode)
		{
		case HttpStatusCode.NotModified:
		case HttpStatusCode.NotFound:
			throw new HttpResponseException(statusCode);
		case HttpStatusCode.Unauthorized:
		case HttpStatusCode.Forbidden:
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AuthorizationError, "Failed to authorize with service: {0}", outgoingResponseMessage.ReasonPhrase);
		default:
		{
			string message = string.Format(CultureInfo.InvariantCulture, "HTTP download failed: {0}", new object[1] { outgoingResponseMessage.ReasonPhrase });
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, message, outgoingResponseMessage.StatusCode);
		}
		}
	}

	public static async Task<HttpResponseMessage> SendAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient, Uri requestUri, Func<HttpRequestMessage> requestMaker)
	{
		HttpResponseMessage response;
		if (httpClient is Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.SharePointHttpClient sharePointHttpClient)
		{
			response = await sharePointHttpClient.SendAsync(requestUri, requestMaker).ConfigureAwait(continueOnCapturedContext: false);
		}
		else
		{
			using HttpRequestMessage request = requestMaker();
			response = await httpClient.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
		}
		return response;
	}

	protected bool IsRetriableError(Exception exception)
	{
		HttpStatusCode? httpStatusCode = null;
		if (exception is DataServiceRequestException ex)
		{
			httpStatusCode = (HttpStatusCode)(ex.Response.FirstOrDefault()?.StatusCode ?? ex.Response.BatchStatusCode);
		}
		DataServiceClientException ex2 = exception as DataServiceClientException;
		if (!httpStatusCode.HasValue && ex2 != null)
		{
			httpStatusCode = (HttpStatusCode)ex2.StatusCode;
		}
		DataServiceQueryException ex3 = exception as DataServiceQueryException;
		if (!httpStatusCode.HasValue && ex3 != null)
		{
			httpStatusCode = (HttpStatusCode)ex3.Response.StatusCode;
		}
		if (!httpStatusCode.HasValue)
		{
			WebException ex4 = exception as WebException;
			if (ex4 != null || (ex4 = exception.InnerException as WebException) != null)
			{
				if (!(ex4.Response is HttpWebResponse httpWebResponse))
				{
					return ex4.Status == WebExceptionStatus.NameResolutionFailure;
				}
				httpStatusCode = httpWebResponse.StatusCode;
			}
		}
		if (httpStatusCode.HasValue)
		{
			if (HttpStatusCode.InternalServerError != httpStatusCode && HttpStatusCode.BadGateway != httpStatusCode)
			{
				return HttpStatusCode.ServiceUnavailable == httpStatusCode;
			}
			return true;
		}
		return false;
	}

	private HttpClient CreateHttpClient()
	{
		HttpClient httpClient = new HttpClient(messageHandler);
		httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (compatible; MSIE 9.0; Windows NT 6.1; WOW64; Trident/5.0; Microsoft Office Existence Discovery)");
		if (!string.IsNullOrEmpty(oauthAccessToken))
		{
			httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", oauthAccessToken);
		}
		return httpClient;
	}
}
