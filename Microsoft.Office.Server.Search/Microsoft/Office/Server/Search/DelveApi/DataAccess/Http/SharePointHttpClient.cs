using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json.Linq;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal class SharePointHttpClient : Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.BaseHttpClient
{
	private struct CacheUser
	{
		public string SharePointDigestValue { get; set; }

		public DateTime SharePointDigestTimestamp { get; set; }
	}

	private const string AcceptHeaderValue = "application/json;odata=verbose;charset=utf-8";

	private const string UserAgentHeader = "Mozilla/5.0 (compatible; MSIE 9.0; Windows NT 6.1; WOW64; Trident/5.0; Microsoft Office Existence Discovery)";

	private const int MaxUserSessionsInCache = 1000;

	private static readonly TimeSpan SharePointSessionLifetime = new TimeSpan(0, 60, 0);

	private static readonly ConcurrentDictionary<string, CacheUser> UserSessions = new ConcurrentDictionary<string, CacheUser>();

	private readonly CookieCollection authOverrideCookies;

	private Uri sharePointUrl;

	private Uri SharePointUrl => sharePointUrl ?? (sharePointUrl = base.ApiContext.SharePointServerUrl);

	public SharePointHttpClient(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, CookieCollection authOverrideCookies = null)
		: base(apiContext)
	{
		this.authOverrideCookies = authOverrideCookies;
	}

	public override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, bool followRedirects = true)
	{
		return SendAsync(request.RequestUri, () => request, followRedirects);
	}

	public async Task<HttpResponseMessage> SendAsync(Uri requestUri, Func<HttpRequestMessage> requestMaker, bool followRedirects = true)
	{
		if (requestUri.IsAbsoluteUri)
		{
			string relativeUri = requestUri.PathAndQuery + requestUri.Fragment;
			requestUri = new Uri(SharePointUrl, relativeUri);
		}
		else
		{
			requestUri = new Uri(SharePointUrl, requestUri);
		}
		using HttpRequestMessage request = requestMaker();
		request.RequestUri = requestUri;
		using HttpClient client = CreateClient(new CookieContainer(), followRedirects);
		AppendXRequestDigestHeaderIfPost(request);
		return await client.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<HttpResponseMessage> SendAsyncWithFormDigest(Uri requestUri, Func<HttpRequestMessage> requestMaker, bool followRedirects)
	{
		bool bypassDigestCacheLookup = false;
		bool digestForwardAttempted = false;
		bool digestLookupAttempted = false;
		while (true)
		{
			using HttpClient client = CreateClient(new CookieContainer(), followRedirects);
			using HttpRequestMessage request = requestMaker();
			request.Headers.Add("Authorization", "Bearer");
			request.RequestUri = requestUri;
			if (request.Method == HttpMethod.Post)
			{
				bool headerCopiedFromIncomingRequest = false;
				if (!digestForwardAttempted)
				{
					headerCopiedFromIncomingRequest = AppendXRequestDigestHeaderIfPost(request);
					digestForwardAttempted = true;
				}
				if (!headerCopiedFromIncomingRequest)
				{
					await AddSharePointDigest(request, bypassDigestCacheLookup).ConfigureAwait(continueOnCapturedContext: false);
					digestLookupAttempted = true;
				}
			}
			HttpResponseMessage response = await client.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
			if (response.IsSuccessStatusCode)
			{
				return response;
			}
			if (request.Method == HttpMethod.Post && !bypassDigestCacheLookup && response.StatusCode == HttpStatusCode.Forbidden)
			{
				if (digestForwardAttempted && digestLookupAttempted)
				{
					bypassDigestCacheLookup = true;
				}
				response.Dispose();
				continue;
			}
			return response;
		}
	}

	private async Task AddSharePointDigest(HttpRequestMessage request, bool bypassCacheLookup)
	{
		NameValueCollection headers = base.ApiContext.RequestContext.Request.Headers;
		string userId = headers.Get("X-DelveApiAuth");
		if (string.IsNullOrEmpty(userId))
		{
			throw new UnauthorizedAccessException("Missing auth cookies.");
		}
		string formDigest = string.Empty;
		if (UserSessions.TryGetValue(userId, out var cacheUserData))
		{
			if (!bypassCacheLookup && DateTime.UtcNow - cacheUserData.SharePointDigestTimestamp < SharePointSessionLifetime)
			{
				formDigest = cacheUserData.SharePointDigestValue;
			}
			else
			{
				UserSessions.TryRemove(userId, out cacheUserData);
			}
		}
		if (string.IsNullOrEmpty(formDigest))
		{
			try
			{
				using HttpRequestMessage requestDigest = new HttpRequestMessage(requestUri: string.Format(CultureInfo.InvariantCulture, "{0}/_api/contextinfo", new object[1] { request.RequestUri.GetComponents(UriComponents.SchemeAndServer, UriFormat.Unescaped) }), method: HttpMethod.Post);
				requestDigest.Headers.Add("Accept", "application/json;odata=verbose;charset=utf-8");
				AppendXRequestDigestHeaderIfPost(requestDigest);
				using HttpClient client = CreateClient(new CookieContainer(), followRedirects: true);
				using HttpResponseMessage response = await client.SendAsync(requestDigest).ConfigureAwait(continueOnCapturedContext: false);
				if (response.IsSuccessStatusCode)
				{
					string text = ExtractFormDigestValue(await response.Content.ReadAsStringAsync().ConfigureAwait(continueOnCapturedContext: false));
					formDigest = text;
					if (!string.IsNullOrEmpty(formDigest))
					{
						TrimUserSessionsCache();
						cacheUserData.SharePointDigestTimestamp = DateTime.UtcNow;
						cacheUserData.SharePointDigestValue = formDigest;
						UserSessions[userId] = cacheUserData;
					}
				}
			}
			catch (Exception)
			{
				throw new UnauthorizedAccessException("Failed to get digest.");
			}
		}
		if (!string.IsNullOrEmpty(formDigest))
		{
			request.Headers.Add("X-RequestDigest", formDigest);
			return;
		}
		throw new UnauthorizedAccessException("Failed to get digest.");
	}

	private static void TrimUserSessionsCache()
	{
		if (UserSessions.Count >= 1000)
		{
			string key = UserSessions.FirstOrDefault().Key;
			if (key != null)
			{
				UserSessions.TryRemove(key, out var _);
			}
		}
	}

	private static string ExtractFormDigestValue(string formDigestJson)
	{
		JToken jToken = JObject.Parse(formDigestJson);
		JToken jToken2 = jToken.SelectToken("d").First.First.SelectToken("FormDigestValue");
		return jToken2.ToString();
	}

	private HttpClient CreateClient(CookieContainer cookieContainer, bool followRedirects)
	{
		LoggingHttpClientHandler loggingHttpClientHandler = new LoggingHttpClientHandler();
		loggingHttpClientHandler.AllowAutoRedirect = followRedirects;
		loggingHttpClientHandler.UseCookies = true;
		loggingHttpClientHandler.CookieContainer = cookieContainer;
		loggingHttpClientHandler.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
		HttpClientHandler httpClientHandler = loggingHttpClientHandler;
		HttpRequest request = base.ApiContext.RequestContext.Request;
		Cookie cookie = null;
		Cookie cookie2 = null;
		ICredentials credentials = AuthenticationHelperWrapper.GetSharePointAppActAsICredentialsFromHttpContextFunc(base.ApiContext.RequestContext);
		if (authOverrideCookies != null)
		{
			cookie = authOverrideCookies["FedAuth"];
			cookie2 = authOverrideCookies["rtFa"];
		}
		List<Cookie> list = null;
		NameValueCollection headers = request.Headers;
		string text = headers.Get("X-DelveApiAuth");
		if (!string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(7907232u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "HTTP client using cookie from {0} header", "X-DelveApiAuth");
			try
			{
				string[] array = text.Split(new char[1] { '=' }, 2);
				if (array[0] != "SPOIDCRL" || string.IsNullOrEmpty(array[1]))
				{
					string message = string.Format(CultureInfo.InvariantCulture, "Invalid {0} header.", new object[1] { "X-DelveApiAuth" });
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.HeaderParseError, message);
				}
				Cookie cookie3 = new Cookie(array[0], array[1]);
				cookie3.HttpOnly = true;
				Cookie cookie4 = cookie3;
				if (request.IsSecureConnection)
				{
					cookie4.Secure = true;
				}
				List<Cookie> list2 = new List<Cookie>();
				list2.Add(cookie4);
				list = list2;
			}
			catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
			{
				throw;
			}
			catch (Exception ex2)
			{
				string message2 = string.Format(CultureInfo.InvariantCulture, "Unable to parse {0} header: {1}", new object[2] { "X-DelveApiAuth", ex2.Message });
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.HeaderParseError, message2);
			}
		}
		else
		{
			HttpCookie httpCookie = null;
			HttpCookie httpCookie2 = null;
			HttpCookie httpCookie3 = null;
			HttpCookieCollection cookies = request.Cookies;
			httpCookie = cookies["SPOIDCRL"];
			httpCookie2 = cookies["rtFa"];
			httpCookie3 = cookies["FedAuth"];
			if (httpCookie != null)
			{
				ULS.SendTraceTag(7907233u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "HTTP client using SPOIDCRL cookie");
				List<Cookie> list3 = new List<Cookie>();
				list3.Add(CopyCookie(httpCookie, request));
				list = list3;
			}
			else if (cookie != null && cookie2 != null)
			{
				list = new List<Cookie>();
				list.Add(cookie2);
				list.Add(cookie);
			}
			else if (httpCookie2 != null && httpCookie3 != null)
			{
				ULS.SendTraceTag(7907234u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "HTTP client using FedAuth cookie");
				List<Cookie> list4 = new List<Cookie>();
				list4.Add(CopyCookie(httpCookie2, request));
				list4.Add(CopyCookie(httpCookie3, request));
				list = list4;
			}
			else if (credentials != null)
			{
				httpClientHandler.Credentials = credentials;
				httpClientHandler.PreAuthenticate = true;
				ULS.SendTraceTag(8402508u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "SharePointHttpClient.CreateClient - Credentials Token [{0}]", credentials);
				list = new List<Cookie>();
				list.Add(new Cookie("S2SAuth", credentials.GetHashCode().ToString()));
			}
		}
		if (list == null || !list.Any())
		{
			string message3 = string.Format(CultureInfo.InvariantCulture, "Missing {0} header or authentication cookie(s).", new object[1] { "X-DelveApiAuth" });
			throw new UnauthorizedAccessException(message3);
		}
		try
		{
			foreach (Cookie item in list)
			{
				cookieContainer.Add(SharePointUrl, item);
			}
		}
		catch (Exception)
		{
			string message4 = string.Format(CultureInfo.InvariantCulture, "Invalid {0} header or cookie format.", new object[1] { "X-DelveApiAuth" });
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.HeaderParseError, message4);
		}
		HttpClient httpClient = new HttpClient(TracingHttpMessageHandlerFactory.GetHttpMessageHandler(httpClientHandler, "SharePoint"));
		httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (compatible; MSIE 9.0; Windows NT 6.1; WOW64; Trident/5.0; Microsoft Office Existence Discovery)");
		return httpClient;
	}

	private static Cookie CopyCookie(HttpCookie cookie, HttpRequest currentRequest)
	{
		Cookie cookie2 = new Cookie(cookie.Name, cookie.Value, cookie.Domain);
		cookie2.HttpOnly = true;
		Cookie cookie3 = cookie2;
		if (currentRequest.IsSecureConnection)
		{
			cookie3.Secure = true;
		}
		return cookie3;
	}

	private bool AppendXRequestDigestHeaderIfPost(HttpRequestMessage request)
	{
		if (request.Method == HttpMethod.Post)
		{
			string value = base.ApiContext.RequestContext.Request.Headers["X-RequestDigest"];
			if (!string.IsNullOrEmpty(value))
			{
				request.Headers.Add("X-RequestDigest", value);
				return true;
			}
		}
		return false;
	}
}
