using System;
using System.Collections.Generic;
using System.Net;
using System.Threading.Tasks;
using Microsoft.SharePoint.Client.Idcrl;

namespace Microsoft.SharePoint.Client;

public sealed class SharePointOnlineCredentials : ICredentials
{
	private class IdcrlHeader
	{
		public string IdcrlType;

		public string ServiceTarget;

		public string ServicePolicy;

		public string Endpoint;
	}

	private class AuthenticationResultCache
	{
		private const int CacheHours = 1;

		private object m_lock = new object();

		private Dictionary<Uri, CookieCacheEntry> m_cachedCookies = new Dictionary<Uri, CookieCacheEntry>();

		public void Add(Uri uri, AuthenticationResult authResult)
		{
			if (uri == null)
			{
				throw new ArgumentNullException("uri");
			}
			if (authResult == null)
			{
				throw new ArgumentNullException("authResult");
			}
			uri = new Uri(uri, "/");
			CookieCacheEntry cookieCacheEntry = new CookieCacheEntry();
			cookieCacheEntry.AuthResult = authResult;
			cookieCacheEntry.Expires = DateTime.UtcNow.AddHours(1.0);
			CookieCacheEntry value = cookieCacheEntry;
			lock (m_lock)
			{
				m_cachedCookies[uri] = value;
			}
		}

		public bool TryGet(Uri uri, out AuthenticationResult authResult)
		{
			if (uri == null)
			{
				throw new ArgumentNullException("uri");
			}
			uri = new Uri(uri, "/");
			CookieCacheEntry value = null;
			bool flag;
			lock (m_lock)
			{
				flag = m_cachedCookies.TryGetValue(uri, out value);
			}
			if (!flag || value == null || !value.IsValid)
			{
				authResult = null;
				return false;
			}
			authResult = value.AuthResult;
			return true;
		}

		public bool Remove(Uri uri)
		{
			if (uri == null)
			{
				throw new ArgumentNullException("uri");
			}
			uri = new Uri(uri, "/");
			lock (m_lock)
			{
				return m_cachedCookies.Remove(uri);
			}
		}
	}

	private class CookieCacheEntry
	{
		public AuthenticationResult AuthResult;

		public DateTime Expires;

		public bool IsValid => DateTime.UtcNow < Expires;
	}

	private string m_userName;

	private string m_password;

	private IdcrlEnvironment m_env;

	private AuthenticationResultCache m_cache;

	internal static string IdcrlServiceEnvironment { get; set; }

	public string UserName => m_userName;

	internal string Password => m_password;

	public event EventHandler<WebRequestEventArgs> ExecutingWebRequest;

	public SharePointOnlineCredentials(string username, string password)
	{
		if (string.IsNullOrEmpty(username))
		{
			throw ClientUtility.CreateArgumentNullException("username");
		}
		if (username.IndexOf('@') < 0)
		{
			throw ClientUtility.CreateArgumentException("username");
		}
		if (password == null)
		{
			throw ClientUtility.CreateArgumentNullException("password");
		}
		m_userName = username;
		m_password = password;
		m_cache = new AuthenticationResultCache();
		string idcrlServiceEnvironment = IdcrlServiceEnvironment;
		if (string.IsNullOrEmpty(idcrlServiceEnvironment))
		{
			idcrlServiceEnvironment = PlatformService.Instance.IdcrlServiceEnvironment;
		}
		if (string.Compare(idcrlServiceEnvironment, "INT-MSO", StringComparison.OrdinalIgnoreCase) == 0)
		{
			m_env = IdcrlEnvironment.Int;
		}
		else
		{
			m_env = IdcrlEnvironment.Production;
		}
		ClientULS.SendTraceTag(3991744u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "AuthenticationEnvironment={0}", m_env);
	}

	public NetworkCredential GetCredential(Uri uri, string authType)
	{
		return null;
	}

	internal async Task OnExecutingWebRequestAsync(WebRequestEventArgs e)
	{
		this.ExecutingWebRequest?.Invoke(this, e);
		if (e != null && e.DeferralTask != null)
		{
			await e.DeferralTask.ConfigureAwait(continueOnCapturedContext: false);
		}
	}

	internal bool InvalidCache(Uri uri)
	{
		return m_cache.Remove(uri);
	}

	public Task<string> GetServiceTokenAsync(string serviceTarget, string servicePolicy)
	{
		if (string.IsNullOrEmpty(serviceTarget))
		{
			throw new ArgumentNullException("serviceTarget");
		}
		IdcrlAuth idcrlAuth = new IdcrlAuth(m_env, OnExecutingWebRequestAsync);
		return idcrlAuth.GetServiceToken(UserName, Password, serviceTarget, servicePolicy);
	}

	public Task<AuthenticationResult> AuthenticateAsync(Uri url)
	{
		return AuthenticateAsync(url, useCache: false);
	}

	public async Task<AuthenticationResult> AuthenticateAsync(Uri url, bool useCache)
	{
		if (url == null)
		{
			throw ClientUtility.CreateArgumentNullException("url");
		}
		if (!url.IsAbsoluteUri)
		{
			throw ClientUtility.CreateArgumentException("url");
		}
		url = new Uri(url, "/");
		if (useCache && m_cache.TryGet(url, out var ret))
		{
			ClientULS.SendTraceTag(3991745u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Get authentication result from cache");
			return ret;
		}
		ClientULS.SendTraceTag(3991746u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Start IDCRL authentication flow to get cookie.");
		IdcrlHeader idcrlHeader = await GetIdcrlHeader(url).ConfigureAwait(continueOnCapturedContext: false);
		ret = await GetAuthenticationResultAsync(serviceToken: await GetServiceTokenAsync(idcrlHeader.ServiceTarget, idcrlHeader.ServicePolicy).ConfigureAwait(continueOnCapturedContext: false), url: url, endpoint: idcrlHeader.Endpoint).ConfigureAwait(continueOnCapturedContext: false);
		m_cache.Add(url, ret);
		return ret;
	}

	private static Uri AppendGuidQueryString(Uri uri)
	{
		UriBuilder uriBuilder = new UriBuilder(uri);
		if (string.IsNullOrEmpty(uriBuilder.Query))
		{
			uriBuilder.Query = "rev=" + Guid.NewGuid().ToString();
		}
		else
		{
			uriBuilder.Query = uriBuilder.Query + "&rev=" + Guid.NewGuid().ToString();
		}
		return uriBuilder.Uri;
	}

	private async Task<AuthenticationResult> GetAuthenticationResultAsync(Uri url, string endpoint, string serviceToken)
	{
		Uri uri = url;
		uri = new Uri(uri, endpoint);
		uri = AppendGuidQueryString(uri);
		HttpWebRequest req = (HttpWebRequest)WebRequest.Create(uri);
		CookieContainer cookieContainer = (req.CookieContainer = new CookieContainer());
		req.Headers[HttpRequestHeader.Authorization] = "BPOSIDCRL " + serviceToken;
		req.Headers[HttpRequestHeader.CacheControl] = "no-cache";
		req.Headers["X-IDCRL_ACCEPTED"] = "t";
		await OnExecutingWebRequestAsync(new WebRequestEventArgs(req)).ConfigureAwait(continueOnCapturedContext: false);
		using (await ClientUtility.GetResponseTask(req).ConfigureAwait(continueOnCapturedContext: false))
		{
			return new AuthenticationResult(cookieContainer);
		}
	}

	private async Task<IdcrlHeader> GetIdcrlHeader(Uri url)
	{
		url = AppendGuidQueryString(url);
		HttpWebRequest request = WebRequest.CreateHttp(url);
		request.Headers[HttpRequestHeader.CacheControl] = "no-cache";
		request.Headers["X-IDCRL_ACCEPTED"] = "t";
		await OnExecutingWebRequestAsync(new WebRequestEventArgs(request)).ConfigureAwait(continueOnCapturedContext: false);
		HttpWebResponse response;
		try
		{
			HttpWebResponse httpWebResponse = (await ClientUtility.GetResponseTask(request).ConfigureAwait(continueOnCapturedContext: false)) as HttpWebResponse;
			response = httpWebResponse;
		}
		catch (WebException ex)
		{
			ClientULS.SendTraceTag(3991748u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Exception in request. Url={0}, WebException={1}", url, ex);
			response = ex.Response as HttpWebResponse;
			if (response == null)
			{
				ClientULS.SendTraceTag(3991749u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Unable to get web response");
				throw;
			}
			if (response.StatusCode != HttpStatusCode.Forbidden && response.StatusCode != HttpStatusCode.Unauthorized)
			{
				ClientULS.SendTraceTag(4839638u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "The status code is {0}. All response headers are {1}", response.StatusCode, IdcrlUtility.GetWebResponseHeader(response));
				throw;
			}
		}
		HttpStatusCode statusCode = response.StatusCode;
		string allResponseHeaders = IdcrlUtility.GetWebResponseHeader(response);
		ClientULS.SendTraceTag(4839639u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "The status code is {0}. All response headers are {1}", statusCode, allResponseHeaders);
		string headerValue = response.Headers["X-IDCRL_AUTH_PARAMS_V1"];
		if (string.IsNullOrEmpty(headerValue))
		{
			headerValue = response.Headers["WWW-Authenticate"];
		}
		ClientULS.SendTraceTag(3991750u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "IdcrlHeader={0}", headerValue);
		response.Dispose();
		return ParseIdcrlHeader(headerValue, url, statusCode, allResponseHeaders);
	}

	private IdcrlHeader ParseIdcrlHeader(string headerValue, Uri url, HttpStatusCode statusCode, string allResponseHeaders)
	{
		if (string.IsNullOrWhiteSpace(headerValue))
		{
			ClientULS.SendTraceTag(3991751u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "IdcrlHeader is empty");
			throw new NotSupportedException(Resources.GetString("SharePointClientCredentialsNotSupported", url.OriginalString, statusCode, allResponseHeaders));
		}
		IdcrlHeader idcrlHeader = new IdcrlHeader();
		string[] array = headerValue.Split(',');
		foreach (string text in array)
		{
			string text2 = text.Trim();
			string[] array2 = text2.Split('=');
			if (array2.Length == 2)
			{
				array2[0] = array2[0].Trim().ToUpperInvariant();
				array2[1] = array2[1].Trim(' ', '"');
				switch (array2[0])
				{
				case "IDCRL TYPE":
					idcrlHeader.IdcrlType = array2[1];
					break;
				case "ENDPOINT":
					idcrlHeader.Endpoint = array2[1];
					break;
				case "ROOTDOMAIN":
					idcrlHeader.ServiceTarget = array2[1];
					break;
				case "POLICY":
					idcrlHeader.ServicePolicy = array2[1];
					break;
				}
			}
		}
		if (idcrlHeader.IdcrlType != "BPOSIDCRL" || string.IsNullOrEmpty(idcrlHeader.ServicePolicy) || string.IsNullOrEmpty(idcrlHeader.ServiceTarget) || string.IsNullOrEmpty(idcrlHeader.Endpoint))
		{
			ClientULS.SendTraceTag(3991752u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Cannot extract required information from IDCRL header. Header={0}, IdcrlType={1}, ServicePolicy={2}, ServiceTarget={3}, Endpoint={4}", headerValue, idcrlHeader.IdcrlType, idcrlHeader.ServicePolicy, idcrlHeader.ServiceTarget, idcrlHeader.Endpoint);
			throw new ClientRequestException(Resources.GetString("InvalidIdcrlHeader", url.OriginalString, headerValue, statusCode, allResponseHeaders));
		}
		return idcrlHeader;
	}
}
