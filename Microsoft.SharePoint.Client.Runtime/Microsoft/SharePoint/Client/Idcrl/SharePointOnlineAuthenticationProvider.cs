using System;
using System.Net;
using System.Net.Security;
using System.Runtime.InteropServices;
using System.Security;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Client.Idcrl;

internal class SharePointOnlineAuthenticationProvider : ISharePointOnlineAuthenticationProvider
{
	private class IdcrlHeader
	{
		public string IdcrlType;

		public string ServiceTarget;

		public string ServicePolicy;

		public string Endpoint;
	}

	private static string s_idcrlEnvironment;

	private static string IdcrlServiceEnvironment
	{
		get
		{
			string text = s_idcrlEnvironment;
			if (text == null)
			{
				text = "production";
				RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("SOFTWARE\\Microsoft\\MSOIdentityCRL");
				if (registryKey != null)
				{
					string strA = (string)registryKey.GetValue("ServiceEnvironment", null);
					if (string.Compare(strA, "INT-MSO", StringComparison.OrdinalIgnoreCase) == 0)
					{
						text = "INT-MSO";
					}
					registryKey.Close();
				}
				ClientULS.SendTraceTag(3991715u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "IdcrlServiceEnvironment={0}", text);
				s_idcrlEnvironment = text;
			}
			return text;
		}
	}

	public string GetAuthenticationCookie(Uri url, string username, SecureString password, bool alwaysThrowOnFailure, EventHandler<SharePointOnlineCredentialsWebRequestEventArgs> executingWebRequest)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		if (string.IsNullOrEmpty(username))
		{
			throw new ArgumentNullException("username");
		}
		if (password == null)
		{
			throw new ArgumentNullException("password");
		}
		IdcrlHeader idcrlHeader = GetIdcrlHeader(url, alwaysThrowOnFailure, executingWebRequest);
		if (idcrlHeader == null)
		{
			ClientULS.SendTraceTag(3991707u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Cannot get IDCRL header for {0}", url);
			if (alwaysThrowOnFailure)
			{
				throw new ClientRequestException(Resources.GetString("CannotContactSite", url));
			}
			return null;
		}
		IdcrlEnvironment env = ((string.Compare(IdcrlServiceEnvironment, "INT-MSO", StringComparison.OrdinalIgnoreCase) == 0) ? IdcrlEnvironment.Int : IdcrlEnvironment.Production);
		IdcrlAuth idcrlAuth = new IdcrlAuth(env, executingWebRequest);
		string password2 = FromSecureString(password);
		string serviceToken = idcrlAuth.GetServiceToken(username, password2, idcrlHeader.ServiceTarget, idcrlHeader.ServicePolicy);
		if (string.IsNullOrEmpty(serviceToken))
		{
			ClientULS.SendTraceTag(3991708u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Cannot get IDCRL ticket for username {0}", username);
			if (alwaysThrowOnFailure)
			{
				throw new IdcrlException(Resources.GetString("PPCRL_REQUEST_E_UNKNOWN", -2147186615));
			}
			return null;
		}
		return GetCookie(url, idcrlHeader.Endpoint, serviceToken, alwaysThrowOnFailure, executingWebRequest);
	}

	private string GetCookie(Uri url, string endpoint, string ticket, bool throwIfFail, EventHandler<SharePointOnlineCredentialsWebRequestEventArgs> executingWebRequest)
	{
		Uri baseUri = url;
		baseUri = new Uri(baseUri, endpoint);
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(baseUri);
		CookieContainer cookieContainer = (httpWebRequest.CookieContainer = new CookieContainer());
		httpWebRequest.Headers[HttpRequestHeader.Authorization] = "BPOSIDCRL " + ticket;
		httpWebRequest.Headers["X-IDCRL_ACCEPTED"] = "t";
		executingWebRequest?.Invoke(this, new SharePointOnlineCredentialsWebRequestEventArgs(httpWebRequest));
		WebResponse response = httpWebRequest.GetResponse();
		string cookieHeader = cookieContainer.GetCookieHeader(baseUri);
		if (string.IsNullOrWhiteSpace(cookieHeader))
		{
			UriBuilder uriBuilder = new UriBuilder(baseUri);
			uriBuilder.Host = httpWebRequest.Host;
			ClientULS.SendTraceTag(5825556u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Try get cookie using {0}", uriBuilder.ToString());
			cookieHeader = cookieContainer.GetCookieHeader(uriBuilder.Uri);
			ClientULS.SendTraceTag(5825557u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Get cookie using {0} and cookie value is {0}", uriBuilder.ToString(), cookieHeader);
		}
		response?.Close();
		if (string.IsNullOrWhiteSpace(cookieHeader))
		{
			ClientULS.SendTraceTag(3991709u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Cannot get cookie for {0}", url);
			if (throwIfFail)
			{
				throw new ClientRequestException(Resources.GetString("CannotGetCookie", url));
			}
		}
		return cookieHeader;
	}

	private IdcrlHeader GetIdcrlHeader(Uri url, bool alwaysThrowOnFailure, EventHandler<SharePointOnlineCredentialsWebRequestEventArgs> executingWebRequest)
	{
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(url);
		httpWebRequest.Headers["X-IDCRL_ACCEPTED"] = "t";
		httpWebRequest.AuthenticationLevel = AuthenticationLevel.None;
		executingWebRequest?.Invoke(this, new SharePointOnlineCredentialsWebRequestEventArgs(httpWebRequest));
		HttpWebResponse httpWebResponse = null;
		try
		{
			httpWebResponse = httpWebRequest.GetResponse() as HttpWebResponse;
		}
		catch (WebException ex)
		{
			ClientULS.SendTraceTag(3991710u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Exception in request. Url={0}, WebException={1}", url, ex);
			httpWebResponse = ex.Response as HttpWebResponse;
			if (alwaysThrowOnFailure && (httpWebResponse == null || (httpWebResponse.StatusCode != HttpStatusCode.Forbidden && httpWebResponse.StatusCode != HttpStatusCode.Unauthorized)))
			{
				throw;
			}
		}
		if (httpWebResponse == null)
		{
			ClientULS.SendTraceTag(3991711u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot get response for request to {0}", url);
			if (alwaysThrowOnFailure)
			{
				throw new ClientRequestException(Resources.GetString("CannotContactSite", url));
			}
			return null;
		}
		string webResponseHeader = IdcrlUtility.GetWebResponseHeader(httpWebResponse);
		HttpStatusCode statusCode = httpWebResponse.StatusCode;
		ClientULS.SendTraceTag(4839637u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Response.StatusCode={0}, Headers={1}", statusCode, webResponseHeader);
		string text = httpWebResponse.Headers["X-IDCRL_AUTH_PARAMS_V1"];
		if (string.IsNullOrEmpty(text))
		{
			text = httpWebResponse.Headers[HttpResponseHeader.WwwAuthenticate];
		}
		httpWebResponse.Close();
		ClientULS.SendTraceTag(3991712u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "IdcrlHeader={0}", text);
		return ParseIdcrlHeader(text, url, statusCode, webResponseHeader, alwaysThrowOnFailure);
	}

	private IdcrlHeader ParseIdcrlHeader(string headerValue, Uri url, HttpStatusCode statusCode, string allResponseHeaders, bool alwaysThrowOnFailure)
	{
		if (string.IsNullOrWhiteSpace(headerValue))
		{
			ClientULS.SendTraceTag(3991713u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "IDCRL header value is empty");
			if (alwaysThrowOnFailure)
			{
				throw new NotSupportedException(Resources.GetString("SharePointClientCredentialsNotSupported", url.OriginalString, statusCode, allResponseHeaders));
			}
			return null;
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
			ClientULS.SendTraceTag(3991714u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Cannot extract required information from IDCRL header. Header={0}, IdcrlType={1}, ServicePolicy={2}, ServiceTarget={3}, Endpoint={4}", headerValue, idcrlHeader.IdcrlType, idcrlHeader.ServicePolicy, idcrlHeader.ServiceTarget, idcrlHeader.Endpoint);
			if (alwaysThrowOnFailure)
			{
				throw new ClientRequestException(Resources.GetString("InvalidIdcrlHeader", url.OriginalString, headerValue, statusCode, allResponseHeaders));
			}
			idcrlHeader = null;
		}
		return idcrlHeader;
	}

	private static string FromSecureString(SecureString value)
	{
		IntPtr intPtr = Marshal.SecureStringToBSTR(value);
		if (intPtr == IntPtr.Zero)
		{
			return string.Empty;
		}
		try
		{
			return Marshal.PtrToStringBSTR(intPtr);
		}
		finally
		{
			Marshal.FreeBSTR(intPtr);
		}
	}

	internal bool DoesSupportIdcrl(Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		return GetIdcrlHeader(uri, alwaysThrowOnFailure: true, null) != null;
	}
}
