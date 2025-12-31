using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Xml;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Query;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class OpenSearchRuntime : ILocationRuntime, IDisposable
{
	private ResultCallback _callback;

	private ICredentials _credentials = new CredentialCache();

	private SearchServiceApplicationProxy _searchProxy;

	internal Location location;

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool SupportsAsync => true;

	public Location Location
	{
		get
		{
			return location;
		}
		set
		{
			location = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Administration.LocationConfiguration" />
	/// .</returns>
	public LocationConfiguration Config
	{
		set
		{
		}
	}

	/// <param name="searchProxy"></param>
	public OpenSearchRuntime(SearchServiceApplicationProxy searchProxy)
	{
		if (searchProxy == null)
		{
			throw new ArgumentNullException("searchProxy");
		}
		_searchProxy = searchProxy;
	}

	/// <returns>Returns 
	/// <see cref="T:System.Xml.XmlDocument" />
	/// .</returns>
	/// <param name="queryURL"></param>
	public XmlDocument SendRequest(string queryURL)
	{
		throw new NotSupportedException();
	}

	/// <returns>Returns 
	/// <see cref="T:System.IAsyncResult" />
	/// .</returns>
	/// <param name="query"></param>
	/// <param name="callback"></param>
	public IAsyncResult SendRequest(string query, ResultCallback callback)
	{
		string errorPage = null;
		string language = ((location.RequestedLanguage == null) ? null : location.RequestedLanguage.IetfLanguageTag);
		if (location == null)
		{
			throw new ApplicationException();
		}
		if (string.IsNullOrEmpty(query))
		{
			throw new ArgumentException("query");
		}
		_callback = callback;
		Microsoft.Office.Server.Search.Query.HttpAsync httpAsync = new Microsoft.Office.Server.Search.Query.HttpAsync();
		ICredentials networkCredential = null;
		CookieCollection cookies = null;
		string username = null;
		string password = null;
		string domain = null;
		string authType = null;
		Uri uriPrefix = new Uri(query);
		switch (location.Config.AuthInfo.AuthenticationType)
		{
		case FederationAuthType.SingleAccountBasicAuth:
		{
			AccountAuthCredentials accountAuthCredentials2 = (AccountAuthCredentials)location.Config.AuthInfo.Data;
			username = accountAuthCredentials2.UserName;
			password = accountAuthCredentials2.Password;
			domain = null;
			authType = "Basic";
			break;
		}
		case FederationAuthType.PerUserBasicAuth:
			networkCredential = location.Credentials;
			authType = "Basic";
			break;
		case FederationAuthType.SingleAccountDigest:
		{
			AccountAuthCredentials accountAuthCredentials = (AccountAuthCredentials)location.Config.AuthInfo.Data;
			username = accountAuthCredentials.UserName;
			password = accountAuthCredentials.Password;
			domain = null;
			authType = "Digest";
			break;
		}
		case FederationAuthType.PerUserDigest:
			networkCredential = location.Credentials;
			authType = "Digest";
			break;
		case FederationAuthType.SingleAccountNTLM:
		{
			AccountAuthCredentials accountAuthCredentials3 = (AccountAuthCredentials)location.Config.AuthInfo.Data;
			username = accountAuthCredentials3.UserName;
			password = accountAuthCredentials3.Password;
			authType = "NTLM";
			break;
		}
		case FederationAuthType.PerUserNTLM:
			networkCredential = location.Credentials;
			authType = "NTLM";
			break;
		case FederationAuthType.Kerberos:
			authType = "Kerberos";
			break;
		case FederationAuthType.SingleAccountFormsAuthentication:
		case FederationAuthType.Custom:
		{
			FormsAuthCredentials formsAuthCredentials2 = (FormsAuthCredentials)location.Config.AuthInfo.Data;
			if (formsAuthCredentials2.Cookies == null)
			{
				formsAuthCredentials2.Cookies = new CookieCollection();
			}
			cookies = formsAuthCredentials2.Cookies;
			string authSubmissionPath = formsAuthCredentials2.AuthSubmissionPath;
			errorPage = formsAuthCredentials2.ErrorPageUrl;
			string authSubmissionMethod = formsAuthCredentials2.AuthSubmissionMethod;
			Dictionary<string, string> pairs = (Dictionary<string, string>)formsAuthCredentials2.NameValuePairs;
			Dictionary<string, SecureString> securepairs = (Dictionary<string, SecureString>)formsAuthCredentials2.SecureableNameValuePairs;
			networkCredential = new FormsCredentials(authSubmissionPath, errorPage, pairs, securepairs, authSubmissionMethod, cookies);
			authType = formsAuthCredentials2.AuthSchemeName;
			break;
		}
		case FederationAuthType.PerUserCustom:
		{
			FormsAuthCredentials formsAuthCredentials = (FormsAuthCredentials)location.Config.AuthInfo.Data;
			networkCredential = location.Credentials;
			cookies = ((FormsCredentials)networkCredential).Cookies;
			authType = formsAuthCredentials.AuthSchemeName;
			break;
		}
		case FederationAuthType.PerUserFormsAuthentication:
			networkCredential = location.Credentials;
			cookies = ((FormsCredentials)networkCredential).Cookies;
			errorPage = ((FormsCredentials)networkCredential).ErrorPage.AbsoluteUri;
			authType = "FormsAuth";
			break;
		case FederationAuthType.SingleAccountCookie:
		{
			CookieAuthData cookieAuthData = (CookieAuthData)location.Config.AuthInfo.Data;
			if (cookieAuthData.Cookies == null)
			{
				cookieAuthData.Cookies = new CookieCollection();
			}
			cookies = cookieAuthData.Cookies;
			errorPage = cookieAuthData.ErrorPageUrl;
			networkCredential = new CookieCredentials(cookies);
			((CookieCredentials)networkCredential).ErrorPage = new Uri(errorPage);
			authType = "CookieAuth";
			break;
		}
		case FederationAuthType.PerUserCookie:
			networkCredential = location.Credentials;
			cookies = ((CookieCredentials)networkCredential).Cookies;
			errorPage = ((CookieCredentials)networkCredential).ErrorPage.AbsoluteUri;
			authType = "CookieAuth";
			break;
		case FederationAuthType.SSO:
			getSsoData(location, ref username, ref password, ref domain, ref authType, ref errorPage, ref networkCredential);
			break;
		default:
			authType = null;
			break;
		}
		switch (authType)
		{
		case "Basic":
		case "Digest":
			if (networkCredential == null)
			{
				networkCredential = new NetworkCredential(username, password);
			}
			break;
		case "NTLM":
			if (username != null)
			{
				string[] array = username.Split('\\');
				if (array.Length > 1)
				{
					domain = array[0];
					username = array[1];
				}
			}
			if (networkCredential == null)
			{
				networkCredential = new NetworkCredential(username, password, domain);
			}
			break;
		}
		CredentialCache credentialCache = new CredentialCache();
		WebProxy proxy = null;
		if (!string.IsNullOrEmpty(location.Config.ProxyUrl))
		{
			proxy = new WebProxy(location.Config.ProxyUrl);
		}
		else if (Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache(_searchProxy, forceRefresh: false).LocationConfigurations.UseCrawlProxy)
		{
			proxy = Microsoft.Office.Server.Search.Administration.LocationCacheManager.GetLocationCache(_searchProxy, forceRefresh: false).LocationConfigurations.CrawlProxy;
		}
		try
		{
			switch (location.Config.AuthInfo.AuthenticationType)
			{
			case FederationAuthType.Anonymous:
				credentialCache = null;
				break;
			case FederationAuthType.LocalNTAuth:
				return httpAsync.Fetch(query, proxy, CredentialCache.DefaultCredentials, openSearchCallback, null, null, language);
			case FederationAuthType.Kerberos:
			{
				if (!SPSecurityContext.IsWindowsIdentityAvailable)
				{
					return httpAsync.Fetch(query, proxy, CredentialCache.DefaultCredentials, openSearchCallback, null, null, language);
				}
				using WindowsIdentity windowsIdentity = SPSecurityContext.GetWindowsIdentity();
				if (windowsIdentity == null)
				{
					ULS.SendTraceTag(1731475050u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Unable to get the Windows Identity while making web request to {0}", query);
					return null;
				}
				using (Microsoft.Office.Server.Security.SecurityContext.Impersonate(windowsIdentity.Token))
				{
					return httpAsync.Fetch(query, proxy, CredentialCache.DefaultCredentials, openSearchCallback, null, null, language);
				}
			}
			case FederationAuthType.ApplicationPoolIdentity:
				using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
				{
					return httpAsync.Fetch(query, proxy, CredentialCache.DefaultCredentials, openSearchCallback, null, null, language);
				}
			default:
				credentialCache.Add(uriPrefix, authType, (NetworkCredential)networkCredential);
				break;
			}
			return httpAsync.Fetch(query, proxy, credentialCache, openSearchCallback, errorPage, cookies, language);
		}
		catch (WebException ex)
		{
			location.ex = ex;
			ULS.SendTraceTag(1684828210u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Web exception while making web request to {0}", query + " - " + ex.Message);
		}
		catch (Exception ex2)
		{
			location.ex = ex2;
			ULS.SendTraceTag(1684828211u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "Exception while making web request to {0}", query + ": " + ex2.ToString());
		}
		return null;
	}

	private void getSsoData(Location location, ref string username, ref string password, ref string domain, ref string authType, ref string errorPage, ref ICredentials networkCredential)
	{
		if (SearchHelper.IsSearchSKU)
		{
			throw new NotImplementedException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Federation_SSO_not_supported_in_MSS));
		}
		SsoAuthData ssoAuthData = (SsoAuthData)location.Config.AuthInfo.Data;
		SecureStoreCredentialCollection secureStoreCredentialCollection = null;
		string text = null;
		string text2 = null;
		StringCollection stringCollection = new StringCollection();
		bool flag = false;
		string ssoAppId = ssoAuthData.SsoAppId;
		ISecureStoreProvider secureStoreProvider = SecureStoreProviderFactory.Create();
		if (secureStoreProvider == null)
		{
			throw new InvalidOperationException("The Secure Store Application associated with this web part cannot be found. The federated location's Target Application ID may be invalid.");
		}
		try
		{
			secureStoreCredentialCollection = (flag ? secureStoreProvider.GetRestrictedCredentials(ssoAppId) : secureStoreProvider.GetCredentials(ssoAppId));
			if (secureStoreCredentialCollection != null)
			{
				foreach (SecureStoreCredential item in secureStoreCredentialCollection)
				{
					if (item == null)
					{
						continue;
					}
					switch (item.CredentialType)
					{
					case SecureStoreCredentialType.UserName:
					case SecureStoreCredentialType.WindowsUserName:
						if (text == null)
						{
							text = (username = GetStringFromSecureString(item.Credential));
						}
						break;
					case SecureStoreCredentialType.Password:
					case SecureStoreCredentialType.WindowsPassword:
						if (text2 == null)
						{
							text2 = (password = GetStringFromSecureString(item.Credential));
						}
						break;
					case SecureStoreCredentialType.Generic:
						stringCollection.Add(GetStringFromSecureString(item.Credential));
						break;
					}
				}
			}
		}
		finally
		{
			secureStoreCredentialCollection?.Dispose();
		}
		authType = ssoAuthData.AuthScheme;
		switch (authType)
		{
		case "CookieAuth":
		{
			CookieCollection cookieCollection = new CookieCollection();
			StringEnumerator enumerator2 = stringCollection.GetEnumerator();
			try
			{
				while (enumerator2.MoveNext())
				{
					string current = enumerator2.Current;
					string[] array = current.Split('=');
					cookieCollection.Add(new Cookie(array[0], array[1]));
				}
			}
			finally
			{
				if (enumerator2 is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
			networkCredential = new CookieCredentials(cookieCollection);
			return;
		}
		case "None":
		case "Anonymous":
		case "Basic":
		case "Digest":
		case "NTLM":
		case "Kerberos":
		case "Negotiate":
			return;
		}
		string formsPage = null;
		string method = null;
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		StringEnumerator enumerator3 = stringCollection.GetEnumerator();
		try
		{
			while (enumerator3.MoveNext())
			{
				string current2 = enumerator3.Current;
				string[] array2 = current2.Split('=');
				if (array2[0] == "FormsPageUrl")
				{
					formsPage = array2[1];
				}
				else if (array2[0] == "ErrorPageUrl")
				{
					errorPage = array2[1];
				}
				else if (array2[0] == "Method")
				{
					method = array2[1];
				}
				else
				{
					dictionary[array2[0]] = array2[1];
				}
			}
		}
		finally
		{
			if (enumerator3 is IDisposable disposable2)
			{
				disposable2.Dispose();
			}
		}
		networkCredential = new FormsCredentials(formsPage, errorPage, dictionary, method, null);
	}

	private static string GetStringFromSecureString(SecureString secStr)
	{
		if (secStr == null)
		{
			return null;
		}
		IntPtr intPtr = IntPtr.Zero;
		try
		{
			intPtr = Marshal.SecureStringToBSTR(secStr);
			return Marshal.PtrToStringBSTR(intPtr);
		}
		finally
		{
			if (intPtr != IntPtr.Zero)
			{
				Marshal.FreeBSTR(intPtr);
			}
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Exception" />
	/// .</returns>
	public Exception GetException()
	{
		if (location._request != null && location._request.AsyncState != null)
		{
			return ((Microsoft.Office.Server.Search.Query.HttpRequestState)location._request.AsyncState).exception;
		}
		return null;
	}

	private void openSearchCallback(string str)
	{
		if (str == null)
		{
			_callback(null);
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		str = str.Substring(str.IndexOf('<'));
		StringReader stringReader = null;
		try
		{
			stringReader = new StringReader(str);
			using XmlReader reader = XmlReader.Create(stringReader);
			stringReader = null;
			xmlDocument.Load(reader);
		}
		finally
		{
			stringReader?.Close();
		}
		_callback(xmlDocument);
	}

	public void Close()
	{
		Dispose();
	}

	public void Dispose()
	{
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="str"></param>
	public string EncodeForLocationQueryFormat(string str)
	{
		return SPHttpUtility.UrlKeyValueEncode(str);
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="str"></param>
	public string DecodeForLocationQueryFormat(string str)
	{
		return SPHttpUtility.UrlKeyValueDecode(str);
	}
}
