using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.Permissions;
using System.ServiceModel.Web;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class OWAWebService : IRESTfulRequestHandler
{
	private const string ServiceName = "OWAWebService";

	private const string RootPath = "/_api/OWAWebService/";

	private const string SharedHoverCardHttpHandlerJs = "sharedhovercardhttphandler.js";

	private const string SharedHoverCardHttpHandlerAshx = "sharedhovercardhttphandler.ashx?resourceurl={0}/_api/OWAWebService/";

	private const string SharedHoverCardGetPersona = "_api/OWAWebService/service.svc?action=GetPersona";

	private const string JavaScriptContentType = "application/x-javascript";

	private const string ClientRequestIdHeader = "client-request-id";

	private const string ActionHeader = "Action";

	private const string XExtClientNameHeader = "X-EXT-ClientName";

	private const string XExtCorrelationIdHeader = "X-EXT-CorrelationId";

	private const string XExtProxyBeginHeader = "X-EXT-ProxyBegin";

	private const string XExtServerHeader = "X-EXT-Server";

	private const string XExtProxyEndHeader = "X-EXT-ProxyEnd";

	private const string XExtClientNameHeaderValue = "Sharepoint";

	private const string XRequestDigestHeader = "X-RequestDigest";

	private const string XContentTypeOptionsHeader = "X-Content-Type-Options";

	private const string XPoweredByHeader = "X-Powered-By";

	private const string XOwaHeaders = "X-OWA";

	private const string XHeaders = "X-";

	private const string XFrontEndBegin = "X-FrontEnd-Begin";

	private const string XBackEndBegin = "X-BackEnd-Begin";

	private const string XBackEndEnd = "X-BackEnd-End";

	private const string XFrontEndEnd = "X-FrontEnd-End";

	private const string LoggingTimeFormat = "yyyy-MM-ddTHH:mm:ss.fff";

	private const string DefaultEmail = "@@DEFAULT_EXCHANGE_HOST_KEY@@";

	private const string Set_Cookie = "Set-Cookie";

	private const string SharedHoverCardIFrameContainer = "SHCIFrameContainer.html";

	private const string IsSharedHoverCardHandlerRequest = "IsSharedHoverCardHandlerRequest";

	private static readonly string[] CacheResponseHeaders = new string[4] { "Expires", "Cache-Control", "Last-Modified", "ETag" };

	private static readonly string[] CacheRequestHeaders = new string[6] { "Cache-Control", "If-Modified-Since", "If-Unmodified-Since", "If-Match", "If-None-Match", "If-Range" };

	private static readonly string[] ForwardCookieNames = new string[2] { "UC", "X-BackEndCookie" };

	private static Regex cookieNameValueRegex = new Regex("(.+?)=(.+?);", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private static Regex cookieExpiresRegex = new Regex("expires=(.+?);", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	public Stream ProcessRequest(string path, Stream inputStream)
	{
		IncreasePerfCounter(PCID.UserProfilesOWAWebService_TotalRequestCount, 1L);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("HoverCard:ProcessRequest", TaggingUtilities.ReserveTag(6566217u), TaggingUtilities.ReserveTag(6566218u), TaggingUtilities.ReserveTag(6566219u));
		Stream stream = null;
		bool failedToRespond = false;
		try
		{
			stream = ProcessRequest_Core(inputStream, ref failedToRespond);
		}
		catch (Exception ex)
		{
			IncreasePerfCounter(PCID.UserProfilesOWAWebService_TotalFailureCount, 1L);
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
		if (failedToRespond)
		{
			IncreasePerfCounter(PCID.UserProfilesOWAWebService_TotalFailureCount, 1L);
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566220u), "Failed to respond");
		}
		else
		{
			sPReliabilityMonitor.Success();
		}
		return stream;
	}

	private static Stream ProcessRequest_Core(Stream inputStream, ref bool failedToRespond)
	{
		Stream stream = null;
		using SPMonitoredScope scope = new SPMonitoredScope("OWAWebServiceModule: ProcessRequest", 30000u, new SPExecutionTimeCounter());
		ClearCurrentHttpResponseHeaders();
		DateTime utcNow = DateTime.UtcNow;
		ULS.SendTraceTag(6394255u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Entering OWAWebService.ProcessRequest, UTC proxyStartTime={0}", utcNow.ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture));
		if (HttpContext.Current == null || HttpContext.Current.Request == null || WebOperationContext.Current == null || WebOperationContext.Current.OutgoingResponse == null)
		{
			failedToRespond = true;
			string text = "At least one of the following is null unexpectedly: HttpContext.Current.Request, WebOperationContext.Current.OutgoingResponse";
			ULS.SendTraceTag(6394256u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
		HttpRequest request = HttpContext.Current.Request;
		OutgoingWebResponseContext response = WebOperationContext.Current.OutgoingResponse;
		if (SPContext.Current != null && !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PeopleHoverCard))
		{
			ULS.SendTraceTag(6394257u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Hover Card feature is not enabled for the current user, returning HTTP 404");
			response.StatusCode = HttpStatusCode.NotFound;
			return null;
		}
		string hostname = string.Empty;
		string absolutePath = string.Empty;
		string requestDigest = string.Empty;
		GetRequestContext(request, out hostname, out absolutePath, out requestDigest);
		ULS.SendTraceTag(6394258u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAWebServiceModule: ProcessRequest context: Host = {0}, AbsolutePath = {1}, RequestDigest = {2}", hostname, absolutePath, requestDigest);
		string userEmail = ExchangeUtility.GetUserEmail();
		bool flag = Microsoft.Office.Server.UserProfiles.ExchangeHostsCache.IsExchangeHostCached(userEmail);
		bool retry = false;
		bool flag2 = !string.IsNullOrEmpty(request.RawUrl) && request.RawUrl.Contains("sharedhovercardhttphandler.js");
		bool flag3 = !string.IsNullOrEmpty(request.RawUrl) && request.RawUrl.Contains("_api/OWAWebService/service.svc?action=GetPersona");
		bool flag4 = !string.IsNullOrEmpty(request.RawUrl) && request.RawUrl.Contains("SHCIFrameContainer.html");
		string siteServerRelativeUrl = string.Empty;
		if (SPContext.Current.Web != null)
		{
			siteServerRelativeUrl = SPContext.Current.Web.ServerRelativeUrl;
		}
		if (flag4)
		{
			ULS.SendTraceTag(6394259u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "isSharedHoverCardIFrameContainerRequest = true, preparing for the iframe content");
			string value = HandleIFrameContainerRequest();
			MemoryStream memoryStream = new MemoryStream();
			StreamWriter streamWriter = new StreamWriter(memoryStream);
			streamWriter.Write(value);
			streamWriter.Flush();
			memoryStream.Position = 0L;
			response.StatusCode = HttpStatusCode.OK;
			response.ContentType = "text/html";
			return memoryStream;
		}
		if (flag3)
		{
			Microsoft.Office.Server.UserProfiles.OWAGetPersona oWAGetPersona = new Microsoft.Office.Server.UserProfiles.OWAGetPersona(request, response);
			if (oWAGetPersona != null)
			{
				MemoryStream response2 = oWAGetPersona.GetResponse();
				if (response2 != null)
				{
					return response2;
				}
			}
		}
		ULS.SendTraceTag(6394260u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ExchangeHostCache status: {0}", Microsoft.Office.Server.UserProfiles.ExchangeHostsCache.GetCacheStatus("@@DEFAULT_EXCHANGE_HOST_KEY@@"));
		string text2 = "@@DEFAULT_EXCHANGE_HOST_KEY@@";
		string oWAWebServiceEndPointPrefix = GetOWAWebServiceEndPointPrefix(text2);
		string text3 = oWAWebServiceEndPointPrefix;
		bool shouldRecordFailure = false;
		HttpWebResponse owaResponse = null;
		ULS.SendTraceTag(6394261u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempt 1: use the endpoint prefix [{0}] based on the host name for default email {1}.", text3, text2);
		if (!string.IsNullOrEmpty(text3))
		{
			owaResponse = CallOwa(request.RawUrl, text3, siteServerRelativeUrl, inputStream, request, utcNow, flag2, shouldRecordFailure, ref failedToRespond, out retry);
		}
		else
		{
			retry = true;
		}
		if (retry && flag)
		{
			text2 = userEmail;
			text3 = GetOWAWebServiceEndPointPrefix(text2);
			ULS.SendTraceTag(6394262u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempt 2: use the endpoint prefix [{0}] based on the cached host name for email {1}.", text3, text2);
			owaResponse = CallOwa(request.RawUrl, text3, siteServerRelativeUrl, inputStream, request, utcNow, flag2, shouldRecordFailure, ref failedToRespond, out retry);
		}
		if (retry)
		{
			text2 = userEmail;
			ULS.SendTraceTag(6394263u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Attempt 3: either there is no cached hostname or cached hostname is invalid, so (re)autodiscover the Exchange enpoint now");
			if (flag && !RemoveExchangeHostUrl(text2))
			{
				ULS.SendTraceTag(6394264u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to remove cached host name for email [{0}]", text2);
			}
			shouldRecordFailure = true;
			string oWAWebServiceEndPointPrefix2 = GetOWAWebServiceEndPointPrefix(text2);
			if (!string.IsNullOrEmpty(oWAWebServiceEndPointPrefix2) && oWAWebServiceEndPointPrefix2 != text3)
			{
				owaResponse = CallOwa(request.RawUrl, oWAWebServiceEndPointPrefix2, siteServerRelativeUrl, inputStream, request, utcNow, flag2, shouldRecordFailure, ref failedToRespond, out retry);
			}
			else
			{
				ULS.SendTraceTag(6394265u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Skipping OWAWebService.GetOwaResponse retry, because newly autodiscovered endpoint {0} is either empty or has been tried already in previous attempts.", oWAWebServiceEndPointPrefix2);
			}
		}
		if (retry)
		{
			ULS.SendTraceTag(6394266u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "All 3 attempts to get the endpoint and call OWA web service failed.");
			if (flag2)
			{
				ULS.SendTraceTag(6394267u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to call the shared hover card handler, returning empty bootstrapper.");
				response.ContentType = "application/x-javascript";
				return null;
			}
			throw new InvalidOperationException(StringResourceManager.GetString("OWAWebService_RestException_FailedToCallOWA"));
		}
		stream = ProcessOWAResponse(flag2, ref response, ref owaResponse, ref failedToRespond);
		response.Headers["X-EXT-ProxyEnd"] = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture);
		ULS.SendTraceTag(6394268u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leaving OWAWebService.ProcessRequest, execution time = {0}", GetExecutionTime(scope));
		return stream;
	}

	private static HttpWebResponse CallOwa(string rawUrl, string owaEndPointPrefix, string siteServerRelativeUrl, Stream inputStream, HttpRequest spHttpRequest, DateTime proxyStartTime, bool isSharedHoverCardHandlerRequest, bool shouldRecordFailure, ref bool failedToRespond, out bool retry)
	{
		HttpWebResponse httpWebResponse = null;
		retry = false;
		if (string.IsNullOrEmpty(owaEndPointPrefix))
		{
			retry = true;
			ULS.SendTraceTag(6394269u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "The endpoint prefix is empty or null.");
			return null;
		}
		string oWAWebServiceEndpointUrl = GetOWAWebServiceEndpointUrl(rawUrl, owaEndPointPrefix, siteServerRelativeUrl);
		httpWebResponse = GetOwaResponse(inputStream, spHttpRequest, oWAWebServiceEndpointUrl, proxyStartTime, isSharedHoverCardHandlerRequest, shouldRecordFailure, ref failedToRespond, out retry);
		if (retry)
		{
			ULS.SendTraceTag(6394270u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "Failed to call OWA endpoint [{0}]. Retry needed.", oWAWebServiceEndpointUrl);
		}
		return httpWebResponse;
	}

	private static Stream ProcessOWAResponse(bool isSharedHoverCardHandlerRequest, ref OutgoingWebResponseContext response, ref HttpWebResponse owaResponse, ref bool failedToRespond)
	{
		if (owaResponse != null)
		{
			ULS.SendTraceTag(6394271u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "owaResponse.ContentType from OWA Web Service: '{0}'", owaResponse.ContentType);
			response.ContentType = owaResponse.ContentType;
			response.StatusCode = owaResponse.StatusCode;
			AddReponseHeaders(response, owaResponse);
		}
		if (isSharedHoverCardHandlerRequest && !ValidateSharedHoverCardHandlerResponse(response, ref owaResponse))
		{
			failedToRespond = true;
		}
		if (owaResponse != null)
		{
			return owaResponse.GetResponseStream();
		}
		return null;
	}

	private static string HandleIFrameContainerRequest()
	{
		return "<!DOCTYPE html><html><head></head>\r\n<body style='background-color:#ffffff; left:-9px; top:-9px'>\r\n<script type='text/javascript'>var g_Workspace = 's4-workspace'; var files = new Array();\r\nfunction FindFiles() {\r\n\tvar scripts = window.parent.document.getElementsByTagName('script');\r\n\tfor (var i = 0; i < scripts.length; i++) {\r\n\t\tvar src = scripts[i].src; if (src.indexOf('/init.js') != -1 || src.indexOf('/init.debug.js') != -1) files[0] = src;\r\n\t\telse if (src.indexOf('/core.js') != -1 || src.indexOf('/core.debug.js') != -1) files[1] = src;\r\n\t}\r\n}\r\nfunction LoadFiles(index) {\r\n\tif (index >= files.length) {\r\n\t\tInitIFrameSharedHoverCard();\r\n\t\treturn;\r\n\t}\r\n\tvar scriptTag = document.createElement('script'); scriptTag.src = files[index];\r\n\tif (scriptTag.readyState) {\r\n\t\tscriptTag.onreadystatechange = function () {\r\n\t\t\tif (scriptTag.readyState == 'loaded' || scriptTag.readyState == 'complete') { LoadFiles(index + 1); }\r\n\t\t};\r\n\t} else {\r\n\t\tscriptTag.onload = function () { LoadFiles(index + 1); };\r\n\t}\r\n\tdocument.getElementsByTagName('head')[0].appendChild(scriptTag);\r\n}\r\nif (window.parent != null) { FindFiles(); LoadFiles(0); }\r\n</script></body></html>";
	}

	private static void ClearCurrentHttpResponseHeaders()
	{
		HttpResponse response = HttpContext.Current.Response;
		if (response == null)
		{
			return;
		}
		if (response.Headers.Count > 0)
		{
			List<KeyValuePair<string, string>> list = new List<KeyValuePair<string, string>>();
			string[] allKeys = response.Headers.AllKeys;
			foreach (string key in allKeys)
			{
				if (!string.IsNullOrEmpty(key) && !Array.Exists(CacheResponseHeaders, (string s) => s.Equals(key, StringComparison.OrdinalIgnoreCase)))
				{
					list.Add(new KeyValuePair<string, string>(key, response.Headers[key]));
				}
			}
			response.ClearHeaders();
			{
				foreach (KeyValuePair<string, string> item in list)
				{
					response.Headers[item.Key] = item.Value;
				}
				return;
			}
		}
		response.ClearHeaders();
	}

	private static void IncreasePerfCounter(PCID counter, long value)
	{
		try
		{
			ULS.PerfmonIncrement(counter, value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6394272u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Exception increasing performance counter for PCID {0} : {1}", counter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	private static bool ShouldPassHeader(string headerName, HttpWebResponse owaResponse)
	{
		if (!WebHeaderCollection.IsRestricted(headerName) && !string.IsNullOrEmpty(owaResponse.Headers[headerName]) && !headerName.Equals("X-Content-Type-Options", StringComparison.OrdinalIgnoreCase) && !headerName.Equals("X-Powered-By", StringComparison.OrdinalIgnoreCase))
		{
			if (!headerName.StartsWith("X-", StringComparison.OrdinalIgnoreCase))
			{
				return Array.Exists(CacheResponseHeaders, (string s) => s.Equals(headerName, StringComparison.OrdinalIgnoreCase));
			}
			return true;
		}
		return false;
	}

	private static void AddReponseHeaders(OutgoingWebResponseContext response, HttpWebResponse owaResponse)
	{
		string value = string.Empty;
		if (SPContext.Current != null && SPContext.Current.Site != null && !string.IsNullOrEmpty(SPContext.Current.Site.HostName))
		{
			value = SPContext.Current.Site.HostName;
		}
		response.Headers["X-EXT-Server"] = value;
		HttpResponse httpResponse = ((HttpContext.Current != null) ? HttpContext.Current.Response : null);
		bool flag = false;
		if (httpResponse != null)
		{
			flag = !TryPassCookiesCollectionFromOWAResponse(owaResponse, httpResponse);
		}
		string[] allKeys = owaResponse.Headers.AllKeys;
		foreach (string text in allKeys)
		{
			if (ShouldPassHeader(text, owaResponse))
			{
				response.Headers[text] = owaResponse.Headers[text];
			}
			else
			{
				if (!flag || !"Set-Cookie".Equals(text, StringComparison.OrdinalIgnoreCase))
				{
					continue;
				}
				string text2 = owaResponse.Headers[text];
				if (string.IsNullOrWhiteSpace(text2))
				{
					continue;
				}
				string[] array = text2.Split(',');
				foreach (string chunk in array)
				{
					if (!string.IsNullOrWhiteSpace(chunk) && Array.Exists(ForwardCookieNames, (string s) => chunk.StartsWith(s, StringComparison.OrdinalIgnoreCase)))
					{
						HttpCookie httpCookie = ParseCookieFromSetCookieHeader(chunk, text2);
						if (httpCookie != null)
						{
							httpResponse.Cookies.Add(httpCookie);
						}
					}
				}
			}
		}
	}

	private static bool TryPassCookiesCollectionFromOWAResponse(HttpWebResponse owaResponse, HttpResponse httpResponse)
	{
		bool result = false;
		if (httpResponse != null && owaResponse != null && owaResponse.Cookies != null && owaResponse.Cookies.Count > 0)
		{
			result = true;
			foreach (Cookie cookie in owaResponse.Cookies)
			{
				if (cookie != null && Array.Exists(ForwardCookieNames, (string s) => s.Equals(cookie.Name, StringComparison.OrdinalIgnoreCase)))
				{
					HttpCookie httpCookie = new HttpCookie(cookie.Name, cookie.Value);
					httpCookie.Expires = cookie.Expires;
					httpCookie.HttpOnly = cookie.HttpOnly;
					httpCookie.Secure = cookie.Secure;
					httpResponse.Cookies.Add(httpCookie);
				}
			}
		}
		return result;
	}

	private static bool ValidateSharedHoverCardHandlerResponse(OutgoingWebResponseContext response, ref HttpWebResponse owaResponse)
	{
		bool flag = false;
		if (owaResponse != null)
		{
			bool flag2 = owaResponse.ContentType.Contains("application/x-javascript");
			if (string.IsNullOrEmpty(owaResponse.ContentType) || !flag2 || owaResponse.StatusCode != HttpStatusCode.OK)
			{
				ULS.SendTraceTag(6394273u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Shared hover card handler request failed. The response returned the following: Content type = {0}, HttpStatusCode = {1}.", owaResponse.ContentType, owaResponse.StatusCode);
				flag = true;
			}
			if ((!flag2 && owaResponse.StatusCode == HttpStatusCode.OK) || owaResponse.StatusCode == HttpStatusCode.Forbidden)
			{
				IncreasePerfCounter(PCID.UserProfilesOWAWebService_OAuthFailureCount, 1L);
			}
		}
		else
		{
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(6394274u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Shared hover card handler request failed, returning empty shared hover card handler.");
			response.ContentType = "application/x-javascript";
			owaResponse = null;
		}
		return !flag;
	}

	private static double GetOwaServerSideExecutionTime(HttpWebResponse owaResponse)
	{
		DateTime result = DateTime.MinValue;
		DateTime result2 = DateTime.MinValue;
		if (owaResponse == null || owaResponse.Headers == null)
		{
			return -1.0;
		}
		string text = owaResponse.Headers["X-FrontEnd-Begin"];
		string text2 = owaResponse.Headers["X-FrontEnd-End"];
		if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2) && DateTime.TryParse(text, out result) && DateTime.TryParse(text2, out result2))
		{
			return (result2 - result).TotalMilliseconds;
		}
		text = owaResponse.Headers["X-BackEnd-Begin"];
		text2 = owaResponse.Headers["X-BackEnd-End"];
		if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2) && DateTime.TryParse(text, out result) && DateTime.TryParse(text2, out result2))
		{
			return (result2 - result).TotalMilliseconds;
		}
		return -2.0;
	}

	private static HttpWebResponse GetOwaResponse(Stream inputStream, HttpRequest request, string endpointUrl, DateTime proxyStartTime, bool isSharedHoverCardHandlerRequest, bool shouldRecordFailure, ref bool failedToRespond, out bool retry)
	{
		HttpWebRequest httpWebRequest = CreateHttpWebRequest(endpointUrl, request, inputStream, proxyStartTime);
		using SPMonitoredScope scope = new SPMonitoredScope("OWAWebService: GetOwaResponse", 30000u, new SPExecutionTimeCounter());
		HttpWebResponse httpWebResponse = null;
		retry = false;
		bool flag = false;
		try
		{
			ULS.SendTraceTag(6394275u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Calling OWA Web Service at endpoint: '{0}'", endpointUrl);
			httpWebResponse = (HttpWebResponse)httpWebRequest.GetResponse();
			ULS.SendTraceTag(6394304u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Finished calling OWA Web Service at endpoint: '{0}'. Action = '{1}', OWA server time = {2}, Execution time = {3}", endpointUrl, GetActionFromURL(endpointUrl), GetOwaServerSideExecutionTime(httpWebResponse), GetExecutionTime(scope));
		}
		catch (WebException ex)
		{
			failedToRespond = true;
			ULS.SendTraceTag(6394305u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception when getting the web response");
			ULS.SendTraceTag(6394306u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "WebException message: " + ex.Message);
			ULS.SendTraceTag(6394307u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "WebException stacktrace: " + ex.StackTrace);
			httpWebResponse = ex.Response as HttpWebResponse;
			if (httpWebResponse == null)
			{
				retry = true;
				flag = true;
				ULS.SendTraceTag(6394308u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Web Exception when getting the web response and the HttpWebResponse is null. Need to autodiscover the exchange endpoint again. Endpoint = {0}, execution time = {1}", endpointUrl, GetExecutionTime(scope));
			}
			else
			{
				if (httpWebResponse.StatusCode == HttpStatusCode.NotFound || httpWebResponse.StatusCode == (HttpStatusCode)440)
				{
					retry = true;
					ULS.SendTraceTag(6394309u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Web Exception when getting the web response. The endpoint was not found, need to autodiscover again. HTTP status code =  {0}, endpoint = {1}, execution time = {2}", httpWebResponse.StatusCode, endpointUrl, GetExecutionTime(scope));
				}
				else
				{
					ULS.SendTraceTag(6394310u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Web Exception when getting the web response, HTTP status code =  {0}, endpoint = {1}, execution time = {2}", httpWebResponse.StatusCode, endpointUrl, GetExecutionTime(scope));
				}
				if (!isSharedHoverCardHandlerRequest && (httpWebResponse.StatusCode == HttpStatusCode.Forbidden || httpWebResponse.StatusCode == HttpStatusCode.ProxyAuthenticationRequired || httpWebResponse.StatusCode == HttpStatusCode.Unauthorized))
				{
					flag = true;
				}
			}
		}
		catch (Exception ex2)
		{
			failedToRespond = true;
			flag = true;
			ULS.SendTraceTag(6394311u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception when getting the web response, endpoint = {0}, execution time = {1}", endpointUrl, GetExecutionTime(scope));
			ULS.SendTraceTag(6394312u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception message: " + ex2.Message);
			ULS.SendTraceTag(6394313u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception stacktrace: " + ex2.StackTrace);
		}
		if (shouldRecordFailure && flag)
		{
			IncreasePerfCounter(PCID.UserProfilesOWAWebService_ExchangeFailureCount, 1L);
		}
		return httpWebResponse;
	}

	private static string GetActionFromURL(string endpointUrl)
	{
		string[] array = new string[7] { "ClientSideLoggingForSharedHoverCard", "GetPersonaOrganizationHierarchy", "sharedhovercardhttphandler.ashx", "GetOwaUserConfiguration", "GetBposNavBarData", "GetPersonaPhoto", "GetPersona" };
		string result = "Other Actions";
		if (string.IsNullOrEmpty(endpointUrl))
		{
			return result;
		}
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (endpointUrl.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0)
			{
				return text;
			}
		}
		return result;
	}

	private static string GetOWAWebServiceEndpointUrl(string rawUrl, string endpointPrefix, string siteServerRelativeUrl)
	{
		ULS.SendTraceTag(6394314u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Entering OWAWebService.GetOWAWebServiceEndpointUrl");
		if (string.IsNullOrEmpty(rawUrl))
		{
			string text = "RawURL of the current web service call is null or empty";
			ULS.SendTraceTag(6394315u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
		int num = rawUrl.IndexOf("/_api/OWAWebService/", StringComparison.OrdinalIgnoreCase);
		checked
		{
			if (num < 0 || num + "/_api/OWAWebService/".Length > rawUrl.Length)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Can't find root path '{0}' in the rawl URL '{1}'", new object[2] { "/_api/OWAWebService/", rawUrl });
				ULS.SendTraceTag(6394316u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text2);
				throw new InvalidOperationException(text2);
			}
			string text3 = rawUrl.Substring(num + "/_api/OWAWebService/".Length);
			ULS.SendTraceTag(6394317u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Core path for the OWA Web Service call endpoint: '{0}'", text3);
			text3 = CheckSpecialCorePaths(siteServerRelativeUrl, text3);
			string text4 = endpointPrefix + text3;
			ULS.SendTraceTag(6394318u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Complete OWA Web Service call endpoint: '{0}'", text4);
			ULS.SendTraceTag(6394319u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leaving OWAWebService.GetOWAWebServiceEndpointUrl");
			return text4;
		}
	}

	private static string CheckSpecialCorePaths(string siteServerRelativeUrl, string corePath)
	{
		if (!string.IsNullOrEmpty(corePath) && corePath.Contains("sharedhovercardhttphandler.js"))
		{
			if (string.IsNullOrEmpty(siteServerRelativeUrl) || siteServerRelativeUrl.Equals("/", StringComparison.OrdinalIgnoreCase))
			{
				siteServerRelativeUrl = string.Empty;
			}
			corePath = corePath.Replace("sharedhovercardhttphandler.js", string.Format(CultureInfo.InvariantCulture, "sharedhovercardhttphandler.ashx?resourceurl={0}/_api/OWAWebService/", new object[1] { siteServerRelativeUrl }));
			ULS.SendTraceTag(6394320u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Replaced core path with the SharedHoverCardHttpHandler.");
		}
		return corePath;
	}

	private static string GetOWAWebServiceEndPointPrefix(string email)
	{
		ULS.SendTraceTag(6394321u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Entering OWAWebService.GetOWAWebServiceEndPointPrefix(email={0})", email);
		string text = GetExchangeHostUrl(email);
		if (string.IsNullOrEmpty(text))
		{
			if (string.Equals(email, "@@DEFAULT_EXCHANGE_HOST_KEY@@", StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(6394322u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "No Exchange host found in the cache for user {0}. Return empty instead of autodiscover, because this is the DEFAULT email.", email);
				return string.Empty;
			}
			ULS.SendTraceTag(6394323u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "No Exchange host found in the cache for user {0}. Need to autodiscover.", email);
			text = AutodiscoverExchangeHostUrl(email);
			if (string.IsNullOrEmpty(text))
			{
				string output = "AutoDiscover OWA Web Service endpoint host failed.";
				ULS.SendTraceTag(6394324u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, output);
				return string.Empty;
			}
			SaveExchangeHostUrl(email, text);
			SaveExchangeHostUrl("@@DEFAULT_EXCHANGE_HOST_KEY@@", text);
			ULS.SendTraceTag(6394325u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Autodiscover returned the following URL {0}", text);
		}
		else
		{
			ULS.SendTraceTag(6394326u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Using Exchange host url found in the cache, user = {0}, url = {1}.", email, text);
		}
		string text2 = text + "/owa/";
		ULS.SendTraceTag(6394327u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "OWA Web Service endpoint prefix: {0}", text2);
		ULS.SendTraceTag(6394328u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leaving OWAWebService.GetOWAWebServiceEndPointPrefix");
		return text2;
	}

	private static HttpWebRequest CreateHttpWebRequest(string endpointUrl, HttpRequest incomingRequest, Stream inputStream, DateTime proxyStartTime)
	{
		ULS.SendTraceTag(6394329u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Entering OWAWebService.CreateHttpWebRequest");
		ULS.SendTraceTag(6394330u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "incomingRequest.ContentType from browser: '{0}'", incomingRequest.ContentType);
		string realm = ExchangeUtility.GetRealm(SPServiceContext.Current);
		SPIdentityContext current = SPIdentityContext.Current;
		HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(endpointUrl);
		httpWebRequest.Credentials = SPOAuth2BearerCredentials.Create(current, null, realm);
		httpWebRequest.PreAuthenticate = true;
		httpWebRequest.Timeout = 180000;
		httpWebRequest.Headers.Add(HttpRequestHeader.Authorization, "Bearer");
		httpWebRequest.Headers["client-request-id"] = ULS.CorrelationGetVisibleID().ToString();
		httpWebRequest.ContentType = incomingRequest.ContentType;
		httpWebRequest.Method = incomingRequest.HttpMethod;
		httpWebRequest.UserAgent = incomingRequest.UserAgent;
		httpWebRequest.Headers["Action"] = incomingRequest.Headers["Action"];
		httpWebRequest.Headers["X-EXT-ClientName"] = "Sharepoint";
		httpWebRequest.Headers["X-EXT-CorrelationId"] = ULS.CorrelationGetVisibleID().ToString();
		httpWebRequest.Headers["X-EXT-ProxyBegin"] = proxyStartTime.ToString("yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture);
		if (incomingRequest.Cookies != null && incomingRequest.Cookies.Count != 0)
		{
			Uri uri = new Uri(httpWebRequest.RequestUri.Scheme + "://" + httpWebRequest.RequestUri.Authority + ":" + httpWebRequest.RequestUri.Port);
			string[] forwardCookieNames = ForwardCookieNames;
			foreach (string name in forwardCookieNames)
			{
				HttpCookie httpCookie = incomingRequest.Cookies[name];
				if (httpCookie != null)
				{
					if (httpWebRequest.CookieContainer == null)
					{
						httpWebRequest.CookieContainer = new CookieContainer();
					}
					Cookie cookie = new Cookie(httpCookie.Name, httpCookie.Value);
					if (!string.IsNullOrEmpty(httpCookie.Domain))
					{
						cookie.Domain = httpCookie.Domain;
					}
					if (!string.IsNullOrEmpty(httpCookie.Path))
					{
						cookie.Path = httpCookie.Path;
					}
					cookie.Expires = httpCookie.Expires;
					cookie.Secure = httpCookie.Secure;
					cookie.HttpOnly = httpCookie.HttpOnly;
					httpWebRequest.CookieContainer.Add(uri, cookie);
				}
			}
		}
		string[] allKeys = incomingRequest.Headers.AllKeys;
		foreach (string headerName in allKeys)
		{
			if (!WebHeaderCollection.IsRestricted(headerName) && (headerName.StartsWith("X-OWA", StringComparison.OrdinalIgnoreCase) || Array.Exists(CacheRequestHeaders, (string s) => s.Equals(headerName, StringComparison.OrdinalIgnoreCase))) && !string.IsNullOrEmpty(incomingRequest.Headers[headerName]))
			{
				httpWebRequest.Headers[headerName] = incomingRequest.Headers[headerName];
			}
		}
		if (inputStream != null && ("POST".Equals(httpWebRequest.Method, StringComparison.OrdinalIgnoreCase) || "PUT".Equals(httpWebRequest.Method, StringComparison.OrdinalIgnoreCase) || "UPDATE".Equals(httpWebRequest.Method, StringComparison.OrdinalIgnoreCase)))
		{
			inputStream.CopyTo(httpWebRequest.GetRequestStream());
		}
		ULS.SendTraceTag(6394331u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Created webrequest with URL=[{0}], credentials=[{1}], realm=[{2}]", endpointUrl, httpWebRequest.Credentials.ToString(), realm);
		ULS.SendTraceTag(6394332u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Leaving OWAWebService.CreateHttpWebRequest");
		return httpWebRequest;
	}

	internal static HttpCookie ParseCookieFromSetCookieHeader(string chunk, string header)
	{
		if (string.IsNullOrWhiteSpace(chunk) || string.IsNullOrWhiteSpace(header))
		{
			return null;
		}
		HttpCookie httpCookie = null;
		Match match = cookieNameValueRegex.Match(chunk);
		checked
		{
			if (match.Captures.Count != 0 && match.Groups.Count == 3 && match.Groups[1] != null && match.Groups[2] != null)
			{
				string text = match.Groups[1].ToString();
				httpCookie = new HttpCookie(text, match.Groups[2].ToString());
				int num = header.IndexOf(text, StringComparison.OrdinalIgnoreCase) + text.Length;
				if (num < header.Length)
				{
					int i;
					for (i = num; i < header.Length && (!header[i].Equals(',') || i + 1 >= header.Length || char.IsWhiteSpace(header[i + 1])); i++)
					{
					}
					if (i == header.Length || header[i].Equals(','))
					{
						i--;
					}
					string cookieString = null;
					if (num <= i)
					{
						cookieString = header.Substring(num, i - num + 1);
					}
					ParseCookieDetailsFromCookieString(cookieString, httpCookie);
				}
			}
			return httpCookie;
		}
	}

	internal static void ParseCookieDetailsFromCookieString(string cookieString, HttpCookie cookie)
	{
		if (!string.IsNullOrEmpty(cookieString) && cookie != null)
		{
			if (!cookieString[checked(cookieString.Length - 1)].Equals(';'))
			{
				cookieString += ";";
			}
			Match match = null;
			match = cookieExpiresRegex.Match(cookieString);
			if (match.Captures.Count != 0 && match.Groups.Count == 2 && match.Groups[1] != null && DateTime.TryParse(match.Groups[1].ToString(), CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
			{
				cookie.Expires = result;
			}
			string text = cookieString.ToUpperInvariant();
			if (text.Contains("SECURE;"))
			{
				cookie.Secure = true;
			}
			if (text.Contains("HTTPONLY;"))
			{
				cookie.HttpOnly = true;
			}
		}
	}

	private static string xDEBUG_EndpointUrl(string endpointUrl)
	{
		if (endpointUrl.Contains("tiger@microsoft.com"))
		{
			ULS.SendTraceTag(6394333u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "xDEBUG_EndpointUrl: tiger@microsoft.com");
			return "http://localhost:65000/tiger.jpg";
		}
		if (endpointUrl.Contains("text@microsoft.com"))
		{
			ULS.SendTraceTag(6394334u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "xDEBUG_EndpointUrl: text@microsoft.com");
			return "http://localhost:65000/test.txt";
		}
		ULS.SendTraceTag(6394335u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "xDEBUG_EndpointUrl: return as is, no debug");
		return endpointUrl;
	}

	private static string AutodiscoverExchangeHostUrl(string email)
	{
		using SPMonitoredScope scope = new SPMonitoredScope("OWAWebService: AutodiscoverExchangeHostUrl", 30000u, new SPExecutionTimeCounter());
		string result = string.Empty;
		if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.Site != null)
		{
			Uri ewsUrl = ExchangeUtility.GetEwsUrl(SPContext.Current.Web.Site.WebApplication, email);
			if (ewsUrl != null)
			{
				ULS.SendTraceTag(6394336u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAWebService.AutodiscoverExchangeHostUrl(), GetEWSUrl returned the following URL {0}, execution time = {1}", ewsUrl.ToString(), GetExecutionTime(scope));
				result = ewsUrl.Scheme + Uri.SchemeDelimiter + ewsUrl.Host;
			}
			else
			{
				ULS.SendTraceTag(6394337u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAWebService.AutodiscoverExchangeHostUrl(), Failed to autodiscover, GetEWSUrl returned an empty URL, execution time = {0} ", GetExecutionTime(scope));
			}
		}
		else
		{
			ULS.SendTraceTag(6394338u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "OWAWebService.AutodiscoverExchangeHostUrl(), At least one of the following is null: SPContext.Current, SPContext.Current.Web, SPContext.Current.Web.Site. Execution time = {0}", GetExecutionTime(scope));
		}
		return result;
	}

	private static string GetExchangeHostUrl(string email)
	{
		return Microsoft.Office.Server.UserProfiles.ExchangeHostsCache.GetExchangeHost(email);
	}

	private static void SaveExchangeHostUrl(string email, string exchangeHostUrl)
	{
		Microsoft.Office.Server.UserProfiles.ExchangeHostsCache.Put(email, exchangeHostUrl);
	}

	private static bool RemoveExchangeHostUrl(string email)
	{
		return Microsoft.Office.Server.UserProfiles.ExchangeHostsCache.Remove(email);
	}

	internal static double GetExecutionTime(SPMonitoredScope scope)
	{
		double result = 0.0;
		try
		{
			SPExecutionTimeCounter monitor = scope.GetMonitor<SPExecutionTimeCounter>();
			if (monitor != null)
			{
				result = monitor.ElapsedTime.TotalMilliseconds;
			}
		}
		catch
		{
		}
		return result;
	}

	private static void GetRequestContext(HttpRequest request, out string hostname, out string absolutePath, out string requestDigest)
	{
		hostname = string.Empty;
		absolutePath = string.Empty;
		requestDigest = string.Empty;
		try
		{
			if (request == null)
			{
				return;
			}
			if (request.UrlReferrer != null)
			{
				if (!string.IsNullOrEmpty(request.UrlReferrer.AbsolutePath))
				{
					absolutePath = request.UrlReferrer.AbsolutePath;
				}
				if (!string.IsNullOrEmpty(request.UrlReferrer.Host))
				{
					hostname = request.UrlReferrer.Host;
				}
			}
			if (request.Headers != null)
			{
				requestDigest = request.Headers["X-RequestDigest"];
			}
		}
		catch
		{
		}
	}
}
