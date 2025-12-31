using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

namespace Microsoft.SharePoint.Client.Idcrl;

internal class IdcrlAuth
{
	private class UserRealmInfo
	{
		public string STSAuthUrl { get; set; }

		public bool IsFederated { get; set; }
	}

	private class FederationProviderInfo
	{
		public string UserRealmServiceUrl { get; set; }

		public string SecurityTokenServiceUrl { get; set; }

		public string FederationTokenIssuer { get; set; }
	}

	private class FederationProviderInfoCacheEntry
	{
		public FederationProviderInfo Value;

		public DateTime Expires;
	}

	private class FederationProviderInfoCache
	{
		private const int CacheLifetimeMinutes = 30;

		private object m_lock = new object();

		private Dictionary<string, FederationProviderInfoCacheEntry> m_cache = new Dictionary<string, FederationProviderInfoCacheEntry>(StringComparer.OrdinalIgnoreCase);

		public bool TryGetValue(string domainname, out FederationProviderInfo value)
		{
			lock (m_lock)
			{
				if (m_cache.TryGetValue(domainname, out var value2) && value2.Expires > DateTime.UtcNow)
				{
					value = value2.Value;
					return true;
				}
			}
			value = null;
			return false;
		}

		public void Put(string domainname, FederationProviderInfo value)
		{
			lock (m_lock)
			{
				m_cache[domainname] = new FederationProviderInfoCacheEntry
				{
					Value = value,
					Expires = DateTime.UtcNow.AddMinutes(30.0)
				};
			}
		}
	}

	private IdcrlEnvironment m_env;

	private string m_userRealmServiceUrl;

	private string m_securityTokenServiceUrl;

	private string m_federationTokenIssuer;

	private Func<WebRequestEventArgs, Task> m_executingWebRequestAsyncHandler;

	private static Dictionary<string, int> s_partnerSoapErrorMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
	{
		{ "InvalidRequest", -2147186474 },
		{ "FailedAuthentication", -2147186446 },
		{ "RequestFailed", -2147186473 },
		{ "InvalidSecurityToken", -2147186472 },
		{ "AuthenticationBadElements", -2147186471 },
		{ "BadRequest", -2147186470 },
		{ "ExpiredData", -2147186469 },
		{ "InvalidTimeRange", -2147186468 },
		{ "InvalidScope", -2147186467 },
		{ "RenewNeeded", -2147186466 },
		{ "UnableToRenew", -2147186465 }
	};

	private static FederationProviderInfoCache s_FederationProviderInfoCache = new FederationProviderInfoCache();

	private string UserRealmServiceUrl => m_userRealmServiceUrl;

	private string ServiceTokenUrl => m_securityTokenServiceUrl;

	private string FederationTokenIssuer => m_federationTokenIssuer;

	public IdcrlAuth(IdcrlEnvironment env, Func<WebRequestEventArgs, Task> executingWebRequestAsyncHandler)
	{
		m_env = env;
		ClientULS.SendTraceTag(3454918u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "IDCRL Environment {0}", env);
		if (m_env == IdcrlEnvironment.Production)
		{
			m_userRealmServiceUrl = "https://login.microsoftonline.com/GetUserRealm.srf";
			m_securityTokenServiceUrl = "https://login.microsoftonline.com/rst2.srf";
			m_federationTokenIssuer = "urn:federation:MicrosoftOnline";
		}
		else
		{
			m_userRealmServiceUrl = "https://login.microsoftonline-int.com/GetUserRealm.srf";
			m_securityTokenServiceUrl = "https://login.microsoftonline-int.com/rst2.srf";
			m_federationTokenIssuer = "urn:federation:MicrosoftOnline-int";
		}
		m_executingWebRequestAsyncHandler = executingWebRequestAsyncHandler;
	}

	public async Task<string> GetServiceToken(string username, string password, string serviceTarget, string servicePolicy)
	{
		if (string.IsNullOrEmpty(username))
		{
			throw new ArgumentNullException("username");
		}
		if (string.IsNullOrEmpty(password))
		{
			throw new ArgumentNullException("password");
		}
		if (string.IsNullOrEmpty(serviceTarget))
		{
			throw new ArgumentNullException("serviceTarget");
		}
		await InitFederationProviderInfoForUser(username).ConfigureAwait(continueOnCapturedContext: false);
		UserRealmInfo userRealmInfo = await GetUserRealm(username).ConfigureAwait(continueOnCapturedContext: false);
		if (userRealmInfo.IsFederated)
		{
			return await GetServiceToken(await GetPartnerTicketFromAdfs(userRealmInfo.STSAuthUrl, username, password).ConfigureAwait(continueOnCapturedContext: false), serviceTarget, servicePolicy).ConfigureAwait(continueOnCapturedContext: false);
		}
		string security = BuildWsSecurityUsingUsernamePassword(username, password);
		return await GetServiceToken(security, serviceTarget, servicePolicy).ConfigureAwait(continueOnCapturedContext: false);
	}

	private async Task<UserRealmInfo> GetUserRealm(string login)
	{
		if (string.IsNullOrWhiteSpace(login))
		{
			throw new ArgumentNullException("login");
		}
		string url = UserRealmServiceUrl;
		string text = string.Format(CultureInfo.InvariantCulture, "login={0}&xml=1", new object[1] { Uri.EscapeDataString(login) });
		XDocument xdoc = await DoPost(url, "application/x-www-form-urlencoded", text, null).ConfigureAwait(continueOnCapturedContext: false);
		XAttribute attr = xdoc.Root.Attribute("Success");
		if (attr == null || string.Compare(attr.Value, "true", StringComparison.OrdinalIgnoreCase) != 0)
		{
			ClientULS.SendTraceTag(3454919u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Failed to get user's realm for user {0}", login);
			throw CreateIdcrlException(-2147186539);
		}
		XElement elem = xdoc.Root.Element("NameSpaceType");
		if (elem == null)
		{
			ClientULS.SendTraceTag(3454920u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "There is no NameSpaceType element in the response when get user realm for user {0}", login);
			throw CreateIdcrlException(-2147186539);
		}
		if (string.Compare(elem.Value, "Federated", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(elem.Value, "Managed", StringComparison.OrdinalIgnoreCase) != 0)
		{
			ClientULS.SendTraceTag(3454921u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Unknown namespace type for user {0}", login);
			throw CreateIdcrlException(-2147186539);
		}
		UserRealmInfo ret = new UserRealmInfo
		{
			IsFederated = (0 == string.Compare(elem.Value, "Federated", StringComparison.OrdinalIgnoreCase))
		};
		elem = xdoc.Root.Element("STSAuthURL");
		if (elem != null)
		{
			ret.STSAuthUrl = elem.Value;
		}
		if (ret.IsFederated && string.IsNullOrEmpty(ret.STSAuthUrl))
		{
			ClientULS.SendTraceTag(3454922u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "User {0} is a federated account, but there is no STSAuthUrl for the user.", login);
			throw CreateIdcrlException(-2147186539);
		}
		ClientULS.SendTraceTag(3454923u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "User={0}, IsFederated={1}, STSAuthUrl={2}", login, ret.IsFederated, ret.STSAuthUrl);
		return ret;
	}

	private async Task<string> GetPartnerTicketFromAdfs(string adfsUrl, string username, string password)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n<s:Envelope xmlns:s=\"http://www.w3.org/2003/05/soap-envelope\" xmlns:wsse=\"http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd\" xmlns:saml=\"urn:oasis:names:tc:SAML:1.0:assertion\" xmlns:wsp=\"http://schemas.xmlsoap.org/ws/2004/09/policy\" xmlns:wsu=\"http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd\" xmlns:wsa=\"http://www.w3.org/2005/08/addressing\" xmlns:wssc=\"http://schemas.xmlsoap.org/ws/2005/02/sc\" xmlns:wst=\"http://schemas.xmlsoap.org/ws/2005/02/trust\">\r\n    <s:Header>\r\n        <wsa:Action s:mustUnderstand=\"1\">http://schemas.xmlsoap.org/ws/2005/02/trust/RST/Issue</wsa:Action>\r\n        <wsa:To s:mustUnderstand=\"1\">{0}</wsa:To>\r\n        <wsa:MessageID>{1}</wsa:MessageID>\r\n        <ps:AuthInfo xmlns:ps=\"http://schemas.microsoft.com/Passport/SoapServices/PPCRL\" Id=\"PPAuthInfo\">\r\n            <ps:HostingApp>Managed IDCRL</ps:HostingApp>\r\n            <ps:BinaryVersion>6</ps:BinaryVersion>\r\n            <ps:UIVersion>1</ps:UIVersion>\r\n            <ps:Cookies></ps:Cookies>\r\n            <ps:RequestParams>AQAAAAIAAABsYwQAAAAxMDMz</ps:RequestParams>\r\n        </ps:AuthInfo>\r\n        <wsse:Security>\r\n            <wsse:UsernameToken wsu:Id=\"user\">\r\n                <wsse:Username>{2}</wsse:Username>\r\n                <wsse:Password>{3}</wsse:Password>\r\n            </wsse:UsernameToken>\r\n            <wsu:Timestamp Id=\"Timestamp\">\r\n                <wsu:Created>{4}</wsu:Created>\r\n                <wsu:Expires>{5}</wsu:Expires>\r\n            </wsu:Timestamp>\r\n        </wsse:Security>\r\n    </s:Header>\r\n    <s:Body>\r\n        <wst:RequestSecurityToken Id=\"RST0\">\r\n            <wst:RequestType>http://schemas.xmlsoap.org/ws/2005/02/trust/Issue</wst:RequestType>\r\n            <wsp:AppliesTo>\r\n                <wsa:EndpointReference>\r\n                    <wsa:Address>{6}</wsa:Address>\r\n                </wsa:EndpointReference>\r\n            </wsp:AppliesTo>\r\n            <wst:KeyType>http://schemas.xmlsoap.org/ws/2005/05/identity/NoProofKey</wst:KeyType>\r\n        </wst:RequestSecurityToken>\r\n    </s:Body>\r\n</s:Envelope>", IdcrlUtility.XmlValueEncode(adfsUrl), Guid.NewGuid().ToString(), IdcrlUtility.XmlValueEncode(username), IdcrlUtility.XmlValueEncode(password), DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture), DateTime.UtcNow.AddMinutes(10.0).ToString("o", CultureInfo.InvariantCulture), FederationTokenIssuer);
		XDocument xdoc = await DoPost(adfsUrl, "application/soap+xml; charset=utf-8", text, HandleWebException).ConfigureAwait(continueOnCapturedContext: false);
		Exception soapEx = GetSoapException(xdoc);
		if (soapEx != null)
		{
			ClientULS.SendTraceTag(3454924u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "SOAP error from {0}. Exception={1}", adfsUrl, soapEx);
			throw soapEx;
		}
		XElement elem = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://schemas.xmlsoap.org/ws/2005/02/trust}RequestSecurityTokenResponse", "{http://schemas.xmlsoap.org/ws/2005/02/trust}RequestedSecurityToken", "{urn:oasis:names:tc:SAML:1.0:assertion}Assertion");
		if (elem == null)
		{
			ClientULS.SendTraceTag(3454925u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot get security assertion for user {0} from {1}", username, adfsUrl);
			throw CreateIdcrlException(-2147186451);
		}
		return elem.ToString(SaveOptions.DisableFormatting | SaveOptions.OmitDuplicateNamespaces);
	}

	private async Task<string> GetServiceToken(string securityXml, string serviceTarget, string servicePolicy)
	{
		string url = ServiceTokenUrl;
		string policyFragment = string.Empty;
		if (!string.IsNullOrEmpty(servicePolicy))
		{
			policyFragment = string.Format(CultureInfo.InvariantCulture, "<wsp:PolicyReference URI=\"{0}\"></wsp:PolicyReference>", new object[1] { servicePolicy });
		}
		string text = string.Format(CultureInfo.InvariantCulture, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\r\n<S:Envelope xmlns:S=\"http://www.w3.org/2003/05/soap-envelope\" xmlns:wsse=\"http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd\" xmlns:wsp=\"http://schemas.xmlsoap.org/ws/2004/09/policy\" xmlns:wsu=\"http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd\" xmlns:wsa=\"http://www.w3.org/2005/08/addressing\" xmlns:wst=\"http://schemas.xmlsoap.org/ws/2005/02/trust\">\r\n  <S:Header>\r\n    <wsa:Action S:mustUnderstand=\"1\">http://schemas.xmlsoap.org/ws/2005/02/trust/RST/Issue</wsa:Action>\r\n    <wsa:To S:mustUnderstand=\"1\">{0}</wsa:To>\r\n    <ps:AuthInfo xmlns:ps=\"http://schemas.microsoft.com/LiveID/SoapServices/v1\" Id=\"PPAuthInfo\">\r\n      <ps:BinaryVersion>5</ps:BinaryVersion>\r\n      <ps:HostingApp>Managed IDCRL</ps:HostingApp>\r\n    </ps:AuthInfo>\r\n    <wsse:Security>{1}</wsse:Security>\r\n  </S:Header>\r\n  <S:Body>\r\n    <wst:RequestSecurityToken xmlns:wst=\"http://schemas.xmlsoap.org/ws/2005/02/trust\" Id=\"RST0\">\r\n      <wst:RequestType>http://schemas.xmlsoap.org/ws/2005/02/trust/Issue</wst:RequestType>\r\n      <wsp:AppliesTo>\r\n        <wsa:EndpointReference>\r\n          <wsa:Address>{2}</wsa:Address>\r\n        </wsa:EndpointReference>\r\n      </wsp:AppliesTo>\r\n      {3}\r\n    </wst:RequestSecurityToken>\r\n  </S:Body>\r\n</S:Envelope>\r\n", IdcrlUtility.XmlValueEncode(url), securityXml, IdcrlUtility.XmlValueEncode(serviceTarget), policyFragment);
		XDocument xdoc = await DoPost(url, "application/soap+xml; charset=utf-8", text, HandleWebException).ConfigureAwait(continueOnCapturedContext: false);
		Exception soapEx = GetSoapException(xdoc);
		if (soapEx != null)
		{
			ClientULS.SendTraceTag(3454926u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Soap error from {0}. Exception={1}", url, soapEx);
			throw soapEx;
		}
		XElement elem = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://schemas.xmlsoap.org/ws/2005/02/trust}RequestSecurityTokenResponse", "{http://schemas.xmlsoap.org/ws/2005/02/trust}RequestedSecurityToken", "{http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd}BinarySecurityToken");
		if (elem == null)
		{
			ClientULS.SendTraceTag(3454927u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot get binary security token for from {0}", url);
			throw CreateIdcrlException(-2147186656);
		}
		return elem.Value;
	}

	private string BuildWsSecurityUsingUsernamePassword(string username, string password)
	{
		DateTime utcNow = DateTime.UtcNow;
		return string.Format(CultureInfo.InvariantCulture, "\r\n            <wsse:UsernameToken wsu:Id=\"user\">\r\n                <wsse:Username>{0}</wsse:Username>\r\n                <wsse:Password>{1}</wsse:Password>\r\n            </wsse:UsernameToken>\r\n            <wsu:Timestamp Id=\"Timestamp\">\r\n                <wsu:Created>{2}</wsu:Created>\r\n                <wsu:Expires>{3}</wsu:Expires>\r\n            </wsu:Timestamp>\r\n", IdcrlUtility.XmlValueEncode(username), IdcrlUtility.XmlValueEncode(password), utcNow.ToString("o", CultureInfo.InvariantCulture), utcNow.AddDays(1.0).ToString("o", CultureInfo.InvariantCulture));
	}

	private async Task<XDocument> DoPost(string url, string contentType, string body, Func<WebException, Exception> webExceptionHandler)
	{
		HttpWebRequest request = (HttpWebRequest)WebRequest.Create(url);
		request.Method = "POST";
		request.ContentType = contentType;
		ClientULS.SendTraceTag(3454928u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Sending POST request to {0}", url);
		if (m_executingWebRequestAsyncHandler != null)
		{
			Task executingWebRequestTask = m_executingWebRequestAsyncHandler(new WebRequestEventArgs(request));
			if (executingWebRequestTask != null)
			{
				await executingWebRequestTask.ConfigureAwait(continueOnCapturedContext: false);
			}
		}
		Task<Stream> requestStreamTask = Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetRequestStream, (Func<IAsyncResult, Stream>)request.EndGetRequestStream, (object)null);
		using (Stream requestStream = await requestStreamTask.ConfigureAwait(continueOnCapturedContext: false))
		{
			if (body != null)
			{
				byte[] bytes = Encoding.UTF8.GetBytes(body);
				requestStream.Write(bytes, 0, bytes.Length);
			}
		}
		try
		{
			Task<WebResponse> responseTask = Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetResponse, (Func<IAsyncResult, WebResponse>)request.EndGetResponse, (object)null);
			HttpWebResponse httpWebResponse = (await responseTask.ConfigureAwait(continueOnCapturedContext: false)) as HttpWebResponse;
			HttpWebResponse response = httpWebResponse;
			if (response == null)
			{
				ClientULS.SendTraceTag(3454929u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Unexpected response for POST request to {0}", url);
				throw new InvalidOperationException();
			}
			using (response)
			{
				using TextReader textReader = new StreamReader(response.GetResponseStream());
				string text = textReader.ReadToEnd();
				ClientULS.SendTraceTag(3454930u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "URL={0}, StatusCode={1}, ResponseText={2}", url, (int)response.StatusCode, text);
				using XmlReader reader = XmlReader.Create(new StringReader(text));
				return XDocument.Load(reader);
			}
		}
		catch (WebException ex)
		{
			ClientULS.SendTraceTag(3454931u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "URL={0}, WebException={1}", url, ex);
			if (webExceptionHandler == null)
			{
				throw;
			}
			Exception ex2 = webExceptionHandler(ex);
			if (ex2 == null)
			{
				throw;
			}
			throw ex2;
		}
	}

	private static Exception HandleWebException(WebException webException)
	{
		if (webException.Response is HttpWebResponse { ContentType: not null } httpWebResponse && httpWebResponse.ContentType.IndexOf("application/soap+xml", StringComparison.OrdinalIgnoreCase) >= 0)
		{
			try
			{
				using TextReader textReader = new StreamReader(httpWebResponse.GetResponseStream());
				string text = textReader.ReadToEnd();
				ClientULS.SendTraceTag(3454932u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "StatusCode={0}, ResponseText={1}", (int)httpWebResponse.StatusCode, text);
				using XmlReader reader = XmlReader.Create(new StringReader(text));
				XDocument xdoc = XDocument.Load(reader);
				return GetSoapException(xdoc);
			}
			catch (XmlException ex)
			{
				ClientULS.SendTraceTag(3454933u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Error when read error response. Exception={0}", ex);
			}
			catch (IOException ex2)
			{
				ClientULS.SendTraceTag(3454934u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Error when read error response. Exception={0}", ex2);
			}
		}
		return null;
	}

	private static Exception GetSoapException(XDocument xdoc)
	{
		XElement elementAtPath = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://www.w3.org/2003/05/soap-envelope}Fault");
		if (elementAtPath == null)
		{
			return null;
		}
		XElement elementAtPath2 = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://www.w3.org/2003/05/soap-envelope}Fault", "{http://www.w3.org/2003/05/soap-envelope}Code", "{http://www.w3.org/2003/05/soap-envelope}Subcode", "{http://www.w3.org/2003/05/soap-envelope}Value");
		XElement elementAtPath3 = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://www.w3.org/2003/05/soap-envelope}Fault", "{http://www.w3.org/2003/05/soap-envelope}Detail", "{http://schemas.microsoft.com/Passport/SoapServices/SOAPFault}error", "{http://schemas.microsoft.com/Passport/SoapServices/SOAPFault}value");
		XElement elementAtPath4 = IdcrlUtility.GetElementAtPath(xdoc.Root, "{http://www.w3.org/2003/05/soap-envelope}Body", "{http://www.w3.org/2003/05/soap-envelope}Fault", "{http://www.w3.org/2003/05/soap-envelope}Detail", "{http://schemas.microsoft.com/Passport/SoapServices/SOAPFault}error", "{http://schemas.microsoft.com/Passport/SoapServices/SOAPFault}internalerror", "{http://schemas.microsoft.com/Passport/SoapServices/SOAPFault}text");
		string text = null;
		if (elementAtPath2 != null)
		{
			text = elementAtPath2.Value;
			int num = text.IndexOf(':');
			if (num >= 0)
			{
				text = text.Substring(num + 1);
			}
		}
		string text2 = null;
		if (elementAtPath3 != null)
		{
			text2 = elementAtPath3.Value;
		}
		string text3 = null;
		if (elementAtPath4 != null)
		{
			text3 = elementAtPath4.Value;
		}
		ClientULS.SendTraceTag(3454935u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "PassportErrorCode={0}, PassportDetailCode={1}, PassportErrorText={2}", text, text2, text3);
		int num2;
		long result;
		if (string.IsNullOrEmpty(text2))
		{
			num2 = MapPartnerSoapFault(text);
		}
		else if ((text2.StartsWith("0x", StringComparison.OrdinalIgnoreCase) && long.TryParse(text2.Substring(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out result)) || long.TryParse(text2, NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
		{
			num2 = (int)result;
			if (string.Compare(text, "FailedAuthentication", StringComparison.OrdinalIgnoreCase) == 0)
			{
				num2 = ((num2 == -2147186639) ? num2 : (-2147186655));
			}
		}
		else
		{
			num2 = -2147186656;
		}
		return CreateIdcrlException(num2);
	}

	private static int MapPartnerSoapFault(string code)
	{
		if (s_partnerSoapErrorMap.TryGetValue(code, out var value))
		{
			return value;
		}
		return -2147186451;
	}

	private static Exception CreateIdcrlException(int hr)
	{
		if (!IdcrlErrorCodes.TryGetErrorStringId(hr, out var stringId))
		{
			stringId = "PPCRL_REQUEST_E_UNKNOWN";
		}
		return new IdcrlException(Resources.GetString(stringId), hr);
	}

	private async Task InitFederationProviderInfoForUser(string username)
	{
		int index = username.IndexOf('@');
		if (index < 0 || index == username.Length - 1)
		{
			throw ClientUtility.CreateArgumentException("username");
		}
		string domainname = username.Substring(index + 1);
		FederationProviderInfo providerInfo = await GetFederationProviderInfo(domainname);
		if (providerInfo != null)
		{
			m_userRealmServiceUrl = providerInfo.UserRealmServiceUrl;
			m_securityTokenServiceUrl = providerInfo.SecurityTokenServiceUrl;
			m_federationTokenIssuer = providerInfo.FederationTokenIssuer;
		}
		ClientULS.SendTraceTag(3454936u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "UserName={0}, UserRealmServiceUrl={1}, SecurityTokenServiceUrl={1}, FederationTokenIssuer={2}", username, m_userRealmServiceUrl, m_securityTokenServiceUrl, m_federationTokenIssuer);
	}

	private async Task<FederationProviderInfo> GetFederationProviderInfo(string domainname)
	{
		if (s_FederationProviderInfoCache.TryGetValue(domainname, out var ret))
		{
			ClientULS.SendTraceTag(3454937u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Get federation provider information for {0} from cache. UserRealmServiceUrl={1}, SecurityTokenServiceUrl={2}, FederationTokenIssuer={3}", domainname, ret?.UserRealmServiceUrl, ret?.SecurityTokenServiceUrl, ret?.FederationTokenIssuer);
			return ret;
		}
		ret = await RequestFederationProviderInfo(domainname);
		s_FederationProviderInfoCache.Put(domainname, ret);
		ClientULS.SendTraceTag(3454938u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Get federation provider information for {0} and put it in cache. UserRealmServcieUrl={1}, SecurityTokenServiceUrl={2}, FederationTokenIssuer={3}", domainname, ret?.UserRealmServiceUrl, ret?.SecurityTokenServiceUrl, ret?.FederationTokenIssuer);
		return ret;
	}

	private async Task<FederationProviderInfo> RequestFederationProviderInfo(string domainname)
	{
		while (true)
		{
			int num;
			int index = (num = domainname.IndexOf('.'));
			if (num <= 0)
			{
				break;
			}
			string url = string.Format(CultureInfo.InvariantCulture, IdcrlMessageConstants.FPUrlFullUrlFormat, new object[1] { domainname });
			try
			{
				string fpDomainName = ParseFPDomainName(await DoGet(url).ConfigureAwait(continueOnCapturedContext: false));
				url = string.Format(CultureInfo.InvariantCulture, IdcrlMessageConstants.FPListFullUrlFormat, new object[1] { domainname });
				return ParseFederationProviderInfo(await DoGet(url).ConfigureAwait(continueOnCapturedContext: false), fpDomainName);
			}
			catch (WebException ex)
			{
				ClientULS.SendTraceTag(3454939u, ClientTraceCategory.Authentication, ClientTraceLevel.Medium, "Exception when request {0}. Exception={1}", url, ex);
			}
			domainname = domainname.Substring(index + 1);
		}
		return null;
	}

	private static string ParseFPDomainName(XDocument xdoc)
	{
		XElement elementAtPath = IdcrlUtility.GetElementAtPath(xdoc.Root, "FPDOMAINNAME");
		if (elementAtPath == null)
		{
			ClientULS.SendTraceTag(3454940u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot find FPDOMAINNAME element");
			throw CreateIdcrlException(-2147186646);
		}
		return elementAtPath.Value;
	}

	private static FederationProviderInfo ParseFederationProviderInfo(XDocument xdoc, string fpDomainName)
	{
		foreach (XElement item in xdoc.Root.Elements("FP"))
		{
			if (item.Attribute("DomainName") != null && string.Equals(item.Attribute("DomainName").Value, fpDomainName, StringComparison.OrdinalIgnoreCase))
			{
				XElement elementAtPath = IdcrlUtility.GetElementAtPath(item, "URL", "GETUSERREALM");
				XElement elementAtPath2 = IdcrlUtility.GetElementAtPath(item, "URL", "RST2");
				XElement elementAtPath3 = IdcrlUtility.GetElementAtPath(item, "URL", "ENTITYID");
				if (elementAtPath == null || elementAtPath2 == null || elementAtPath3 == null)
				{
					ClientULS.SendTraceTag(3454941u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot get the user realm service url or security token service url for federation provider {0}", fpDomainName);
					throw CreateIdcrlException(-2147186646);
				}
				ClientULS.SendTraceTag(3454942u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Find federation provider information for federation provider domain name {0}. UserRealmServiceUrl={1}, SecurityTokenServiceUrl={2}, FederationTokenIssuer={3}", fpDomainName, elementAtPath.Value, elementAtPath2.Value, elementAtPath3.Value);
				FederationProviderInfo federationProviderInfo = new FederationProviderInfo();
				federationProviderInfo.UserRealmServiceUrl = elementAtPath.Value;
				federationProviderInfo.SecurityTokenServiceUrl = elementAtPath2.Value;
				federationProviderInfo.FederationTokenIssuer = elementAtPath3.Value;
				return federationProviderInfo;
			}
		}
		ClientULS.SendTraceTag(3454943u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Cannot find federation provider information for federation domain {0}", fpDomainName);
		throw CreateIdcrlException(-2147186646);
	}

	private async Task<XDocument> DoGet(string url)
	{
		HttpWebRequest request = (HttpWebRequest)WebRequest.Create(url);
		request.Method = "GET";
		ClientULS.SendTraceTag(3454944u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "Sending GET request to {0}", url);
		if (m_executingWebRequestAsyncHandler != null)
		{
			Task executingWebRequestTask = m_executingWebRequestAsyncHandler(new WebRequestEventArgs(request));
			if (executingWebRequestTask != null)
			{
				await executingWebRequestTask.ConfigureAwait(continueOnCapturedContext: false);
			}
		}
		Task<WebResponse> responseTask = Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetResponse, (Func<IAsyncResult, WebResponse>)request.EndGetResponse, (object)null);
		HttpWebResponse httpWebResponse = (await responseTask.ConfigureAwait(continueOnCapturedContext: false)) as HttpWebResponse;
		HttpWebResponse response = httpWebResponse;
		if (response == null)
		{
			ClientULS.SendTraceTag(3454945u, ClientTraceCategory.Authentication, ClientTraceLevel.High, "Unexpected response for GET request to URL {0}", url);
			throw new InvalidOperationException();
		}
		using (response)
		{
			using TextReader textReader = new StreamReader(response.GetResponseStream());
			string text = textReader.ReadToEnd();
			ClientULS.SendTraceTag(3454946u, ClientTraceCategory.Authentication, ClientTraceLevel.Verbose, "StatusCode={0}, ResponseText={1}", (int)response.StatusCode, text);
			using XmlReader reader = XmlReader.Create(new StringReader(text));
			return XDocument.Load(reader);
		}
	}
}
