using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Xml;

namespace Microsoft.SharePoint.Client;

public class ClientContext : ClientRuntimeContext
{
	private const string GetUpdatedFormDigestInfoRequestBody = "<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n<soap:Envelope xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:soap=\"http://schemas.xmlsoap.org/soap/envelope/\">\r\n  <soap:Body>\r\n    <GetUpdatedFormDigestInformation xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\" />\r\n  </soap:Body>\r\n</soap:Envelope>";

	private Web m_web;

	private Site m_site;

	private RequestResources m_requestResources;

	private bool m_formDigestHandlingEnabled = true;

	private FormDigestInfo m_formDigestInfo;

	private static XmlNamespaceManager s_nsmgr;

	public Web Web
	{
		get
		{
			if (m_web == null)
			{
				RequestContext current = RequestContext.GetCurrent(this);
				m_web = current.Web;
			}
			return m_web;
		}
	}

	public Site Site
	{
		get
		{
			if (m_site == null)
			{
				RequestContext current = RequestContext.GetCurrent(this);
				m_site = current.Site;
			}
			return m_site;
		}
	}

	public RequestResources RequestResources
	{
		get
		{
			if (m_requestResources == null)
			{
				m_requestResources = new RequestResources();
			}
			return m_requestResources;
		}
	}

	private string RequestResourceHeaderValue
	{
		get
		{
			if (m_requestResources == null)
			{
				return null;
			}
			return m_requestResources.ToHttpHeaderValue();
		}
	}

	public bool FormDigestHandlingEnabled
	{
		get
		{
			return m_formDigestHandlingEnabled;
		}
		set
		{
			m_formDigestHandlingEnabled = value;
		}
	}

	public Version ServerVersion => base.ServerLibraryVersion;

	private static XmlNamespaceManager NamespaceManager
	{
		get
		{
			if (s_nsmgr == null)
			{
				XmlNameTable nameTable = new NameTable();
				XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(nameTable);
				xmlNamespaceManager.AddNamespace("soap", "http://schemas.xmlsoap.org/soap/envelope/");
				xmlNamespaceManager.AddNamespace("spsoap", "http://schemas.microsoft.com/sharepoint/soap/");
				s_nsmgr = xmlNamespaceManager;
			}
			return s_nsmgr;
		}
	}

	public ClientContext(string webFullUrl)
		: base(webFullUrl)
	{
	}

	public ClientContext(Uri webFullUrl)
		: base((webFullUrl == null) ? null : webFullUrl.ToString())
	{
	}

	public FormDigestInfo GetFormDigestDirect()
	{
		return GetFormDigestInfoPrivate();
	}

	private string GetValueFromResponse(string response, string beginTag, string endTag)
	{
		int num = response.IndexOf(beginTag);
		if (num < 0)
		{
			return null;
		}
		num += beginTag.Length;
		int num2 = response.IndexOf(endTag);
		if (num2 < 0)
		{
			return null;
		}
		if (num > num2)
		{
			return null;
		}
		return response.Substring(num, num2 - num);
	}

	private string GetSitesAsmxUrl()
	{
		string text = base.Url;
		if (!text.EndsWith("/"))
		{
			text += "/";
		}
		return text + "_vti_bin/sites.asmx";
	}

	private void BuildGetUpdatedFormDigestInfoRequestBody(Stream requestStream)
	{
		TextWriter textWriter = new StreamWriter(requestStream, Encoding.UTF8);
		textWriter.Write("<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n<soap:Envelope xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:soap=\"http://schemas.xmlsoap.org/soap/envelope/\">\r\n  <soap:Body>\r\n    <GetUpdatedFormDigestInformation xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\" />\r\n  </soap:Body>\r\n</soap:Envelope>");
		textWriter.Flush();
	}

	private FormDigestInfo ParseFormDigest(Stream responseStream)
	{
		TextReader textReader = new StreamReader(responseStream);
		string response = textReader.ReadToEnd();
		string valueFromResponse = GetValueFromResponse(response, "<DigestValue>", "</DigestValue>");
		string valueFromResponse2 = GetValueFromResponse(response, "<TimeoutSeconds>", "</TimeoutSeconds>");
		string valueFromResponse3 = GetValueFromResponse(response, "<SupportedSchemaVersions>", "</SupportedSchemaVersions>");
		if (valueFromResponse == null || valueFromResponse2 == null)
		{
			return null;
		}
		int num = int.Parse(valueFromResponse2, CultureInfo.InvariantCulture);
		Version version = null;
		if (valueFromResponse3 != null)
		{
			IEnumerable<Version> source = from str in valueFromResponse3.Split(',')
				select new Version(str);
			foreach (Version item in source.OrderBy((Version v) => v))
			{
				if (!(item > ClientSchemaVersions.CurrentVersion))
				{
					version = item;
					continue;
				}
				break;
			}
		}
		if (version == null)
		{
			version = ClientSchemaVersions.CurrentVersion;
		}
		FormDigestInfo formDigestInfo = new FormDigestInfo();
		formDigestInfo.DigestValue = valueFromResponse;
		formDigestInfo.Expiration = DateTime.UtcNow.AddSeconds((double)num * 0.75);
		formDigestInfo.RequestSchemaVersion = version;
		return formDigestInfo;
	}

	internal void FireExecutingWebRequestEventInternal(WebRequestEventArgs args)
	{
		OnExecutingWebRequest(args);
	}

	public override void ExecuteQuery()
	{
		string requestResourceHeaderValue = RequestResourceHeaderValue;
		if (!string.IsNullOrEmpty(requestResourceHeaderValue))
		{
			base.PendingRequest.RequestExecutor.RequestHeaders["X-SP-REQUESTRESOURCES"] = requestResourceHeaderValue;
		}
		if (FormDigestHandlingEnabled)
		{
			EnsureFormDigest();
			base.PendingRequest.RequestExecutor.RequestHeaders["X-RequestDigest"] = m_formDigestInfo.DigestValue;
			if (m_formDigestInfo.RequestSchemaVersion != null)
			{
				base.RequestSchemaVersion = m_formDigestInfo.RequestSchemaVersion;
			}
		}
		base.ExecuteQuery();
	}

	private string ExtractSoapError(WebException webEx)
	{
		try
		{
			if (webEx.Response is HttpWebResponse { StatusCode: HttpStatusCode.InternalServerError } httpWebResponse && httpWebResponse.ContentType.IndexOf("text/xml", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				using StreamReader reader = new StreamReader(httpWebResponse.GetResponseStream());
				XmlDocument xmlDocument = SPClientUtility.LoadXml(reader);
				XmlNode xmlNode = xmlDocument.SelectSingleNode("soap:Envelope/soap:Body/soap:Fault/detail/spsoap:errorstring", NamespaceManager);
				if (xmlNode != null)
				{
					return xmlNode.InnerText;
				}
			}
		}
		catch (Exception)
		{
		}
		return null;
	}

	private void EnsureFormDigest()
	{
		if (m_formDigestInfo == null || DateTime.UtcNow >= m_formDigestInfo.Expiration)
		{
			m_formDigestInfo = GetFormDigestInfoPrivate();
		}
	}

	private FormDigestInfo GetFormDigestInfoPrivate()
	{
		string sitesAsmxUrl = GetSitesAsmxUrl();
		WebRequestExecutor webRequestExecutor = base.WebRequestExecutorFactory.CreateWebRequestExecutor(this, sitesAsmxUrl);
		FireExecutingWebRequestEventInternal(new WebRequestEventArgs(webRequestExecutor));
		webRequestExecutor.RequestContentType = "text/xml";
		webRequestExecutor.RequestHeaders["SOAPAction"] = "http://schemas.microsoft.com/sharepoint/soap/GetUpdatedFormDigestInformation";
		if (base.AuthenticationMode == ClientAuthenticationMode.Default)
		{
			webRequestExecutor.RequestHeaders["X-RequestForceAuthentication"] = "true";
		}
		BuildGetUpdatedFormDigestInfoRequestBody(webRequestExecutor.GetRequestStream());
		webRequestExecutor.GetRequestStream().Close();
		try
		{
			webRequestExecutor.Execute();
		}
		catch (WebException webEx)
		{
			string text = ExtractSoapError(webEx);
			if (string.IsNullOrEmpty(text))
			{
				throw;
			}
			throw new ClientRequestException(Resources.GetString("CannotContactSiteWithDetails", base.Url, text));
		}
		if (webRequestExecutor.StatusCode != HttpStatusCode.OK || webRequestExecutor.ResponseContentType.IndexOf("text/xml", StringComparison.OrdinalIgnoreCase) < 0)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", base.Url));
		}
		FormDigestInfo formDigestInfo = ParseFormDigest(webRequestExecutor.GetResponseStream());
		if (formDigestInfo == null)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", base.Url));
		}
		return formDigestInfo;
	}
}
