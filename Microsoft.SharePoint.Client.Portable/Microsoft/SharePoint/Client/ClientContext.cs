using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

namespace Microsoft.SharePoint.Client;

public class ClientContext : ClientRuntimeContext
{
	private const string GetUpdatedFormDigestInfoRequestBody = "<?xml version=\"1.0\" encoding=\"utf-8\"?>\r\n<soap:Envelope xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:soap=\"http://schemas.xmlsoap.org/soap/envelope/\">\r\n  <soap:Body>\r\n    <GetUpdatedFormDigestInformation xmlns=\"http://schemas.microsoft.com/sharepoint/soap/\" />\r\n  </soap:Body>\r\n</soap:Envelope>";

	private Web m_web;

	private Site m_site;

	private RequestResources m_requestResources;

	private bool m_formDigestHandlingEnabled = true;

	private FormDigestInfo m_formDigestInfo;

	private static volatile bool s_addedScriptTypeAssembly;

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

	public ClientContext(string webFullUrl)
		: base(webFullUrl)
	{
	}

	public ClientContext(Uri webFullUrl)
		: base((webFullUrl == null) ? null : webFullUrl.ToString())
	{
	}

	public Task<FormDigestInfo> GetFormDigestAsync()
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

	internal Task FireExecutingWebRequestEventInternalAsync(WebRequestEventArgs args)
	{
		return OnExecutingWebRequestAsync(args);
	}

	internal void FireWebRequestErrorEventInternal(WebRequestErrorEventArgs args)
	{
		OnWebRequestError(args);
	}

	public override async Task ExecuteQueryAsync()
	{
		ClientRequest req = SetPendingRequestToBeExecuted();
		if (!s_addedScriptTypeAssembly)
		{
			Assembly currentAssembly = typeof(ClientContext).GetTypeInfo().Assembly;
			await ClientRuntimeContext.AddClientTypeAssemblyAsync(currentAssembly).ConfigureAwait(continueOnCapturedContext: false);
			s_addedScriptTypeAssembly = true;
		}
		if (FormDigestHandlingEnabled)
		{
			await EnsureFormDigest().ConfigureAwait(continueOnCapturedContext: false);
			req.WebRequest.Headers["X-RequestDigest"] = m_formDigestInfo.DigestValue;
			if (m_formDigestInfo.RequestSchemaVersion != null)
			{
				base.RequestSchemaVersion = m_formDigestInfo.RequestSchemaVersion;
			}
		}
		string requestResourceHeaderValue = RequestResourceHeaderValue;
		if (!string.IsNullOrEmpty(requestResourceHeaderValue))
		{
			req.WebRequest.Headers["X-SP-REQUESTRESOURCES"] = requestResourceHeaderValue;
		}
		Task task = ExecuteQueryAsync(req);
		await task.ConfigureAwait(continueOnCapturedContext: false);
	}

	private string ExtractSoapError(WebException webEx)
	{
		try
		{
			if (webEx.Response is HttpWebResponse { StatusCode: HttpStatusCode.InternalServerError } httpWebResponse && httpWebResponse.ContentType.IndexOf("text/xml", StringComparison.OrdinalIgnoreCase) >= 0)
			{
				using StreamReader input = new StreamReader(httpWebResponse.GetResponseStream());
				XmlReader reader = XmlReader.Create(input);
				XDocument xDocument = XDocument.Load(reader);
				XName name = XName.Get("errorstring", "http://schemas.microsoft.com/sharepoint/soap/");
				XElement xElement = xDocument.Descendants(name).FirstOrDefault();
				if (xElement != null)
				{
					return xElement.Value;
				}
			}
		}
		catch (Exception)
		{
		}
		return null;
	}

	private async Task EnsureFormDigest()
	{
		if (m_formDigestInfo == null || DateTime.UtcNow >= m_formDigestInfo.Expiration)
		{
			m_formDigestInfo = await GetFormDigestInfoPrivate().ConfigureAwait(continueOnCapturedContext: false);
		}
	}

	private async Task<FormDigestInfo> GetFormDigestInfoPrivate()
	{
		string url = GetSitesAsmxUrl();
		HttpWebRequest request = GetWebRequest(new Uri(url));
		await FireExecutingWebRequestEventInternalAsync(new WebRequestEventArgs(request)).ConfigureAwait(continueOnCapturedContext: false);
		request.ContentType = "text/xml";
		request.Method = "POST";
		request.Headers["SOAPAction"] = "http://schemas.microsoft.com/sharepoint/soap/GetUpdatedFormDigestInformation";
		Stream requestStream = await Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetRequestStream, (Func<IAsyncResult, Stream>)request.EndGetRequestStream, (object)null).ConfigureAwait(continueOnCapturedContext: false);
		BuildGetUpdatedFormDigestInfoRequestBody(requestStream);
		requestStream.Dispose();
		HttpWebResponse response;
		try
		{
			response = (await Task.Factory.FromAsync((Func<AsyncCallback, object, IAsyncResult>)request.BeginGetResponse, (Func<IAsyncResult, WebResponse>)request.EndGetResponse, (object)null).ConfigureAwait(continueOnCapturedContext: false)) as HttpWebResponse;
		}
		catch (WebException ex)
		{
			FireWebRequestErrorEventInternal(new WebRequestErrorEventArgs(request, ex));
			string text = ExtractSoapError(ex);
			if (string.IsNullOrEmpty(text))
			{
				throw;
			}
			throw new ClientRequestException(Resources.GetString("CannotContactSiteWithDetails", base.Url, text));
		}
		if (response.StatusCode != HttpStatusCode.OK || response.ContentType.IndexOf("text/xml", StringComparison.OrdinalIgnoreCase) < 0)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", base.Url));
		}
		FormDigestInfo formDigestInfo = ParseFormDigest(response.GetResponseStream());
		if (formDigestInfo == null)
		{
			throw new ClientRequestException(Resources.GetString("CannotContactSite", base.Url));
		}
		return formDigestInfo;
	}
}
