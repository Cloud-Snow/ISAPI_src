using System;
using System.IO;
using System.Net;
using System.Web;

namespace Microsoft.SharePoint.Client;

public sealed class RequestForwarder
{
	private const string KEY_Url = "MS.SP.url";

	private const int BufferLen = 256;

	private HttpContext m_context;

	private ExternalApplicationRequestToken m_requestToken;

	private HttpWebRequest m_webRequest;

	private static string[] s_headersToCopy = new string[7] { "X-RequestToken", "X-RequestDigest", "SPResponseGuid", "SPRequestGuid", "E-TAG", "IF-MATCH", "X-HTTP-METHOD" };

	public string Url => m_context.Request.QueryString["MS.SP.url"];

	public ExternalApplicationRequestToken RequestToken
	{
		get
		{
			if (m_requestToken == null)
			{
				string text = m_context.Request.Headers["X-RequestToken"];
				if (string.IsNullOrEmpty(text))
				{
					return null;
				}
				m_requestToken = ExternalApplicationRequestToken.TryParse(text);
			}
			return m_requestToken;
		}
	}

	public HttpWebRequest WebRequest
	{
		get
		{
			if (m_webRequest == null)
			{
				string requestUriString = m_context.Request.QueryString["MS.SP.url"];
				m_webRequest = (HttpWebRequest)System.Net.WebRequest.Create(requestUriString);
			}
			return m_webRequest;
		}
	}

	public RequestForwarder(HttpContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		m_context = context;
	}

	public void ProcessRequest()
	{
		HttpWebRequest webRequest = WebRequest;
		webRequest.Method = m_context.Request.RequestType;
		webRequest.ContentType = m_context.Request.ContentType;
		CopyHeaders(m_context.Request, webRequest);
		webRequest.Headers["X-RequestForceAuthentication"] = "true";
		string text = webRequest.Method.ToUpperInvariant();
		if (text != "GET" && text != "HEAD")
		{
			Stream requestStream = webRequest.GetRequestStream();
			TransferStream(m_context.Request.InputStream, requestStream);
			requestStream.Flush();
			requestStream.Close();
		}
		Stream stream = null;
		try
		{
			HttpWebResponse httpWebResponse = (HttpWebResponse)webRequest.GetResponse();
			m_context.Response.ContentType = httpWebResponse.ContentType;
			m_context.Response.StatusCode = (int)httpWebResponse.StatusCode;
			CopyHeaders(httpWebResponse, m_context.Response);
			stream = httpWebResponse.GetResponseStream();
		}
		catch (WebException ex)
		{
			if (!(ex.Response is HttpWebResponse httpWebResponse2))
			{
				throw;
			}
			m_context.Response.ContentType = httpWebResponse2.ContentType;
			m_context.Response.StatusCode = (int)httpWebResponse2.StatusCode;
			CopyHeaders(httpWebResponse2, m_context.Response);
			stream = httpWebResponse2.GetResponseStream();
		}
		if (stream != null)
		{
			TransferStream(stream, m_context.Response.OutputStream);
			stream.Close();
		}
	}

	private void CopyHeaders(HttpWebResponse response, HttpResponse httpResponse)
	{
		string[] array = s_headersToCopy;
		foreach (string name in array)
		{
			string value = response.Headers[name];
			if (!string.IsNullOrEmpty(value))
			{
				httpResponse.Headers[name] = value;
			}
		}
	}

	private void CopyHeaders(HttpRequest httpRequest, HttpWebRequest request)
	{
		string[] array = s_headersToCopy;
		foreach (string name in array)
		{
			string value = httpRequest.Headers[name];
			if (!string.IsNullOrEmpty(value))
			{
				request.Headers[name] = value;
			}
		}
		string text = httpRequest.Headers["ACCEPT"];
		if (!string.IsNullOrEmpty(text))
		{
			request.Accept = text;
		}
	}

	private void TransferStream(Stream input, Stream output)
	{
		byte[] array = new byte[256];
		int count;
		while ((count = input.Read(array, 0, array.Length)) > 0)
		{
			output.Write(array, 0, count);
		}
	}
}
