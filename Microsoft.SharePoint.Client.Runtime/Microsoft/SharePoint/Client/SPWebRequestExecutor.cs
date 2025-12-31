using System;
using System.IO;
using System.Net;

namespace Microsoft.SharePoint.Client;

internal class SPWebRequestExecutor : WebRequestExecutor
{
	private HttpWebRequest m_webRequest;

	private HttpWebResponse m_webResponse;

	private ClientRuntimeContext m_context;

	private bool m_setupCredential;

	public override HttpWebRequest WebRequest => m_webRequest;

	public override string RequestContentType
	{
		get
		{
			return m_webRequest.ContentType;
		}
		set
		{
			m_webRequest.ContentType = value;
		}
	}

	public override string RequestMethod
	{
		get
		{
			return m_webRequest.Method;
		}
		set
		{
			m_webRequest.Method = value;
		}
	}

	public override bool RequestKeepAlive
	{
		get
		{
			return m_webRequest.KeepAlive;
		}
		set
		{
			m_webRequest.KeepAlive = value;
		}
	}

	public override WebHeaderCollection RequestHeaders => m_webRequest.Headers;

	public override HttpStatusCode StatusCode
	{
		get
		{
			if (m_webResponse == null)
			{
				throw new InvalidOperationException();
			}
			return m_webResponse.StatusCode;
		}
	}

	public override string ResponseContentType
	{
		get
		{
			if (m_webResponse == null)
			{
				throw new InvalidOperationException();
			}
			return m_webResponse.ContentType;
		}
	}

	public override WebHeaderCollection ResponseHeaders
	{
		get
		{
			if (m_webResponse == null)
			{
				throw new InvalidOperationException();
			}
			return m_webResponse.Headers;
		}
	}

	public SPWebRequestExecutor(ClientRuntimeContext context, string requestUrl)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (string.IsNullOrEmpty(requestUrl))
		{
			throw new ArgumentNullException("requestUrl");
		}
		m_context = context;
		m_webRequest = (HttpWebRequest)System.Net.WebRequest.Create(requestUrl);
		m_webRequest.Timeout = context.RequestTimeout;
		m_webRequest.Method = "POST";
	}

	public override Stream GetRequestStream()
	{
		if (!m_setupCredential)
		{
			ClientRuntimeContext.SetupRequestCredential(m_context, m_webRequest);
			m_setupCredential = true;
		}
		return m_webRequest.GetRequestStream();
	}

	public override void Execute()
	{
		m_webRequest.GetRequestStream().Close();
		m_webResponse = (HttpWebResponse)m_webRequest.GetResponse();
	}

	public override Stream GetResponseStream()
	{
		if (m_webResponse == null)
		{
			throw new InvalidOperationException();
		}
		return m_webResponse.GetResponseStream();
	}

	public override void Dispose()
	{
		if (m_webResponse != null)
		{
			m_webResponse.Close();
		}
	}
}
