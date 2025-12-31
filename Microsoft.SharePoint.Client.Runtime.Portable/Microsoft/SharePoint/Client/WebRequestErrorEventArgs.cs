using System;
using System.Net;

namespace Microsoft.SharePoint.Client;

public sealed class WebRequestErrorEventArgs : EventArgs
{
	private HttpWebRequest m_webRequest;

	private WebException m_webException;

	public HttpWebRequest WebRequest => m_webRequest;

	public WebException WebException => m_webException;

	public WebRequestErrorEventArgs(HttpWebRequest webRequest, WebException webException)
	{
		if (webRequest == null)
		{
			throw new ArgumentNullException("webRequest");
		}
		if (webException == null)
		{
			throw new ArgumentNullException("webException");
		}
		m_webRequest = webRequest;
		m_webException = webException;
	}
}
