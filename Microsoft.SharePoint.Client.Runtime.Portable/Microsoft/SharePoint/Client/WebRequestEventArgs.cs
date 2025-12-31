using System;
using System.Net;
using System.Threading.Tasks;

namespace Microsoft.SharePoint.Client;

public class WebRequestEventArgs : EventArgs
{
	private HttpWebRequest m_webRequest;

	public HttpWebRequest WebRequest => m_webRequest;

	public Task DeferralTask { get; set; }

	public WebRequestEventArgs(HttpWebRequest webRequest)
	{
		if (webRequest == null)
		{
			throw new ArgumentNullException("webRequest");
		}
		m_webRequest = webRequest;
	}
}
