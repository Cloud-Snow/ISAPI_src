using System;
using System.Net;

namespace Microsoft.SharePoint.Client;

public sealed class SharePointOnlineCredentialsWebRequestEventArgs : EventArgs
{
	private HttpWebRequest m_webRequest;

	public HttpWebRequest WebRequest => m_webRequest;

	internal SharePointOnlineCredentialsWebRequestEventArgs(HttpWebRequest webRequest)
	{
		m_webRequest = webRequest;
	}
}
