using System;

namespace Microsoft.SharePoint.Client;

public class WebRequestEventArgs : EventArgs
{
	private WebRequestExecutor m_webRequestExecutor;

	public WebRequestExecutor WebRequestExecutor => m_webRequestExecutor;

	public WebRequestEventArgs(WebRequestExecutor webRequestExecutor)
	{
		if (webRequestExecutor == null)
		{
			throw new ArgumentNullException("webRequestExecutor");
		}
		m_webRequestExecutor = webRequestExecutor;
	}
}
