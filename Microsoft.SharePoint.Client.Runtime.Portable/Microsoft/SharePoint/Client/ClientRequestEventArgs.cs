using System;

namespace Microsoft.SharePoint.Client;

public class ClientRequestEventArgs : EventArgs
{
	private ClientRequest m_request;

	public ClientRequest Request => m_request;

	internal ClientRequestEventArgs(ClientRequest request)
	{
		m_request = request;
	}
}
