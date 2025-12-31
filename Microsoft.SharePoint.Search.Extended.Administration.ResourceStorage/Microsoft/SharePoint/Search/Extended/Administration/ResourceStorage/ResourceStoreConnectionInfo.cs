using System.Net;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

internal class ResourceStoreConnectionInfo
{
	public string Host { get; private set; }

	public int Port { get; private set; }

	public string Address => Host + ":" + Port;

	public ICredentials Credentials { get; private set; }

	public ResourceStoreConnectionInfo(string host, int port)
		: this(host, port, CredentialCache.DefaultNetworkCredentials)
	{
	}

	public ResourceStoreConnectionInfo(string host, int port, ICredentials resourceStoreCredentials)
	{
		Host = host;
		Port = port;
		Credentials = resourceStoreCredentials;
	}
}
