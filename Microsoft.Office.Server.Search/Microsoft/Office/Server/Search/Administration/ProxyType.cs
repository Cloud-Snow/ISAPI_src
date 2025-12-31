namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies whether the search service uses a proxy server or connects directly when crawling content.</summary>
public enum ProxyType
{
	/// <summary>Uses the default connection method.</summary>
	Default,
	/// <summary>Does not use a proxy server.</summary>
	Direct,
	/// <summary>Uses a proxy server.</summary>
	Proxy
}
