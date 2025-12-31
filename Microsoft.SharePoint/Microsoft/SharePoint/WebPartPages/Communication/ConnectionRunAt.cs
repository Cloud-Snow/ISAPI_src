using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Specifies whether the implementation of a Web Part connection interface can run on the server or by rendering client script.</summary>
[Obsolete("Use ConnectionProvider or ConnectionConsumer attribute to create ConnectionPoint instead.")]
public enum ConnectionRunAt
{
	/// <summary>Indicates that the interface implementation cannot currently support connections.</summary>
	None,
	/// <summary>Indicates that the interface implementation can run connection code on the server</summary>
	Server,
	/// <summary>Indicates that the interface implementation can render client script for connections.</summary>
	Client,
	/// <summary>Indicates that the interface implementation can run connection code on the server and can render client script for connections</summary>
	ServerAndClient
}
