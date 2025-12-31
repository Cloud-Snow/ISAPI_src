using System;

namespace Microsoft.SharePoint.Client;

public sealed class ServerObjectNullReferenceException : InvalidOperationException
{
	public ServerObjectNullReferenceException()
		: base(Resources.GetString("ServerObjectIsNull"))
	{
	}

	public ServerObjectNullReferenceException(string message)
		: base(message)
	{
	}

	public ServerObjectNullReferenceException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
