using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Client;

[Serializable]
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

	private ServerObjectNullReferenceException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	public ServerObjectNullReferenceException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
