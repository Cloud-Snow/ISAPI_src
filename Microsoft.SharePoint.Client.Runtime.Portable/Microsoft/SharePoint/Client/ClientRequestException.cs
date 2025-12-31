using System;

namespace Microsoft.SharePoint.Client;

public class ClientRequestException : Exception
{
	public ClientRequestException(string message)
		: base(message)
	{
	}

	public ClientRequestException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
