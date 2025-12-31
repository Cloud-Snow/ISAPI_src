using System;

namespace Microsoft.SharePoint.Client;

public sealed class CollectionNotInitializedException : InvalidOperationException
{
	public CollectionNotInitializedException()
		: base(Resources.GetString("CollectionHasNotBeenInitialized"))
	{
	}

	public CollectionNotInitializedException(string message)
		: base(message)
	{
	}

	public CollectionNotInitializedException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
