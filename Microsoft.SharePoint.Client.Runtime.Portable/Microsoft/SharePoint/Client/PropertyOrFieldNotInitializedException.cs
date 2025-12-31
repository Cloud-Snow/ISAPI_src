using System;

namespace Microsoft.SharePoint.Client;

public sealed class PropertyOrFieldNotInitializedException : InvalidOperationException
{
	public PropertyOrFieldNotInitializedException()
		: base(Resources.GetString("PropertyHasNotBeenInitialized"))
	{
	}

	public PropertyOrFieldNotInitializedException(string message)
		: base(message)
	{
	}

	public PropertyOrFieldNotInitializedException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
