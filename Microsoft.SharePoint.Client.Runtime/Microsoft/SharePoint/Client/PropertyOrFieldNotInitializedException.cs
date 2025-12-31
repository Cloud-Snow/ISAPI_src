using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Client;

[Serializable]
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

	private PropertyOrFieldNotInitializedException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	public PropertyOrFieldNotInitializedException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
