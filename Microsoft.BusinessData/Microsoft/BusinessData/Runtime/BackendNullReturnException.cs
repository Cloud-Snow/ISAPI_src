using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an exception that is thrown when the back-end method returns null.</summary>
[DataContract]
[Serializable]
public class BackendNullReturnException : RuntimeException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public BackendNullReturnException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public BackendNullReturnException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public BackendNullReturnException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected BackendNullReturnException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221267;
	}
}
