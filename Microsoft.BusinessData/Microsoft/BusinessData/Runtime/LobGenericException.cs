using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an exception thrown when an error occurs in the line-of-business system during a method execution.</summary>
[DataContract]
[Serializable]
public class LobGenericException : RuntimeException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public LobGenericException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public LobGenericException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.
	/// </summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public LobGenericException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected LobGenericException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221263;
	}
}
