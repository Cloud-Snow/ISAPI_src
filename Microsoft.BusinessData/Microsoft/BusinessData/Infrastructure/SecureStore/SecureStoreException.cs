using System;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents an exception class that is thrown from a SecureStore object.</summary>
[Serializable]
public class SecureStoreException : Exception, ISerializable
{
	/// <summary>Constructs a new instance of the class.</summary>
	public SecureStoreException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public SecureStoreException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class with a message and an inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="innerException">The inner exception object.</param>
	public SecureStoreException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected SecureStoreException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <summary>Sets the Serializationinfo object with information about the exception.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
	}
}
