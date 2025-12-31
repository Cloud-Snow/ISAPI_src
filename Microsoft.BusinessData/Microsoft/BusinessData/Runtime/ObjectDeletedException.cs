using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when you try to use an object that has been deleted.</summary>
[Serializable]
public class ObjectDeletedException : ObjectNotFoundException
{
	internal override void SetHResultOfException()
	{
		base.HResult = -2147221250;
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public ObjectDeletedException()
		: this(null)
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public ObjectDeletedException(string message)
		: this(message, null)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public ObjectDeletedException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected ObjectDeletedException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
