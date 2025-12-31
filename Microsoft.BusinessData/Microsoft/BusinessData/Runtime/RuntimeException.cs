using System;
using System.Runtime.Serialization;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents any exception thrown during runtime.</summary>
[DataContract]
[Serializable]
public class RuntimeException : BdcException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public RuntimeException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public RuntimeException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public RuntimeException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected RuntimeException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221260;
	}
}
