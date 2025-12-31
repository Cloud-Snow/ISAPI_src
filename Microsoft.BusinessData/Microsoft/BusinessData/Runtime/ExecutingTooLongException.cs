using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when the execution takes too long time.</summary>
[DataContract]
[Serializable]
public class ExecutingTooLongException : RuntimeException
{
	/// <summary>Initializes a new instance of the exception class.</summary>
	public ExecutingTooLongException()
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public ExecutingTooLongException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception. </param>
	public ExecutingTooLongException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Initializes a new instance of the class with serialized data and a streaming context.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	protected ExecutingTooLongException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221272;
	}
}
