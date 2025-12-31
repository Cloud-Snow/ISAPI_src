using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when too many instances are returned.</summary>
[DataContract]
[Serializable]
public class TooManyInstancesReturnedException : RuntimeException
{
	/// <summary>Initializes a new instance of the exception class.</summary>
	public TooManyInstancesReturnedException()
	{
	}

	/// <summary>Initializes a new instance of the exception class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public TooManyInstancesReturnedException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the exception class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The message that describes the error.</param>
	/// <param name="inner">The inner exception that caused the current exception. </param>
	public TooManyInstancesReturnedException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Initializes a new instance of the exception class with serialized data and a streaming context.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	protected TooManyInstancesReturnedException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221271;
	}
}
