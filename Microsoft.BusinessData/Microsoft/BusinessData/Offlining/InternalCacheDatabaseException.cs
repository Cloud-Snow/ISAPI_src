using System;
using System.Runtime.Serialization;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an exception that is thrown when an error is encountered while executing a query on the internal cache database.</summary>
[Serializable]
public sealed class InternalCacheDatabaseException : RuntimeException
{
	/// <summary>Initializes a new instance of the class.</summary>
	public InternalCacheDatabaseException()
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public InternalCacheDatabaseException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception.</param>
	public InternalCacheDatabaseException(string message, Exception inner)
		: base(message, inner)
	{
	}

	private InternalCacheDatabaseException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
