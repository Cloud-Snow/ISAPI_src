using System;
using System.Runtime.Serialization;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an exception class that is thrown when the token belongs to a previously installed version of the view.</summary>
[Serializable]
public sealed class InvalidTokenForViewException : RuntimeException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public InvalidTokenForViewException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public InvalidTokenForViewException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public InvalidTokenForViewException(string message, Exception inner)
		: base(message, inner)
	{
	}

	private InvalidTokenForViewException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
