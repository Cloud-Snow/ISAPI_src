using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the exception that is thrown when application access is denied by the LDAP Pluggable Authentication Provider.</summary>
[Serializable]
public class PluggableAccessCheckException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.PluggableAccessCheckException" /> class.</summary>
	public PluggableAccessCheckException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.PluggableAccessCheckException" /> class.</summary>
	/// <param name="message">A message describing the nature of the exception.
	/// </param>
	public PluggableAccessCheckException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.PluggableAccessCheckException" /> class.</summary>
	/// <param name="message">A message describing the nature of the exception.
	/// </param>
	/// <param name="inner">The inner exception that triggered the PluggableAccessCheckException exception.</param>
	public PluggableAccessCheckException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.PluggableAccessCheckException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="info">A serialized version of the data for the exception object.</param>
	/// <param name="context">An object with information about the source and destination of the exception.
	/// </param>
	protected PluggableAccessCheckException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
