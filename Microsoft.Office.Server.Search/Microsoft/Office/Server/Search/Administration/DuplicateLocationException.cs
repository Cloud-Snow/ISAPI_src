using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the exception that is thrown when users attempt to create a duplicate version of a federated search location.</summary>
[Serializable]
public class DuplicateLocationException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.DuplicateLocationException" /> class.</summary>
	public DuplicateLocationException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.DuplicateLocationException" /> class.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	public DuplicateLocationException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.DuplicateLocationException" /> class.</summary>
	/// <param name="message">The error message that explains the exception.</param>
	/// <param name="innerException">The inner exception passed with the <see cref="T:Microsoft.Office.Server.Search.Administration.DuplicateLocationException" /> object.</param>
	public DuplicateLocationException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.DuplicateLocationException" /> class.</summary>
	/// <param name="info">The serialized object data about the exception being thrown.</param>
	/// <param name="context">Contextual information about the source or destination.</param>
	public DuplicateLocationException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
