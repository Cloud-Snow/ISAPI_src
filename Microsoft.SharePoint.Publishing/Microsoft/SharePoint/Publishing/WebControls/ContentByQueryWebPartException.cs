using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents errors that occur during Content By Query Web Part execution.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentByQueryWebPartException : Exception
{
	/// <summary>Initializes a new instance of the ContentByQueryWebPartException class.</summary>
	public ContentByQueryWebPartException()
	{
	}

	/// <summary>Initializes a new instance of the ContentByQueryWebPartException class with a specified error message.</summary>
	/// <param name="message">Message that describes the error.</param>
	public ContentByQueryWebPartException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the ContentByQueryWebPartException class with a specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="message">Error message that explains the exception.</param>
	/// <param name="innerException">Exception that is the cause of the current exception. If the <paramref name="innerException" /> parameter is not a null reference, the current exception is raised in a catch block that handles the inner exception.</param>
	public ContentByQueryWebPartException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private ContentByQueryWebPartException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
