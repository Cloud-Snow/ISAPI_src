using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents the exception that is thrown when an error involving a <see cref="T:Microsoft.Office.Server.Infrastructure.SafeHtmlWrapper" /> method occurs.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SafeHtmlWrapperException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SafeHtmlWrapperException" /> class.</summary>
	public SafeHtmlWrapperException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SafeHtmlWrapperException" /> class with the given <paramref name="message" /> parameter.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	public SafeHtmlWrapperException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.SafeHtmlWrapperException" /> class with the specified error message and a reference to the inner exception that is the cause of the exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="exception">The exception that is the cause of the current exception. If the <paramref name="exception" /> parameter is not a null reference, the current exception is raised in a catch block that handles the inner exception.</param>
	public SafeHtmlWrapperException(string message, Exception exception)
		: base(message, exception)
	{
	}

	private SafeHtmlWrapperException(SerializationInfo serializationInfo, StreamingContext streamingContext)
		: base(serializationInfo, streamingContext)
	{
	}
}
