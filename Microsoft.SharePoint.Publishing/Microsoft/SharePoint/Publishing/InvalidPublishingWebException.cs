using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Indicates the exception that is thrown when a property get, property set, or method related to a <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> structure fails because the <see cref="T:Microsoft.SharePoint.Publishing.PublishingWeb" /> structure is not valid.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class InvalidPublishingWebException : ApplicationException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.InvalidPublishingWebException" /> class.</summary>
	public InvalidPublishingWebException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.InvalidPublishingWebException" /> class with the specified error message.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	public InvalidPublishingWebException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.InvalidPublishingWebException" /> class with the specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="innerException">The exception that is the cause of the current exception. If the <paramref name="innerException" /> parameter is not a null reference, the current exception is raised in a catch block that handles the inner exception.</param>
	public InvalidPublishingWebException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.InvalidPublishingWebException" /> class with serialized data.</summary>
	/// <param name="info">The <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The <see cref="T:System.Runtime.Serialization.StreamingContext" /> object that contains contextual information about the source or destination.</param>
	protected InvalidPublishingWebException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
