using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Represents an exception that is thrown during a content deployment operation.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentException" /> class.</summary>
	public ContentDeploymentException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentException" /> class.</summary>
	/// <param name="message">A string that contains the error message that explains the reason for the exception.</param>
	public ContentDeploymentException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentException" /> class.</summary>
	/// <param name="message">A string that contains the error message that explains the reason for the exception.</param>
	/// <param name="innerException">A System.Exception object that represents the cause of the current exception.</param>
	public ContentDeploymentException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private ContentDeploymentException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
