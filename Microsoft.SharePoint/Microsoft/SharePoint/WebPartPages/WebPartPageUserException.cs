using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Extends the System.ApplicationException class. This class is used by the Web Part infrastructure and Web Part developers to throw and identify exceptions that will be rendered as error messages to users. </summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WebPartPageUserException : ApplicationException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartPageUserException" /> class.</summary>
	public WebPartPageUserException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartPageUserException" /> class with a specified error message. </summary>
	/// <param name="s">A message that describes the error.</param>
	public WebPartPageUserException(string s)
		: base(s)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartPageUserException" /> class with serialized data. </summary>
	/// <param name="info">The object that holds the serialized object data.</param>
	/// <param name="context">The contextual information about the source or destination.</param>
	public WebPartPageUserException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartPageUserException" /> class with a specified error message and a reference to the inner exception that is the cause of this exception. </summary>
	/// <param name="s">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that is the cause of the current exception. If the parameter is not a null reference, the current exception is raised in a catch block that handles the inner exception.</param>
	public WebPartPageUserException(string s, Exception inner)
		: base(s, inner)
	{
	}
}
