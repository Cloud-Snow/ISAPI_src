using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Represents the exception that is thrown when an update fails because database values have been updated since the client last read them.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ChangeConflictException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> class.</summary>
	public ChangeConflictException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="info">A serialized version of the data for the exception object.
	///
	/// </param>
	/// <param name="context">An object with information about the source and destination of the exception.
	/// </param>
	protected ChangeConflictException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> class that uses the specified error message.</summary>
	/// <param name="message">A message describing the nature of the exception.
	/// </param>
	public ChangeConflictException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> class that uses the specified error message and inner exception.</summary>
	/// <param name="message">A message describing the nature of the exception.
	/// </param>
	/// <param name="innerException">The inner exception that triggered the <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" />.</param>
	public ChangeConflictException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
