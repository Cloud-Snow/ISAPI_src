using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>The exception that is thrown when access to an Active Directory object is denied to the user context of the calling code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ADAccessDeniedException : ADException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADAccessDeniedException" /> class. </summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	public ADAccessDeniedException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADAccessDeniedException" /> class that uses the specified error message and inner exception. </summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	/// <param name="e">The inner exception that triggered the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADAccessDeniedException" />. </param>
	public ADAccessDeniedException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADAccessDeniedException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="Info">A serialized version of the data for the exception object.</param>
	/// <param name="Context">An object with information about the source and destination of the exception.</param>
	public ADAccessDeniedException(SerializationInfo Info, StreamingContext Context)
		: base(Info, Context)
	{
	}
}
