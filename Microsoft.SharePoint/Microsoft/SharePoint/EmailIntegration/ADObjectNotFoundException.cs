using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>The exception that is thrown when an Active Directory object referred to by the calling code cannot be found on the Lightweight Directory Access Protocol (LDAP) server. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ADObjectNotFoundException : ADException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADObjectNotFoundException" /> class that uses the specified message. </summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	public ADObjectNotFoundException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADObjectNotFoundException" /> class that uses the specified error message and inner exception.</summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	/// <param name="ex">The inner exception that triggered the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADObjectNotFoundException" />. </param>
	public ADObjectNotFoundException(string msg, Exception ex)
		: base(msg, ex)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADObjectNotFoundException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="Info">A serialized version of the data for the exception object.</param>
	/// <param name="Context">An object with information about the source and destination of the exception.</param>
	public ADObjectNotFoundException(SerializationInfo Info, StreamingContext Context)
		: base(Info, Context)
	{
	}
}
