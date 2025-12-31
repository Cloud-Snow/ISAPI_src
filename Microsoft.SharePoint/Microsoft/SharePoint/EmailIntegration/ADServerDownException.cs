using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>The exception that is thrown when the domain server is not responding.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ADServerDownException : ADException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADServerDownException" /> class that uses the specified error message. </summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	public ADServerDownException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADServerDownException" /> class that uses the specified error message and inner exception.</summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	/// <param name="e">The inner exception that triggered the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADServerDownException" />. </param>
	public ADServerDownException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADServerDownException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="Info">A serialized version of the data for the exception object.</param>
	/// <param name="Context">An object with information about the source and destination of the exception.</param>
	public ADServerDownException(SerializationInfo Info, StreamingContext Context)
		: base(Info, Context)
	{
	}
}
