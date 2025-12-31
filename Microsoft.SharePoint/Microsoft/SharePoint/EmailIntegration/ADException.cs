using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>The exception that is thrown when an Active Directory error occurs.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ADException : ApplicationException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADException" /> class that uses the specified error message.</summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	public ADException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADException" /> class that uses the specified error message and inner exception.</summary>
	/// <param name="msg">A message describing the nature of the exception.</param>
	/// <param name="ex">The inner exception that triggered the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADException" />. </param>
	public ADException(string msg, Exception ex)
		: base(msg, ex)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.ADException" /> class from a serialized version of the exception and contextual data.</summary>
	/// <param name="Info">A serialized version of the data for the exception object.</param>
	/// <param name="Context">An object with information about the source and destination of the exception.</param>
	public ADException(SerializationInfo Info, StreamingContext Context)
		: base(Info, Context)
	{
	}
}
