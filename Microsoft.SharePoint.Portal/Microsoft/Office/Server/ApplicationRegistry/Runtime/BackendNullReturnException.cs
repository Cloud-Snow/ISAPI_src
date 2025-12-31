using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an exception that is thrown when the back-end method returns null. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class BackendNullReturnException : RuntimeException
{
	public BackendNullReturnException()
	{
	}

	/// <summary>Gets a message that describes the current exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception, or an empty string ("").</param>
	public BackendNullReturnException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public BackendNullReturnException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected BackendNullReturnException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
