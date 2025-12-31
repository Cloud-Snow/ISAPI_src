using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an exception that occurs when there is a general line-of-business (LOB) error.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LobGenericException : RuntimeException
{
	public LobGenericException()
	{
	}

	/// <param name="message"></param>
	public LobGenericException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public LobGenericException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected LobGenericException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
