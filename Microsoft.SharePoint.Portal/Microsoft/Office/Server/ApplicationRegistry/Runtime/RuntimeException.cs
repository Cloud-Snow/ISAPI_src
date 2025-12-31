using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents a run-time exception in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class RuntimeException : Exception
{
	public RuntimeException()
	{
	}

	/// <param name="message"></param>
	public RuntimeException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public RuntimeException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected RuntimeException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
