using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents an exception that is thrown when the Business Data Catalog cannot find an object.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ObjectNotFoundException : RuntimeException
{
	public ObjectNotFoundException()
	{
	}

	/// <param name="message"></param>
	public ObjectNotFoundException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public ObjectNotFoundException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected ObjectNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
