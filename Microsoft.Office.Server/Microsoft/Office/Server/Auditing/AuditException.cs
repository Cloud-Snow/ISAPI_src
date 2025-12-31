using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Auditing;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AuditException : Exception
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public AuditException()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="message"></param>
	public AuditException(string message)
		: base(message)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="message"></param>
	/// <param name="innerException"></param>
	public AuditException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected AuditException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
