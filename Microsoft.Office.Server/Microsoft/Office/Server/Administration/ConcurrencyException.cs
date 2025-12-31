using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class ConcurrencyException : Exception
{
	internal ConcurrencyException()
	{
	}

	internal ConcurrencyException(string message)
		: this(message, null)
	{
	}

	internal ConcurrencyException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="info"></param>
	/// <param name="context"></param>
	protected ConcurrencyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
