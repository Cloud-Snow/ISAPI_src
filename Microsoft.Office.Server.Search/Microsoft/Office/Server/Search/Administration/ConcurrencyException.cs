using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the exception that is thrown when multiple users attempt to modify data at the same time.</summary>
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

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.ConcurrencyException" /> class.</summary>
	/// <param name="info">The serialized object data about the exception being thrown.</param>
	/// <param name="context">The contextual information about the source or destination.</param>
	protected ConcurrencyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
