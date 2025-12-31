using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the exception that is thrown when the object that is the target of an update operation is updated by another user after the database record was last retrieved.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class UpdatedConcurrencyException : ConcurrencyException
{
	internal UpdatedConcurrencyException(string message)
		: this(message, null)
	{
	}

	internal UpdatedConcurrencyException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private UpdatedConcurrencyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
