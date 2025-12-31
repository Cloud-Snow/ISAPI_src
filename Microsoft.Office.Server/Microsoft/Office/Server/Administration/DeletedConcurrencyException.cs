using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DeletedConcurrencyException : ConcurrencyException
{
	internal DeletedConcurrencyException(string message)
		: this(message, null)
	{
	}

	internal DeletedConcurrencyException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private DeletedConcurrencyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
