using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Indicates that the account name for the Enterprise Search service is invalid or does not exist, or the password is invalid for the account name.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InvalidAccountException : Exception
{
	internal InvalidAccountException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SecureSearchServiceAccountException))
	{
	}

	private InvalidAccountException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
