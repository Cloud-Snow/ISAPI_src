using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InvalidCanaryException : Exception
{
	internal InvalidCanaryException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCanaryExceptionText))
	{
	}

	private InvalidCanaryException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
