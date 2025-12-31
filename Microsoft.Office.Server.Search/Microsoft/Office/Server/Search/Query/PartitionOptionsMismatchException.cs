using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class PartitionOptionsMismatchException : SearchQueryException
{
	internal PartitionOptionsMismatchException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchApplicationPartitioningMismatch))
	{
	}

	internal PartitionOptionsMismatchException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchApplicationPartitioningMismatch), innerEx)
	{
	}

	private PartitionOptionsMismatchException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
