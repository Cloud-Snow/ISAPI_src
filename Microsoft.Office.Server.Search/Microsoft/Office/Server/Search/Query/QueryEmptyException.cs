using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class QueryEmptyException : SearchQueryException
{
	internal QueryEmptyException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoQuery_Error))
	{
	}

	internal QueryEmptyException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_NoQuery_Error), innerEx)
	{
	}

	internal QueryEmptyException(string strMessage)
		: base(strMessage)
	{
	}

	internal QueryEmptyException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private QueryEmptyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
