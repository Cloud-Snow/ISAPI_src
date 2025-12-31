using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the exception that is thrown when a query has been sent to an unsupported server topology.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class UnSupportedTopologyException : SearchQueryException
{
	internal UnSupportedTopologyException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_UnsupportedTopologyExceptionMsg_Error))
	{
	}

	internal UnSupportedTopologyException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_UnsupportedTopologyExceptionMsg_Error), innerEx)
	{
	}

	internal UnSupportedTopologyException(string strMessage)
		: base(strMessage)
	{
	}

	internal UnSupportedTopologyException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private UnSupportedTopologyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
