using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the exception that is thrown when the scope name specified for a search query does not exist.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeNotFoundException : SearchQueryException
{
	internal ScopeNotFoundException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ScopeNotFoundExceptionMsg_Error))
	{
	}

	internal ScopeNotFoundException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_ScopeNotFoundExceptionMsg_Error), innerEx)
	{
	}

	internal ScopeNotFoundException(string strMessage)
		: base(strMessage)
	{
	}

	internal ScopeNotFoundException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private ScopeNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
