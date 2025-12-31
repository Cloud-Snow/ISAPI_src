using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents the exception that is thrown when the scope name specified for a search query does not exist.</summary>
[Obsolete("This class is obsolete.")]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class ScopeNotFoundException : SearchQueryException
{
	internal ScopeNotFoundException()
		: base(StringResourceManager.GetString(LocStringId.SearchResults_ScopeNotFoundExceptionMsg_Error))
	{
	}

	internal ScopeNotFoundException(Exception innerEx)
		: base(StringResourceManager.GetString(LocStringId.SearchResults_ScopeNotFoundExceptionMsg_Error), innerEx)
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
