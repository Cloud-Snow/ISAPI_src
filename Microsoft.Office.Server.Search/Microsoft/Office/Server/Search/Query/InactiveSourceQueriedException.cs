using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InactiveSourceQueriedException : SearchQueryException
{
	public InactiveSourceQueriedException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InactiveSourceQueriedExceptionMsg_Error))
	{
	}

	public InactiveSourceQueriedException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InactiveSourceQueriedExceptionMsg_Error), innerEx)
	{
	}

	public InactiveSourceQueriedException(string strMessage)
		: base(strMessage)
	{
	}

	public InactiveSourceQueriedException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}
}
