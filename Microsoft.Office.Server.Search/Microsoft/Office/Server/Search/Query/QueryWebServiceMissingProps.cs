using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class QueryWebServiceMissingProps : SearchQueryException
{
	internal QueryWebServiceMissingProps()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_QueryWebServiceMissingPropsExceptionMsg_Error))
	{
	}

	internal QueryWebServiceMissingProps(string strMessage)
		: base(strMessage)
	{
	}

	internal QueryWebServiceMissingProps(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private QueryWebServiceMissingProps(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
