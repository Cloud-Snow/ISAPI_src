using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents the exception that is thrown when a search query's terms are all noise words. </summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AllNoiseQueryException : SearchQueryException
{
	internal AllNoiseQueryException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AllNoiseQueryExceptionMsg_Error))
	{
	}

	internal AllNoiseQueryException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_AllNoiseQueryExceptionMsg_Error), innerEx)
	{
	}

	internal AllNoiseQueryException(string strMessage)
		: base(strMessage)
	{
	}

	internal AllNoiseQueryException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private AllNoiseQueryException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
