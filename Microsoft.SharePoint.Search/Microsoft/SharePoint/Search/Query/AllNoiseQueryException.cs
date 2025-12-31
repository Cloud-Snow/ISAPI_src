using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents the exception that is thrown when a search query's terms are all noise words.</summary>
[Obsolete("This class is obsolete.")]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class AllNoiseQueryException : SearchQueryException
{
	internal AllNoiseQueryException()
		: base(StringResourceManager.GetString(LocStringId.SearchResults_AllNoiseQueryExceptionMsg_Error))
	{
	}

	internal AllNoiseQueryException(Exception innerEx)
		: base(StringResourceManager.GetString(LocStringId.SearchResults_AllNoiseQueryExceptionMsg_Error), innerEx)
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
