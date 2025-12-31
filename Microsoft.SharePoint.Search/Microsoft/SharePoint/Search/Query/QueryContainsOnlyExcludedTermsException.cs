using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents the exception that is thrown when the search query contains only excluded terms.</summary>
[Obsolete("This class is obsolete.")]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class QueryContainsOnlyExcludedTermsException : SearchQueryException
{
	internal QueryContainsOnlyExcludedTermsException()
		: base(StringResourceManager.GetString(LocStringId.SearchResults_QueryContainsOnlyExcludedTermsExceptionMsg_Error))
	{
	}

	internal QueryContainsOnlyExcludedTermsException(Exception innerEx)
		: base(StringResourceManager.GetString(LocStringId.SearchResults_QueryContainsOnlyExcludedTermsExceptionMsg_Error), innerEx)
	{
	}

	internal QueryContainsOnlyExcludedTermsException(string strMessage)
		: base(strMessage)
	{
	}

	internal QueryContainsOnlyExcludedTermsException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	private QueryContainsOnlyExcludedTermsException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
