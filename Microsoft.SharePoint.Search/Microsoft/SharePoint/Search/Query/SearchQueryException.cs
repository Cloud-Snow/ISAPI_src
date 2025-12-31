using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Provides the base class for Search query exceptions.</summary>
[Obsolete("This class is obsolete.")]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SearchQueryException : Exception
{
	public SearchQueryException()
	{
	}

	public SearchQueryException(string strMessage)
		: base(strMessage)
	{
	}

	public SearchQueryException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected SearchQueryException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
