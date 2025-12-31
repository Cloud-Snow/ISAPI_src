using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Provides the base class for Enterprise Search query exceptions.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SearchQueryException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.SearchQueryException" /> class.</summary>
	public SearchQueryException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.SearchQueryException" /> class with a specified error message.</summary>
	/// <param name="strMessage">A string containing the error message.</param>
	public SearchQueryException(string strMessage)
		: base(strMessage)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.SearchQueryException" /> class with a specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="strMessage">A string containing the error message.</param>
	/// <param name="innerEx">A System.Exception object representing the error that triggered this exception.</param>
	public SearchQueryException(string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
	}

	protected SearchQueryException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
