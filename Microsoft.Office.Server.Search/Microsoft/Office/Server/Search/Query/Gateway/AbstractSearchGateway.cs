using System;
using System.Collections;
using System.Collections.Specialized;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query.Common;

namespace Microsoft.Office.Server.Search.Query.Gateway;

internal abstract class AbstractSearchGateway : Microsoft.Office.Server.Search.Query.Gateway.ISearchGateway, IDisposable
{
	protected NameValueCollection searchConfig;

	protected Hashtable mappings;

	internal AbstractSearchGateway(NameValueCollection searchConfig, Hashtable mappings)
	{
		this.searchConfig = searchConfig;
		this.mappings = mappings;
	}

	public Microsoft.Office.Server.Search.Query.Gateway.SearchResult Search(Microsoft.Office.Server.Search.Query.Gateway.SearchRequest request)
	{
		if (request == null)
		{
			throw new ArgumentNullException("request");
		}
		string userQuery = request.UserQuery;
		ULS.SendTraceTag(1684814183u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "AbstractSearchGateway::Search--Using query string {0} ", Microsoft.Office.Server.Search.Query.Common.LogHelper.FormatLogString(userQuery));
		Microsoft.Office.Server.Search.Query.Gateway.SearchResult searchResult = null;
		try
		{
			searchResult = ExecuteSearch(request, userQuery);
			ULS.SendTraceTag(1684814184u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "AbstractSearchGateway::Search--Returning search result for query {0} ", Microsoft.Office.Server.Search.Query.Common.LogHelper.FormatLogString(userQuery));
			return searchResult;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731487851u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Monitorable, "AbstractSearchGateway::Search--Exception when searching for {0}. Ex: {1}", Microsoft.Office.Server.Search.Query.Common.LogHelper.FormatLogString(userQuery), ex);
			throw;
		}
	}

	internal abstract Microsoft.Office.Server.Search.Query.Gateway.SearchResult ExecuteSearch(Microsoft.Office.Server.Search.Query.Gateway.SearchRequest searchRequest, string queryString);

	public abstract void Dispose();
}
