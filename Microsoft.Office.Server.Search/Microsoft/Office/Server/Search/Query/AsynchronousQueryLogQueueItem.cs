using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal class AsynchronousQueryLogQueueItem
{
	private SearchServiceApplicationProxy _SearchProxy;

	private QueryInfo _QueryInfo;

	public QueryInfo QueryInfo => _QueryInfo;

	public SearchServiceApplicationProxy SearchProxy => _SearchProxy;

	public AsynchronousQueryLogQueueItem(SearchServiceApplicationProxy searchProxy, QueryInfo info)
	{
		if (searchProxy == null)
		{
			throw new ArgumentNullException("searchProxy");
		}
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		_SearchProxy = searchProxy;
		_QueryInfo = info;
	}
}
