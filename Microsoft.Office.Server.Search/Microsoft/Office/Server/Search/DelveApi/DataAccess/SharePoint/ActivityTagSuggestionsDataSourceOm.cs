using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class ActivityTagSuggestionsDataSourceOm : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IActivityTagSuggestionsDataSource
{
	private readonly SearchServiceApplicationProxy ssaProxy;

	private readonly SPContext spContext;

	public ActivityTagSuggestionsDataSourceOm(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext delveApiContext)
	{
		ssaProxy = GetSearchServiceApplicationProxy();
		spContext = ((Microsoft.Office.Server.Search.DelveApi.DataAccess.DelveApiContext)delveApiContext).SPContext;
	}

	public Task<IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion>> GetActivityTagSuggestions(string queryText, int limit, string sources)
	{
		KeywordQuery keywordQuery = new KeywordQuery(spContext.Web);
		keywordQuery.QueryText = queryText;
		keywordQuery.QueryProxy = ssaProxy;
		QueryAutoCompletionResults queryCompletions = keywordQuery.GetQueryCompletions(limit, sources, -1);
		IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion> list = new List<Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion>();
		foreach (QueryAutoCompletion query in queryCompletions.Queries)
		{
			foreach (QueryAutoCompletionMatch match in query.Matches)
			{
				list.Add(new Microsoft.Office.Server.Search.DelveApi.DataModel.ActivityTagSuggestion
				{
					Key = match.Key,
					Length = match.Length,
					Score = match.Score,
					Start = match.Start,
					Value = match.Value
				});
			}
		}
		return Task.FromResult(list);
	}

	private SearchServiceApplicationProxy GetSearchServiceApplicationProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException("SPServiceContext is null");
		}
		return SearchServiceApplicationProxy.GetProxy(current) as SearchServiceApplicationProxy;
	}
}
