using System.Data;
using Microsoft.SharePoint.Search.Query;

namespace Microsoft.SharePoint.Search.WebControls;

internal class SimpleSearchQuery
{
	internal static IDataReader ExecuteQuery(string keyWord, string scope, string properties, string appName, int start, int resultsRequested, out int resultsReturned, out int totalResults)
	{
		KeywordQuery keywordQuery = new KeywordQuery(appName);
		keywordQuery.QueryText = keyWord;
		keywordQuery.ResultTypes = ResultType.RelevantResults;
		keywordQuery.RowLimit = resultsRequested;
		keywordQuery.StartRow = start - 1;
		ResultTableCollection resultTableCollection = keywordQuery.Execute();
		ResultTable resultTable = resultTableCollection[ResultType.RelevantResults];
		resultsReturned = resultTable.RowCount;
		totalResults = resultTable.TotalRows;
		return resultTable;
	}
}
