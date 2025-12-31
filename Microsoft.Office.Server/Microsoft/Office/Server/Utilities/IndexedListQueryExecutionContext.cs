using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Utilities;

internal class IndexedListQueryExecutionContext
{
	internal delegate Exception QueryExecutionCallback(string listCamlQuery, FieldIndexRef indexUsed, bool isPartialResultsFallback, IndexedListQueryExecutionContext context);

	internal const int ERROR_IS_JOIN_PATH = -2147024749;

	internal const string FallbackPanelBeginHTML = "<table cellpadding='2' cellspacing='0' width='100%' class='ms-informationbar s4-status-s3 ms-status-msg ms-status-yellow' style='margin-bottom: 5px;' border='0'><tbody><tr><td>";

	internal const string FallbackPanelBeginText = "<DIV><STRONG>";

	internal const string FallbackPanelEndText = "</STRONG></DIV>";

	internal const string FallbackPanelEndHTML = "</td></tr></tbody></table>";

	private Exception queryExecutionException;

	private IndexedQueryCollection applicableIndexedQueriesCache = new IndexedQueryCollection();

	private SPList contextList;

	private SPWeb contextWeb;

	private QueryClauseCollection originalOrderedClauses;

	private QueryClauseCollection originalOrderedWithIndexClauses;

	private ParsedCamlQuery contextParsedQueryShared;

	private bool skipRedundantIndexedQueries = true;

	private int partialResultsLowerLimitId = -1;

	private NameValueCollection unusedIndexedFields = new NameValueCollection();

	private NameValueCollection usedIndexedInClauseFields = new NameValueCollection();

	private NameValueCollection unsuccessfulIndexedFields = new NameValueCollection();

	private FieldIndexRef indexUsed = FieldIndexRef.NoIndex;

	private string contextOriginalCamlQuery;

	private string contextCurrentCamlQuery = string.Empty;

	private SPViewScope contextQueryScope = SPViewScope.RecursiveAll;

	private QueryExecutionCallback queryExecutionCallback;

	private int skippedQueryCount;

	public Exception LastQueryExecutionException => queryExecutionException;

	public IndexedQueryCollection ApplicableIndexedQueries => applicableIndexedQueriesCache;

	public SPList List => contextList;

	public SPWeb Web => contextWeb;

	public ParsedCamlQuery ParsedQuery => contextParsedQueryShared;

	internal bool ReturningPartialResults => PartialResultsLowerLimitId > -1;

	internal bool SkipRedundantIndexedQueries => skipRedundantIndexedQueries;

	internal int PartialResultsLowerLimitId => partialResultsLowerLimitId;

	public NameValueCollection UnusedIndexedFields => unusedIndexedFields;

	public NameValueCollection UsedIndexedInClauseFields => usedIndexedInClauseFields;

	public NameValueCollection UnsuccessfulIndexedFields => unsuccessfulIndexedFields;

	internal FieldIndexRef IndexUsed => indexUsed;

	public string OriginalCamlQuery => contextOriginalCamlQuery;

	public string CurrentCamlQuery => contextCurrentCamlQuery;

	public SPViewScope ListQueryScope => contextQueryScope;

	private bool HasCurrentLargeListException => IsLargeListException(LastQueryExecutionException);

	private IndexedListQueryExecutionContext()
	{
	}

	private IndexedListQueryExecutionContext(SPWeb web, SPList list, string originalCamlQuery, ParsedCamlQuery parsedCamlQuery, SPViewScope listQueryScope, QueryExecutionCallback callbackForQueryExecution)
		: this(web, list, originalCamlQuery, parsedCamlQuery, listQueryScope, callbackForQueryExecution, skipRedundantQueries: true)
	{
	}

	private IndexedListQueryExecutionContext(SPWeb web, SPList list, string originalCamlQuery, ParsedCamlQuery parsedCamlQuery, SPViewScope listQueryScope, QueryExecutionCallback callbackForQueryExecution, bool skipRedundantQueries)
	{
		contextWeb = web;
		contextList = list;
		contextOriginalCamlQuery = originalCamlQuery;
		contextParsedQueryShared = parsedCamlQuery;
		originalOrderedClauses = ((contextParsedQueryShared == null) ? new QueryClauseCollection() : contextParsedQueryShared.AllAndedClauses);
		originalOrderedWithIndexClauses = ((contextParsedQueryShared == null) ? new QueryClauseCollection() : contextParsedQueryShared.AllAndedWithIndexClauses);
		skipRedundantIndexedQueries = skipRedundantQueries;
		contextQueryScope = listQueryScope;
		queryExecutionCallback = callbackForQueryExecution;
	}

	internal static IndexedListQueryExecutionContext ExecuteListQueryWithRetryAndFallback(SPWeb web, SPList list, string listCamlQuery, SPViewScope listQueryScope, QueryExecutionCallback callbackForQueryExecution)
	{
		return ExecuteListQueryInternal(web, list, listCamlQuery, new ParsedCamlQuery(listCamlQuery), listQueryScope, callbackForQueryExecution);
	}

	internal static IndexedListQueryExecutionContext ExecuteListQueryWithRetryAndFallback(SPWeb web, SPList list, ParsedCamlQuery parsedCamlQuery, SPViewScope listQueryScope, QueryExecutionCallback callbackForQueryExecution)
	{
		return ExecuteListQueryInternal(web, list, parsedCamlQuery.GenerateCamlXml(), parsedCamlQuery, listQueryScope, callbackForQueryExecution);
	}

	private static IndexedListQueryExecutionContext ExecuteListQueryInternal(SPWeb web, SPList list, string originalCamlQuery, ParsedCamlQuery parsedCamlQuery, SPViewScope listQueryScope, QueryExecutionCallback callbackForQueryExecution)
	{
		IndexedListQueryExecutionContext indexedListQueryExecutionContext = new IndexedListQueryExecutionContext(web, list, originalCamlQuery, parsedCamlQuery, listQueryScope, callbackForQueryExecution);
		indexedListQueryExecutionContext.RunIndexedAndFallbackQueries();
		return indexedListQueryExecutionContext;
	}

	public static IndexedListQueryExecutionContext GenerateFallbackRecoverySuggestionInfo(SPWeb web, SPList list, ParsedCamlQuery parsedCamlQuery, SPViewScope listQueryScope)
	{
		IndexedListQueryExecutionContext indexedListQueryExecutionContext = new IndexedListQueryExecutionContext(web, list, parsedCamlQuery.GenerateCamlXml(), parsedCamlQuery, listQueryScope, null);
		indexedListQueryExecutionContext.GenerateFallbackRecoverySuggestionInfoDetails();
		return indexedListQueryExecutionContext;
	}

	internal static bool IsLargeListException(Exception exception)
	{
		if (exception is SPQueryThrottledException ex)
		{
			return -2147024749 != ex.ErrorCode;
		}
		return false;
	}

	private void RunIndexedAndFallbackQueries()
	{
		bool flag = false;
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			bool? flag2 = SPRequestParameterUtility.TryGetValue<bool?>(current.Request, "ForceSkip");
			if (flag2.HasValue)
			{
				flag = true;
				skipRedundantIndexedQueries = flag2.Value;
			}
		}
		using (new SPMonitoredScope("Throttling Error Recovery" + (flag ? (":ForceSkip=" + skipRedundantIndexedQueries) : string.Empty), 1000u, new SPSqlQueryCounter()))
		{
			IndexedQuery indexedFallbackQueryCandidate = null;
			if (SPViewScope.RecursiveAll == ListQueryScope)
			{
				CalculateApplicableIndexedQueries();
				indexedFallbackQueryCandidate = RetryIndexedQueries();
			}
			if (HasCurrentLargeListException || applicableIndexedQueriesCache.Count == 0 || applicableIndexedQueriesCache.Count == skippedQueryCount)
			{
				if (SPViewScope.RecursiveAll == ListQueryScope)
				{
					ExecuteFallbackQuery(indexedFallbackQueryCandidate);
				}
				GenerateFallbackRecoverySuggestionInfoDetails();
			}
		}
	}

	private void GenerateFallbackRecoverySuggestionInfoDetails()
	{
		if (List == null || applicableIndexedQueriesCache == null)
		{
			return;
		}
		FieldIndexDictionary availableIndicesForList = FieldIndexDictionary.GetAvailableIndicesForList(List);
		unusedIndexedFields = new NameValueCollection();
		usedIndexedInClauseFields = new NameValueCollection();
		unsuccessfulIndexedFields = new NameValueCollection();
		foreach (IndexedQuery item in applicableIndexedQueriesCache)
		{
			FieldIndexRef indexToUse = item.IndexToUse;
			unsuccessfulIndexedFields.Add(indexToUse.FieldName, indexToUse.ToString());
			if (indexToUse.IsCompoundIndex)
			{
				unsuccessfulIndexedFields.Add(indexToUse.FieldNameSecondary, indexToUse.ToString());
			}
			if (availableIndicesForList.Contains(indexToUse.FieldIndexKey))
			{
				availableIndicesForList.Remove(indexToUse.FieldIndexKey);
			}
			QueryClauseCollection indexedQueryClauses = item.IndexedQueryClauses;
			foreach (QueryClause item2 in indexedQueryClauses)
			{
				if (item2.IsIn && item2.TermIncludeDescendents && !item2.IsEqualityForIndexing)
				{
					usedIndexedInClauseFields.Add(item2.FieldName, item2.ToString());
				}
			}
		}
		foreach (FieldIndexRef item3 in availableIndicesForList)
		{
			if (unsuccessfulIndexedFields.GetValues(item3.FieldName) == null && contextParsedQueryShared != null && !contextParsedQueryShared.AndedClauseLookup.Contains(item3.FieldName))
			{
				unusedIndexedFields.Add(item3.FieldName, item3.ToString());
			}
			else if (item3.IsCompoundIndex && unsuccessfulIndexedFields.GetValues(item3.FieldNameSecondary) == null && contextParsedQueryShared != null && !contextParsedQueryShared.AndedClauseLookup.Contains(item3.FieldNameSecondary))
			{
				unusedIndexedFields.Add(item3.FieldNameSecondary, item3.ToString());
			}
		}
	}

	internal static Control CreateSimplePartialResutlsWarningControl()
	{
		Literal literal = new Literal();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<table cellpadding='2' cellspacing='0' width='100%' class='ms-informationbar s4-status-s3 ms-status-msg ms-status-yellow' style='margin-bottom: 5px;' border='0'><tbody><tr><td>");
		stringBuilder.Append("<DIV><STRONG>");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(GetThrottlingText(SPViewScope.RecursiveAll)));
		stringBuilder.Append("</STRONG></DIV>");
		stringBuilder.Append("</td></tr></tbody></table>");
		literal.Text = SPHttpUtility.NoEncode(stringBuilder.ToString());
		return literal;
	}

	internal static string GetThrottlingText(SPViewScope scopeOfThrottledQuery)
	{
		if (IsRecursiveScope(scopeOfThrottledQuery))
		{
			return StringResourceManager.GetString("ListQueryExecution_FallbackMessage_Intro");
		}
		return StringResourceManager.GetString("ListQueryExecution_FallbackMessage_ThrottledFolder");
	}

	internal static bool IsRecursiveScope(SPViewScope scopeOfThrottledQuery)
	{
		if (SPViewScope.Recursive != scopeOfThrottledQuery)
		{
			return SPViewScope.RecursiveAll == scopeOfThrottledQuery;
		}
		return true;
	}

	private void ExecuteFallbackQuery(IndexedQuery indexedFallbackQueryCandidate)
	{
		FieldIndexRef fieldIndexRef = null;
		string text = string.Empty;
		if (indexedFallbackQueryCandidate != null)
		{
			text = indexedFallbackQueryCandidate.GenerateIndexedFallbackQueryXml(Web, List, ListQueryScope);
			if (indexedFallbackQueryCandidate.FallbackLowerLimitID > -1)
			{
				partialResultsLowerLimitId = indexedFallbackQueryCandidate.FallbackLowerLimitID;
			}
			fieldIndexRef = indexedFallbackQueryCandidate.IndexToUse;
		}
		if (string.IsNullOrEmpty(text))
		{
			text = contextParsedQueryShared.GenerateCamlXmlWithSimpleFallback(Web, List, ListQueryScope, out partialResultsLowerLimitId);
			fieldIndexRef = FieldIndexRef.NoIndex;
		}
		if (fieldIndexRef == null)
		{
			fieldIndexRef = FieldIndexRef.NoIndex;
		}
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		indexUsed = fieldIndexRef;
		contextCurrentCamlQuery = text;
		ULS.SendTraceTag(1647851063u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "ExecuteFallbackQuery CAML Index[{0}][{1}] Due to previous exception[{2}]", fieldIndexRef.ToString(), text, (LastQueryExecutionException == null) ? "{No Exception Found}" : LastQueryExecutionException.Message);
		StaticScopeValue staticScopeValue = new StaticScopeValue("Fallback CAML", text, "The reorganized CAML for a fallback Query");
		using (SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Fallback Query:" + fieldIndexRef.FieldIndexKey, 200u, new SPSqlQueryCounter(), staticScopeValue))
		{
			queryExecutionException = queryExecutionCallback(text, indexUsed, isPartialResultsFallback: true, this);
			if (queryExecutionException != null)
			{
				if (queryExecutionException is SPQueryThrottledException)
				{
					sPMonitoredScope.Name += ":ERROR";
					staticScopeValue.Value = string.Concat(staticScopeValue.Value, " fallback was unexpectedly throttled.  The fallback lowerlimitID condition did not allow the query to succeed.");
				}
				else
				{
					sPMonitoredScope.Name += ":ERROR";
					staticScopeValue.Value = string.Concat(staticScopeValue.Value, " ERROR: Unexpected Exception (not simply a throttled query) - ", queryExecutionException.ToString());
				}
			}
		}
		staticScopeValue.Dispose();
	}

	private IndexedQuery RetryIndexedQueries()
	{
		IndexedQuery indexedQuery = null;
		int num = 0;
		skippedQueryCount = 0;
		QueryClauseCollectionComparer queryClauseCollectionComparer = new QueryClauseCollectionComparer();
		Dictionary<string, FieldIndexRef> dictionary = new Dictionary<string, FieldIndexRef>();
		checked
		{
			foreach (IndexedQuery item in applicableIndexedQueriesCache)
			{
				string text = ((item.IndexToUse == null) ? "{Query not indexed}" : item.IndexToUse.FieldIndexKey);
				text = "[" + num.ToString(CultureInfo.InvariantCulture) + "]" + text;
				contextCurrentCamlQuery = item.GenerateIndexedQueryXml();
				indexUsed = item.IndexToUse;
				bool flag = false;
				string text2 = string.Empty;
				if (item.IndexToUse.IsCompoundIndex)
				{
					if (dictionary.ContainsKey(item.IndexKey))
					{
						flag = true;
						text2 = dictionary[item.IndexKey].ToString();
					}
					else
					{
						dictionary[item.IndexToUse.FieldName] = item.IndexToUse;
						dictionary[item.IndexToUse.FieldNameSecondary] = item.IndexToUse;
						dictionary[item.IndexToUse.FieldIndexKey] = item.IndexToUse;
						string key = item.IndexToUse.FieldNameSecondary + "+" + item.IndexToUse.FieldName;
						dictionary[key] = item.IndexToUse;
					}
				}
				else if (dictionary.ContainsKey(item.IndexToUse.FieldName))
				{
					flag = true;
					text2 = dictionary[item.IndexToUse.FieldName].ToString();
				}
				else if (originalOrderedClauses.Count < 2 && !item.IsUnfilteredOrderByIndex && queryClauseCollectionComparer.Compare(item.ParsedQuery.AllAndedClauses, originalOrderedClauses) == 0 && queryClauseCollectionComparer.Compare(item.ParsedQuery.AllAndedWithIndexClauses, originalOrderedWithIndexClauses) == 0)
				{
					flag = true;
					text2 = "{Original CAML Query}";
				}
				ULS.SendTraceTag(1647851064u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "MDNContext Retry[{0}]: IndexChosen[{1}] - {2}]  Due to previous exception: [{3}]", num.ToString(CultureInfo.InvariantCulture), item.ToString(), (flag ? "Skipping equivalent CAML: [" : "Rewriting CAML to: [") + CurrentCamlQuery, (LastQueryExecutionException == null) ? "{No Exception Found}" : LastQueryExecutionException.Message);
				StaticScopeValue staticScopeValue = new StaticScopeValue("Indexed CAML", item.ToString() + " - " + CurrentCamlQuery, "The reorganized CAML using this list index");
				using (SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Retry Index" + text, 200u, new SPSqlQueryCounter(), staticScopeValue))
				{
					if (!flag || !SkipRedundantIndexedQueries)
					{
						queryExecutionException = queryExecutionCallback(CurrentCamlQuery, IndexUsed, isPartialResultsFallback: false, this);
						if (queryExecutionException == null)
						{
							sPMonitoredScope.Name += " : SUCCESS";
						}
						else if (queryExecutionException is SPQueryThrottledException)
						{
							staticScopeValue.Value = string.Concat(staticScopeValue.Value, " was throttled because the indexed clause was not selective enough.  Will continue to try any remaining possible indexed queries.");
						}
						else
						{
							sPMonitoredScope.Name += " : ERROR";
							staticScopeValue.Value = string.Concat(staticScopeValue.Value, " ERROR: Unexpected Exception (not simply a throttled query) - ", queryExecutionException.ToString());
						}
					}
					else
					{
						skippedQueryCount++;
						sPMonitoredScope.Name = "Skip Index" + text;
						staticScopeValue.Value = "Skipping because equivalent indexed CAML [" + text2 + "] was already attempted: " + staticScopeValue.Value;
					}
				}
				staticScopeValue.Dispose();
				if (indexedQuery == null && item.SupportsIndexedFallbackQuery)
				{
					indexedQuery = item;
					ULS.SendTraceTag(1647851065u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Caching the first indexed query that can support fallback: [{1}]", indexedQuery.ToString());
				}
				if (!flag)
				{
					if (queryExecutionException == null)
					{
						return indexedQuery;
					}
					if (!IsLargeListException(queryExecutionException))
					{
						return indexedQuery;
					}
				}
				num++;
			}
			return indexedQuery;
		}
	}

	private void CalculateApplicableIndexedQueries()
	{
		StaticScopeValue staticScopeValue = new StaticScopeValue("Applicable Indices", 0, "A list of the different list indices found that can be used for the current list view CAML query.");
		using (new SPMonitoredScope("Find Applicable Indexed Queries", 5u, staticScopeValue, new SPSqlQueryCounter()))
		{
			applicableIndexedQueriesCache = IndexedQuery.GetApplicableIndexedQueries(contextParsedQueryShared, List);
			staticScopeValue.Value = applicableIndexedQueriesCache.ToString() + " from CAML: " + OriginalCamlQuery;
			QueryClauseCollection allAndedClauses = contextParsedQueryShared.AllAndedClauses;
			ULS.SendTraceTag(1647851105u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Calculated applicable Indexed Queries[{0}] in Count[{1}] AndedClauses[{2}] Parsed from CAML[{3}]", applicableIndexedQueriesCache.ToString(), allAndedClauses.Count.ToString(CultureInfo.InvariantCulture), allAndedClauses.ToString(), OriginalCamlQuery);
		}
		staticScopeValue.Dispose();
	}
}
