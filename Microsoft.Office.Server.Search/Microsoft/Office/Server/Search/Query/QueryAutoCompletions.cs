using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Text;
using Microsoft.Ceres.ContentEngine.Util;
using Microsoft.Ceres.Flighting;
using Microsoft.Ceres.NlpBase.Dictionaries;
using Microsoft.Ceres.NlpBase.DictionaryInterface;
using Microsoft.Ceres.NlpBase.LanguageAndEncodingDetection;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal class QueryAutoCompletions
{
	private const int DictionaryMinScore = 180;

	private const int MaximumEditDistance = 0;

	private const double MinimunSimilarity = 0.7;

	private const int ExactPrefixLength = 2;

	private int currentCursorPosition;

	private int maxNumberOfQueryCompletions;

	private string sources;

	private readonly QueryCompletion queryCompletion = new QueryCompletion(new List<ICompletion>
	{
		CompletionFactory.Instance.Get(CompletionSourceType.PersonalQuery, new AssemblyName("Microsoft.QueryAutoCompletion.PersonalizedQueryLogs"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.Query, new AssemblyName("Microsoft.QueryAutoCompletion.QueryLogs"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.Content, new AssemblyName("Microsoft.System_Dictionaries_Spellcheck_align"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.People, new AssemblyName("Microsoft.QueryAutoCompletion.PersonalizedPeople"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.People, new AssemblyName("Microsoft.QueryAutoCompletion.People"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.Tag, new AssemblyName("Microsoft.QueryAutoCompletion.Tags"), 0, 0.7, 2),
		CompletionFactory.Instance.Get(CompletionSourceType.PersonalizedTag, new AssemblyName("Microsoft.QueryAutoCompletion.PersonalizedTags"), 0, 0.7, 2)
	});

	private string queryText;

	private CultureInfo queryCulture;

	private SearchServiceApplication searchApp;

	private Guid tenantId;

	private Guid siteId;

	private Guid webId;

	private Guid sourceId;

	private DateTime filterUserTimestamp = DateTime.MinValue;

	public QueryAutoCompletions(QueryProperties q, int numberOfCompletions, string selectedSources, int cursorPosition)
	{
		queryText = q.QueryText;
		sources = selectedSources;
		currentCursorPosition = cursorPosition;
		queryCulture = q.Culture;
		tenantId = (q.PartitionId.Equals(Guid.Empty) ? SearchObjectOwner.DefaultTenantId : q.PartitionId);
		siteId = q.SiteId;
		webId = q.WebId;
		sourceId = q.SourceId;
		maxNumberOfQueryCompletions = numberOfCompletions;
		searchApp = SearchServiceApplication.GetApplication((Guid)q[QueryProperties.SearchApplicationIdKey]);
		if (q.TryGetValue(QueryProperties.FilterUserTimestampKey, out var value))
		{
			filterUserTimestamp = (DateTime)value;
		}
		if (sourceId == Guid.Empty)
		{
			sourceId = Guid.Parse("8413CD39-2156-4E00-B54D-11EFD9ABDB89");
		}
	}

	public QueryAutoCompletionResults GetQueryCompletions()
	{
		if (queryText == null)
		{
			throw new ArgumentNullException("QueryText");
		}
		bool flag = VariantConfiguration.IsFeatureEnabled(ExpFeatureId.QueryCompletionsOff);
		bool querySuggestionsEnabled = searchApp.QuerySuggestionsEnabled;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(3773205u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryCompletion: GetQueryCompletions called for query: {0}, Max No of Completions: {1}, QuerySuggestionsEnabled: {2}, QueryCompletionsOff flight: {3}", queryText, maxNumberOfQueryCompletions, querySuggestionsEnabled, flag);
		}
		string correlationId = ULS.CorrelationGetVisibleID().ToString();
		if (flag || !querySuggestionsEnabled)
		{
			return new QueryAutoCompletionResults(Enumerable.Empty<QueryAutoCompletion>(), Guid.Empty.ToString(), 0L);
		}
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		IEnumerable<QueryAutoCompletion> dictionaryBasedQueryCompletions = GetDictionaryBasedQueryCompletions();
		stopwatch.Stop();
		return new QueryAutoCompletionResults(dictionaryBasedQueryCompletions, correlationId, stopwatch.ElapsedMilliseconds);
	}

	private IEnumerable<QueryAutoCompletion> GetDictionaryBasedQueryCompletions()
	{
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("TenantId", tenantId.ToString());
		dictionary.Add("UserId", LinguisticQueryProcessingUtils.NormalizeUserId(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName()));
		dictionary.Add("Language", LanguageFunctions.ToLanguageCode(queryCulture.Name));
		IReadOnlyDictionary<string, string> readOnlyDictionary = dictionary;
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(4048384u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryCompletion: TenantId: {0}, UserId: {1}, Normalized UserId: {2}, filterUserTimestamp: {3}", readOnlyDictionary["TenantId"], Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCurrentUserName(), readOnlyDictionary["UserId"], filterUserTimestamp);
		}
		List<QueryAutoCompletion> list = new List<QueryAutoCompletion>();
		try
		{
			QueryCompletion.CompletionFilterInfo completionFilterInfo = new QueryCompletion.CompletionFilterInfo
			{
				Timestamp = filterUserTimestamp
			};
			CompletionSourceType completionSourceType = ParseSourceTypes(sources);
			if ((completionSourceType & CompletionSourceType.PreFetch) != 0)
			{
				return PreFetchAutoCompletions(readOnlyDictionary, completionFilterInfo);
			}
			List<ICompletionResult> list2 = queryCompletion.GetCompletions(queryText, currentCursorPosition, readOnlyDictionary, maxNumberOfQueryCompletions, queryCulture, null, completionSourceType, completionFilterInfo).ToList();
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(3678432u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryCompletion: Sorting and creating list - {0} Entries: {1}", list2.Count, string.Join(";", list2));
			}
			for (int i = 0; i < Math.Min(maxNumberOfQueryCompletions, list2.Count); i++)
			{
				ICompletionResult completionResult = list2[i];
				if (completionResult.Score < 180.0)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
					{
						ULS.SendTraceTag(3678433u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "QueryCompletion: score of '{0}' is below 180", completionResult.Query);
					}
					break;
				}
				List<QueryAutoCompletionMatch> list3 = new List<QueryAutoCompletionMatch>();
				foreach (IMatchResult match in completionResult.Matches)
				{
					list3.Add(new QueryAutoCompletionMatch(match.MatchType.ToString(), match.Start, match.End - match.Start, match.MatchedItem, string.Join("/", match.Attributes.Select((KeyValuePair<string, string> m) => m.Key + "/" + m.Value).ToArray()), match.Score, match.Alternation, match.SourceName));
				}
				list.Add(new QueryAutoCompletion(list3, completionResult.Query, completionResult.CompletionSourceType.ToString(), completionResult.Score));
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(3678434u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryCompletion: Completions for query '{0}': {1}", queryText, string.Join(";", list));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3678435u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryCompletion: Caught Exception: {0}\n{1}", ex.Message, ex.StackTrace);
		}
		return list;
	}

	private IEnumerable<QueryAutoCompletion> PreFetchAutoCompletions(IReadOnlyDictionary<string, string> metaData, QueryCompletion.CompletionFilterInfo filterInfo)
	{
		List<QueryAutoCompletion> list = new List<QueryAutoCompletion>();
		Stopwatch stopwatch = new Stopwatch();
		stopwatch.Start();
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("TenantId", metaData["TenantId"]);
		Dictionary<string, string> metaData2 = dictionary;
		VerbatimLookUp verbatimLookUp = new VerbatimLookUp(new AssemblyName("Microsoft.QueryAutoCompletion.PreFetch"));
		IEnumerable<KeyValuePair<string, string>> source = verbatimLookUp.LookUp(metaData["UserId"], metaData2, filterInfo);
		stopwatch.Stop();
		KeyValuePair<string, string> keyValuePair = source.FirstOrDefault();
		if (string.IsNullOrWhiteSpace(keyValuePair.Value))
		{
			ULS.SendTraceTag(4569281u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "QueryCompletion: No PreFetch candidates for tenant:{0}, user:{1}", metaData["TenantId"], metaData["UserId"]);
			return new List<QueryAutoCompletion>();
		}
		ULS.SendTraceTag(4532313u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryCompletion: PreFetch candidates for tenant: {0}, user:{1}, look-up time: {2}ms, PreFetch size: {3}bytes", metaData["TenantId"], metaData["UserId"], stopwatch.ElapsedMilliseconds.ToString(), Encoding.Unicode.GetByteCount(keyValuePair.Value));
		list.Add(new QueryAutoCompletion(Enumerable.Empty<QueryAutoCompletionMatch>(), keyValuePair.Value, CompletionSourceType.PreFetch.ToString(), 0.0));
		return list;
	}

	private static CompletionSourceType ParseSourceTypes(string sources)
	{
		if (sources == null)
		{
			return CompletionSourceType.All;
		}
		try
		{
			return (CompletionSourceType)Enum.Parse(typeof(CompletionSourceType), sources, ignoreCase: true);
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(3678467u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "QueryCompletion: {0} is not a valid CompletionSourceType enumeration; will use all source types for matching.", sources);
			return CompletionSourceType.All;
		}
	}
}
