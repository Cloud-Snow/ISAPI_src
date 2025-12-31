using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Query;

internal class QuerySuggestion
{
	public const int MaxQueryCount = 1000000;

	private Guid _tenantId;

	private Guid _siteId;

	private Guid _webId;

	private Guid _sourceId;

	private int _iQueryId;

	private string _strQuery;

	private string _strTermToReplace;

	private string _strAcronymToMatch;

	private int _iTermCount;

	private int _iQueryCount;

	private int _iExactTermCount;

	private int _iCorrectPositionTermCount;

	private Microsoft.Office.Server.Search.Query.TokenDictionary _tokens;

	private Microsoft.Office.Server.Search.Query.PhraseToTokenTree _wbTokens;

	private bool _fNoCapitalization;

	private bool _fPersonalQuery;

	public Guid TenantId => _tenantId;

	public Guid SiteId => _siteId;

	public Guid WebId => _webId;

	public Guid SourceId => _sourceId;

	public string Query => _strQuery;

	public int QueryId => _iQueryId;

	public string TermToReplace => _strTermToReplace;

	public string Acronym => _strAcronymToMatch;

	public int TermCount => _iTermCount;

	public int QueryCount => _iQueryCount;

	public int ExactTermCount => _iExactTermCount;

	public int CorrectPositionTermCount => _iCorrectPositionTermCount;

	public bool PersonalQuery => _fPersonalQuery;

	public Microsoft.Office.Server.Search.Query.TokenDictionary Tokens => _tokens;

	public Microsoft.Office.Server.Search.Query.PhraseToTokenTree TokenTree => _wbTokens;

	public bool NoCapitalization
	{
		get
		{
			return _fNoCapitalization;
		}
		set
		{
			_fNoCapitalization = value;
		}
	}

	public QuerySuggestion(Guid tenantId, Guid siteId, Guid webId, Guid sourceId, int iQueryId, string strQuery, Microsoft.Office.Server.Search.Query.PhraseToTokenTree tokenTree, int iTermCount, string strTermToReplace, string strAcronymToMatch, int iQueryCount, int iExactTermCount, int iCorrectPositionTermCount, bool fPersonalQuery)
	{
		_tenantId = tenantId;
		_siteId = siteId;
		_webId = webId;
		_sourceId = sourceId;
		_iQueryId = iQueryId;
		_strQuery = strQuery;
		_iTermCount = iTermCount;
		_strTermToReplace = strTermToReplace;
		_strAcronymToMatch = strAcronymToMatch;
		_iQueryCount = ((iQueryCount > 1000000) ? 1000000 : iQueryCount);
		_iExactTermCount = iExactTermCount;
		_iCorrectPositionTermCount = iCorrectPositionTermCount;
		_fPersonalQuery = fPersonalQuery;
		_tokens = new Microsoft.Office.Server.Search.Query.TokenDictionary();
		tokenTree.ForEachNode(fIncludeInflections: true, delegate(Microsoft.Office.Server.Search.Query.TokenTreeNode token)
		{
			_tokens.AddToken(token);
			return Microsoft.Office.Server.Search.Query.PhraseToTokenTree.TraversalContinuation.ContinueAll;
		});
		_wbTokens = tokenTree;
	}

	public string GetCapitalizedQuery(SearchServiceApplication searchApp, CultureInfo queryCulture)
	{
		char[] array = _strQuery.ToCharArray();
		if (!_fNoCapitalization)
		{
			Microsoft.Office.Server.Search.Query.QuerySuggestions.s_CacheLock.AcquireReaderLock(-1);
			try
			{
				Microsoft.Office.Server.Search.Query.QuerySuggestionApplicationCache appCache = Microsoft.Office.Server.Search.Query.QuerySuggestions.GetAppCache(searchApp.Name);
				foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode token2 in _wbTokens.Tokens)
				{
					string token = token2.Token;
					if (appCache.IsAcronym(_tenantId, token.ToUpper(queryCulture)))
					{
						for (int i = token2.SrcPos; i < token2.SrcPos + token2.SrcLen; i++)
						{
							array[i] = char.ToUpper(array[i], queryCulture);
						}
					}
					else
					{
						array[token2.SrcPos] = char.ToUpper(array[token2.SrcPos], queryCulture);
					}
				}
			}
			finally
			{
				Microsoft.Office.Server.Search.Query.QuerySuggestions.s_CacheLock.ReleaseReaderLock();
			}
		}
		return new string(array);
	}
}
