using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.WebControls;

internal class KeywordQueryReader : Microsoft.Office.Server.Search.WebControls.QueryReader
{
	private const string SharedKeywordQueryReaderKeySuffix = "_Shared_QueryReader";

	private HttpContext _Context;

	private string _Keywords = string.Empty;

	private string _FixedQuery = string.Empty;

	private QueryId _QueryId;

	private string _Scope = string.Empty;

	private string _ContextualScope = string.Empty;

	private string _ContextualScopeUrl = string.Empty;

	private string _DefaultSort = string.Empty;

	private int _StartAt = 1;

	private short _ForwardPages;

	private string _AppendedQuery = string.Empty;

	private string _RankingModelID = string.Empty;

	private int _QueryLanguageID = -1;

	private int _ExpandSubstrate = -1;

	private bool _IsPeopleScope;

	private bool _HasPeopleSort;

	private string _RefinementFilters = string.Empty;

	private string _SimilarTo = string.Empty;

	private string _SimilarType = string.Empty;

	private bool _SimilarSort = true;

	private long _TrimDuplicatesIncludeId;

	public string Keywords
	{
		get
		{
			EnsureInitialized();
			return _Keywords;
		}
	}

	public string FixedQuery
	{
		get
		{
			return _FixedQuery;
		}
		set
		{
			_FixedQuery = value;
		}
	}

	public bool IsFirstPage
	{
		get
		{
			EnsureInitialized();
			return _StartAt <= 1;
		}
	}

	public bool IsPeopleScope
	{
		get
		{
			EnsureInitialized();
			return _IsPeopleScope;
		}
		set
		{
			EnsureInitialized();
			_IsPeopleScope = value;
		}
	}

	public string Scope
	{
		get
		{
			EnsureInitialized();
			return _Scope;
		}
		set
		{
			EnsureInitialized();
			_Scope = value;
		}
	}

	public string ContextualScopeUrl
	{
		get
		{
			EnsureInitialized();
			return _ContextualScopeUrl;
		}
	}

	public string ContextualScope
	{
		get
		{
			EnsureInitialized();
			return _ContextualScope;
		}
	}

	public int StartAt
	{
		get
		{
			EnsureInitialized();
			return _StartAt;
		}
	}

	public string DefaultSort
	{
		get
		{
			EnsureInitialized();
			return _DefaultSort;
		}
		set
		{
			EnsureInitialized();
			_DefaultSort = value;
		}
	}

	public string RankingModelID
	{
		get
		{
			EnsureInitialized();
			return _RankingModelID;
		}
		set
		{
			EnsureInitialized();
			_RankingModelID = value;
		}
	}

	public int QueryLanguageID
	{
		get
		{
			EnsureInitialized();
			return _QueryLanguageID;
		}
		set
		{
			EnsureInitialized();
			_QueryLanguageID = value;
		}
	}

	public int ExpandSubstrate
	{
		get
		{
			EnsureInitialized();
			return _ExpandSubstrate;
		}
		set
		{
			EnsureInitialized();
			_ExpandSubstrate = value;
		}
	}

	public bool HasPeopleSort
	{
		get
		{
			EnsureInitialized();
			return _HasPeopleSort;
		}
		set
		{
			EnsureInitialized();
			_HasPeopleSort = value;
		}
	}

	public short ForwardPages
	{
		get
		{
			return _ForwardPages;
		}
		set
		{
			_ForwardPages = value;
		}
	}

	public string AppendedQuery
	{
		get
		{
			return _AppendedQuery;
		}
		set
		{
			_AppendedQuery = value;
		}
	}

	public string RefinementFilters
	{
		get
		{
			EnsureInitialized();
			return _RefinementFilters;
		}
	}

	public string SimilarTo
	{
		get
		{
			EnsureInitialized();
			return _SimilarTo;
		}
	}

	public string SimilarType
	{
		get
		{
			EnsureInitialized();
			return _SimilarType;
		}
	}

	public bool SimilarSort
	{
		get
		{
			EnsureInitialized();
			return _SimilarSort;
		}
	}

	public long TrimDuplicatesIncludeId
	{
		get
		{
			EnsureInitialized();
			return _TrimDuplicatesIncludeId;
		}
	}

	public KeywordQueryReader(HttpContext context)
	{
		_Context = context;
		_QueryId = QueryId.Query1;
	}

	public KeywordQueryReader(HttpContext context, QueryId queryId)
	{
		_Context = context;
		_QueryId = queryId;
	}

	public static Microsoft.Office.Server.Search.WebControls.KeywordQueryReader GetInstance(Page CurrentPage)
	{
		return GetInstance(CurrentPage, QueryId.Query1);
	}

	public static Microsoft.Office.Server.Search.WebControls.KeywordQueryReader GetInstance(Page CurrentPage, QueryId queryId)
	{
		if (CurrentPage == null || CurrentPage.Items == null)
		{
			return null;
		}
		string key = CurrentPage.UniqueID + "_Shared_QueryReader" + queryId;
		Microsoft.Office.Server.Search.WebControls.KeywordQueryReader keywordQueryReader = null;
		if (CurrentPage.Items.Contains(key))
		{
			keywordQueryReader = CurrentPage.Items[key] as Microsoft.Office.Server.Search.WebControls.KeywordQueryReader;
		}
		if (keywordQueryReader == null)
		{
			keywordQueryReader = new Microsoft.Office.Server.Search.WebControls.KeywordQueryReader(HttpContext.Current, queryId);
			CurrentPage.Items[key] = keywordQueryReader;
		}
		return keywordQueryReader;
	}

	protected override void Initialize()
	{
		if (_Context == null || _Context.Request == null || _Context.Request.QueryString == null)
		{
			_Initialized = true;
			return;
		}
		NameValueCollection queryString = _Context.Request.QueryString;
		string param = null;
		try
		{
			param = "k";
			if (queryString[param] != null)
			{
				_Keywords = queryString[param];
			}
			param = "r";
			string text = queryString[param];
			string pattern = "(?<filter>\"?owstaxId[^=]+=#0?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})(:\"[^\"]*\")?";
			text = queryString[param];
			if (text != null)
			{
				text = Regex.Replace(text, pattern, "${filter}");
				_RefinementFilters = text;
			}
			ReadStartAtParameter(ref param);
			ULS.SendTraceTag(1684943987u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "FetchDataFromURL start at(outside if): {0} param: {1}", _StartAt.ToString(), param);
			param = "s";
			if (queryString[param] != null)
			{
				_Scope = queryString[param];
			}
			param = "u";
			if (queryString[param] != null)
			{
				_ContextualScopeUrl = queryString[param];
			}
			param = "cs";
			if (queryString[param] != null)
			{
				_ContextualScope = queryString[param];
			}
			param = "sortsimilar";
			if (queryString[param] != null && !(_SimilarSort = bool.TryParse(queryString[param], out _SimilarSort)))
			{
				ULS.SendTraceTag(1684943988u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "could not read SimilarTo parameter as int. Setting to true!");
				_SimilarSort = true;
			}
			param = "similartype";
			if (queryString[param] != null)
			{
				_SimilarType = queryString[param];
			}
			param = "similarto";
			if (queryString[param] != null)
			{
				_SimilarTo = queryString[param];
			}
			param = "dupid";
			if (queryString[param] != null)
			{
				long.TryParse(queryString[param], out _TrimDuplicatesIncludeId);
			}
			param = Microsoft.Office.Server.Search.WebControls.SearchCommon.m_csQIViewArr[(int)_QueryId];
			if (queryString[param] != null)
			{
				_DefaultSort = queryString[param];
			}
			if (_QueryId == QueryId.Query1)
			{
				param = "a";
				if (queryString[param] != null)
				{
					_AppendedQuery = queryString[param];
				}
			}
			param = Microsoft.Office.Server.Search.WebControls.SearchCommon.m_csQIRankingModelIDArr[(int)_QueryId];
			if (queryString[param] != null)
			{
				_RankingModelID = queryString[param];
			}
			else if (_QueryId == QueryId.Query1)
			{
				param = "rm";
				if (queryString[param] != null)
				{
					_RankingModelID = queryString[param];
				}
			}
			param = Microsoft.Office.Server.Search.WebControls.SearchCommon.QIQueryLanguageIDArr[(int)_QueryId];
			if (queryString[param] != null)
			{
				if (!int.TryParse(queryString[param], out _QueryLanguageID))
				{
					_QueryLanguageID = -1;
				}
			}
			else if (_QueryId == QueryId.Query1)
			{
				param = "ql";
				if (queryString[param] != null && !int.TryParse(queryString[param], out _QueryLanguageID))
				{
					_QueryLanguageID = -1;
				}
			}
			param = Microsoft.Office.Server.Search.WebControls.SearchCommon.QIHasSortArr[(int)_QueryId];
			if (queryString[param] != null)
			{
				if (!bool.TryParse(queryString[param], out _HasPeopleSort))
				{
					_HasPeopleSort = false;
				}
			}
			else if (_QueryId == QueryId.Query1)
			{
				param = "hs";
				if (queryString[param] != null && !bool.TryParse(queryString[param], out _HasPeopleSort))
				{
					_HasPeopleSort = false;
				}
			}
			param = "e";
			if (queryString[param] != null && !int.TryParse(queryString[param], out _ExpandSubstrate))
			{
				_ExpandSubstrate = -1;
			}
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException)
		{
			throw;
		}
		catch (Exception)
		{
			throw new Microsoft.Office.Server.Search.WebControls.SrhdcException(string.Format(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InvalidUrl), param), 0);
		}
	}

	private string ReadStartAtParameter(ref string param)
	{
		param = Microsoft.Office.Server.Search.WebControls.SearchCommon.m_csQIStartAtArr[(int)_QueryId];
		int startAt = 1;
		string text = _Context.Request.QueryString[param];
		if (text != null)
		{
			try
			{
				startAt = Convert.ToInt32(text, CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InvalidStartAtQueryExceptionMsg_Error), new object[1] { text });
				ULS.SendTraceTag(1684943989u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, text2);
				throw new Microsoft.Office.Server.Search.WebControls.SrhdcException(text2, 0);
			}
		}
		else if (_QueryId == QueryId.Query1)
		{
			param = "start";
			text = _Context.Request.QueryString[param];
			if (text != null)
			{
				try
				{
					startAt = Convert.ToInt32(text, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
					string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchResults_InvalidStartAtQueryExceptionMsg_Error), new object[1] { text });
					ULS.SendTraceTag(1684943990u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, text);
					throw new Microsoft.Office.Server.Search.WebControls.SrhdcException(message, 0);
				}
			}
		}
		_StartAt = startAt;
		return param;
	}

	internal string GetSearchedQueryString()
	{
		string text = string.Empty;
		string text2 = Keywords;
		if (!string.IsNullOrEmpty(FixedQuery) && _QueryId != QueryId.Query1)
		{
			text2 = FixedQuery;
		}
		if (!string.IsNullOrEmpty(text2))
		{
			text = text + "?k=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(text2);
		}
		if (!string.IsNullOrEmpty(Scope))
		{
			text = text + "&s=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(Scope);
		}
		else if (IsPeopleScope)
		{
			string scopeNameByScopeID = Microsoft.Office.Server.Search.WebControls.SearchCommon.GetScopeNameByScopeID(0);
			if (!string.IsNullOrEmpty(scopeNameByScopeID))
			{
				text = text + "&s=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(scopeNameByScopeID);
			}
		}
		if (!string.IsNullOrEmpty(ContextualScope))
		{
			text = text + "&cs=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(ContextualScope);
		}
		if (!string.IsNullOrEmpty(ContextualScopeUrl))
		{
			text = text + "&u=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(ContextualScopeUrl);
		}
		text = text + "&start=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(StartAt.ToString(CultureInfo.InvariantCulture));
		if (!string.IsNullOrEmpty(DefaultSort))
		{
			text = text + "&v=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(DefaultSort);
		}
		if (!string.IsNullOrEmpty(RankingModelID))
		{
			text = text + "&rm=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(RankingModelID);
		}
		if (QueryLanguageID != -1)
		{
			text = text + "&ql=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(QueryLanguageID.ToString(CultureInfo.InvariantCulture));
		}
		if (ExpandSubstrate > 0)
		{
			text = text + "&e=" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.UrlKeyValueEncode(ExpandSubstrate.ToString(CultureInfo.InvariantCulture));
		}
		if (text.Length > 0 && text[0] == '&')
		{
			text = "?" + text.Substring(1);
		}
		return text;
	}
}
