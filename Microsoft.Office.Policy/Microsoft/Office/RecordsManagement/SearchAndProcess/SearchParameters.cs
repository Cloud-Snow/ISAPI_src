using System;
using System.Collections.Generic;

namespace Microsoft.Office.RecordsManagement.SearchAndProcess;

public class SearchParameters : ISearchParameters3, ISearchParameters2, ISearchParameters
{
	private string m_strKeywordQuery;

	private string m_strScope;

	private string m_strContextualScopeUrl;

	private string m_strContextualScopePath;

	private bool m_fTrimDuplicates;

	private bool m_fEnableStemming;

	private bool m_fNoiseIgnored = true;

	private bool m_enableQueryRules = true;

	private bool m_enableResultTableStacking;

	private int? m_LCID = null;

	private HashSet<string> searchProperties = new HashSet<string>();

	private int pageSize;

	public string KeywordQuery
	{
		get
		{
			return m_strKeywordQuery;
		}
		set
		{
			m_strKeywordQuery = value;
		}
	}

	public string Scope
	{
		get
		{
			return m_strScope;
		}
		set
		{
			m_strScope = value;
		}
	}

	public string ContextualScopeUrl
	{
		get
		{
			return m_strContextualScopeUrl;
		}
		set
		{
			m_strContextualScopeUrl = value;
		}
	}

	public string ContextualScopePath
	{
		get
		{
			return m_strContextualScopePath;
		}
		set
		{
			m_strContextualScopePath = value;
		}
	}

	public bool TrimDuplicates
	{
		get
		{
			return m_fTrimDuplicates;
		}
		set
		{
			m_fTrimDuplicates = value;
		}
	}

	public bool EnableStemming
	{
		get
		{
			return m_fEnableStemming;
		}
		set
		{
			m_fEnableStemming = value;
		}
	}

	public bool NoiseIgnored
	{
		get
		{
			return m_fNoiseIgnored;
		}
		set
		{
			m_fNoiseIgnored = value;
		}
	}

	public bool EnableQueryRules
	{
		get
		{
			return m_enableQueryRules;
		}
		set
		{
			m_enableQueryRules = value;
		}
	}

	public bool EnableResultTableStacking
	{
		get
		{
			return m_enableResultTableStacking;
		}
		set
		{
			m_enableResultTableStacking = value;
		}
	}

	public int? LCID
	{
		get
		{
			return m_LCID;
		}
		set
		{
			m_LCID = value;
		}
	}

	public HashSet<string> SearchProperties
	{
		get
		{
			return searchProperties;
		}
		set
		{
			if (value == null)
			{
				searchProperties = new HashSet<string>();
			}
			else
			{
				searchProperties = value;
			}
		}
	}

	public int PageSize
	{
		get
		{
			return pageSize;
		}
		set
		{
			if (value < 0)
			{
				throw new ArgumentException("pageSize");
			}
			pageSize = value;
		}
	}
}
