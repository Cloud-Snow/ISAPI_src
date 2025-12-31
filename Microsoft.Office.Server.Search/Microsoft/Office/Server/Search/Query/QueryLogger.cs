using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.Search.Query;

internal static class QueryLogger
{
	internal const int MaxInsertDelay = 300000;

	internal const int MaxQueueLength = 1000;

	internal const int MaxClicksInsertDelay = 300000;

	internal const int MaxClicksQueueLength = 1000;

	internal static DateTime MinDate = new DateTime(1900, 1, 1);

	internal static DateTime MaxDate = new DateTime(2079, 6, 5);

	private static readonly Regex s_parseReg = new Regex(Microsoft.Office.Server.Search.Query.KeywordQueryLexer.ParseRegexString, RegexOptions.ExplicitCapture | RegexOptions.Compiled);

	private static HybridDictionary m_pageImpressionQueues = new HybridDictionary();

	private static HybridDictionary m_clicksQueues = new HybridDictionary();

	internal static bool IsQueryLoggingEnabled(SearchContext searchContext)
	{
		if (searchContext == null)
		{
			return false;
		}
		SearchServiceApplication searchApplication = searchContext.SearchApplication;
		return IsQueryLoggingEnabled(searchApplication);
	}

	internal static bool IsQueryLoggingEnabled(SearchServiceApplication searchApp)
	{
		if (searchApp == null)
		{
			return false;
		}
		return searchApp.QueryLoggingEnabled;
	}

	internal static void SetQueryLoggingEnabled(SearchContext searchContext, bool enabled)
	{
		if (searchContext != null)
		{
			SearchServiceApplication searchApplication = searchContext.SearchApplication;
			SetQueryLoggingEnabled(searchApplication, enabled);
		}
	}

	internal static void SetQueryLoggingEnabled(SearchServiceApplication searchApp, bool enabled)
	{
		if (!(searchApp == null))
		{
			searchApp.QueryLoggingEnabled = enabled;
			searchApp.Update();
		}
	}

	internal static string NormalizeUrl(string url)
	{
		if (url == null)
		{
			return null;
		}
		try
		{
			return new Uri(url).ToString();
		}
		catch (UriFormatException)
		{
			return url;
		}
	}

	public static string NormalizeQueryString(string queryString)
	{
		if (queryString == null)
		{
			return string.Empty;
		}
		return s_parseReg.Replace(queryString.Trim(), (Match match) => (!match.Groups["ci"].Success) ? match.Value : match.Value.ToLowerInvariant());
	}

	internal static string ConcatenateScopes(string[] scopes)
	{
		if (scopes == null)
		{
			return null;
		}
		int num = scopes.Length;
		if (num > 1)
		{
			Array.Sort(scopes);
		}
		if (num > 0)
		{
			StringBuilder stringBuilder = new StringBuilder(scopes[0]);
			stringBuilder.Replace("\\", "\\\\");
			stringBuilder.Replace(";", "\\;");
			for (int i = 1; i < num; i++)
			{
				stringBuilder.Append(";");
				int length = stringBuilder.Length;
				stringBuilder.Append(scopes[i]);
				stringBuilder.Replace("\\", "\\\\", length, stringBuilder.Length - length);
				stringBuilder.Replace(";", "\\;", length, stringBuilder.Length - length);
			}
			return stringBuilder.ToString();
		}
		return null;
	}

	internal static string[] ParseScopes(string scopes)
	{
		if (scopes == null)
		{
			return null;
		}
		if (scopes.IndexOf(';') == -1 && scopes.IndexOf('\\') == -1)
		{
			return new string[1] { scopes };
		}
		List<string> list = new List<string>();
		int length = scopes.Length;
		bool flag = false;
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < length; i++)
		{
			char c = scopes[i];
			if (!flag)
			{
				switch (c)
				{
				case ';':
					list.Add(stringBuilder.ToString());
					stringBuilder = new StringBuilder();
					break;
				case '\\':
					flag = true;
					break;
				default:
					stringBuilder.Append(c);
					break;
				}
			}
			else
			{
				stringBuilder.Append(c);
				flag = false;
			}
		}
		list.Add(stringBuilder.ToString());
		return list.ToArray();
	}

	public static void RecordClick(SearchServiceApplication searchApp, QueryInfo info)
	{
		if (!IsQueryLoggingEnabled(searchApp))
		{
			ULS.SendTraceTag(1684877929u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Client attempted to record search click-through,      on the Shared Service Provider.");
			return;
		}
		Microsoft.Office.Server.Search.Query.ClicksQueue clicksQueue = null;
		clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
		if (clicksQueue == null)
		{
			lock (m_clicksQueues)
			{
				clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
				if (clicksQueue == null)
				{
					clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)(m_clicksQueues[searchApp.ApplicationName] = new Microsoft.Office.Server.Search.Query.ClicksQueue(searchApp, 1000, 300000));
				}
			}
		}
		clicksQueue.AddO14Click(info);
	}

	public static void RecordPageImpression(SearchServiceApplication searchApp, QueryLogPageImpression pageImpression, PageImpressionInfo info)
	{
		if (!IsQueryLoggingEnabled(searchApp))
		{
			ULS.SendTraceTag(299138u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Client attempted to record search click-through, but query logging is disabled on the Shared Service Provider.");
			return;
		}
		Microsoft.Office.Server.Search.Query.PageImpressionQueue pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)m_pageImpressionQueues[searchApp.ApplicationName];
		if (pageImpressionQueue == null)
		{
			lock (m_pageImpressionQueues)
			{
				pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)m_pageImpressionQueues[searchApp.ApplicationName];
				if (pageImpressionQueue == null)
				{
					pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)(m_pageImpressionQueues[searchApp.ApplicationName] = new Microsoft.Office.Server.Search.Query.PageImpressionQueue(searchApp, 1000, 300000));
				}
			}
		}
		pageImpressionQueue.AddPageImpression(pageImpression, info);
	}

	internal static Microsoft.Office.Server.Search.Query.PageImpressionQueue GetPageImpressionQueue(SearchServiceApplication searchApp)
	{
		Microsoft.Office.Server.Search.Query.PageImpressionQueue pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)m_pageImpressionQueues[searchApp.ApplicationName];
		if (pageImpressionQueue == null)
		{
			lock (m_pageImpressionQueues)
			{
				pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)m_pageImpressionQueues[searchApp.ApplicationName];
				if (pageImpressionQueue == null)
				{
					pageImpressionQueue = (Microsoft.Office.Server.Search.Query.PageImpressionQueue)(m_pageImpressionQueues[searchApp.ApplicationName] = new Microsoft.Office.Server.Search.Query.PageImpressionQueue(searchApp, 1000, 300000));
				}
			}
		}
		return pageImpressionQueue;
	}

	public static void RecordPageClick(SearchServiceApplication searchApp, QueryLogPageClick click, QueryLogImmediacyInfo immediacy)
	{
		if (!IsQueryLoggingEnabled(searchApp))
		{
			ULS.SendTraceTag(299139u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Client attempted to record search click-through, but query logging is disabled on the Shared Service Provider.");
			return;
		}
		Microsoft.Office.Server.Search.Query.ClicksQueue clicksQueue = null;
		clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
		if (clicksQueue == null)
		{
			lock (m_clicksQueues)
			{
				clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
				if (clicksQueue == null)
				{
					clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)(m_clicksQueues[searchApp.ApplicationName] = new Microsoft.Office.Server.Search.Query.ClicksQueue(searchApp, 1000, 300000));
				}
			}
		}
		if (clicksQueue.IsDailyLimitExceeded(click.TenantId))
		{
			return;
		}
		if (immediacy != null && !string.IsNullOrEmpty(immediacy.Url) && !string.IsNullOrEmpty(immediacy.Title) && !string.IsNullOrEmpty(immediacy.QueryString) && !string.IsNullOrEmpty(immediacy.UserName))
		{
			if (immediacy.TenantId == Guid.Empty)
			{
				immediacy.TenantId = SPServiceApplicationUtilities.DefaultPartitionId;
			}
			SqlSession searchSettingsStoreSqlSession = searchApp.SearchSettingsStoreSqlSession;
			SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandText = "INSERT INTO MSSQLogQuerySuggestion (queryString, title, url, userName, clickTime, tenantId, lcid, siteGuid, webGuid, sourceId) VALUES (@query, @title, @url, @userName, @clickTime, @tenantId, @lcid, @siteGuid, @webGuid, @sourceId)";
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.Parameters.Add("@query", SqlDbType.NVarChar).Value = immediacy.QueryString;
			sqlCommand.Parameters.Add("@title", SqlDbType.NVarChar).Value = immediacy.Title;
			sqlCommand.Parameters.Add("@url", SqlDbType.NVarChar).Value = immediacy.Url;
			sqlCommand.Parameters.Add("@userName", SqlDbType.NVarChar).Value = immediacy.UserName;
			sqlCommand.Parameters.Add("@clickTime", SqlDbType.DateTime).Value = click.ClickTime.ToUniversalTime();
			sqlCommand.Parameters.Add("@tenantId", SqlDbType.UniqueIdentifier).Value = immediacy.TenantId;
			sqlCommand.Parameters.Add("@lcid", SqlDbType.Int).Value = immediacy.LCID;
			sqlCommand.Parameters.Add("@siteGuid", SqlDbType.UniqueIdentifier).Value = immediacy.SiteGuid;
			sqlCommand.Parameters.Add("@webGuid", SqlDbType.UniqueIdentifier).Value = immediacy.WebGuid;
			sqlCommand.Parameters.Add("@sourceId", SqlDbType.UniqueIdentifier).Value = immediacy.SourceId;
			searchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
		}
		clicksQueue.AddClick(click);
	}

	internal static Microsoft.Office.Server.Search.Query.ClicksQueue GetPageClicksQueue(SearchServiceApplication searchApp)
	{
		Microsoft.Office.Server.Search.Query.ClicksQueue clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
		if (clicksQueue == null)
		{
			lock (m_clicksQueues)
			{
				clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)m_clicksQueues[searchApp.ApplicationName];
				if (clicksQueue == null)
				{
					clicksQueue = (Microsoft.Office.Server.Search.Query.ClicksQueue)(m_clicksQueues[searchApp.ApplicationName] = new Microsoft.Office.Server.Search.Query.ClicksQueue(searchApp, 1000, 300000));
				}
			}
		}
		return clicksQueue;
	}
}
