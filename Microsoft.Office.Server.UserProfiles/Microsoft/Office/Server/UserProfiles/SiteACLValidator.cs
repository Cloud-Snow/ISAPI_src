using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class SiteACLValidator<T>
{
	private Dictionary<string, List<T>> m_dictSiteMemberships = new Dictionary<string, List<T>>(StringComparer.OrdinalIgnoreCase);

	private SearchServiceApplicationProxy m_SearchServiceApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private bool fSearchProvisioned = true;

	private List<string> m_webIdList = new List<string>();

	internal List<T> this[string webId] => m_dictSiteMemberships[webId];

	internal int Count => m_dictSiteMemberships.Count;

	internal SiteACLValidator()
		: this(SPServiceContext.Current)
	{
	}

	internal SiteACLValidator(SPServiceContext serviceContext)
	{
		SearchServiceApplicationProxy searchProxy = null;
		if (serviceContext != null)
		{
			m_UserProfileApplicationProxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
			try
			{
				searchProxy = (SearchServiceApplicationProxy)serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
			}
			catch (SearchServiceNotFoundException ex)
			{
				ULS.SendExceptionTag(1667904625u, ULSCat.msoulscat_SPS_UserProfiles, ex, "SiteACLValidator: Search Service not found: {0}.", ex);
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(1667904626u, ULSCat.msoulscat_SPS_UserProfiles, ex2, "SiteACLValidator: failure fetching search proxy: {0}.", ex2);
				throw;
			}
		}
		Initialize(searchProxy);
	}

	internal SiteACLValidator(SearchServiceApplicationProxy searchProxy)
	{
		Initialize(searchProxy);
	}

	private void Initialize(SearchServiceApplicationProxy searchProxy)
	{
		m_SearchServiceApplicationProxy = searchProxy;
		if (m_SearchServiceApplicationProxy == null)
		{
			fSearchProvisioned = false;
		}
	}

	internal void AddSite(string webId, T obj)
	{
		if (fSearchProvisioned)
		{
			if (!StringUtility.IsValidGuidFormat(webId))
			{
				ULS.SendTraceTag(1869051752u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SiteACLValidator.AddSite(): Invalid SiteID passed as input: {0}.", webId);
			}
			webId = ('{' + webId + '}').Replace("'", "''").ToUpperInvariant();
			if (!m_dictSiteMemberships.ContainsKey(webId))
			{
				m_dictSiteMemberships.Add(webId, new List<T>());
				m_webIdList.Add(webId);
			}
			m_dictSiteMemberships[webId].Add(obj);
		}
	}

	internal IEnumerable<T> TrimmedMemberships()
	{
		if (!fSearchProvisioned || m_dictSiteMemberships.Count == 0)
		{
			yield break;
		}
		string[] arrWebIds = m_webIdList.ToArray();
		checked
		{
			using KeywordQuery sqlRequest = new KeywordQuery(m_SearchServiceApplicationProxy);
			sqlRequest.Timeout = m_UserProfileApplicationProxy.SearchSecurityTrimmerTimeout;
			sqlRequest.WcfTimeout = sqlRequest.Timeout + 500;
			sqlRequest.SelectProperties.Add("WebId");
			int maxLen = sqlRequest.QueryProperties.QueryTextMaxLength;
			StringBuilder sbQuery = new StringBuilder(maxLen);
			int maxStringLengthBeforeSplit = maxLen - arrWebIds[0].Length - 20;
			int currentIndex = 0;
			while (currentIndex < arrWebIds.Length)
			{
				sbQuery.Length = 0;
				bool bFirst = true;
				for (; currentIndex < arrWebIds.Length; currentIndex++)
				{
					if (sbQuery.Length >= maxStringLengthBeforeSplit)
					{
						break;
					}
					if (!bFirst)
					{
						sbQuery.Append(" OR ");
					}
					bFirst = false;
					sbQuery.Append("(WebId=\"");
					sbQuery.Append(arrWebIds[currentIndex]);
					sbQuery.Append("\")");
				}
				ResultTableCollection sqlResult;
				try
				{
					sqlRequest.QueryText = sbQuery.ToString();
					sqlRequest.ResultTypes = ResultType.RelevantResults;
					sqlResult = sqlRequest.Execute();
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(1869051753u, ULSCat.msoulscat_SPS_UserProfiles, ex, "SiteACLValidator: failure issuing search request to trim site memberships.");
					break;
				}
				using ResultTable sqlSearchResults = sqlResult[ResultType.RelevantResults];
				while (sqlSearchResults.Read())
				{
					string webId = sqlSearchResults["WebId"] as string;
					m_dictSiteMemberships.TryGetValue(webId.ToUpperInvariant(), out var results);
					if (results != null)
					{
						foreach (T item in results)
						{
							yield return item;
						}
						m_dictSiteMemberships.Remove(webId);
					}
					else
					{
						ULS.SendTraceTag(1869051754u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SiteACLValidator: search request returned a site that was not requested: {0}.", webId);
					}
				}
			}
		}
	}
}
