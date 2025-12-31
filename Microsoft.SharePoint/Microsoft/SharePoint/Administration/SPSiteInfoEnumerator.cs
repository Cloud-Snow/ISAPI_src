using System;
using System.Collections;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Administration;

internal class SPSiteInfoEnumerator : IEnumerator<SPSiteInfo>, IDisposable, IEnumerator
{
	private enum SiteInfoFields
	{
		Min = 0,
		SiteId = 0,
		HostHeader = 1,
		ServerRelativeUrl = 2,
		SiteFlags = 3,
		DiskQuota = 4,
		TemplateId = 5,
		DiskUsed = 6,
		TimeCreated = 7,
		LastContentChange = 8,
		SiteSubscriptionId = 9,
		PlatformVersion = 10,
		SiteOwnerLogin = 11,
		SiteOwnerSystemUserKey = 12,
		AuditFlags = 13,
		SiteSecondaryOwnerLogin = 14,
		SiteOwnerName = 15,
		SiteSecondaryOwnerName = 16,
		StorageMetricsTotalSize = 17,
		StorageMetricsLastModified = 18,
		StorageMetricsDocSize = 19,
		StorageMetricsDocCount = 20,
		Max = 21
	}

	private const int CountLimit = 5000;

	private SPSiteQuery m_query;

	private SPWebApplication m_wa;

	private List<SPSiteInfo> m_rgsi;

	private int m_isi;

	private Uri m_uriPathFilter;

	private bool? m_bHostHeader;

	private string m_strPathLike;

	private string m_strFullUrlLike;

	private SPHostHeaderSiteUriScheme? m_uriScheme;

	public virtual SPSiteInfo Current
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_rgsi[m_isi];
		}
	}

	object IEnumerator.Current
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return Current;
		}
	}

	internal SPSiteInfoEnumerator(SPSiteQuery query)
	{
		m_query = query;
		m_wa = ((query.WebApplication != null) ? query.WebApplication : query.ContentDatabase.WebApplication);
		if (!string.IsNullOrEmpty(m_query.PathFilter))
		{
			m_uriPathFilter = new Uri(m_query.PathFilter);
			if (!m_uriPathFilter.IsAbsoluteUri)
			{
				throw new ArgumentException(WebPartPageResource.GetString("AbsoluteUriRequired"), "PathFilter");
			}
			m_uriScheme = SPHostHeaderSiteUri.SchemeFromUri(m_uriPathFilter);
			Uri requestUri = new Uri(m_uriPathFilter, new Uri("/", UriKind.Relative));
			if (SPFarm.Local == null)
			{
				throw new InvalidOperationException(SPResource.GetString("OperationInvalidInRemoteFarm"));
			}
			SPAlternateUrl alternateUrl;
			ISPSiteLookupInfo hostHeaderSiteInfo;
			bool lookupRequiredContext;
			SPWebApplication sPWebApplication = SPWebApplication.Lookup(SPFarm.Local, requestUri, fallbackToHttpContext: false, out alternateUrl, out hostHeaderSiteInfo, out lookupRequiredContext);
			m_bHostHeader = sPWebApplication == null || hostHeaderSiteInfo != null;
			if (m_bHostHeader.Value)
			{
				m_strPathLike = SPSite.GetHostHeaderLookupKey(m_uriPathFilter, m_wa.Farm);
			}
			else
			{
				m_strPathLike = m_uriPathFilter.AbsolutePath;
			}
			m_strFullUrlLike = m_uriPathFilter.AbsolutePath;
			m_strFullUrlLike = Regex.Replace(m_strFullUrlLike, "[[]", "[[]");
			m_strFullUrlLike = Regex.Replace(m_strFullUrlLike, "[%]", "[%]");
			m_strFullUrlLike = Regex.Replace(m_strFullUrlLike, "[_]", "[_]");
			m_strFullUrlLike += "%";
			if (m_strFullUrlLike.Length > 0 && m_strFullUrlLike.Substring(0, 1) == "/")
			{
				m_strFullUrlLike = m_strFullUrlLike.Substring(1, m_strFullUrlLike.Length - 1);
			}
		}
		m_rgsi = new List<SPSiteInfo>();
		ResetPosition();
	}

	private bool NeedMore()
	{
		return m_isi >= m_rgsi.Count;
	}

	private void FillBuffer()
	{
		Guid guid;
		Guid guid2;
		if (m_rgsi.Count == 0)
		{
			guid = m_query.DatabaseIdStart;
			guid2 = m_query.SiteIdStart;
		}
		else
		{
			SPSiteInfo sPSiteInfo = m_rgsi[m_rgsi.Count - 1];
			guid = sPSiteInfo.DatabaseId;
			guid2 = sPSiteInfo.SiteId;
		}
		ClearBuffer();
		List<Guid> list = null;
		if (m_query.ContentDatabase != null)
		{
			list = new List<Guid>();
			list.Add(m_query.ContentDatabase.Id);
		}
		else
		{
			list = m_wa.Farm.ConfigurationDatabase.GetSiteInfoDatabases(m_wa, m_strPathLike, m_query.SiteSubscriptionId, m_bHostHeader, m_uriScheme, guid, guid2);
		}
		foreach (Guid item in list)
		{
			if (!QueryContentDatabase(item, (item == guid) ? guid2 : Guid.Empty))
			{
				break;
			}
		}
	}

	private bool QueryContentDatabase(Guid dbId, Guid siteIdStart)
	{
		SPContentDatabase sPContentDatabase = (SPContentDatabase)SPFarm.Local.GetObject(dbId);
		if (sPContentDatabase == null)
		{
			ULS.SendTraceTag(3552148u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Database Id = {0} cannot be located.", dbId.ToString());
			return true;
		}
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteInfo(m_query.SiteSubscriptionId, (m_bHostHeader.HasValue && m_bHostHeader.Value) ? m_uriPathFilter.Host : null, m_bHostHeader.HasValue, m_uriScheme.HasValue ? new bool?(m_uriScheme.Value == SPHostHeaderSiteUriScheme.Https) : ((bool?)null), m_strFullUrlLike, siteIdStart, m_query.TemplateId, 5000))
		{
			using SqlDataReader sqlDataReader = sPContentDatabase.SqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				string text = "/" + sqlDataReader.GetString(2);
				string path;
				if (!sqlDataReader.IsDBNull(1))
				{
					uint @int = (uint)sqlDataReader.GetInt32(3);
					SPHostHeaderSiteUriScheme inputScheme = SPHostHeaderSiteUri.SchemeFromSiteFlags(@int);
					string schemeString = SPHostHeaderSiteUri.GetSchemeString(inputScheme);
					path = schemeString + Uri.SchemeDelimiter + sqlDataReader.GetString(1) + text;
				}
				else
				{
					SPUrlZone zone = ((SPContext.Current != null && SPContext.Current.Site != null) ? SPContext.Current.Site.Zone : SPUrlZone.Default);
					Uri responseUri = m_wa.GetResponseUri(zone, text);
					path = responseUri.OriginalString;
				}
				SPSiteInfo sPSiteInfo = new SPSiteInfo();
				sPSiteInfo.WebApplicationId = m_wa.Id;
				sPSiteInfo.DatabaseId = sPContentDatabase.Id;
				sPSiteInfo.Path = path;
				sPSiteInfo.SiteId = sqlDataReader.GetGuid(0);
				sPSiteInfo.DiskQuota = sqlDataReader.GetInt64(4);
				sPSiteInfo.TemplateId = sqlDataReader.GetInt32(5);
				sPSiteInfo.SiteFlags = (uint)sqlDataReader.GetInt32(3);
				sPSiteInfo.DiskUsed = sqlDataReader.GetInt64(6);
				sPSiteInfo.TimeCreated = sqlDataReader.GetDateTime(7);
				sPSiteInfo.LastContentChange = sqlDataReader.GetDateTime(8);
				sPSiteInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(9) ? Guid.Empty : sqlDataReader.GetGuid(9));
				sPSiteInfo.PlatformVersion = (sqlDataReader.IsDBNull(10) ? string.Empty : sqlDataReader.GetString(10));
				if (sPContentDatabase.SupportsGetOwnerForSites)
				{
					sPSiteInfo.SiteOwnerLogin = (sqlDataReader.IsDBNull(11) ? string.Empty : sqlDataReader.GetString(11));
					sPSiteInfo.SiteOwnerSystemUserKey = (sqlDataReader.IsDBNull(12) ? string.Empty : sqlDataReader.GetString(12));
				}
				if (sPContentDatabase.SupportsAuditSettings)
				{
					sPSiteInfo.AuditFlags = ((!sqlDataReader.IsDBNull(13)) ? sqlDataReader.GetInt32(13) : 0);
				}
				sPSiteInfo.TrimAuditLog = (sPSiteInfo.SiteFlags & 0x10000) == 65536;
				if (sPContentDatabase.SupportsGetSecondaryOwnerForSites)
				{
					sPSiteInfo.SiteSecondaryOwnerLogin = (sqlDataReader.IsDBNull(14) ? string.Empty : sqlDataReader.GetString(14));
					sPSiteInfo.SiteOwnerName = (sqlDataReader.IsDBNull(15) ? string.Empty : sqlDataReader.GetString(15));
					sPSiteInfo.SiteSecondaryOwnerName = (sqlDataReader.IsDBNull(16) ? string.Empty : sqlDataReader.GetString(16));
				}
				if (sPContentDatabase.SupportsNewStorageMetricsColumns)
				{
					sPSiteInfo.StorageMetrics.TotalSize = (sqlDataReader.IsDBNull(17) ? 0 : sqlDataReader.GetInt64(17));
					sPSiteInfo.StorageMetrics.LastModified = (sqlDataReader.IsDBNull(18) ? DateTime.MinValue : sqlDataReader.GetDateTime(18));
					sPSiteInfo.StorageMetrics.TotalFileStreamSize = (sqlDataReader.IsDBNull(19) ? 0 : sqlDataReader.GetInt64(19));
					sPSiteInfo.StorageMetrics.TotalFileCount = (sqlDataReader.IsDBNull(20) ? 0 : sqlDataReader.GetInt64(20));
				}
				m_rgsi.Add(sPSiteInfo);
			}
		}
		return m_rgsi.Count < 5000;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public virtual void Reset()
	{
		ResetPosition();
	}

	private void ClearBuffer()
	{
		m_rgsi.Clear();
		m_isi = 0;
	}

	private void ResetPosition()
	{
		ClearBuffer();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public virtual bool MoveNext()
	{
		m_isi++;
		if (NeedMore())
		{
			FillBuffer();
		}
		return !NeedMore();
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	void IDisposable.Dispose()
	{
	}
}
