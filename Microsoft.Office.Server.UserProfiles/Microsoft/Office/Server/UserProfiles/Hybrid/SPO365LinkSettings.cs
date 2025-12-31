using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles.Hybrid;

public sealed class SPO365LinkSettings
{
	private const string RedirectUrlPropertyName = "Url";

	private const string RedirectAudiencePropertyName = "TargetTo";

	private const string RedirectRowItemIdPropertyName = "ItemId";

	private const int RedirectRowIndex = 0;

	private static readonly string[] EMPTY_DL_DISTINGUISHEDNAMES = new string[0];

	private static readonly string[] EMPTY_SPGROUP_NAMES = new string[0];

	private readonly Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_upaProxy;

	private readonly Microsoft.Office.Server.UserProfiles.HybridPersonalSiteLinksList m_hybridPersonalSiteLinks;

	private readonly AudienceManager m_audienceManager;

	private readonly HashSet<string> m_audiences = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

	private readonly int m_mySiteHostUrlMaxLength;

	private string m_mySiteHostUrl;

	private bool m_redirectSites;

	private bool m_hybridAppLauncherEnabled;

	public ISet<string> Audiences => m_audiences;

	public int MySiteHostUrlMaxLength => m_mySiteHostUrlMaxLength;

	public string MySiteHostUrl
	{
		get
		{
			return m_mySiteHostUrl;
		}
		set
		{
			if (string.IsNullOrWhiteSpace(value))
			{
				m_mySiteHostUrl = string.Empty;
				return;
			}
			value = value.Trim();
			if (value.Length > m_mySiteHostUrlMaxLength)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_SPO365LinkSettings_InvalidMySiteHostURL_Length), new object[1] { m_mySiteHostUrlMaxLength }));
			}
			if (!Uri.IsWellFormedUriString(value, UriKind.RelativeOrAbsolute))
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_SPO365LinkSettings_InvalidMySiteHostURL_Format), new object[1] { value }));
			}
			Uri uri = new Uri(value);
			if (!(uri.Scheme == Uri.UriSchemeHttp) && !(uri.Scheme == Uri.UriSchemeHttps))
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_SPO365LinkSettings_InvalidMySiteHostURL_Scheme), new object[1] { value }));
			}
			m_mySiteHostUrl = value;
		}
	}

	internal string AudienceText
	{
		get
		{
			return SerializeAudiences();
		}
		set
		{
			InitializeAudiences(value);
		}
	}

	public bool RedirectSites
	{
		get
		{
			return m_redirectSites;
		}
		set
		{
			m_redirectSites = value;
		}
	}

	public bool HybridAppLauncherEnabled
	{
		get
		{
			return m_hybridAppLauncherEnabled;
		}
		set
		{
			m_hybridAppLauncherEnabled = value;
		}
	}

	public bool IsEnabledForEveryone => m_audiences.Count == 0;

	internal bool HasEmptyMySiteHostUrl => string.IsNullOrWhiteSpace(MySiteHostUrl);

	internal SPO365LinkSettings(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, AudienceManager audienceManager, Guid partitionId)
	{
		if (null == proxy)
		{
			throw new ArgumentNullException("proxy");
		}
		if (partitionId.Equals(Guid.Empty))
		{
			throw new ArgumentNullException("partitionId");
		}
		if (audienceManager == null)
		{
			throw new ArgumentNullException("audienceManager");
		}
		m_upaProxy = proxy;
		m_hybridPersonalSiteLinks = new Microsoft.Office.Server.UserProfiles.HybridPersonalSiteLinksList(m_upaProxy, partitionId);
		m_audienceManager = audienceManager;
		Initialize(out m_mySiteHostUrlMaxLength, out m_mySiteHostUrl, out m_redirectSites, out m_hybridAppLauncherEnabled);
		ULS.SendTraceTag(7914457u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Loaded current O365LinkSettings as: MySiteHostUrl := {0}, Audience:= {1} and RedirectSites := {2} And HybridAppLauncherEnabled := {3}", m_mySiteHostUrl, AudienceText, m_redirectSites, m_hybridAppLauncherEnabled);
	}

	internal SPO365LinkSettings(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, AudienceManager audienceManager, Microsoft.Office.Server.UserProfiles.HybridPersonalSiteLinksList list)
	{
		if (null == proxy)
		{
			throw new ArgumentNullException("proxy");
		}
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (audienceManager == null)
		{
			throw new ArgumentNullException("audienceManager");
		}
		m_upaProxy = proxy;
		m_hybridPersonalSiteLinks = list;
		m_audienceManager = audienceManager;
		Initialize(out m_mySiteHostUrlMaxLength, out m_mySiteHostUrl, out m_redirectSites, out m_hybridAppLauncherEnabled);
		ULS.SendTraceTag(7914458u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Loaded current O365LinkSettings as: MySiteHostUrl := {0}, Audience:= {1} and RedirectSites := {2} and HybridAppLauncherEnabled := {3}", m_mySiteHostUrl, AudienceText, m_redirectSites, m_hybridAppLauncherEnabled);
	}

	private void Initialize(out int mySiteHostUrlMaxLength, out string mySiteHostUrl, out bool redirectSites, out bool hybridAppLauncherEnabled)
	{
		string users = null;
		DataTable listData = m_hybridPersonalSiteLinks.GetListData();
		mySiteHostUrlMaxLength = listData.Columns["Url"].MaxLength;
		if (listData.Rows.Count >= 1)
		{
			GetSettingsData(listData, out mySiteHostUrl, out users);
		}
		else
		{
			mySiteHostUrl = string.Empty;
			users = string.Empty;
		}
		InitializeAudiences(users);
		redirectSites = m_upaProxy.UserProfileApplication.RemotePersonalSitePages.HasFlag(Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.SitesPage);
		hybridAppLauncherEnabled = !m_upaProxy.UserProfileApplication.RemotePersonalSitePages.HasFlag(Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.DisableHybridAppLauncher);
	}

	private void InitializeAudiences(string audienceText)
	{
		m_audiences.Clear();
		if (string.IsNullOrWhiteSpace(audienceText))
		{
			return;
		}
		string[] globalAudienceIDs = null;
		string[] dlDistinguishedNames = null;
		string[] sharePointGroupNames = null;
		int audienceIDsFromText = AudienceManager.GetAudienceIDsFromText(audienceText, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
		ULS.SendTraceTag(8001609u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Parsed audience text {0} into {1} audience IDs", audienceText, audienceIDsFromText);
		if (audienceIDsFromText == 0)
		{
			return;
		}
		if (globalAudienceIDs != null && globalAudienceIDs.Length > 0)
		{
			ArrayList arrayList = new ArrayList(globalAudienceIDs.Length);
			string[] array = globalAudienceIDs;
			foreach (string input in array)
			{
				Guid guid = Guid.Parse(input);
				arrayList.Add(guid);
			}
			ArrayList audienceNames = m_audienceManager.GetAudienceNames(arrayList);
			if (audienceNames.Count != globalAudienceIDs.Length)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_UnknownGlobalAudienceIds), new object[2] { globalAudienceIDs, audienceNames }));
			}
			foreach (object item in audienceNames)
			{
				AudienceNameID audienceNameID = (AudienceNameID)item;
				m_audiences.Add(audienceNameID.AudienceName);
			}
		}
		if ((dlDistinguishedNames == null || dlDistinguishedNames.Length <= 0) && (sharePointGroupNames == null || sharePointGroupNames.Length <= 0))
		{
			return;
		}
		throw new InvalidOperationException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_UnsupportedAudienceTypes), new object[2] { dlDistinguishedNames, sharePointGroupNames }));
	}

	private string SerializeAudiences()
	{
		List<string> list = new List<string>();
		foreach (string audience2 in m_audiences)
		{
			Microsoft.Office.Server.Audience.Audience audience = m_audienceManager.GetAudience(audience2);
			if (audience == null)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_UnrecognizedAudienceName), new object[1] { audience2 }));
			}
			list.Add(audience.AudienceID.ToString("D"));
		}
		return AudienceManager.GetAudienceIDsAsText(list.ToArray(), EMPTY_DL_DISTINGUISHEDNAMES, EMPTY_SPGROUP_NAMES);
	}

	public void Save()
	{
		if (HasEmptyMySiteHostUrl)
		{
			if (m_hybridPersonalSiteLinks.GetListData().Rows.Count > 0)
			{
				long num = (long)m_hybridPersonalSiteLinks.GetListData().Rows[0]["ItemId"];
				m_hybridPersonalSiteLinks.DeleteListData(new long[1] { num });
			}
			m_audiences.Clear();
			m_redirectSites = false;
			m_hybridAppLauncherEnabled = true;
		}
		else
		{
			m_hybridPersonalSiteLinks.SetLoneListDataRow(m_mySiteHostUrl, AudienceText);
		}
		Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus remotePersonalSitePages = m_upaProxy.UserProfileApplication.RemotePersonalSitePages;
		remotePersonalSitePages = ((!m_redirectSites) ? (remotePersonalSitePages & ~Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.SitesPage) : (remotePersonalSitePages | Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.SitesPage));
		remotePersonalSitePages = ((!m_hybridAppLauncherEnabled) ? (remotePersonalSitePages | Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.DisableHybridAppLauncher) : (remotePersonalSitePages & ~Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus.DisableHybridAppLauncher));
		m_upaProxy.UpdateRemotePersonalSitePages(remotePersonalSitePages);
		ULS.SendTraceTag(7914459u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Updated O365LinkSettings to: MySiteHostUrl := {0}, Audience:= {1} and RedirectSites := {2} and HybridAppLauncherEnabled := {3}", m_mySiteHostUrl, AudienceText, m_redirectSites, m_hybridAppLauncherEnabled);
	}

	private static void GetSettingsData(DataTable table, out string url, out string users)
	{
		if (table == null)
		{
			throw new ArgumentNullException("table");
		}
		DataRow dataRow = table.Rows[0];
		url = dataRow["Url"] as string;
		users = dataRow["TargetTo"] as string;
		url = (string.IsNullOrWhiteSpace(url) ? string.Empty : url.Trim());
		users = (string.IsNullOrWhiteSpace(users) ? string.Empty : users.Trim());
	}
}
