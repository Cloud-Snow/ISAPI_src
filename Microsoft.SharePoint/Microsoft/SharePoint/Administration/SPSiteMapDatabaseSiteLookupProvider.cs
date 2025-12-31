using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPSiteMapDatabaseSiteLookupProvider : SPSiteLookupProvider, ISPSiteLookupProviderRecycleBin, ISPSiteLookupProviderEvalSites, ISPSiteLookupProviderHostHeaderMultiUrl, ISPSiteLookupProvider15, ISPSiteLookupProvider16, ISPSiteLookupProviderSiteSubscription, ISPSiteLookupProviderAppSiteDomain, ISPSiteLookupProviderSiteMapDatabase, ISPSiteLookupProviderExtensionMap
{
	private SPSiteMapDatabase m_SiteMapDatabase;

	private SPConfigurationDatabaseSiteLookupProvider m_configDBSiteLookupProvider;

	internal SPSiteMapDatabaseSiteLookupProvider(SPSiteMapDatabase siteMapDatabase)
	{
		m_SiteMapDatabase = siteMapDatabase;
		m_configDBSiteLookupProvider = new SPConfigurationDatabaseSiteLookupProvider(m_SiteMapDatabase.Farm.ConfigurationDatabase);
	}

	public override SPSiteLookupInfo LookupSite(SPWebApplication application, string sitePath)
	{
		SPSiteLookupInfo sPSiteLookupInfo = null;
		if (sitePath.Length > SPConstants.MaximumSiteLength)
		{
			return null;
		}
		if (application is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.LookupSite(application, sitePath);
		}
		ULS.SendTraceTag(6678088u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for path '{1}' for web app {2}", m_SiteMapDatabase, sitePath, application);
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870853u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "SPSiteMapDatabaseSiteLookupProvider.LookupSite(application, sitePath)", new SPExecutionTimeCounter(50u), new SPSqlQueryCounter(), new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteMap(application.Id, sitePath, SPFarm.Local.Id);
			if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
			{
				sPSqlCommand.Parameters.RemoveAt("@FarmId");
			}
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					sPSiteLookupInfo = new SPSiteLookupInfo();
					sPSiteLookupInfo.ApplicationId = application.Id;
					sPSiteLookupInfo.Path = sitePath;
					sPSiteLookupInfo.HostHeaderIsSiteName = false;
					sPSiteLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(1) ? Guid.Empty : sqlDataReader.GetGuid(1));
					sPSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(2);
					if (!sqlDataReader.IsDBNull(5) && !sqlDataReader.IsDBNull(6))
					{
						((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName = sqlDataReader.GetString(5);
						((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId = sqlDataReader.GetString(6);
						((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainPrefix = SPUtility.BuildAppSiteDomainPrefix(((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName, ((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId);
					}
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new InvalidOperationException();
			}
			return sPSiteLookupInfo;
		}
	}

	public override SPSiteLookupInfo LookupSite(Guid siteId)
	{
		SPSiteLookupInfo sPSiteLookupInfo = null;
		ULS.SendTraceTag(6678089u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for site ID '{1}'.", m_SiteMapDatabase, siteId);
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870854u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "SPSiteMapDatabaseSiteLookupProvider.LookupSite(siteId)", new SPExecutionTimeCounter(50u), new SPSqlQueryCounter(), new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteMapById(siteId, SPFarm.Local.Id);
			if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
			{
				sPSqlCommand.Parameters.RemoveAt("@FarmId");
			}
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					sPSiteLookupInfo = new SPSiteLookupInfo();
					sPSiteLookupInfo.ApplicationId = sqlDataReader.GetGuid(0);
					sPSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(1);
					sPSiteLookupInfo.SiteId = sqlDataReader.GetGuid(2);
					sPSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(3) ? Guid.Empty : sqlDataReader.GetGuid(3));
					sPSiteLookupInfo.Path = sqlDataReader.GetString(4);
					sPSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(7);
					if (sPSiteLookupInfo.HostHeaderIsSiteName)
					{
						((ISPSiteLookupInfo)sPSiteLookupInfo).HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
					}
					if (!sqlDataReader.IsDBNull(8) && !sqlDataReader.IsDBNull(9))
					{
						((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName = sqlDataReader.GetString(8);
						((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId = sqlDataReader.GetString(9);
						((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainPrefix = SPUtility.BuildAppSiteDomainPrefix(((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName, ((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId);
					}
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new InvalidOperationException();
			}
		}
		if (sPSiteLookupInfo == null)
		{
			sPSiteLookupInfo = m_configDBSiteLookupProvider.LookupSite(siteId);
		}
		return sPSiteLookupInfo;
	}

	public override SPSiteMultiUrlLookupInfo LookupHostHeaderSiteInfo(string hostHeaderSiteName)
	{
		SPSiteMultiUrlLookupInfo sPSiteMultiUrlLookupInfo = null;
		ULS.SendTraceTag(6678090u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for host header site name '{1}'", m_SiteMapDatabase, hostHeaderSiteName);
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870855u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "SPSiteMapDatabaseSiteLookupProvider.LookupHostHeaderSiteInfo", new SPExecutionTimeCounter(50u), new SPSqlQueryCounter(), new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteInfoOfHostHeaderSite(hostHeaderSiteName, SPFarm.Local.Id);
			if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
			{
				sPSqlCommand.Parameters.RemoveAt("@FarmId");
			}
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					sPSiteMultiUrlLookupInfo = new SPSiteMultiUrlLookupInfo();
					sPSiteMultiUrlLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					if (!sqlDataReader.IsDBNull(1))
					{
						sPSiteMultiUrlLookupInfo.AppSiteDomainId = sqlDataReader.GetString(1);
					}
					sPSiteMultiUrlLookupInfo.SiteUrl = null;
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new InvalidOperationException();
			}
		}
		if (sPSiteMultiUrlLookupInfo == null)
		{
			sPSiteMultiUrlLookupInfo = m_configDBSiteLookupProvider.LookupHostHeaderSiteInfo(hostHeaderSiteName);
		}
		return sPSiteMultiUrlLookupInfo;
	}

	internal override SPSiteMultiUrlLookupInfo LookupAppSiteDomainPrefixSiteIdAndZone(string appSiteDomainPrefix, SPHostHeaderSiteUriScheme scheme)
	{
		SPSiteMultiUrlLookupInfo sPSiteMultiUrlLookupInfo = new SPSiteMultiUrlLookupInfo();
		string subscriptionName = null;
		string appSiteDomainId = null;
		bool flag = false;
		if (!SPUtility.SplitAppSiteDomainPrefix(appSiteDomainPrefix, ref subscriptionName, ref appSiteDomainId))
		{
			ULS.SendTraceTag(4071689u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "Splitting the AppSiteDomainPrefix using {0} failed.", appSiteDomainPrefix);
			SPUtility.ThrowSPExceptionWithTraceTag(4071690u, ULSCat.msoulscat_WSS_Topology, "InvalidArgumentText", "AppSiteDomainPrefix");
		}
		ULS.SendTraceTag(6678091u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for app domain prefix '{1}' and scheme {2}", m_SiteMapDatabase, appSiteDomainPrefix, scheme);
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870856u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "SPSiteMapDatabaseSiteLookupProvider.LookupAppSiteDomainPrefixSiteIdAndZone", new SPExecutionTimeCounter(50u), new SPSqlQueryCounter(), new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_GetSiteInfoFromAppSiteDomainPrefix(subscriptionName, appSiteDomainId, (byte)SPHostHeaderSiteUri.SerializeUriScheme(scheme), SPFarm.Local.Id);
			if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
			{
				sPSqlCommand.Parameters.RemoveAt("@FarmId");
			}
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					sPSiteMultiUrlLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPSiteMultiUrlLookupInfo.Zone = SPSiteUrl.GetZoneFromByte(sqlDataReader.GetByte(1));
					sPSiteMultiUrlLookupInfo.AppSiteDomainId = appSiteDomainId;
					sPSiteMultiUrlLookupInfo.SiteUrl = sqlDataReader.GetString(2);
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_GetSiteInfoFromAppSiteDomainPrefix", sPSqlCommand.ReturnValue));
			}
			return sPSiteMultiUrlLookupInfo;
		}
	}

	public override int AddSite(SPSiteLookupInfo info)
	{
		return AddSite(info, resyncMode: false);
	}

	public int AddSite(SPSiteLookupInfo info, bool resyncMode)
	{
		SPStoredProceduresSiteMap.tvpSiteUrls2 SiteUrls;
		SqlParameter CurrentDatabaseSiteCount;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_putSiteMap(SPFarm.Local.Id, info.ApplicationId, info.DatabaseId, info.SiteId, (info.SiteSubscriptionId != Guid.Empty) ? new Guid?(info.SiteSubscriptionId) : ((Guid?)null), info.Path, (byte)SPHostHeaderSiteUri.SerializeUriScheme(((ISPSiteLookupInfo)info).HostHeaderSiteUriScheme), null, info.HostHeaderIsSiteName, resyncMode, ((ISPSiteLookupInfo)info).SubscriptionName, ((ISPSiteLookupInfo)info).AppSiteDomainId, out SiteUrls, out CurrentDatabaseSiteCount);
		if (((ISPSiteLookupInfo)info).SiteUrls != null)
		{
			foreach (SPSiteUrl siteUrl in ((ISPSiteLookupInfo)info).SiteUrls)
			{
				Uri url = siteUrl.Url;
				if (url.PathAndQuery.Equals("/"))
				{
					SiteUrls.Add(url.Authority, url.Scheme, (byte)siteUrl.Zone, siteUrl.AppSiteDomainId);
				}
				else
				{
					SiteUrls.Add(url.Authority + url.PathAndQuery, url.Scheme, (byte)siteUrl.Zone, siteUrl.AppSiteDomainId);
				}
			}
		}
		try
		{
			using SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
			if (sqlDataReader.Read())
			{
				sqlDataReader.GetGuid(0);
			}
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", info.Path), ex);
			}
		}
		switch (sPSqlCommand.ReturnValue)
		{
		case 0:
			return (int)CurrentDatabaseSiteCount.Value;
		case 1356:
			ULS.SendTraceTag(4071691u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "The app site domain prefix for this site or one of the app site domain ids for the site urls is in use. Site Id is {0} Subscription name is {1} AppSiteDomainId is {2}.", info.SiteId.ToString(), ((ISPSiteLookupInfo)info).SubscriptionName, ((ISPSiteLookupInfo)info).AppSiteDomainId);
			throw new SPDatabaseException(SPResource.GetString("AppSiteDomainPrefixAlreadyExists", ((ISPSiteLookupInfo)info).AppSiteDomainId, info.Path), 1356);
		default:
			throw new InvalidOperationException();
		}
	}

	public override bool RemoveSite(Guid siteId)
	{
		bool result = false;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_dropSiteMap(siteId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException();
		}
		return result;
	}

	public override void RenameHostHeaderSite(Guid siteId, Uri newHostHeaderSiteUri)
	{
		if (null == newHostHeaderSiteUri)
		{
			throw new ArgumentNullException("newHostHeaderSiteUri");
		}
		RenameSite(siteId, newHostHeaderSiteUri, isHostHeaderSite: true);
	}

	public override void RenamePathBasedSite(Guid siteId, Uri newUri)
	{
		if (null == newUri)
		{
			throw new ArgumentNullException("newUri");
		}
		RenameSite(siteId, newUri, isHostHeaderSite: false);
	}

	private void RenameSite(Guid siteId, Uri newUri, bool isHostHeaderSite)
	{
		string path = ((!isHostHeaderSite) ? newUri.AbsolutePath : SPSite.GetHostHeaderLookupKey(newUri, m_SiteMapDatabase.Farm));
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(newUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_renameSiteMap(siteId, path, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601 || ex.Number == 2627)
			{
				throw new ArgumentException(SPResource.GetString(CultureInfo.InvariantCulture, "SiteNameInUse", newUri.ToString()), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	public override bool SiteExists(Guid id)
	{
		ULS.SendTraceTag(6678092u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for existence of site ID '{1}'", m_SiteMapDatabase, id);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_SiteExists(id, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		int returnValue = sPSqlCommand.ReturnValue;
		if (returnValue == 1)
		{
			return true;
		}
		return m_configDBSiteLookupProvider.SiteExists(id);
	}

	public override void SetSiteSubscription(Guid siteId, Guid siteSubscriptionId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_setSubscription(siteId, siteSubscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_setSubscription", sPSqlCommand.ReturnValue));
		}
	}

	public override IList<string> GetSiteNames(SPWebApplication application)
	{
		return GetSiteNames(application, SPSiteCollection.Scope.WebApplication, SPSiteCollection.CollectionType.NonRedirected);
	}

	public override IList<string> GetSiteNames(SPContentDatabase database)
	{
		return GetSiteNames(database, SPSiteCollection.Scope.ContentDatabase, SPSiteCollection.CollectionType.NonRedirected);
	}

	internal IList<string> GetSiteNames(SPPersistedObject obj, SPSiteCollection.Scope scope, SPSiteCollection.CollectionType type)
	{
		SPWebApplication sPWebApplication = obj as SPWebApplication;
		if (sPWebApplication == null)
		{
			sPWebApplication = (obj as SPContentDatabase).WebApplication;
		}
		if (sPWebApplication is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.GetSiteNames(obj, scope, type);
		}
		ULS.SendTraceTag(6678093u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Checking database {0} for all site collections of type {1} within {2} {3}.", m_SiteMapDatabase, type, scope, obj);
		List<string> list = new List<string>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteNames(obj.Id, (int)scope, (int)type, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				string text = sqlDataReader.GetString(0);
				bool boolean = sqlDataReader.GetBoolean(1);
				string schemeString = SPHostHeaderSiteUri.GetSchemeString((SPHostHeaderSiteUriScheme)sqlDataReader.GetByte(2));
				string item = ((!boolean) ? text.Substring(text.IndexOf('/') + 1) : (schemeString + "://" + text));
				list.Add(item);
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException();
		}
		return list;
	}

	public List<Guid> GetSiteInfoDatabases(SPWebApplication wa, string strPathLike, Guid? siteSubscriptionId, bool? bHostHeader, SPHostHeaderSiteUriScheme? uriScheme, Guid dbIdStart, Guid siteIdStart)
	{
		if (wa is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.GetSiteInfoDatabases(wa, strPathLike, siteSubscriptionId, bHostHeader, uriScheme, dbIdStart, siteIdStart);
		}
		List<Guid> list = new List<Guid>();
		if (strPathLike != null)
		{
			strPathLike = Regex.Replace(strPathLike, "[[]", "[[]");
			strPathLike = Regex.Replace(strPathLike, "[%]", "[%]");
			strPathLike = Regex.Replace(strPathLike, "[_]", "[_]");
			strPathLike += "%";
		}
		byte? hostHeaderSiteUrlScheme = null;
		if (uriScheme.HasValue)
		{
			hostHeaderSiteUrlScheme = (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme.Value);
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteInfoDatabases(wa.Id, siteSubscriptionId, bHostHeader, strPathLike, dbIdStart, siteIdStart, hostHeaderSiteUrlScheme, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException();
		}
		return list;
	}

	public List<Guid> GetDiskUsedDatabases(Guid? webAppId, Guid? dbId, Guid? siteSubscriptionId)
	{
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getDiskUsedDatabases(webAppId, dbId, siteSubscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException();
		}
		return list;
	}

	public bool AddDeletedSite(SPDeletedSiteLookupInfo dsli)
	{
		bool flag = !string.IsNullOrEmpty(dsli.SubscriptionName) && !string.IsNullOrEmpty(dsli.AppSiteDomainId);
		SPStoredProceduresSiteMap.tvpSiteUrls2 SiteUrls;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_putDeletedSiteMap(m_SiteMapDatabase.Farm.Id, dsli.ApplicationId, dsli.DatabaseId, dsli.SiteId, (dsli.SiteSubscriptionId != Guid.Empty) ? new Guid?(dsli.SiteSubscriptionId) : ((Guid?)null), dsli.Path, (byte)(SPHostHeaderSiteUri.IsValidUriScheme(dsli.HostHeaderSiteUriScheme) ? ((uint)SPHostHeaderSiteUri.SerializeUriScheme(dsli.HostHeaderSiteUriScheme)) : 0u), null, dsli.HostHeaderIsSiteName, dsli.DeletionTime, flag ? dsli.SubscriptionName : null, flag ? dsli.AppSiteDomainId : null, out SiteUrls);
		if (dsli.SiteUrls != null)
		{
			foreach (SPSiteUrl siteUrl in dsli.SiteUrls)
			{
				Uri url = siteUrl.Url;
				SiteUrls.Add(url.Authority, url.Scheme, (byte)siteUrl.Zone, siteUrl.AppSiteDomainId);
			}
		}
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", dsli.Path), ex);
			}
		}
		switch (sPSqlCommand.ReturnValue)
		{
		case 0:
			return true;
		case 1356:
			ULS.SendTraceTag(4071693u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Unexpected, "The app site domain prefix for this site or one of the app site domain ids for the site urls is in use. Site Id is {0} Subscription name is {1} AppSiteDomainId is {2}.", dsli.SiteId.ToString(), dsli.SubscriptionName, dsli.AppSiteDomainId);
			throw new SPDatabaseException(SPResource.GetString("AppSiteDomainPrefixAlreadyExists", dsli.AppSiteDomainId, dsli.Path), 1356);
		default:
			throw new InvalidOperationException();
		}
	}

	public bool ChangeDatabaseHostForSites(Guid[] siteIds, SPContentDatabase srcContentDb, SPContentDatabase destContentDb)
	{
		if (srcContentDb.WebApplication.Id != destContentDb.WebApplication.Id)
		{
			throw new InvalidOperationException();
		}
		bool result = false;
		SPStoredProceduresSiteMap.tvpArrayOfGuids SiteIds;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_moveSitesToDatabase(out SiteIds, srcContentDb.Id, destContentDb.Id);
		foreach (Guid guidValue in siteIds)
		{
			SiteIds.Add(guidValue);
		}
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		return result;
	}

	public bool RemoveSite(Guid siteId, Guid databaseId)
	{
		bool result = false;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_dropSiteMap2");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = siteId;
		sqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
		if ((int)sqlParameter.Value != 0)
		{
			throw new InvalidOperationException();
		}
		return result;
	}

	public bool RecycleSite(Guid siteId, Guid databaseId)
	{
		bool result = false;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_hideSiteMap");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = siteId;
		sqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
		if ((int)sqlParameter.Value != 0)
		{
			throw new InvalidOperationException();
		}
		return result;
	}

	public bool RestoreSite(Guid siteId, Guid databaseId)
	{
		bool result = false;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_unhideSiteMap");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = siteId;
		sqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
		if ((int)sqlParameter.Value != 0)
		{
			throw new InvalidOperationException();
		}
		return result;
	}

	public bool IsRecycleBinEnabled()
	{
		return true;
	}

	public ArrayList LookupDeletedSites(SPWebApplication application, string sitePath, int rowLimit)
	{
		if (application is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.LookupDeletedSites(application, sitePath, rowLimit);
		}
		if (sitePath.Length > SPConstants.MaximumSiteLength)
		{
			return null;
		}
		ArrayList arrayList = new ArrayList();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_getDeletedSitesByUrl"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@ApplicationId", SqlDbType.UniqueIdentifier);
			sqlParameter2.Value = application.Id;
			SqlParameter sqlParameter3 = sqlCommand.Parameters.Add("@Path", SqlDbType.NVarChar, SPConstants.MaximumSiteLength);
			sqlParameter3.Value = sitePath;
			sqlCommand.Parameters.AddWithValue("@RowLimit", rowLimit);
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection))
			{
				while (sqlDataReader.Read())
				{
					SPDeletedSiteLookupInfo sPDeletedSiteLookupInfo = new SPDeletedSiteLookupInfo();
					sPDeletedSiteLookupInfo.ApplicationId = application.Id;
					sPDeletedSiteLookupInfo.Path = sitePath;
					sPDeletedSiteLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPDeletedSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(1) ? Guid.Empty : sqlDataReader.GetGuid(1));
					sPDeletedSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(2);
					sPDeletedSiteLookupInfo.DeletionTime = sqlDataReader.GetDateTime(3);
					sPDeletedSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(4);
					if (SPHostHeaderSiteUri.IsValidUriScheme((SPHostHeaderSiteUriScheme)sqlDataReader.GetByte(5)))
					{
						sPDeletedSiteLookupInfo.HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(5));
					}
					arrayList.Add(sPDeletedSiteLookupInfo);
				}
			}
			if ((int)sqlParameter.Value != 0)
			{
				throw new InvalidOperationException();
			}
		}
		if (arrayList.Count <= 0)
		{
			return null;
		}
		return arrayList;
	}

	public ArrayList LookupDeletedSitesByQuery(SPWebApplication application, Guid siteSubscriptionId, string strPathLike, DateTime deletionTimeFrom, DateTime deletionTimeTo, Guid siteId, int rowLimit)
	{
		if (application is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.LookupDeletedSitesByQuery(application, siteSubscriptionId, strPathLike, deletionTimeFrom, deletionTimeTo, siteId, rowLimit);
		}
		ArrayList arrayList = new ArrayList();
		if (strPathLike != null)
		{
			strPathLike = Regex.Replace(strPathLike, "[[]", "[[]");
			strPathLike = Regex.Replace(strPathLike, "[%]", "[%]");
			strPathLike = Regex.Replace(strPathLike, "[_]", "[_]");
			strPathLike = Regex.Replace(strPathLike, "[*]", "%");
			strPathLike = Regex.Replace(strPathLike, "[?]", "_");
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_getDeletedSitesByQuery"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.AddWithValue("@ApplicationId", application.Id);
			if (siteSubscriptionId != Guid.Empty)
			{
				sqlCommand.Parameters.AddWithValue("@SubscriptionId", siteSubscriptionId);
			}
			else
			{
				sqlCommand.Parameters.AddWithValue("@SubscriptionId", DBNull.Value);
			}
			if (strPathLike != null)
			{
				sqlCommand.Parameters.AddWithValue("@PathLike", strPathLike);
			}
			else
			{
				sqlCommand.Parameters.AddWithValue("@PathLike", DBNull.Value);
			}
			if (deletionTimeFrom == DateTime.MinValue)
			{
				sqlCommand.Parameters.AddWithValue("@DeletionTimeFrom", SqlDateTime.MinValue);
			}
			else
			{
				sqlCommand.Parameters.AddWithValue("@DeletionTimeFrom", deletionTimeFrom);
			}
			if (deletionTimeTo == DateTime.MaxValue)
			{
				sqlCommand.Parameters.AddWithValue("@DeletionTimeTo", SqlDateTime.MaxValue);
			}
			else
			{
				sqlCommand.Parameters.AddWithValue("@DeletionTimeTo", deletionTimeTo);
			}
			sqlCommand.Parameters.AddWithValue("@SiteId", siteId);
			sqlCommand.Parameters.AddWithValue("@RowLimit", rowLimit);
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection))
			{
				while (sqlDataReader.Read())
				{
					SPDeletedSiteLookupInfo sPDeletedSiteLookupInfo = new SPDeletedSiteLookupInfo();
					sPDeletedSiteLookupInfo.ApplicationId = application.Id;
					sPDeletedSiteLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPDeletedSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(1) ? Guid.Empty : sqlDataReader.GetGuid(1));
					sPDeletedSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(2);
					sPDeletedSiteLookupInfo.DeletionTime = sqlDataReader.GetDateTime(3);
					sPDeletedSiteLookupInfo.Path = sqlDataReader.GetString(4);
					sPDeletedSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(5);
					if (SPHostHeaderSiteUri.IsValidUriScheme((SPHostHeaderSiteUriScheme)sqlDataReader.GetByte(6)))
					{
						sPDeletedSiteLookupInfo.HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
					}
					arrayList.Add(sPDeletedSiteLookupInfo);
				}
			}
			if ((int)sqlParameter.Value != 0)
			{
				throw new InvalidOperationException();
			}
		}
		if (arrayList.Count <= 0)
		{
			return null;
		}
		return arrayList;
	}

	public ArrayList LookupDeletedSitesBySiteId(SPWebApplication application, Guid siteId, int rowLimit)
	{
		if (application is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.LookupDeletedSitesBySiteId(application, siteId, rowLimit);
		}
		ArrayList arrayList = new ArrayList();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_getDeletedSitesBySiteId"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.AddWithValue("@ApplicationId", application.Id);
			sqlCommand.Parameters.AddWithValue("@SiteId", siteId);
			sqlCommand.Parameters.AddWithValue("@RowLimit", rowLimit);
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection))
			{
				while (sqlDataReader.Read())
				{
					SPDeletedSiteLookupInfo sPDeletedSiteLookupInfo = new SPDeletedSiteLookupInfo();
					sPDeletedSiteLookupInfo.ApplicationId = application.Id;
					sPDeletedSiteLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPDeletedSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(1) ? Guid.Empty : sqlDataReader.GetGuid(1));
					sPDeletedSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(2);
					sPDeletedSiteLookupInfo.DeletionTime = sqlDataReader.GetDateTime(3);
					sPDeletedSiteLookupInfo.Path = sqlDataReader.GetString(4);
					sPDeletedSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(5);
					if (SPHostHeaderSiteUri.IsValidUriScheme((SPHostHeaderSiteUriScheme)sqlDataReader.GetByte(6)))
					{
						sPDeletedSiteLookupInfo.HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
					}
					arrayList.Add(sPDeletedSiteLookupInfo);
				}
			}
			if ((int)sqlParameter.Value != 0)
			{
				throw new InvalidOperationException();
			}
		}
		if (arrayList.Count <= 0)
		{
			return null;
		}
		return arrayList;
	}

	public SPDeletedSiteLookupInfo LookupDeletedSite(SPWebApplication application, Guid databaseId, Guid siteId)
	{
		if (application is SPAdministrationWebApplication)
		{
			return m_configDBSiteLookupProvider.LookupDeletedSite(application, databaseId, siteId);
		}
		SPDeletedSiteLookupInfo sPDeletedSiteLookupInfo = null;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_getDeletedSite");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.AddWithValue("@ApplicationId", application.Id);
		sqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
		sqlCommand.Parameters.AddWithValue("@SiteId", siteId);
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection))
		{
			if (sqlDataReader.Read())
			{
				sPDeletedSiteLookupInfo = new SPDeletedSiteLookupInfo();
				sPDeletedSiteLookupInfo.ApplicationId = application.Id;
				sPDeletedSiteLookupInfo.SiteId = sqlDataReader.GetGuid(0);
				sPDeletedSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(1) ? Guid.Empty : sqlDataReader.GetGuid(1));
				sPDeletedSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(2);
				sPDeletedSiteLookupInfo.DeletionTime = sqlDataReader.GetDateTime(3);
				sPDeletedSiteLookupInfo.Path = sqlDataReader.GetString(4);
				sPDeletedSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(5);
				if (SPHostHeaderSiteUri.IsValidUriScheme((SPHostHeaderSiteUriScheme)sqlDataReader.GetByte(6)))
				{
					sPDeletedSiteLookupInfo.HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
				}
			}
		}
		if ((int)sqlParameter.Value != 0)
		{
			throw new InvalidOperationException();
		}
		return sPDeletedSiteLookupInfo;
	}

	public void SetSourceSiteId(Guid siteId, Guid sourceSiteId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_setSourceSiteId(siteId, sourceSiteId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "InvalidStoredProcedureReturnValue", "proc_setSourceSiteId", sPSqlCommand.ReturnValue));
		}
	}

	public ArrayList LookupEvalSites(SPWebApplication application, Guid siteSubscriptionId)
	{
		ArrayList arrayList = new ArrayList();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getEvalSites(application.Id, siteSubscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
		while (sqlDataReader.Read())
		{
			SPSiteLookupInfo sPSiteLookupInfo = new SPSiteLookupInfo();
			sPSiteLookupInfo.ApplicationId = sqlDataReader.GetGuid(0);
			sPSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(1);
			sPSiteLookupInfo.SiteId = sqlDataReader.GetGuid(2);
			sPSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(3) ? Guid.Empty : sqlDataReader.GetGuid(3));
			sPSiteLookupInfo.Path = sqlDataReader.GetString(4);
			sPSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(7);
			if (sPSiteLookupInfo.HostHeaderIsSiteName)
			{
				((ISPSiteLookupInfo)sPSiteLookupInfo).HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
			}
			arrayList.Add(sPSiteLookupInfo);
		}
		return arrayList;
	}

	SPSiteMultiUrlLookupInfo ISPSiteLookupProviderHostHeaderMultiUrl.LookupHostHeaderSiteIdAndZone(string hostHeaderAndPath, SPHostHeaderSiteUriScheme scheme)
	{
		SPSiteMultiUrlLookupInfo sPSiteMultiUrlLookupInfo = new SPSiteMultiUrlLookupInfo();
		using (SPMonitoredScopeFactory.Create(TaggingUtilities.ReserveTag(6870857u), ULSCat.msoulscat_WSS_Monitoring, ULSTraceLevel.Medium, "SPSiteMapDatabaseSiteLookupProvider.ISPSiteLookupProviderHostHeaderMultiUrl.LookupHostHeaderSiteIdAndZone", new SPExecutionTimeCounter(50u), new SPSqlQueryCounter(), new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteIdAndZoneOfHostHeaderSite(hostHeaderAndPath, (byte)SPHostHeaderSiteUri.SerializeUriScheme(scheme));
			using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					sPSiteMultiUrlLookupInfo.SiteId = sqlDataReader.GetGuid(0);
					sPSiteMultiUrlLookupInfo.Zone = SPSiteUrl.GetZoneFromByte(sqlDataReader.GetByte(1));
					if (!sqlDataReader.IsDBNull(2))
					{
						sPSiteMultiUrlLookupInfo.AppSiteDomainId = sqlDataReader.GetString(2);
					}
					sPSiteMultiUrlLookupInfo.SiteUrl = null;
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new InvalidOperationException();
			}
			return sPSiteMultiUrlLookupInfo;
		}
	}

	void ISPSiteLookupProviderHostHeaderMultiUrl.SetZoneForHostHeaderSiteUrl(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone)
	{
		if (null == hostHeaderSiteUri)
		{
			throw new ArgumentNullException("hostHeaderSiteUri");
		}
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(hostHeaderSiteUri, m_SiteMapDatabase.Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_setZoneForUrl(siteId, hostHeaderLookupKey, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone);
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", hostHeaderSiteUri.ToString()), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	void ISPSiteLookupProviderHostHeaderMultiUrl.AddUrlToHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, string appSiteDomainId, out string newAppSiteDomainId)
	{
		newAppSiteDomainId = null;
		if (null == hostHeaderSiteUri)
		{
			throw new ArgumentNullException("hostHeaderSiteUri");
		}
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(hostHeaderSiteUri, m_SiteMapDatabase.Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		SqlParameter NewAppSiteDomainId = null;
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_addUrlToSite(siteId, hostHeaderLookupKey, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone, appSiteDomainId, out NewAppSiteDomainId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", hostHeaderSiteUri.ToString()), ex);
			}
			throw;
		}
		switch (sPSqlCommand.ReturnValue)
		{
		case 1357:
			ULS.SendTraceTag(4071695u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "The app site domain prefix for this site or one of the app site domain ids for the site urls could not be created because a new app site domain id could not be found. Site Id is {0}.", siteId.ToString());
			SPUtility.ThrowSPExceptionWithTraceTag(4071696u, ULSCat.msoulscat_WSS_Database, "AppSiteDomainIdCreationFailed");
			break;
		case 183:
			SPUtility.ThrowSPExceptionWithTraceTag(4071697u, ULSCat.msoulscat_WSS_Database, "SiteNameInUse", hostHeaderSiteUri.ToString());
			break;
		default:
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_addUrlToSite", sPSqlCommand.ReturnValue));
		case 0:
			break;
		}
		if (NewAppSiteDomainId != null && DBNull.Value != NewAppSiteDomainId.Value)
		{
			newAppSiteDomainId = (string)NewAppSiteDomainId.Value;
		}
	}

	void ISPSiteLookupProviderHostHeaderMultiUrl.RemoveUrlFromHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri)
	{
		if (null == hostHeaderSiteUri)
		{
			throw new ArgumentNullException("hostHeaderSiteUri");
		}
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(hostHeaderSiteUri, m_SiteMapDatabase.Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_removeUrlFromSite(siteId, hostHeaderLookupKey, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme));
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	List<SPSiteUrl> ISPSiteLookupProviderHostHeaderMultiUrl.GetUrlsForHostHeaderSite(Guid siteId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getUrlsForSite(siteId);
		List<SPSiteUrl> list = new List<SPSiteUrl>();
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				SPSiteUrl sPSiteUrl = new SPSiteUrl();
				string text = sqlDataReader.GetString(0);
				sPSiteUrl.Url = new Uri(SPHostHeaderSiteUri.GetSchemeString(SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(1))) + Uri.SchemeDelimiter + text);
				sPSiteUrl.Zone = (SPUrlZone)sqlDataReader.GetByte(2);
				if (!sqlDataReader.IsDBNull(3))
				{
					sPSiteUrl.AppSiteDomainId = sqlDataReader.GetString(3);
				}
				list.Add(sPSiteUrl);
			}
		}
		if (sPSqlCommand.ReturnValue == 0)
		{
			return list;
		}
		throw new InvalidOperationException();
	}

	void ISPSiteLookupProviderHostHeaderMultiUrl.AddUrlToDeletedHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, string appSiteDomainId, Guid databaseId)
	{
		if (null == hostHeaderSiteUri)
		{
			throw new ArgumentNullException("hostHeaderSiteUri");
		}
		if (Guid.Empty == databaseId)
		{
			throw new ArgumentNullException("databaseId");
		}
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(hostHeaderSiteUri, m_SiteMapDatabase.Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_addUrlToDeletedSite(siteId, hostHeaderLookupKey, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone, appSiteDomainId, databaseId);
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", hostHeaderSiteUri.ToString()), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	void ISPSiteLookupProviderHostHeaderMultiUrl.SetUrlZoneForDeletedSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, Guid databaseId)
	{
		if (null == hostHeaderSiteUri)
		{
			throw new ArgumentNullException("hostHeaderSiteUri");
		}
		if (Guid.Empty == databaseId)
		{
			throw new ArgumentNullException("databaseId");
		}
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(hostHeaderSiteUri, m_SiteMapDatabase.Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(hostHeaderSiteUri);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_SetUrlZoneForDeletedSite(siteId, hostHeaderLookupKey, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), (byte)zone, databaseId);
		try
		{
			m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2601)
			{
				throw new ArgumentException(SPResource.GetString("SiteNameInUse", hostHeaderSiteUri.ToString()), ex);
			}
			throw;
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	List<SPSiteLookupInfo> ISPSiteLookupProviderHostHeaderMultiUrl.LookupManagedPathSitesByRootHostHeader(string rootHostHeader, SPHostHeaderSiteUriScheme uriScheme)
	{
		List<SPSiteLookupInfo> list = new List<SPSiteLookupInfo>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getManagedPathSite(rootHostHeader, (byte)SPHostHeaderSiteUri.SerializeUriScheme(uriScheme), SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				SPSiteLookupInfo sPSiteLookupInfo = new SPSiteLookupInfo();
				sPSiteLookupInfo.ApplicationId = sqlDataReader.GetGuid(0);
				sPSiteLookupInfo.DatabaseId = sqlDataReader.GetGuid(1);
				sPSiteLookupInfo.SiteId = sqlDataReader.GetGuid(2);
				sPSiteLookupInfo.SiteSubscriptionId = (sqlDataReader.IsDBNull(3) ? Guid.Empty : sqlDataReader.GetGuid(3));
				sPSiteLookupInfo.Path = sqlDataReader.GetString(4);
				sPSiteLookupInfo.HostHeaderIsSiteName = sqlDataReader.GetBoolean(7);
				if (sPSiteLookupInfo.HostHeaderIsSiteName)
				{
					((ISPSiteLookupInfo)sPSiteLookupInfo).HostHeaderSiteUriScheme = SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(6));
				}
				if (!sqlDataReader.IsDBNull(8) && !sqlDataReader.IsDBNull(9))
				{
					((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName = sqlDataReader.GetString(8);
					((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId = sqlDataReader.GetString(9);
					((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainPrefix = SPUtility.BuildAppSiteDomainPrefix(((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName, ((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId);
				}
				list.Add(sPSiteLookupInfo);
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException();
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteSubscriptionsInContentDB(Guid databaseId, bool onlySubsWithFunSites)
	{
		ULS.SendTraceTag(6678094u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all site subscriptions in content database {1}.", m_SiteMapDatabase, databaseId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteSubscriptionsInContentDB(databaseId, onlySubsWithFunSites);
		if (!m_SiteMapDatabase.SupportsFunSiteFilterParam)
		{
			sPSqlCommand.Parameters.RemoveAt("@OnlySubsWithFunSites");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteSubscriptionsInContentDB", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	private Dictionary<Guid, List<Guid>> GetSiteSubscriptionsWithFundamentalDatabases()
	{
		ULS.SendTraceTag(6678095u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all site subscriptions with fundamental databases.", m_SiteMapDatabase);
		Dictionary<Guid, List<Guid>> dictionary = new Dictionary<Guid, List<Guid>>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteSubscriptionsWithFundamentalDbs();
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				if (!dictionary.ContainsKey(guid))
				{
					dictionary[guid] = new List<Guid>();
				}
				dictionary[guid].Add(sqlDataReader.GetGuid(1));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteSubscriptionsWithFundamentalDb", sPSqlCommand.ReturnValue));
		}
		return dictionary;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteSubscriptionsInWebApplication(Guid applicationId)
	{
		ULS.SendTraceTag(6678096u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all site subscriptions in web application {1}.", m_SiteMapDatabase, applicationId);
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable))
		{
			ULS.SendTraceTag(6678097u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable, "Site subscription in web app enumeration stack: {0}", SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable));
		}
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteSubscriptionsInWebApplication(applicationId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteSubscriptionsInWebApplication", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteSubscriptionsInFarm()
	{
		ULS.SendTraceTag(6678098u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all site subscriptions in entire farm.", m_SiteMapDatabase);
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable))
		{
			ULS.SendTraceTag(6678099u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable, "Site subscription in farm enumeration stack: {0}", SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable));
		}
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSubscriptionIds();
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSubscriptionIds", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteIdsBySiteSubscription(Guid subscriptionId)
	{
		ULS.SendTraceTag(6678100u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all sites in site subscription {1}.", m_SiteMapDatabase, subscriptionId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteIds(subscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteIds", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetContentDatabaseIdsBySiteSubscription(Guid subscriptionId)
	{
		ULS.SendTraceTag(6678101u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all content databases in site subscription {1}.", m_SiteMapDatabase, subscriptionId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getContentDatabaseIdsWithSubscriptionName(subscriptionId);
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getContentDatabaseIdsWithSubscriptionName", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteSubscriptionSiteIdsInContentDatabase(Guid databaseId, Guid subscriptionId)
	{
		ULS.SendTraceTag(6678102u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all sites in site subscription {1} in content database {2}.", m_SiteMapDatabase, subscriptionId, databaseId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteSubscriptionSiteIdsInContentDatabase(databaseId, subscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteSubscriptionSiteIdsInContentDatabase", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	List<Guid> ISPSiteLookupProviderSiteSubscription.GetSiteSubscriptionSiteIdsInWebApplication(Guid applicationId, Guid subscriptionId)
	{
		ULS.SendTraceTag(6678103u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking database {0} for all sites in site subscription {1} in web application {2}.", m_SiteMapDatabase, subscriptionId, applicationId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getSiteSubscriptionSiteIdsInWebApplication(applicationId, subscriptionId, SPFarm.Local.Id);
		if (!m_SiteMapDatabase.SupportFarmIdFilterForDualMount)
		{
			sPSqlCommand.Parameters.RemoveAt("@FarmId");
		}
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_getSiteSubscriptionSiteIdsInWebApplication", sPSqlCommand.ReturnValue));
		}
		return list;
	}

	void ISPSiteLookupProviderSiteSubscription.SetSubscriptionName(Guid subscriptionId, string subscriptionName)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_setSubscriptionName(subscriptionId, subscriptionName);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_setSubscriptionName", sPSqlCommand.ReturnValue));
		}
	}

	bool ISPSiteLookupProviderSiteSubscription.SupportsSingletonSubscriptionLookups()
	{
		return m_SiteMapDatabase.SupportsSingletonSubscriptionLookups;
	}

	bool ISPSiteLookupProviderSiteSubscription.DoesSubscriptionExist(Guid subscriptionId, Guid farmId, Guid? webApplicationId, Guid? databaseId)
	{
		if (databaseId.HasValue)
		{
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_checkSubscriptionIdExistsInContentDB(subscriptionId, farmId, databaseId.Value))
			{
				m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
				return sPSqlCommand.ReturnValue == 1;
			}
		}
		if (webApplicationId.HasValue)
		{
			using (SPSqlCommand sPSqlCommand2 = SPStoredProceduresSiteMap.proc_checkSubscriptionIdExistsInWebApplication(subscriptionId, farmId, webApplicationId.Value))
			{
				m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand2);
				return sPSqlCommand2.ReturnValue == 1;
			}
		}
		using SPSqlCommand sPSqlCommand3 = SPStoredProceduresSiteMap.proc_checkSubscriptionIdExistsInFarm(subscriptionId, farmId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand3);
		return sPSqlCommand3.ReturnValue == 1;
	}

	List<SPSiteUrl> ISPSiteLookupProviderAppSiteDomain.SetAppSiteDomainPrefix(Guid siteId, string subscriptionName, bool overwrite, string appSiteDomainIdToUse, out string newAppSiteDomainId)
	{
		List<SPSiteUrl> list = null;
		newAppSiteDomainId = null;
		SqlParameter NewAppSiteDomainId = null;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_SetAppSiteDomainPrefix(siteId, subscriptionName, overwrite, appSiteDomainIdToUse, out NewAppSiteDomainId))
		{
			using SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
			if (sqlDataReader.FieldCount != 0)
			{
				while (sqlDataReader.Read())
				{
					string text = null;
					if (list == null)
					{
						list = new List<SPSiteUrl>();
					}
					SPSiteUrl sPSiteUrl = new SPSiteUrl();
					text = sqlDataReader.GetString(0);
					sPSiteUrl.Url = new Uri(SPHostHeaderSiteUri.GetSchemeString(SPHostHeaderSiteUri.DeserializeUriScheme(sqlDataReader.GetByte(1))) + Uri.SchemeDelimiter + text);
					sPSiteUrl.Zone = (SPUrlZone)sqlDataReader.GetByte(2);
					sPSiteUrl.AppSiteDomainId = sqlDataReader.GetString(3);
					list.Add(sPSiteUrl);
				}
				sqlDataReader.NextResult();
			}
			switch (sPSqlCommand.ReturnValue)
			{
			case 1357:
				SPUtility.ThrowSPExceptionWithTraceTag(4071702u, ULSCat.msoulscat_WSS_AppDeployment, "AppSiteDomainIdCreationFailed");
				break;
			case 85:
				SPUtility.ThrowSPExceptionWithTraceTag(4071703u, ULSCat.msoulscat_WSS_AppDeployment, "AppSiteDomainPrefixAlreadyAssigned");
				break;
			case 2:
				SPUtility.ThrowSPExceptionWithTraceTag(4071704u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteWithIdCouldNotBeFound", siteId.ToString());
				break;
			default:
				throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_SetAppSiteDomainPrefix", sPSqlCommand.ReturnValue));
			case 0:
				break;
			}
			if (NewAppSiteDomainId != null && DBNull.Value != NewAppSiteDomainId.Value)
			{
				newAppSiteDomainId = (string)NewAppSiteDomainId.Value;
			}
			if (string.IsNullOrEmpty(appSiteDomainIdToUse) && string.IsNullOrEmpty(newAppSiteDomainId))
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(4071705u, ULSCat.msoulscat_WSS_AppDeployment, "newAppSiteDomainId", typeof(ArgumentNullException));
			}
		}
		return list;
	}

	string ISPSiteLookupProviderAppSiteDomain.CreateNewAppSiteDomainIds(int count, string subscriptionName)
	{
		string text = null;
		SqlParameter AppSiteDomainIds = null;
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_createNewAppSiteDomainIds(count, subscriptionName, out AppSiteDomainIds))
		{
			using (m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				switch (sPSqlCommand.ReturnValue)
				{
				case 1357:
					SPUtility.ThrowSPExceptionWithTraceTag(4071706u, ULSCat.msoulscat_WSS_AppDeployment, "AppSiteDomainIdCreationFailed");
					break;
				default:
					throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_createNewAppSiteDomainIds", sPSqlCommand.ReturnValue));
				case 0:
					break;
				}
				if (AppSiteDomainIds != null && DBNull.Value != AppSiteDomainIds.Value)
				{
					text = (string)AppSiteDomainIds.Value;
				}
				if (string.IsNullOrEmpty(text))
				{
					SPUtility.ThrowArgumentExceptionWithTraceTag(4071707u, ULSCat.msoulscat_WSS_AppDeployment, "appSiteDomainIdsFlat", typeof(ArgumentNullException));
				}
			}
		}
		return text;
	}

	void ISPSiteLookupProviderSiteMapDatabase.RegisterContentDatabase(Guid databaseId, Guid farmId, Guid applicationId)
	{
		ULS.SendTraceTag(6678104u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Registering database {0} for farm {1} and web application {2}", databaseId, farmId, applicationId);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_setDatabaseRegistration(databaseId, farmId, applicationId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	void ISPSiteLookupProviderSiteMapDatabase.UnregisterContentDatabase(Guid databaseId, Guid farmId, Guid applicationId)
	{
		ULS.SendTraceTag(6678105u, ULSCat.msoulscat_WSS_SiteMap, ULSTraceLevel.Medium, "Unregistering database {0} for farm {1} and web application {2}", databaseId, farmId, applicationId);
		if (applicationId == Guid.Empty)
		{
			using (SqlCommand sqlCommand = new SqlCommand("DELETE FROM dbo.DatabaseRegistration WHERE DatabaseId=@DatabaseId AND FarmId=@FarmId"))
			{
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.Parameters.Add("@DatabaseId", SqlDbType.UniqueIdentifier).Value = databaseId;
				sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = farmId;
				m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
				return;
			}
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_dropDatabaseRegistration(databaseId, farmId, applicationId);
		m_SiteMapDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
	}

	bool ISPSiteLookupProviderSiteMapDatabase.IsContentDatabaseRegistered(Guid databaseId, Guid farmId, Guid applicationId, out Guid foreignFarmId, out Guid foreignApplicationId)
	{
		bool result = false;
		foreignFarmId = Guid.Empty;
		foreignApplicationId = Guid.Empty;
		ULS.SendTraceTag(6678106u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Checking registration of database {0} for farm {1} and web application {2}", databaseId, farmId, applicationId);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getDatabaseRegistration(databaseId, null, null);
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(1);
				Guid guid2 = sqlDataReader.GetGuid(2);
				if (guid == farmId)
				{
					if (guid2 != applicationId)
					{
						ULS.SendTraceTag(4301150u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Database {0} is registered to farm {1}, but under a different web application {2}", databaseId, farmId, guid2);
					}
					else
					{
						ULS.SendTraceTag(4301151u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "Database {0} is registered to farm {1} and  web application {2}", databaseId, farmId, applicationId);
					}
					result = true;
				}
				else
				{
					ULS.SendTraceTag(4301152u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Database {0} is registered to a foreign farm {1} and web application {2}", databaseId, guid, guid2);
					foreignFarmId = guid;
					foreignApplicationId = guid2;
				}
			}
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
		return result;
	}

	List<Guid> ISPSiteLookupProviderSiteMapDatabase.GetRegisteredContentDatabases(Guid farmId, Guid applicationId)
	{
		ULS.SendTraceTag(6678107u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Getting all registered content databases for farm {0} and web application {1}", farmId, applicationId);
		List<Guid> list = new List<Guid>();
		using SPSqlCommand sPSqlCommand = SPStoredProceduresSiteMap.proc_getDatabaseRegistration(null, farmId, applicationId);
		using (SqlDataReader sqlDataReader = m_SiteMapDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				list.Add(guid);
			}
		}
		int returnValue = sPSqlCommand.ReturnValue;
		_ = 0;
		return list;
	}

	internal static Dictionary<Guid, int> GetAllExtensionMap(SqlSession sqlSession, int mapValueMask)
	{
		SPFarm local = SPFarm.Local;
		Dictionary<Guid, int> dictionary = new Dictionary<Guid, int>();
		try
		{
			ULS.SendTraceTag(6678108u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Getting all extensions map with mask {0}", mapValueMask);
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_GetAllExtensionMap");
			sPSqlCommand.Parameters.AddWithValue("@FarmId", local.Id);
			sPSqlCommand.Parameters.AddWithValue("@MapValueMask", mapValueMask);
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				int @int = sqlDataReader.GetInt32(1);
				dictionary[guid] = @int;
			}
			return dictionary;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5611746u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling GetAllExtensionMap on database [{0}], mapvalueMask [{1}] : {2}", sqlSession.ConnectionString, mapValueMask, ex.ToString());
			throw;
		}
	}

	internal static Dictionary<Guid, int> GetExtensionMap(SqlSession sqlSession, Guid siteSubscriptionId)
	{
		SPFarm local = SPFarm.Local;
		Dictionary<Guid, int> dictionary = new Dictionary<Guid, int>();
		try
		{
			ULS.SendTraceTag(6678109u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Getting extension map for site subscription {0}", siteSubscriptionId);
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_GetExtensionMap");
			sPSqlCommand.Parameters.AddWithValue("@SiteSubscriptionId", siteSubscriptionId);
			sPSqlCommand.Parameters.AddWithValue("@FarmId", local.Id);
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				int @int = sqlDataReader.GetInt32(1);
				if (dictionary.ContainsKey(guid))
				{
					dictionary[guid] |= @int;
				}
				else
				{
					dictionary[guid] = @int;
				}
			}
			return dictionary;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5611747u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling GetExtensionMap on database [{0}], subid [{1}] : {2}", sqlSession.ConnectionString, siteSubscriptionId, ex.ToString());
			throw;
		}
	}

	internal static void SetExtensionMap(SqlSession sqlSession, Guid siteSubscriptionId, Guid databaseId, int mapValue)
	{
		try
		{
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_SetExtensionMap");
			sPSqlCommand.Parameters.AddWithValue("@SiteSubscriptionId", siteSubscriptionId);
			sPSqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
			sPSqlCommand.Parameters.AddWithValue("@MapValue", mapValue);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
			ULS.SendTraceTag(6571354u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "SUCCESS: SetExtensionMap on database [{0}], subid [{1}], dbid [{2}], mapvalue [{3}]", sqlSession.ConnectionString, siteSubscriptionId, databaseId, mapValue);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5611776u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling SetExtensionMap on database [{0}], subid [{1}], dbid [{2}], mapvalue [{3}] : {4}", sqlSession.ConnectionString, siteSubscriptionId, databaseId, mapValue, ex.ToString());
			throw;
		}
	}

	internal static void ResetExtensionMap(SqlSession sqlSession, Guid siteSubscriptionId, Guid databaseId, int mapValue)
	{
		try
		{
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_ResetExtensionMap");
			sPSqlCommand.Parameters.AddWithValue("@SiteSubscriptionId", siteSubscriptionId);
			sPSqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
			sPSqlCommand.Parameters.AddWithValue("@MapValue", mapValue);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
			ULS.SendTraceTag(6571355u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "SUCCESS: ResetExtensionMap on database [{0}], subid [{1}], dbid [{2}], mapvalue [{3}]", sqlSession.ConnectionString, siteSubscriptionId, databaseId, mapValue);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5611777u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling ResetExtensionMap on database [{0}], subid [{1}], dbid [{2}], mapvalue [{3}]: {4}", sqlSession.ConnectionString, siteSubscriptionId, databaseId, mapValue, ex.ToString());
			throw;
		}
	}

	internal static void RestoreExtensionMap(SqlSession sqlSession, Dictionary<Guid, int> dict, Guid databaseId, int extensionMapValue, int countRootSiteCollection)
	{
		if (countRootSiteCollection > 0)
		{
			extensionMapValue |= SPServiceDataMap.ExtensionIndexAddDefaultDatabase(extensionMapValue);
		}
		try
		{
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_RestoreExtensionMap");
			sPSqlCommand.Parameters.AddWithValue("@DatabaseId", databaseId);
			string text = string.Empty;
			foreach (KeyValuePair<Guid, int> item in dict)
			{
				text += string.Format(CultureInfo.InvariantCulture, "INSERT INTO ExtensionMap (SiteSubscriptionId, DatabaseId, MapValue) VALUES ('{0}', '{1}', {2});", new object[3] { item.Key, databaseId, item.Value });
			}
			sPSqlCommand.Parameters.AddWithValue("@InsertQuery", text);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5611778u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling RestoreExtensionMap on database [{0}], countRootSiteCollection [{1}], dict size [{2}] : {3}", sqlSession.ConnectionString, countRootSiteCollection, dict.Count, ex.ToString());
			throw;
		}
	}

	internal static Guid GetDefaultExtensionDataHost(SqlSession sqlSession, Guid siteSubscriptionId)
	{
		try
		{
			Guid result = Guid.Empty;
			ULS.SendTraceTag(6678110u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Getting extension data host for site subscription {0}", siteSubscriptionId);
			using (SPSqlCommand sPSqlCommand = new SPSqlCommand())
			{
				sPSqlCommand.SetStoredProcedure("proc_GetDefaultExtensionDataHost");
				sPSqlCommand.Parameters.AddWithValue("@SubscriptionId", siteSubscriptionId);
				using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
				if (sqlDataReader.Read())
				{
					result = sqlDataReader.GetGuid(0);
				}
			}
			return result;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5838917u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Error calling GetDefaultExtensionHost for subscription {0} : {1}", siteSubscriptionId, ex.ToString());
			throw;
		}
	}

	Dictionary<Guid, int> ISPSiteLookupProviderExtensionMap.GetAllExtensionMap(int mapValueMask)
	{
		return GetAllExtensionMap(m_SiteMapDatabase.SqlSession, mapValueMask);
	}

	Dictionary<Guid, int> ISPSiteLookupProviderExtensionMap.GetExtensionMap(Guid siteSubscriptionId)
	{
		return GetExtensionMap(m_SiteMapDatabase.SqlSession, siteSubscriptionId);
	}

	void ISPSiteLookupProviderExtensionMap.SetExtensionMap(Guid siteSubscriptionId, Guid databaseId, int mapValue)
	{
		SetExtensionMap(m_SiteMapDatabase.SqlSession, siteSubscriptionId, databaseId, mapValue);
	}

	void ISPSiteLookupProviderExtensionMap.ResetExtensionMap(Guid siteSubscriptionId, Guid databaseId, int mapValue)
	{
		ResetExtensionMap(m_SiteMapDatabase.SqlSession, siteSubscriptionId, databaseId, mapValue);
	}

	void ISPSiteLookupProviderExtensionMap.RestoreExtensionMap(Dictionary<Guid, int> extensionMapEntries, Guid databaseId, int extensionMapValue, int countRootSiteCollection)
	{
		RestoreExtensionMap(m_SiteMapDatabase.SqlSession, extensionMapEntries, databaseId, extensionMapValue, countRootSiteCollection);
	}

	Guid ISPSiteLookupProviderExtensionMap.GetDefaultExtensionDataHost(Guid siteSubscriptionId)
	{
		return GetDefaultExtensionDataHost(m_SiteMapDatabase.SqlSession, siteSubscriptionId);
	}
}
