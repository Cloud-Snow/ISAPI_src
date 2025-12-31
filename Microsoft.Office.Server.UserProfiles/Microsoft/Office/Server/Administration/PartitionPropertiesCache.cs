using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Threading;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

internal sealed class PartitionPropertiesCache : IDisposable
{
	private class TenantQueueState
	{
		public Dictionary<Guid, Microsoft.Office.Server.Administration.PartitionProperties> m_partitionProperties = new Dictionary<Guid, Microsoft.Office.Server.Administration.PartitionProperties>();

		public DateTime? m_LastCachedTime = null;

		public long? m_MaxTenantQueueId = null;

		public bool m_isServiceDatabase;

		public Microsoft.Office.Server.Administration.PartitionProperties m_defaultTenant;

		public TenantQueueState(bool isServiceDatabase)
		{
			m_isServiceDatabase = isServiceDatabase;
		}
	}

	private delegate Microsoft.Office.Server.Administration.PartitionPropertiesCache CreateCacheDelegate();

	private struct ProfileDbStat
	{
		public string ConnectionString;

		public bool IsUpaSchema;

		public bool IsServiceDatabase;

		public DateTime? LastCachedTime;

		public long? MaxTenantQueueId;
	}

	private delegate T GetDataDelegate<T>();

	private delegate bool BeforeLoadGetDataDelegate<T>(out T ret);

	private const int InvalidOrdinal = -1;

	private static Dictionary<Guid, Microsoft.Office.Server.Administration.PartitionPropertiesCache> s_caches = new Dictionary<Guid, Microsoft.Office.Server.Administration.PartitionPropertiesCache>();

	private static ReaderWriterLockSlim s_rwLock = new ReaderWriterLockSlim();

	private readonly Guid m_ApplicationID;

	private Microsoft.Office.Server.UserProfiles.ProfilePropertyData m_PropertyData;

	private long m_NextRefreshTime = DateTime.MinValue.Ticks;

	private long m_CurrentlyRefreshingThreadId;

	private readonly ReaderWriterLockSlim m_rwLock = new ReaderWriterLockSlim();

	private volatile bool m_InitialLoadCompleted;

	private readonly ManualResetEventSlim m_InitialLoadEvent = new ManualResetEventSlim(initialState: false);

	private volatile bool m_DbConnectionLoadCompleted;

	private readonly ManualResetEventSlim m_DbConnectionLoadEvent = new ManualResetEventSlim(initialState: false);

	private readonly IDictionary<Guid, Microsoft.Office.Server.Administration.PartitionProperties> m_PartitionProperties = new Dictionary<Guid, Microsoft.Office.Server.Administration.PartitionProperties>();

	private readonly IDictionary<string, Microsoft.Office.Server.Administration.PartitionProperties> m_OUToPartitionProperties = new Dictionary<string, Microsoft.Office.Server.Administration.PartitionProperties>(StringComparer.OrdinalIgnoreCase);

	private volatile bool m_IsMinDBConnectionStringEnabled;

	private volatile bool m_IsUserProfileSqlLogging;

	private volatile bool m_IsTenantReadOnlyEnabled;

	private readonly IDictionary<string, TenantQueueState> m_TenantQueueMap = new Dictionary<string, TenantQueueState>();

	private bool m_disposed;

	internal Guid ApplicationID => m_ApplicationID;

	internal static Microsoft.Office.Server.Administration.PartitionPropertiesCache GetPartitionPropertiesCache(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		return GetPartitionPropertiesCache(upa.Id, () => new Microsoft.Office.Server.Administration.PartitionPropertiesCache(upa));
	}

	internal static Microsoft.Office.Server.Administration.PartitionPropertiesCache GetPartitionPropertiesCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		return GetPartitionPropertiesCache(proxy.Id, () => new Microsoft.Office.Server.Administration.PartitionPropertiesCache(proxy));
	}

	private static Microsoft.Office.Server.Administration.PartitionPropertiesCache GetPartitionPropertiesCache(Guid appId, CreateCacheDelegate deleg)
	{
		Microsoft.Office.Server.Administration.PartitionPropertiesCache partitionPropertiesCache = null;
		Microsoft.Office.Server.Administration.PartitionPropertiesCache value = null;
		try
		{
			s_rwLock.EnterReadLock();
			if (s_caches.TryGetValue(appId, out value))
			{
				return value;
			}
		}
		finally
		{
			s_rwLock.ExitReadLock();
		}
		partitionPropertiesCache = deleg();
		if (partitionPropertiesCache == null)
		{
			return partitionPropertiesCache;
		}
		try
		{
			s_rwLock.EnterWriteLock();
			if (s_caches.TryGetValue(appId, out value))
			{
				return value;
			}
			s_caches.Add(appId, partitionPropertiesCache);
			partitionPropertiesCache.RefreshPartitionPropertiesAsynchronously();
			return partitionPropertiesCache;
		}
		finally
		{
			s_rwLock.ExitWriteLock();
		}
	}

	private PartitionPropertiesCache(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		m_ApplicationID = upa.Id;
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData properties = upa.GetProperties(skipPartitionIds: true);
		SetApplicationProperties(properties);
	}

	private PartitionPropertiesCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		m_ApplicationID = proxy.AppID;
		if (m_ApplicationID == Guid.Empty)
		{
			ULS.SendTraceTag(8245474u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Cannot find an application id for proxy {0}.", proxy.Id);
			throw new UserProfileApplicationNotAvailableException();
		}
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData applicationProperties = GetApplicationProperties(proxy);
		SetApplicationProperties(applicationProperties);
	}

	private Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetApplicationProperties(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = null)
	{
		Microsoft.Office.Server.UserProfiles.ProfilePropertyData profilePropertyData = null;
		Guid guid = ((proxy != null) ? proxy.Id : Guid.Empty);
		try
		{
			SPFarm local = SPFarm.Local;
			if (null == local)
			{
				ULS.SendTraceTag(8245475u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPFarm object is not available.");
			}
			else
			{
				Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = local.GetObject(m_ApplicationID) as Microsoft.Office.Server.Administration.UserProfileApplication;
				if (!(null == userProfileApplication))
				{
					return userProfileApplication.GetProperties(skipPartitionIds: true);
				}
				ULS.SendTraceTag(8245504u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Could not find UserProfileApplication with id '{0}'.", m_ApplicationID);
			}
			if (proxy == null)
			{
				foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
				{
					if (applicationProxy.AppID == m_ApplicationID)
					{
						proxy = applicationProxy;
						guid = applicationProxy.Id;
						break;
					}
				}
			}
			if (proxy == null)
			{
				throw new UserProfileApplicationProxyNotFoundException(m_ApplicationID);
			}
			using Microsoft.Office.Server.UserProfiles.ProfilePropertyServiceClient profilePropertyServiceClient = proxy.GetProfilePropertyServiceClient();
			profilePropertyData = profilePropertyServiceClient.GetProfileProperties();
			if (SPServiceApplicationProxyUtilities.GetPartitionOptions(proxy) != profilePropertyData.PartitionOptions)
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_UPAPartitioningMismatch"));
			}
			if (!Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsCompatibleDatabaseSchema(profilePropertyData))
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_UPADatabaseSchemaVersionMismatch"));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8245505u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PartitionPropertiesCache::GetApplicationProperties -- Exception occurred with proxy [Id={0}]: {1}", guid, ex);
			if (profilePropertyData == null)
			{
				ULS.SendTraceTag(8245506u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PartitionPropertiesCache::GetApplicationProperties -- Failed to retrieve new property data, will retain expired cached data for proxy [Id={0}].", guid);
			}
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
		}
		return profilePropertyData;
	}

	private string GetServiceDatabaseConnectionString()
	{
		if (m_PropertyData == null)
		{
			return null;
		}
		return m_PropertyData.ProfileDatabaseConnectionString;
	}

	private void SetApplicationProperties(Microsoft.Office.Server.UserProfiles.ProfilePropertyData newPropertyData)
	{
		if (newPropertyData == null)
		{
			return;
		}
		try
		{
			m_rwLock.EnterWriteLock();
			if (m_PropertyData != null && string.Equals(m_PropertyData.SerializedAdministratorAcl, newPropertyData.SerializedAdministratorAcl, StringComparison.Ordinal))
			{
				newPropertyData.AdministratorAcl = m_PropertyData.AdministratorAcl;
			}
			else
			{
				newPropertyData.SetAdministratorAcl();
			}
			m_PropertyData = newPropertyData;
			m_PropertyData.PartitionIDs = null;
			m_IsMinDBConnectionStringEnabled = Microsoft.Office.Server.Administration.UserProfileApplication.IsFlightEnabled(ExpFeatureId.MinDBConnectionStringEnabled);
			m_IsUserProfileSqlLogging = Microsoft.Office.Server.Administration.UserProfileApplication.IsFlightEnabled(ExpFeatureId.UserProfileSqlLogging);
			m_IsTenantReadOnlyEnabled = Microsoft.Office.Server.Administration.UserProfileApplication.IsFlightEnabled(ExpFeatureId.TenantReadOnly);
		}
		finally
		{
			m_rwLock.ExitWriteLock();
		}
	}

	private void ClearTenantQueueState(string oldConn)
	{
		TenantQueueState value = null;
		if (!m_TenantQueueMap.TryGetValue(oldConn, out value))
		{
			return;
		}
		foreach (Microsoft.Office.Server.Administration.PartitionProperties value2 in value.m_partitionProperties.Values)
		{
			if (!string.IsNullOrEmpty(value2.SynchronizationOU))
			{
				m_OUToPartitionProperties.Remove(value2.SynchronizationOU);
			}
			m_PartitionProperties.Remove(value2.PartitionID);
		}
		m_TenantQueueMap.Remove(oldConn);
	}

	private TenantQueueState GetOrCreateTenantQueueState(string newConn, bool isServiceDatabase)
	{
		TenantQueueState value = null;
		if (!m_TenantQueueMap.TryGetValue(newConn, out value))
		{
			value = new TenantQueueState(isServiceDatabase);
			m_TenantQueueMap.Add(newConn, value);
			m_InitialLoadCompleted = false;
			m_InitialLoadEvent.Reset();
		}
		return value;
	}

	private List<ProfileDbStat> RefreshTenantQueueStates()
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		if (m_IsMinDBConnectionStringEnabled)
		{
			foreach (SPContentDatabase item in SPServiceDataMap.GetAllServiceDataDsn(ServiceExtensionType.UserProfile))
			{
				if (item.Status == SPObjectStatus.Online)
				{
					dictionary.Add(item.DatabaseConnectionString, value: false);
				}
			}
		}
		try
		{
			m_rwLock.EnterWriteLock();
			if (GetServiceDatabaseConnectionString() != null)
			{
				dictionary.Add(GetServiceDatabaseConnectionString(), value: true);
			}
			List<string> list = new List<string>();
			foreach (string key in m_TenantQueueMap.Keys)
			{
				if (!dictionary.ContainsKey(key))
				{
					list.Add(key);
				}
			}
			foreach (string item2 in list)
			{
				ClearTenantQueueState(item2);
			}
			foreach (string key2 in dictionary.Keys)
			{
				GetOrCreateTenantQueueState(key2, dictionary[key2]);
			}
			List<ProfileDbStat> profileDbStats = GetProfileDbStats();
			m_DbConnectionLoadCompleted = true;
			m_DbConnectionLoadEvent.Set();
			return profileDbStats;
		}
		finally
		{
			m_rwLock.ExitWriteLock();
		}
	}

	private List<ProfileDbStat> GetProfileDbStats()
	{
		List<ProfileDbStat> list = new List<ProfileDbStat>();
		foreach (KeyValuePair<string, TenantQueueState> item in m_TenantQueueMap)
		{
			list.Add(new ProfileDbStat
			{
				ConnectionString = item.Key,
				IsUpaSchema = (!item.Value.m_isServiceDatabase || m_PropertyData.UpaSchemaEnabled),
				IsServiceDatabase = item.Value.m_isServiceDatabase,
				LastCachedTime = item.Value.m_LastCachedTime,
				MaxTenantQueueId = item.Value.m_MaxTenantQueueId
			});
		}
		return list;
	}

	private bool WaitForInitialLoadComplete()
	{
		if (m_InitialLoadCompleted)
		{
			return true;
		}
		return m_InitialLoadEvent.Wait(60000);
	}

	private void UpdateInitialLoadState()
	{
		try
		{
			m_rwLock.EnterReadLock();
			foreach (TenantQueueState value in m_TenantQueueMap.Values)
			{
				if (!(m_IsTenantReadOnlyEnabled ? value.m_MaxTenantQueueId.HasValue : value.m_LastCachedTime.HasValue))
				{
					m_InitialLoadCompleted = false;
					m_InitialLoadEvent.Reset();
					return;
				}
			}
			m_InitialLoadCompleted = true;
			m_InitialLoadEvent.Set();
		}
		finally
		{
			m_rwLock.ExitReadLock();
		}
	}

	private Microsoft.Office.Server.Administration.PartitionProperties UpdateCacheWithValues(IList<Microsoft.Office.Server.Administration.PartitionPropertiesData> changedPartitionData, ProfileDbStat state)
	{
		Microsoft.Office.Server.Administration.PartitionProperties partitionProperties = null;
		try
		{
			m_rwLock.EnterWriteLock();
			foreach (Microsoft.Office.Server.Administration.PartitionPropertiesData changedPartitionDatum in changedPartitionData)
			{
				Microsoft.Office.Server.Administration.PartitionProperties partitionProperties2 = new Microsoft.Office.Server.Administration.PartitionProperties(this, changedPartitionDatum);
				partitionProperties2.DbConnectionString = state.ConnectionString;
				partitionProperties2.IsUpaSchema = state.IsUpaSchema;
				TenantQueueState orCreateTenantQueueState = GetOrCreateTenantQueueState(partitionProperties2.DbConnectionString, state.IsServiceDatabase);
				if (partitionProperties2.PartitionID == SPServiceApplicationUtilities.DefaultPartitionId)
				{
					orCreateTenantQueueState.m_defaultTenant = partitionProperties2;
					if (!state.IsServiceDatabase)
					{
						continue;
					}
				}
				Microsoft.Office.Server.Administration.PartitionProperties value = null;
				if ((changedPartitionDatum.m_State & 6) != 0)
				{
					if (m_PartitionProperties.TryGetValue(partitionProperties2.PartitionID, out value) && string.Equals(partitionProperties2.DbConnectionString, value.DbConnectionString, StringComparison.Ordinal))
					{
						if (!string.IsNullOrEmpty(value.SynchronizationOU))
						{
							m_OUToPartitionProperties.Remove(value.SynchronizationOU);
						}
						orCreateTenantQueueState.m_partitionProperties.Remove(value.PartitionID);
						m_PartitionProperties.Remove(value.PartitionID);
					}
					continue;
				}
				if (m_PartitionProperties.TryGetValue(partitionProperties2.PartitionID, out value))
				{
					if (!string.Equals(partitionProperties2.SynchronizationOU, value.SynchronizationOU, StringComparison.Ordinal) && !string.IsNullOrEmpty(value.SynchronizationOU))
					{
						m_OUToPartitionProperties.Remove(value.SynchronizationOU);
					}
					if (!string.Equals(partitionProperties2.DbConnectionString, value.DbConnectionString, StringComparison.Ordinal))
					{
						TenantQueueState value2 = null;
						if (m_TenantQueueMap.TryGetValue(value.DbConnectionString, out value2))
						{
							value2.m_partitionProperties.Remove(partitionProperties2.PartitionID);
						}
					}
				}
				m_PartitionProperties[partitionProperties2.PartitionID] = partitionProperties2;
				if (!string.IsNullOrEmpty(partitionProperties2.SynchronizationOU))
				{
					m_OUToPartitionProperties[partitionProperties2.SynchronizationOU] = partitionProperties2;
				}
				orCreateTenantQueueState.m_partitionProperties[partitionProperties2.PartitionID] = partitionProperties2;
				if (partitionProperties == null)
				{
					partitionProperties = partitionProperties2;
				}
			}
			if (m_IsTenantReadOnlyEnabled ? state.MaxTenantQueueId.HasValue : state.LastCachedTime.HasValue)
			{
				TenantQueueState value3 = null;
				if (m_TenantQueueMap.TryGetValue(state.ConnectionString, out value3))
				{
					value3.m_LastCachedTime = state.LastCachedTime;
					value3.m_MaxTenantQueueId = state.MaxTenantQueueId;
				}
			}
		}
		finally
		{
			m_rwLock.ExitWriteLock();
		}
		return partitionProperties;
	}

	private T GetData<T>(GetDataDelegate<T> afterLoadCallback, BeforeLoadGetDataDelegate<T> beforeLoadCallback = null)
	{
		int num = 1;
		while (true)
		{
			RefreshPartitionPropertiesCacheIfExpiredAsync();
			if (beforeLoadCallback != null)
			{
				try
				{
					m_rwLock.EnterReadLock();
					if (beforeLoadCallback(out var ret))
					{
						return ret;
					}
				}
				finally
				{
					m_rwLock.ExitReadLock();
				}
			}
			if (!WaitForInitialLoadComplete())
			{
				if ((num = checked(num + 1)) > 30)
				{
					break;
				}
				continue;
			}
			try
			{
				m_rwLock.EnterReadLock();
				if (!m_InitialLoadCompleted)
				{
					num = 1;
					continue;
				}
				return afterLoadCallback();
			}
			finally
			{
				m_rwLock.ExitReadLock();
			}
		}
		ULS.SendTraceTag(8245507u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Timeout while loading tenants data.");
		throw new TimeoutException("Timeout while loading tenants data.");
	}

	private static int GetSafeOrdinal(SqlDataReader sqlRecords, string columnName, bool throwIfNotFound)
	{
		int num;
		try
		{
			num = sqlRecords.GetOrdinal(columnName);
		}
		catch (IndexOutOfRangeException)
		{
			num = -1;
		}
		if (num == -1 && throwIfNotFound)
		{
			string msg = "GetSafeOrdinal: FATAL ERROR: Could not find column '" + columnName + "' in PartitionProperties. Please check if the Content and Federated Services farm are of compatible versions.";
			throw new UserProfileException(msg);
		}
		return num;
	}

	private IEnumerable<Microsoft.Office.Server.Administration.PartitionPropertiesData> EnumeratePartitionPropertiesRecords(SqlDataReader sqlRecords)
	{
		if (sqlRecords.HasRows)
		{
			int iPartitionID = GetSafeOrdinal(sqlRecords, "PartitionID", throwIfNotFound: true);
			int iLastModifiedTime = GetSafeOrdinal(sqlRecords, "LastModifiedTime", throwIfNotFound: true);
			int iCanonicalMySitePortalUrl = GetSafeOrdinal(sqlRecords, "CanonicalMySitePortalUrl", throwIfNotFound: true);
			int iPreviousMySitePortalUrl = GetSafeOrdinal(sqlRecords, "PreviousMySitePortalUrl", throwIfNotFound: true);
			int iCanonicalSearchCenterUrl = GetSafeOrdinal(sqlRecords, "CanonicalSearchCenterUrl", throwIfNotFound: true);
			int iPeopleResultsScope = GetSafeOrdinal(sqlRecords, "PeopleResultsScope", throwIfNotFound: true);
			int iDocumentResultsScope = GetSafeOrdinal(sqlRecords, "DocumentResultsScope", throwIfNotFound: true);
			int iMySiteEmailSenderName = GetSafeOrdinal(sqlRecords, "MySiteEmailSenderName", throwIfNotFound: false);
			int iSynchronizationOU = GetSafeOrdinal(sqlRecords, "SynchronizationOU", throwIfNotFound: false);
			int iSerializedUserAcl = GetSafeOrdinal(sqlRecords, "SerializedUserAcl", throwIfNotFound: false);
			int? iSecondaryMySiteOwner = GetSafeOrdinal(sqlRecords, "SecondaryMySiteOwner", throwIfNotFound: false);
			int iNewsFeedEnabled = GetSafeOrdinal(sqlRecords, "NewsFeedEnabled", throwIfNotFound: false);
			int iMigrateO14ActivitiesEnabled = GetSafeOrdinal(sqlRecords, "MigrateO14ActivitiesEnabled", throwIfNotFound: false);
			int iMySiteMicroblogEMailsEnabled = GetSafeOrdinal(sqlRecords, "MySiteMicroblogEMailsEnabled", throwIfNotFound: false);
			int iMySitesPublicEnabled = GetSafeOrdinal(sqlRecords, "MySitesPublicEnabled", throwIfNotFound: false);
			int iAccessDelegationOnMySiteCleanupEnabled = GetSafeOrdinal(sqlRecords, "AccessDelegationOnMySiteCleanupEnabled", throwIfNotFound: false);
			int iLangPacksApplied = GetSafeOrdinal(sqlRecords, "LangPacksApplied", throwIfNotFound: false);
			int iSecondaryMySiteAdminEnabled = -1;
			int iSecondaryMySiteAdmin = -1;
			int iState = GetSafeOrdinal(sqlRecords, "State", throwIfNotFound: false);
			int iId = GetSafeOrdinal(sqlRecords, "Id", throwIfNotFound: false);
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.MySiteSecondaryAdmin))
			{
				iSecondaryMySiteAdminEnabled = GetSafeOrdinal(sqlRecords, "SecondaryMySiteAdminEnabled", throwIfNotFound: false);
				iSecondaryMySiteAdmin = GetSafeOrdinal(sqlRecords, "SecondaryMySiteAdmin", throwIfNotFound: false);
			}
			while (sqlRecords.Read())
			{
				yield return new Microsoft.Office.Server.Administration.PartitionPropertiesData(secondaryMySiteOwner: (iSecondaryMySiteOwner.HasValue && iSecondaryMySiteOwner != -1 && !sqlRecords.IsDBNull(iSecondaryMySiteOwner.Value)) ? sqlRecords.GetString(iSecondaryMySiteOwner.Value) : null, partitionID: sqlRecords.GetGuid(iPartitionID), lastModifiedTime: sqlRecords.GetDateTime(iLastModifiedTime), canonicalMySitePortalUrl: sqlRecords.GetString(iCanonicalMySitePortalUrl), previousMySitePortalUrl: sqlRecords.GetString(iPreviousMySitePortalUrl), canonicalSearchCenterUrl: sqlRecords.GetString(iCanonicalSearchCenterUrl), peopleResultsScope: sqlRecords.GetInt32(iPeopleResultsScope), documentResultsScope: sqlRecords.GetInt32(iDocumentResultsScope), mySiteEmailSenderName: (iMySiteEmailSenderName == -1 || sqlRecords.IsDBNull(iMySiteEmailSenderName)) ? null : sqlRecords.GetString(iMySiteEmailSenderName), synchronizationOU: (iSynchronizationOU == -1 || sqlRecords.IsDBNull(iSynchronizationOU)) ? null : sqlRecords.GetString(iSynchronizationOU), serializedUserAcl: (iSerializedUserAcl == -1 || sqlRecords.IsDBNull(iSerializedUserAcl)) ? null : sqlRecords.GetString(iSerializedUserAcl), newsFeedEnabled: iNewsFeedEnabled != -1 && !sqlRecords.IsDBNull(iNewsFeedEnabled) && sqlRecords.GetBoolean(iNewsFeedEnabled), migrateO14ActivitiesEnabled: iMigrateO14ActivitiesEnabled != -1 && !sqlRecords.IsDBNull(iMigrateO14ActivitiesEnabled) && sqlRecords.GetBoolean(iMigrateO14ActivitiesEnabled), mySiteMicroblogEMailsEnabled: iMySiteMicroblogEMailsEnabled != -1 && !sqlRecords.IsDBNull(iMySiteMicroblogEMailsEnabled) && sqlRecords.GetBoolean(iMySiteMicroblogEMailsEnabled), mySitesPublicEnabled: iMySitesPublicEnabled != -1 && !sqlRecords.IsDBNull(iMySitesPublicEnabled) && sqlRecords.GetBoolean(iMySitesPublicEnabled), accessDelegationOnMySiteCleanupEnabled: iAccessDelegationOnMySiteCleanupEnabled != -1 && !sqlRecords.IsDBNull(iAccessDelegationOnMySiteCleanupEnabled) && sqlRecords.GetBoolean(iAccessDelegationOnMySiteCleanupEnabled), langPacksApplied: (iLangPacksApplied == -1 || sqlRecords.IsDBNull(iLangPacksApplied)) ? null : sqlRecords.GetString(iLangPacksApplied), secondaryMySiteAdminEnabled: iSecondaryMySiteAdminEnabled != -1 && !sqlRecords.IsDBNull(iSecondaryMySiteAdminEnabled) && sqlRecords.GetBoolean(iSecondaryMySiteAdminEnabled), secondaryMySiteAdmin: (iSecondaryMySiteAdmin == -1 || sqlRecords.IsDBNull(iSecondaryMySiteAdmin)) ? null : sqlRecords.GetString(iSecondaryMySiteAdmin), state: (iState != -1) ? sqlRecords.GetInt32(iState) : 0, id: (iId == -1) ? 0 : sqlRecords.GetInt64(iId));
			}
		}
	}

	internal SqlSession GetSqlSession(string conn, bool isUpaSchema, out string schemaName)
	{
		schemaName = (isUpaSchema ? "upa" : "dbo");
		SqlSession sqlSession = new SqlSession(conn);
		if (m_IsUserProfileSqlLogging)
		{
			sqlSession.LogQueries = true;
		}
		return sqlSession;
	}

	private bool GetAllPartitionProperties(ProfileDbStat state)
	{
		try
		{
			DateTime? lastCachedTime = null;
			long? maxTenantQueueId = null;
			string schemaName;
			SqlSession sqlSession = GetSqlSession(state.ConnectionString, state.IsUpaSchema, out schemaName);
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(schemaName, m_IsTenantReadOnlyEnabled ? "Admin_GetPartitionPropertiesWithQueue" : "Admin_GetPartitionProperties");
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@top", SqlDbType.Int).Value = 10000;
				SqlParameter sqlParameter = sqlCommand.Parameters.Add("@lastPartitionID", SqlDbType.UniqueIdentifier);
				sqlParameter.Value = DBNull.Value;
				SqlParameter sqlParameter2 = null;
				SqlParameter sqlParameter3 = null;
				if (m_IsTenantReadOnlyEnabled)
				{
					sqlParameter3 = sqlCommand.Parameters.Add("@maxTenantQueueId", SqlDbType.BigInt);
					sqlParameter3.Direction = ParameterDirection.Output;
				}
				else
				{
					sqlParameter2 = sqlCommand.Parameters.Add("@currentCachedTime", SqlDbType.DateTime);
					sqlParameter2.Direction = ParameterDirection.Output;
				}
				int count;
				do
				{
					List<Microsoft.Office.Server.Administration.PartitionPropertiesData> list = new List<Microsoft.Office.Server.Administration.PartitionPropertiesData>();
					using (SqlDataReader sqlRecords = sqlSession.ExecuteReader(sqlCommand))
					{
						list.AddRange(EnumeratePartitionPropertiesRecords(sqlRecords));
					}
					count = list.Count;
					if (count == 0)
					{
						break;
					}
					sqlParameter.Value = list[checked(count - 1)].m_PartitionID;
					if (m_IsTenantReadOnlyEnabled)
					{
						object value = sqlParameter3.Value;
						if (value != null && value != DBNull.Value && !maxTenantQueueId.HasValue)
						{
							maxTenantQueueId = (long)value;
						}
					}
					else
					{
						object value2 = sqlParameter2.Value;
						if (value2 != null && value2 != DBNull.Value)
						{
							DateTime dateTime = (DateTime)value2;
							if (!lastCachedTime.HasValue || dateTime < lastCachedTime.Value)
							{
								lastCachedTime = dateTime;
							}
						}
					}
					UpdateCacheWithValues(list, state);
				}
				while (count == 10000);
				if (m_IsTenantReadOnlyEnabled)
				{
					state.MaxTenantQueueId = maxTenantQueueId;
				}
				else
				{
					state.LastCachedTime = lastCachedTime;
				}
				UpdateCacheWithValues(new List<Microsoft.Office.Server.Administration.PartitionPropertiesData>(), state);
			}
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8245509u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache.GetUpdatedPartitionProperties: Encountered error: {0}", ex);
			return false;
		}
	}

	private bool GetUpdatedPartitionProperties(ProfileDbStat state)
	{
		checked
		{
			try
			{
				string schemaName;
				SqlSession sqlSession = GetSqlSession(state.ConnectionString, state.IsUpaSchema, out schemaName);
				using (SqlCommand sqlCommand = new SqlCommand())
				{
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(schemaName, m_IsTenantReadOnlyEnabled ? "Admin_GetUpdatedPartitionPropertiesWithQueue" : "Admin_GetUpdatedPartitionProperties");
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					SqlParameter sqlParameter = null;
					if (m_IsTenantReadOnlyEnabled)
					{
						sqlCommand.Parameters.Add("@tenantQueueId", SqlDbType.BigInt).Value = state.MaxTenantQueueId;
					}
					else
					{
						sqlCommand.Parameters.Add("@lastCachedTime", SqlDbType.DateTime).Value = state.LastCachedTime;
						sqlParameter = sqlCommand.Parameters.Add("@currentCachedTime", SqlDbType.DateTime);
						sqlParameter.Direction = ParameterDirection.Output;
					}
					List<Microsoft.Office.Server.Administration.PartitionPropertiesData> list = new List<Microsoft.Office.Server.Administration.PartitionPropertiesData>();
					using (SqlDataReader sqlRecords = sqlSession.ExecuteReader(sqlCommand))
					{
						list.AddRange(EnumeratePartitionPropertiesRecords(sqlRecords));
					}
					if (m_IsTenantReadOnlyEnabled)
					{
						int count = list.Count;
						if (count > 0 && list[count - 1].m_Id > 0)
						{
							state.MaxTenantQueueId = list[count - 1].m_Id;
						}
					}
					else
					{
						object value = sqlParameter.Value;
						state.LastCachedTime = ((value != null && value != DBNull.Value) ? ((DateTime?)value) : ((DateTime?)null));
					}
					UpdateCacheWithValues(list, state);
				}
				return true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8245510u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache.GetUpdatedPartitionProperties: Encountered error: {0}", ex);
				return false;
			}
		}
	}

	private Microsoft.Office.Server.Administration.PartitionProperties FetchPartitionPropertiesSynchronously(Guid partitionID, ProfileDbStat state)
	{
		try
		{
			ULS.SendTraceTag(8245511u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Fetching partition properties for PartitionId {0}", partitionID);
			using SqlCommand sqlCommand = new SqlCommand();
			string schemaName;
			SqlSession sqlSession = GetSqlSession(state.ConnectionString, state.IsUpaSchema, out schemaName);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, "Admin_FetchPartitionProperties");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlRecords = sqlSession.ExecuteReader(sqlCommand);
			int num = 0;
			List<Microsoft.Office.Server.Administration.PartitionPropertiesData> list = new List<Microsoft.Office.Server.Administration.PartitionPropertiesData>(1);
			foreach (Microsoft.Office.Server.Administration.PartitionPropertiesData item in EnumeratePartitionPropertiesRecords(sqlRecords))
			{
				list.Add(item);
				num = checked(num + 1);
			}
			if (num == 1)
			{
				return UpdateCacheWithValues(list, state);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8451228u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache.FetchPartitionPropertiesSynchronously: Encountered error: {0}", ex);
		}
		return null;
	}

	private void RefreshCacheProperties(object dummy)
	{
		try
		{
			if (Interlocked.CompareExchange(ref m_CurrentlyRefreshingThreadId, Thread.CurrentThread.ManagedThreadId, 0L) != 0)
			{
				return;
			}
			Microsoft.Office.Server.UserProfiles.ProfilePropertyData applicationProperties = GetApplicationProperties();
			SetApplicationProperties(applicationProperties);
			bool flag = false;
			foreach (ProfileDbStat item in RefreshTenantQueueStates())
			{
				bool hasValue;
				if (!m_IsTenantReadOnlyEnabled)
				{
					DateTime? lastCachedTime = item.LastCachedTime;
					hasValue = lastCachedTime.HasValue;
				}
				else
				{
					long? maxTenantQueueId = item.MaxTenantQueueId;
					hasValue = maxTenantQueueId.HasValue;
				}
				if (hasValue)
				{
					if (!GetUpdatedPartitionProperties(item))
					{
						flag = true;
					}
				}
				else if (!GetAllPartitionProperties(item))
				{
					flag = true;
				}
			}
			long ticks = DateTime.UtcNow.AddMinutes(Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.PartitionPropertiesCacheDuration).Ticks;
			Interlocked.Exchange(ref m_NextRefreshTime, ticks);
			if (!flag)
			{
				UpdateInitialLoadState();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8245512u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "PartitionPropertiesCache.RefreshCacheProperties: Encountered error: {0}", ex);
		}
		finally
		{
			Interlocked.CompareExchange(ref m_CurrentlyRefreshingThreadId, 0L, Thread.CurrentThread.ManagedThreadId);
		}
	}

	private void RefreshPartitionPropertiesCacheIfExpiredAsync()
	{
		long num = Interlocked.Read(ref m_NextRefreshTime);
		if (DateTime.UtcNow.Ticks > num || !m_InitialLoadCompleted)
		{
			RefreshPartitionPropertiesAsynchronously();
		}
	}

	private void RefreshPartitionPropertiesAsynchronously()
	{
		if (Interlocked.Read(ref m_CurrentlyRefreshingThreadId) == 0)
		{
			ThreadPool.QueueUserWorkItem(RefreshCacheProperties);
		}
	}

	public Microsoft.Office.Server.Administration.PartitionProperties GetPartitionProperties(Guid partitionId)
	{
		RefreshPartitionPropertiesCacheIfExpiredAsync();
		Microsoft.Office.Server.Administration.PartitionProperties value;
		try
		{
			m_rwLock.EnterReadLock();
			if (m_PartitionProperties.TryGetValue(partitionId, out value))
			{
				return value;
			}
		}
		finally
		{
			m_rwLock.ExitReadLock();
		}
		string text = null;
		bool isUpaSchema = true;
		bool isServiceDatabase = false;
		if (m_IsMinDBConnectionStringEnabled)
		{
			foreach (SPContentDatabase item in SPServiceDataMap.GetServiceDataDsn(partitionId, ServiceExtensionType.UserProfile))
			{
				if (item.Status == SPObjectStatus.Online)
				{
					text = item.DatabaseConnectionString;
					isUpaSchema = true;
					break;
				}
			}
		}
		if (text == null)
		{
			try
			{
				m_rwLock.EnterReadLock();
				text = GetServiceDatabaseConnectionString();
				isUpaSchema = m_PropertyData.UpaSchemaEnabled;
				isServiceDatabase = true;
			}
			finally
			{
				m_rwLock.ExitReadLock();
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			value = FetchPartitionPropertiesSynchronously(partitionId, new ProfileDbStat
			{
				ConnectionString = text,
				IsUpaSchema = isUpaSchema,
				IsServiceDatabase = isServiceDatabase
			});
		}
		if (value == null)
		{
			throw new PartitionNotFoundException(partitionId);
		}
		return value;
	}

	public bool TryGetPartitionPropertiesForSynchOU(string synchronizationOU, out Guid partitionId)
	{
		Guid tempPartitionId = Guid.Empty;
		bool data = GetData(delegate
		{
			Microsoft.Office.Server.Administration.PartitionProperties value = null;
			if (m_OUToPartitionProperties.TryGetValue(synchronizationOU, out value))
			{
				tempPartitionId = value.PartitionID;
				ULS.SendTraceTag(8245513u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PartitionPropertiesCache(ApplicationID {0})::TryGetPartitionPropertiesForSynchOU({1}): found matching partition {2}.", m_ApplicationID, synchronizationOU, tempPartitionId);
				return true;
			}
			ULS.SendTraceTag(8245514u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "PartitionPropertiesCache(ApplicationID {0})::TryGetPartitionPropertiesForSynchOU({1}): no cached partition matched the OU.", m_ApplicationID, synchronizationOU);
			return false;
		}, delegate(out bool tempBool)
		{
			Microsoft.Office.Server.Administration.PartitionProperties value = null;
			if (m_OUToPartitionProperties.TryGetValue(synchronizationOU, out value))
			{
				tempPartitionId = value.PartitionID;
				ULS.SendTraceTag(8245515u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "PartitionPropertiesCache(ApplicationID {0})::TryGetPartitionPropertiesForSynchOU({1}): found matching partition {2}.", m_ApplicationID, synchronizationOU, tempPartitionId);
				tempBool = true;
			}
			else
			{
				tempBool = false;
			}
			return tempBool;
		});
		partitionId = tempPartitionId;
		return data;
	}

	public void ClearPartitionProperties(Guid partitionID)
	{
		try
		{
			m_rwLock.EnterWriteLock();
			if (partitionID != Guid.Empty)
			{
				if (m_PartitionProperties.TryGetValue(partitionID, out var value))
				{
					m_PartitionProperties.Remove(partitionID);
					if (!string.IsNullOrEmpty(value.SynchronizationOU))
					{
						m_OUToPartitionProperties.Remove(value.SynchronizationOU);
					}
					TenantQueueState value2 = null;
					if (m_TenantQueueMap.TryGetValue(value.DbConnectionString, out value2))
					{
						value2.m_partitionProperties.Remove(value.PartitionID);
					}
				}
			}
			else
			{
				m_PartitionProperties.Clear();
				m_OUToPartitionProperties.Clear();
				m_TenantQueueMap.Clear();
				m_DbConnectionLoadCompleted = false;
				m_DbConnectionLoadEvent.Reset();
			}
			m_InitialLoadCompleted = false;
			m_InitialLoadEvent.Reset();
		}
		finally
		{
			m_rwLock.ExitWriteLock();
		}
	}

	public Guid[] GetPartitionIds()
	{
		return GetData(delegate
		{
			ICollection<Guid> keys = m_PartitionProperties.Keys;
			Guid[] array = new Guid[keys.Count];
			keys.CopyTo(array, 0);
			return array;
		});
	}

	public string GetProfileDatabaseConnectionString(Guid partitionId, out string schemaName, out bool isDefaultSchema, out bool isUpaSchema)
	{
		RefreshPartitionPropertiesCacheIfExpiredAsync();
		isDefaultSchema = false;
		isUpaSchema = true;
		schemaName = null;
		if (partitionId == Guid.Empty || partitionId == SPServiceApplicationUtilities.DefaultPartitionId)
		{
			try
			{
				m_rwLock.EnterReadLock();
				isDefaultSchema = !m_PropertyData.UpaSchemaEnabled;
				isUpaSchema = m_PropertyData.UpaSchemaEnabled && partitionId != Guid.Empty;
				schemaName = (isUpaSchema ? "upa" : "dbo");
				return GetServiceDatabaseConnectionString();
			}
			finally
			{
				m_rwLock.ExitReadLock();
			}
		}
		Microsoft.Office.Server.Administration.PartitionProperties partitionProperties = GetPartitionProperties(partitionId);
		if (partitionProperties != null)
		{
			schemaName = (partitionProperties.IsUpaSchema ? "upa" : "dbo");
			isDefaultSchema = !partitionProperties.IsUpaSchema;
			return partitionProperties.DbConnectionString;
		}
		return null;
	}

	public SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string schemaName, out bool isDefaultSchema)
	{
		bool isUpaSchema;
		string profileDatabaseConnectionString = GetProfileDatabaseConnectionString(partitionId, out schemaName, out isDefaultSchema, out isUpaSchema);
		if (profileDatabaseConnectionString == null)
		{
			return null;
		}
		return GetSqlSession(profileDatabaseConnectionString, isUpaSchema, out schemaName);
	}

	public SqlSession GetProfileDatabaseSqlSessionForNewTenant(Guid partitionId, out string schemaName)
	{
		bool flag = true;
		string text = null;
		if (m_IsMinDBConnectionStringEnabled)
		{
			foreach (SPContentDatabase item in SPServiceDataMap.GetServiceDataDsn(partitionId, ServiceExtensionType.UserProfile))
			{
				if (item.Status == SPObjectStatus.Online)
				{
					text = item.DatabaseConnectionString;
					break;
				}
			}
		}
		if (text == null)
		{
			RefreshPartitionPropertiesCacheIfExpiredAsync();
			try
			{
				m_rwLock.EnterReadLock();
				flag = m_PropertyData.UpaSchemaEnabled;
				text = GetServiceDatabaseConnectionString();
			}
			finally
			{
				m_rwLock.ExitReadLock();
			}
		}
		schemaName = ((flag && partitionId != Guid.Empty) ? "upa" : "dbo");
		if (text != null)
		{
			return GetSqlSession(text, flag, out schemaName);
		}
		return null;
	}

	public IEnumerable<Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair> GetProfileDatabaseSqlSessions()
	{
		List<ProfileDbStat> dbList = null;
		while (true)
		{
			RefreshPartitionPropertiesCacheIfExpiredAsync();
			if (!m_DbConnectionLoadCompleted && !m_DbConnectionLoadEvent.Wait(900000))
			{
				ULS.SendTraceTag(8245516u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Timeout while loading profile database connection strings.");
				throw new TimeoutException("Timeout while loading profile database connection strings.");
			}
			try
			{
				m_rwLock.EnterReadLock();
				if (!m_DbConnectionLoadCompleted)
				{
					continue;
				}
				dbList = GetProfileDbStats();
				break;
			}
			finally
			{
				m_rwLock.ExitReadLock();
			}
		}
		if (dbList == null)
		{
			yield break;
		}
		foreach (ProfileDbStat item in dbList)
		{
			string schemaName;
			SqlSession session = GetSqlSession(item.ConnectionString, item.IsUpaSchema, out schemaName);
			yield return new Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair
			{
				SchemaName = schemaName,
				Session = session
			};
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfilePropertyData GetProfilePropertyData()
	{
		RefreshPartitionPropertiesCacheIfExpiredAsync();
		try
		{
			m_rwLock.EnterReadLock();
			return m_PropertyData;
		}
		finally
		{
			m_rwLock.ExitReadLock();
		}
	}

	public string GetLangPacksApplied(string connectionString)
	{
		return GetData(delegate
		{
			if (!m_TenantQueueMap.TryGetValue(connectionString, out var value) || value.m_defaultTenant == null)
			{
				throw new PartitionNotFoundException(SPServiceApplicationUtilities.DefaultPartitionId);
			}
			return value.m_defaultTenant.LangPacksApplied;
		});
	}

	public void SetLangPacksApplied(string connectionString, string langPacksApplied)
	{
		Microsoft.Office.Server.Administration.PartitionProperties data = GetData(delegate
		{
			if (!m_TenantQueueMap.TryGetValue(connectionString, out var value) || value.m_defaultTenant == null)
			{
				throw new PartitionNotFoundException(SPServiceApplicationUtilities.DefaultPartitionId);
			}
			return value.m_defaultTenant;
		});
		data.LangPacksApplied = langPacksApplied;
	}

	public List<Microsoft.Office.Server.Administration.MySiteHostRecord> EnumMySiteHostBucket(int bucketNumber, int bucketSize)
	{
		return GetData(checked(delegate
		{
			List<Microsoft.Office.Server.Administration.MySiteHostRecord> list = new List<Microsoft.Office.Server.Administration.MySiteHostRecord>();
			ICollection<Guid> keys = m_PartitionProperties.Keys;
			int count = keys.Count;
			if (count == 0 || bucketNumber < 0 || bucketSize < 1)
			{
				return list;
			}
			Guid[] array = new Guid[count];
			keys.CopyTo(array, 0);
			Array.Sort(array);
			for (int i = bucketNumber * bucketSize; i < count && i < (bucketNumber + 1) * bucketSize; i++)
			{
				list.Add(new Microsoft.Office.Server.Administration.MySiteHostRecord
				{
					PartitionId = array[i],
					CanonicalMySitePortalUrl = m_PartitionProperties[array[i]].CanonicalMySitePortalUrl
				});
			}
			return list;
		}));
	}

	void IDisposable.Dispose()
	{
		Dispose(disposing: true);
	}

	private void Dispose(bool disposing)
	{
		if (!m_disposed)
		{
			if (disposing)
			{
				m_rwLock.Dispose();
				m_InitialLoadEvent.Dispose();
				m_DbConnectionLoadEvent.Dispose();
			}
			m_disposed = true;
		}
	}
}
