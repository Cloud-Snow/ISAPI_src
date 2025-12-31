using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Administration;

[Guid("E6591A38-008A-4f23-A88F-36A181C7D4EB")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal sealed class SPConfigurationDatabase : SPDatabase, ISPPersistedStoreProvider, IDisposable
{
	private struct QualifiedObjectName : IEquatable<QualifiedObjectName>
	{
		public Guid Parent;

		public Type Class;

		public string Name;

		public QualifiedObjectName(SPPersistedObject obj)
		{
			Parent = obj.ParentId;
			Class = obj.GetType();
			Name = obj.Name;
		}

		public bool Equals(QualifiedObjectName lhs)
		{
			if (Class == lhs.Class && Parent == lhs.Parent)
			{
				return string.Equals(Name, lhs.Name, StringComparison.InvariantCultureIgnoreCase);
			}
			return false;
		}

		public static bool operator ==(QualifiedObjectName lhs, QualifiedObjectName rhs)
		{
			return lhs.Equals(rhs);
		}

		public static bool operator !=(QualifiedObjectName lhs, QualifiedObjectName rhs)
		{
			return !lhs.Equals(rhs);
		}

		public override bool Equals(object obj)
		{
			return Equals((QualifiedObjectName)obj);
		}

		public override int GetHashCode()
		{
			int num = SPUtilityInternal.CombineHashCodes(Parent.GetHashCode(), Class.GetHashCode());
			if (Name != null)
			{
				num = SPUtilityInternal.CombineHashCodes(num, Name.GetHashCode());
			}
			return num;
		}
	}

	private sealed class SPFileSystemObjectCacheWatcher : DelayedFileSystemWatcher
	{
		private class IdParentIdInfo
		{
			private Guid id;

			private Guid parentId;

			public Guid Id => id;

			public Guid ParentId => parentId;

			public IdParentIdInfo(Guid guid1, Guid guid2)
			{
				id = guid1;
				parentId = guid2;
			}
		}

		private SPConfigurationDatabase m_configurationDatabase;

		private ConcurrentDictionary<int, string> m_appDomainMap;

		public SPConfigurationDatabase ConfigurationDatabase => m_configurationDatabase;

		internal bool AppDomainMapContains(int domainId)
		{
			string value = null;
			if (m_appDomainMap != null)
			{
				return m_appDomainMap.TryGetValue(domainId, out value);
			}
			return false;
		}

		private void EnsureAppDomainInMap(int domainId, string domainName)
		{
			if (m_appDomainMap == null)
			{
				lock (this)
				{
					if (m_appDomainMap == null)
					{
						m_appDomainMap = new ConcurrentDictionary<int, string>();
					}
				}
			}
			if (!AppDomainMapContains(domainId))
			{
				bool flag = m_appDomainMap.TryAdd(domainId, domainName);
				ULS.SendTraceTag(7685252u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPFileSystemObjectCacheWatcher: Monitoring appdomain {0} [{1}]: added to map with result {2}.", domainId, domainName, flag);
			}
		}

		private void EnsureCurrentAppDomainInMap()
		{
			AppDomain currentDomain = AppDomain.CurrentDomain;
			if (currentDomain != null)
			{
				EnsureAppDomainInMap(currentDomain.Id, currentDomain.FriendlyName);
			}
		}

		[FileIOPermission(SecurityAction.Assert, AllLocalFiles = FileIOPermissionAccess.AllAccess)]
		[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
		public SPFileSystemObjectCacheWatcher(SPConfigurationDatabase configurationDatabase, string path, string filter)
			: base(path, orderedChanges: true)
		{
			m_configurationDatabase = configurationDatabase;
			base.Filter = filter;
			base.ObjectChanged += OnChanged;
			base.ObjectChangesToOrder += OnBulkChanged;
			base.Error += OnError;
			EnsureCurrentAppDomainInMap();
		}

		protected override void Dispose(bool disposing)
		{
			base.Dispose(disposing);
			m_configurationDatabase = null;
		}

		private static int GetIndexOfLastChild(List<IdParentIdInfo> objectOrder, int idx)
		{
			Guid id = objectOrder[idx].Id;
			int result = -1;
			for (int i = idx + 1; i < objectOrder.Count; i++)
			{
				if (objectOrder[i].ParentId == id)
				{
					result = i;
				}
			}
			return result;
		}

		private static void OnBulkChanged(object source, FileSystemEventArgs e)
		{
			ULS.SendTraceTag(16847635u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "OnBulkChanged: While processing bulk notifications.");
			ConcurrentDictionary<string, ChangeParams> concurrentDictionary = (ConcurrentDictionary<string, ChangeParams>)source;
			ULS.SendTraceTag(16847636u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "OnBulkChanged: There are {0} changes", concurrentDictionary.Count);
			ConcurrentDictionary<Guid, ChangeParams> concurrentDictionary2 = new ConcurrentDictionary<Guid, ChangeParams>();
			SPFileSystemObjectCacheWatcher sPFileSystemObjectCacheWatcher = null;
			SPConfigurationDatabase sPConfigurationDatabase = null;
			List<IdParentIdInfo> list = new List<IdParentIdInfo>(concurrentDictionary.Count);
			foreach (ChangeParams value2 in concurrentDictionary.Values)
			{
				sPFileSystemObjectCacheWatcher = (SPFileSystemObjectCacheWatcher)value2.Source;
				Guid idFromFileName = GetIdFromFileName(value2.FileSystemArgs.Name);
				sPConfigurationDatabase = sPFileSystemObjectCacheWatcher.ConfigurationDatabase;
				Guid parentId = sPConfigurationDatabase.FileCache.GetParentId(idFromFileName);
				IdParentIdInfo item = new IdParentIdInfo(idFromFileName, parentId);
				list.Add(item);
				if (concurrentDictionary2.TryGetValue(idFromFileName, out var _))
				{
					ULS.SendTraceTag(16847637u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "OnBulkChanged: Change already exists for {0}.", idFromFileName);
				}
				concurrentDictionary2[idFromFileName] = value2;
			}
			ULS.SendTraceTag(16847638u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "OnBulkChanged: Change Map has been built with {0} items.", concurrentDictionary2.Count);
			bool flag;
			do
			{
				flag = false;
				for (int i = 0; i < list.Count; i++)
				{
					IdParentIdInfo idParentIdInfo = list[i];
					int indexOfLastChild = GetIndexOfLastChild(list, i);
					if (indexOfLastChild > i)
					{
						ULS.SendTraceTag(16847639u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "OnBulkChanged: lastChildren order is {0} for {1} and Ids:{2}:{3}", indexOfLastChild, i, idParentIdInfo.Id, idParentIdInfo.ParentId);
						list.RemoveAt(i);
						list.Insert(indexOfLastChild, idParentIdInfo);
						flag = true;
					}
				}
			}
			while (flag);
			ULS.SendTraceTag(16847640u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "OnBulkChanged: Sorted topologically, children will be read before parent");
			foreach (IdParentIdInfo item2 in list)
			{
				ChangeParams changeParams = concurrentDictionary2[item2.Id];
				OnChanged(changeParams.Source, changeParams.FileSystemArgs);
			}
			ULS.SendTraceTag(16847641u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "OnBulkChanged: Notifications have been sent for {0} items.", list.Count);
		}

		private static void OnChanged(object source, FileSystemEventArgs e)
		{
			try
			{
				SPFileSystemObjectCacheWatcher sPFileSystemObjectCacheWatcher = (SPFileSystemObjectCacheWatcher)source;
				Guid idFromFileName = GetIdFromFileName(e.Name);
				SPConfigurationDatabase configurationDatabase = sPFileSystemObjectCacheWatcher.ConfigurationDatabase;
				if (configurationDatabase != null && idFromFileName != Guid.Empty)
				{
					SPPersistedObjectChangeEvent sPPersistedObjectChangeEvent = e.ChangeType switch
					{
						WatcherChangeTypes.Changed => SPPersistedObjectChangeEvent.Change, 
						WatcherChangeTypes.Created => SPPersistedObjectChangeEvent.Create, 
						WatcherChangeTypes.Deleted => SPPersistedObjectChangeEvent.Delete, 
						_ => SPPersistedObjectChangeEvent.Create, 
					};
					SPPersistedObject sPPersistedObject = configurationDatabase.GetObject(idFromFileName, checkInMemoryCache: false, checkFileSystemCache: true);
					if (idFromFileName == configurationDatabase.Farm.Id)
					{
						if (sPPersistedObject != null && sPPersistedObject.Version != configurationDatabase.Farm.Version)
						{
							configurationDatabase.Farm.Initialize(sPPersistedObject);
						}
						configurationDatabase.SiteLookupProvider = null;
					}
					else if (idFromFileName == configurationDatabase.Id)
					{
						if (sPPersistedObject != null && sPPersistedObject.Version != configurationDatabase.Version)
						{
							configurationDatabase.Initialize(sPPersistedObject);
						}
						configurationDatabase.SiteLookupProvider = null;
					}
					else if (sPPersistedObject is SPWebService)
					{
						SPSiteCache.s_ClearCachesOnNextAccess = true;
						configurationDatabase.SiteLookupProvider = null;
					}
					if (sPPersistedObject != null)
					{
						SPPersistedObjectCollectionCache.InvalidateCache(configurationDatabase, sPPersistedObject.Id, sPPersistedObject.GetType(), sPPersistedObjectChangeEvent, updateFileCache: false);
					}
					configurationDatabase.Farm.FireChangeEvent(idFromFileName, sPPersistedObjectChangeEvent);
					sPFileSystemObjectCacheWatcher.EnsureCurrentAppDomainInMap();
				}
				if (s_ObjectsInNativeConfigurationCache.ContainsKey(idFromFileName))
				{
					SPWebService.s_InvalidateNativeCacheOnNextRequest = true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(943208551u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0}", ex.ToString());
			}
		}

		private static void OnError(object source, ErrorEventArgs e)
		{
			ULS.SendTraceTag(943208555u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "File system cache monitor encoutered error, flushing in memory cache: {0}", e.GetException().ToString());
			try
			{
				SPWebApplication.FlushCaches();
				((SPFileSystemObjectCacheWatcher)source).ConfigurationDatabase.m_ObjectCache = new SPLoggedVolatileCache<Guid, SPPersistedObject>("Configuration Object Cache");
				((SPFileSystemObjectCacheWatcher)source).ConfigurationDatabase.m_NameCache = new SPVolatileCache<QualifiedObjectName, Guid>("Configuration Object Name Lookup Cache");
				IncrementCacheClearCount();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(943208556u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", ex.ToString());
			}
		}

		private static Guid GetIdFromFileName(string filename)
		{
			string g = filename.Substring(0, 36);
			return new Guid(g);
		}
	}

	private sealed class SPFileSystemExtensionMapCacheWatcher : DelayedFileSystemWatcher
	{
		[FileIOPermission(SecurityAction.Assert, AllLocalFiles = FileIOPermissionAccess.AllAccess)]
		[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
		public SPFileSystemExtensionMapCacheWatcher(string path, string filter, List<WatcherChangeTypes> ignoredChangeTypes)
			: base(path, ignoredChangeTypes, orderedChanges: false)
		{
			base.Filter = filter;
			base.ObjectChanged += OnChanged;
			base.Error += OnError;
		}

		private static void OnChanged(object source, FileSystemEventArgs e)
		{
			try
			{
				ULS.SendTraceTag(7177624u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "File system watcher change of type {0} on file {1} is received.", e.ChangeType, e.FullPath);
				string fileNameWithoutExtension = System.IO.Path.GetFileNameWithoutExtension(e.FullPath);
				if (Guid.TryParse(fileNameWithoutExtension, out var result))
				{
					SPExtensionMapCache.Local.LogActivity(SPExtensionMapCacheActivity.FileSystemEvent, result, e.ChangeType, e.FullPath);
					SPServiceDataMap.InvalidateInMemCache(result);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7177625u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "{0}", ex.ToString());
			}
		}

		private static void OnError(object source, ErrorEventArgs e)
		{
			ULS.SendTraceTag(7177626u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "File system cache monitor encoutered error, flushing in memory extension map cache: {0}", e.GetException().ToString());
			try
			{
				SPServiceDataMap.FlushInMemCache();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7177627u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", ex.ToString());
			}
		}
	}

	private sealed class SPFileSystemSiteCacheWatcher : DelayedFileSystemWatcher
	{
		[FileIOPermission(SecurityAction.Assert, AllLocalFiles = FileIOPermissionAccess.AllAccess)]
		[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
		public SPFileSystemSiteCacheWatcher(string path, string filter, List<WatcherChangeTypes> ignoredChangeTypes)
			: base(path, ignoredChangeTypes, orderedChanges: false)
		{
			base.Filter = filter;
			base.ObjectChanged += OnChanged;
			base.Error += OnError;
		}

		private static void OnChanged(object source, FileSystemEventArgs e)
		{
			try
			{
				ULS.SendTraceTag(6304779u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Verbose, "File system watcher change of type {0} on file {1} is received.", e.ChangeType, e.FullPath);
				SPSiteCache.FireSiteCacheChangeEvent(evt: e.ChangeType switch
				{
					WatcherChangeTypes.Changed => SPSiteCacheEntryChangeEvent.Change, 
					WatcherChangeTypes.Deleted => SPSiteCacheEntryChangeEvent.Delete, 
					WatcherChangeTypes.Created => SPSiteCacheEntryChangeEvent.Create, 
					_ => SPSiteCacheEntryChangeEvent.Create, 
				}, cacheFileFullPath: e.FullPath);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6304780u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "{0}", ex.ToString());
			}
		}

		private static void OnError(object source, ErrorEventArgs e)
		{
			ULS.SendTraceTag(6304781u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.High, "File system cache monitor encoutered error, flushing in memory site lookup cache: {0}", e.GetException().ToString());
			try
			{
				SPSiteCache.ClearAllCaches();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6304782u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.High, "{0}", ex.ToString());
			}
		}
	}

	internal const string s_sqlstrGetConfigObjectsInOrder = "            \r\n                DECLARE @ObjectLevelTbl TABLE (Id uniqueidentifier PRIMARY KEY, ClassId uniqueidentifier, Level int)\r\n                INSERT INTO @ObjectLevelTbl SELECT Id, ClassId, NULL FROM Objects\r\n\r\n                UPDATE \r\n                    @ObjectLevelTbl \r\n                SET \r\n                    Level=0 \r\n                FROM \r\n                    @ObjectLevelTbl AS O\r\n                LEFT OUTER JOIN\r\n                    Dependencies AS D\r\n                ON\r\n                    O.Id = D.ObjectId\r\n                WHERE\r\n                    D.ObjectId IS NULL\r\n\r\n                DECLARE @Level int\r\n                SET @Level = 0\r\n                WHILE EXISTS(\r\n                    SELECT TOP 1 Id FROM @ObjectLevelTbl WHERE Level IS NULL)\r\n                BEGIN\r\n                    UPDATE\r\n                        @ObjectLevelTbl\r\n                    SET\r\n                        Level = @Level + 1\r\n                    WHERE\r\n                        Id IN (\r\n                            SELECT \r\n                                OL.Id\r\n                            FROM\r\n                                @ObjectLevelTbl AS OL\r\n                            JOIN\r\n                                Dependencies AS D\r\n                            ON\r\n                                OL.Id = D.ObjectId\r\n                            JOIN\r\n                                @ObjectLevelTbl AS OD\r\n                            ON\r\n                                OD.Id = D.DependantId\r\n                            WHERE\r\n                                OD.Level = @Level\r\n                            )\r\n                    SET @Level = @Level + 1\r\n                END                \r\n                SELECT Id, ClassId FROM @ObjectLevelTbl ORDER BY Level DESC\r\n                ";

	private SPVolatileCache<QualifiedObjectName, Guid> m_NameCache = new SPVolatileCache<QualifiedObjectName, Guid>("Configuration Object Name Lookup Cache");

	private SPLoggedVolatileCache<Guid, SPPersistedObject> m_ObjectCache = new SPLoggedVolatileCache<Guid, SPPersistedObject>("Configuration Object Cache");

	private SPFileSystemCache m_FileSystemCache = new SPFileSystemCache();

	private SPFileSystemObjectCacheWatcher m_ObjectCacheWatcher;

	private SPFileSystemSiteCacheWatcher m_SiteCacheWatcher;

	private SPFileSystemExtensionMapCacheWatcher m_ExtensionMapCacheWatcher;

	private static SPConfigurationDatabase s_Local;

	private long m_LastCacheRefresh;

	private static string s_CacheIniFile = "cache.ini";

	private SPFarm m_Farm;

	internal static ConcurrentDictionary<Guid, bool> s_ObjectsInNativeConfigurationCache = new ConcurrentDictionary<Guid, bool>();

	private bool m_LoggedDatabaseCapacityWarning;

	private bool m_LoggedDatabaseCapacityError;

	private bool m_AutoResolveMissingTypes;

	private bool m_NoUpdate;

	internal SPSiteLookupProvider m_SiteLookupProvider;

	private static bool? s_mainProcessModuleValidated = null;

	private static bool s_InDatabaseProvision = false;

	internal static SPCachePerformanceProvider s_ObjectCacheProvider = new SPCachePerformanceProvider();

	internal static SPCachePerformanceProvider s_NameCacheProvider = new SPCachePerformanceProvider();

	private static string s_RecursionTestString = "IN_REFRESH_CACHE";

	private static readonly string[] s_AdminSprocsUsedByContentApplications = new string[68]
	{
		"proc_dropEmailEnabledList", "proc_dropEmailEnabledListsByWeb", "proc_dropPendingDistributionList", "proc_dropSiteMap", "proc_putDeletedSiteMap", "proc_dropSiteMap2", "proc_hideSiteMap", "proc_unhideSiteMap", "proc_getDeletedSitesByUrl", "proc_getDeletedSitesByQuery",
		"proc_getDeletedSitesBySiteId", "proc_getDeletedSite", "proc_getDependentObjectsByBaseClass", "proc_getEmailEnabledListByAlias", "proc_getObjectsByBaseClass", "proc_getObjectsByClass", "proc_getFile", "proc_getSiteCount", "proc_GetSiteInfoFromAppSiteDomainPrefix", "proc_getSiteInfoOfHostHeaderSite",
		"proc_getSiteIds", "proc_getSiteIdAndZoneOfHostHeaderSite", "proc_getSiteMap", "proc_getSiteMapById", "proc_getSiteNames", "proc_getSubscriptionIds", "proc_gettemplate", "proc_markForDeletionEmailEnabledList", "proc_markForDeletionEmailEnabledListsBySite", "proc_markForDeletionEmailEnabledListsByWeb",
		"proc_putDistributionListToDelete", "proc_putEmailEnabledList", "proc_putPendingDistributionList", "proc_putSiteMap", "proc_getObject", "proc_setSubscription", "proc_setSourceSiteId", "proc_getEvalSites", "proc_SetAppSiteDomainPrefix", "proc_addUrlToSite",
		"proc_setZoneForUrl", "proc_getUrlsForSite", "proc_deleteCacheConfigEntry", "proc_deleteCacheConfigEntries", "proc_getCacheConfigEntry", "proc_getCacheConfigEntries", "proc_getCacheClusterConfigUtcTime", "proc_getCacheConfigEntry", "proc_insertCacheConfigEntry", "proc_getCacheClusterConfigSchemaVersion",
		"proc_updateCacheConfigEntry", "proc_setSubscriptionName", "proc_getContentDatabaseIdsWithSubscriptionName", "proc_createNewAppSiteDomainIds", "proc_getSiteSubscriptionsInWebApplication", "proc_getSiteInfoDatabases", "proc_getDiskUsedDatabases", "proc_DeleteExtensionMap", "proc_GetAllExtensionMap", "proc_GetExtensionMap",
		"proc_SetExtensionMap", "proc_ResetExtensionMap", "proc_RestoreExtensionMap", "proc_GetDefaultExtensionDataHost", "proc_getSiteSubscriptionsInContentDB", "proc_checkSubscriptionIdExistsInFarm", "proc_checkSubscriptionIdExistsInWebApplication", "proc_checkSubscriptionIdExistsInContentDB"
	};

	private static readonly string[] s_AdminTablesUsedByContentApplications = new string[1] { "[dbo].[Versions]" };

	private static readonly string[] s_AdminTvpsUsedByContentApplications = new string[2] { "tvpSiteUrls2", "tvpArrayOfGuids" };

	private static Guid s_nullGuid = Guid.NewGuid();

	private Dictionary<string, Type> m_dictUpgradeConvertedType;

	public static SPConfigurationDatabase Local
	{
		[EnvironmentPermission(SecurityAction.Assert, Read = "SystemDrive")]
		get
		{
			SPConfigurationDatabase sPConfigurationDatabase = s_Local;
			if (sPConfigurationDatabase == null)
			{
				string registryConnectionString = RegistryConnectionString;
				if (registryConnectionString != null)
				{
					using (new SPMonitoredScope("Initializing Admin OM"))
					{
						ULS.SendTraceTag(846035297u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Found the connection string in the registry.");
						try
						{
							sPConfigurationDatabase = new SPConfigurationDatabase();
							sPConfigurationDatabase.Id = RegistryId;
							sPConfigurationDatabase.Initialize(new SqlConnectionStringBuilder(registryConnectionString), enableCaching: false, checkCompatibility: true);
							SPConfigurationDatabase sPConfigurationDatabase2 = null;
							using (SPInitializeOnceLock.AcquireWriterLock())
							{
								if (s_Local == null)
								{
									sPConfigurationDatabase.SetCacheState(enabled: true);
									sPConfigurationDatabase.ObjectCache[sPConfigurationDatabase.Id] = sPConfigurationDatabase;
									s_Local = sPConfigurationDatabase;
								}
								else
								{
									sPConfigurationDatabase2 = sPConfigurationDatabase;
									sPConfigurationDatabase = s_Local;
								}
							}
							if (sPConfigurationDatabase2 != null)
							{
								ULS.SendTraceTag(846278762u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "The configuration subsystem was initialized by multiple threads.  One of the caches will be disposed.");
								sPConfigurationDatabase2.Dispose();
								sPConfigurationDatabase2 = null;
							}
						}
						catch (SqlException ex)
						{
							ULS.SendTraceTag(943208311u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Unexpected, "{0}", string.Format(CultureInfo.InvariantCulture, "Can not connect to configuration database: {0}", new object[1] { ex.ToString() }));
							sPConfigurationDatabase = null;
							s_Local = null;
						}
						catch (SPUpgradeException ex2)
						{
							ULS.SendTraceTag(1668904246u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "Can not connect to configuration database due to compatibility issue: {0} ", new object[1] { ex2.ToString() }));
							sPConfigurationDatabase = null;
							s_Local = null;
						}
						catch
						{
							sPConfigurationDatabase = null;
							s_Local = null;
							throw;
						}
						if (sPConfigurationDatabase != null)
						{
							sPConfigurationDatabase.ValidateSecondaryRegistryConnectionStringProperties();
						}
						try
						{
							SPCertificateValidator.SetServicePointManagerCertificateValidationPolicy();
						}
						catch (Exception ex3)
						{
							ULS.SendTraceTag(2140241u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "An error occurred while setting certificate validation policy: {0}", ex3.ToString());
						}
					}
				}
			}
			return sPConfigurationDatabase;
		}
	}

	public static string RegistryConnectionString
	{
		[RegistryPermission(SecurityAction.Assert, Read = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions")]
		get
		{
			Microsoft.SharePoint.Utilities.SPUtility.CheckFrameworkAndProcess();
			string result = null;
			try
			{
				using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
				{
					using RegistryKey registryKey = Registry.LocalMachine;
					using RegistryKey registryKey2 = registryKey.OpenSubKey(SPUtilityInternal.VKEY_FPSEConfigDb);
					if (registryKey2 != null)
					{
						result = (string)registryKey2.GetValue(SPConstants.ConfigDbDsnValueName);
					}
				}
				return result;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(943208312u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Unexpected, "{0}", string.Format(CultureInfo.InvariantCulture, "Can not access configuration database registry key: {0}", new object[1] { ex.ToString() }));
				throw;
			}
		}
		set
		{
			bool flag = false;
			using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(SPUtilityInternal.VKEY_FPSEConfigDb, writable: true))
			{
				if (flag = registryKey != null)
				{
					registryKey.SetValue(SPConstants.ConfigDbDsnValueName, value);
				}
			}
			if (!flag)
			{
				using RegistryKey registryKey2 = SPServer.CreateRegistryKey(Registry.LocalMachine, SPUtilityInternal.VKEY_FPSEConfigDb);
				registryKey2.SetValue(SPConstants.ConfigDbDsnValueName, value);
			}
			EnsureCredentialsRegKey();
			InvalidateLocal();
		}
	}

	internal static Guid RegistryId
	{
		[RegistryPermission(SecurityAction.Assert, Read = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Shared Tools\\Web Server Extensions")]
		get
		{
			string text = null;
			try
			{
				using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
				{
					using RegistryKey registryKey = Registry.LocalMachine;
					using RegistryKey registryKey2 = registryKey.OpenSubKey(SPUtilityInternal.VKEY_FPSEConfigDb);
					if (registryKey2 != null)
					{
						text = (string)registryKey2.GetValue(SPConstants.ConfigDbIdValueName);
					}
				}
				if (text != null)
				{
					return new Guid(text);
				}
			}
			catch (Exception)
			{
				throw;
			}
			return Guid.Empty;
		}
		set
		{
			bool flag = false;
			using RegistryKey registryKey = Registry.LocalMachine;
			using (RegistryKey registryKey2 = registryKey.OpenSubKey(SPUtilityInternal.VKEY_FPSEConfigDb, writable: true))
			{
				if (flag = registryKey2 != null)
				{
					registryKey2.SetValue(SPConstants.ConfigDbIdValueName, value);
				}
			}
			if (!flag)
			{
				using RegistryKey registryKey3 = SPServer.CreateRegistryKey(registryKey, SPUtilityInternal.VKEY_FPSEConfigDb);
				registryKey3.SetValue(SPConstants.ConfigDbIdValueName, value);
			}
			EnsureCredentialsRegKey();
		}
	}

	public bool ObjectCacheEnabled
	{
		get
		{
			return m_ObjectCacheWatcher != null;
		}
		set
		{
			if (value && m_ObjectCacheWatcher == null)
			{
				using (new SPLoggingLockTag(7148638u, this))
				{
					if (m_ObjectCacheWatcher == null)
					{
						ULS.SendTraceTag(846035299u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Creating a new filesystem watcher for the configuration cache.");
						try
						{
							using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
							{
								if (Directory.Exists(CachePath))
								{
									m_ObjectCacheWatcher = new SPFileSystemObjectCacheWatcher(this, CachePath, "*.xml");
								}
							}
						}
						catch (Exception)
						{
							throw;
						}
					}
				}
			}
			ObjectCache.Enabled = value;
		}
	}

	internal bool CollectionFileCacheEnabled
	{
		get
		{
			return SPPersistedObjectCollectionCache.FileCacheEnabled;
		}
		set
		{
			SPPersistedObjectCollectionCache.FileCacheEnabled = value;
		}
	}

	internal bool SiteCacheEnabled
	{
		get
		{
			return m_SiteCacheWatcher != null;
		}
		set
		{
			if (value && m_SiteCacheWatcher == null)
			{
				using (new SPLoggingLockTag(7148640u, this))
				{
					if (m_SiteCacheWatcher == null)
					{
						ULS.SendTraceTag(6304773u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Creating a new filesystem watcher for the site lookup cache.");
						try
						{
							using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
							{
								if (Directory.Exists(SPSiteCache.FSCache.ISPFSCache.CacheDirectory))
								{
									List<WatcherChangeTypes> list = new List<WatcherChangeTypes>();
									list.Add(WatcherChangeTypes.Created);
									list.Add(WatcherChangeTypes.Renamed);
									list.Add(WatcherChangeTypes.Changed);
									m_SiteCacheWatcher = new SPFileSystemSiteCacheWatcher(SPSiteCache.FSCache.ISPFSCache.CacheDirectory, "*.xml", list);
									m_SiteCacheWatcher.IncludeSubdirectories = true;
									ULS.SendTraceTag(6304774u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "A new filesystem watcher for the site lookup cache is created.");
								}
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(6304775u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Exception during creating filesystem watcher for the site lookup cache: {0}.", ex.ToString());
							throw;
						}
					}
				}
			}
			SPSiteCache.FSCache.ISPFSCache.Enabled = value;
		}
	}

	private SPLoggedVolatileCache<Guid, SPPersistedObject> ObjectCache => m_ObjectCache;

	private SPVolatileCache<QualifiedObjectName, Guid> NameCache => m_NameCache;

	private SPFileSystemCache FileCache => m_FileSystemCache;

	internal override SqlPartitionKey PartitionKey => null;

	internal string CachePath => SPAdministrationServiceUtilities.ConfigurationCacheDirectoryPath + base.Id.ToString() + "\\";

	internal long LastCacheRefresh => m_LastCacheRefresh;

	public override string TypeName => SPResource.GetString("ConfigurationDatabaseTypeName");

	internal bool AutoResolveMissingTypes
	{
		get
		{
			return m_AutoResolveMissingTypes;
		}
		set
		{
			m_AutoResolveMissingTypes = value;
		}
	}

	internal bool NoUpdate
	{
		get
		{
			return m_NoUpdate;
		}
		set
		{
			m_NoUpdate = value;
		}
	}

	internal SPSiteLookupProvider SiteLookupProvider
	{
		get
		{
			SPSiteLookupProvider sPSiteLookupProvider = m_SiteLookupProvider;
			if (sPSiteLookupProvider == null)
			{
				SPSiteMapDatabase siteMapDatabase = SPWebService.ContentService.SiteMapDatabase;
				sPSiteLookupProvider = ((!(siteMapDatabase != null)) ? ((SPSiteLookupProvider)new SPConfigurationDatabaseSiteLookupProvider(this)) : ((SPSiteLookupProvider)new SPSiteMapDatabaseSiteLookupProvider(siteMapDatabase)));
				ULS.SendTraceTag(6616021u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Initializing SPConfigurationDatabase.SPSiteLookupProvider to {0}", sPSiteLookupProvider.ToString());
				using (SPInitializeOnceLock.AcquireWriterLock())
				{
					if (m_SiteLookupProvider == null)
					{
						m_SiteLookupProvider = sPSiteLookupProvider;
					}
				}
			}
			return sPSiteLookupProvider;
		}
		set
		{
			ULS.SendTraceTag(6616022u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Setting SPConfigurationDatabase.SPSiteLookupProvider to {0} at {1}", value, new StackTrace(fNeedFileInfo: true).ToString());
			using (SPInitializeOnceLock.AcquireWriterLock())
			{
				m_SiteLookupProvider = value;
			}
		}
	}

	internal ISPSiteLookupProviderHostHeaderMultiUrl SiteLookupProviderMultiUrl => SiteLookupProvider as ISPSiteLookupProviderHostHeaderMultiUrl;

	public new SPFarm Farm
	{
		get
		{
			SPFarm sPFarm = m_Farm;
			if (sPFarm == null)
			{
				Microsoft.SharePoint.Utilities.SPUtility.CheckFrameworkAndProcess();
				sPFarm = (SPFarm)GetObject(null, Guid.Empty, typeof(SPFarm));
				if (sPFarm == null)
				{
					ULS.SendTraceTag(943208545u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Monitorable, "{0}", string.Format(CultureInfo.InvariantCulture, "Can not find farm object in configuration database"));
				}
				m_Farm = sPFarm;
				if (sPFarm != null && !s_InDatabaseProvision)
				{
					_ = SPPerformanceCounterAgent.Current;
					SPSiteCache.InitializeCacheInvalidators();
				}
			}
			return sPFarm;
		}
		set
		{
			m_Farm = value;
		}
	}

	internal bool IsSiteRestoreCapable
	{
		get
		{
			if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
			{
				return true;
			}
			return false;
		}
	}

	internal Version StoredProceduresSchemaVersion
	{
		get
		{
			Version buildVersion = base.BuildVersion;
			return base.VersionsCache[new Guid("DB9FF490-74DB-418E-AEFC-6F4230C7CDD7")];
		}
	}

	internal bool SupportsSingletonSubscriptionLookups => StoredProceduresSchemaVersion >= new Version("16.0.1.0");

	internal bool SupportsGetTimerTargetInstanceId => StoredProceduresSchemaVersion >= new Version("16.0.2.0");

	public override bool CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	public override bool CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	SPFarm ISPPersistedStoreProvider.Farm => Farm;

	SPConfigurationDatabase ISPPersistedStoreProvider.ConfigurationDatabase => this;

	string ISPPersistedStoreProvider.Name => base.ConnectionString.InitialCatalog;

	internal bool HasObjectCacheWatcherForAppDomain(int domainId)
	{
		if (m_ObjectCacheWatcher != null)
		{
			return m_ObjectCacheWatcher.AppDomainMapContains(domainId);
		}
		return false;
	}

	internal void EnableExtensionMapCacheWatcher()
	{
		if (m_ExtensionMapCacheWatcher != null)
		{
			return;
		}
		lock (this)
		{
			if (m_ExtensionMapCacheWatcher != null)
			{
				return;
			}
			ULS.SendTraceTag(7177621u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Creating a new filesystem watcher for the extension map cache.");
			try
			{
				using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
				{
					string cacheDirectory = SPExtensionMapCache.Local.CacheDirectory;
					if (Directory.Exists(cacheDirectory))
					{
						List<WatcherChangeTypes> list = new List<WatcherChangeTypes>();
						list.Add(WatcherChangeTypes.Created);
						list.Add(WatcherChangeTypes.Renamed);
						m_ExtensionMapCacheWatcher = new SPFileSystemExtensionMapCacheWatcher(cacheDirectory, "*.xml", list);
						m_ExtensionMapCacheWatcher.IncludeSubdirectories = true;
						ULS.SendTraceTag(7177622u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "A new filesystem watcher for the extension map cache is created.");
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7177623u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Exception during creating filesystem watcher for the extension map cache: {0}.", ex.ToString());
				throw;
			}
		}
	}

	private static void EnsureCredentialsRegKey()
	{
		bool flag = false;
		using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(SPUtilityInternal.VKEY_FPSECredentials, writable: true))
		{
			if (registryKey != null)
			{
				flag = true;
			}
		}
		if (!flag)
		{
			using (SPServer.CreateRegistryKey(Registry.LocalMachine, SPUtilityInternal.VKEY_FPSECredentials))
			{
			}
		}
		flag = false;
		using (RegistryKey registryKey2 = Registry.LocalMachine.OpenSubKey(SPUtilityInternal.VKEY_FPSEFarmCredentials, writable: true))
		{
			if (registryKey2 != null)
			{
				flag = true;
			}
		}
		if (!flag)
		{
			using (SPServer.CreateFarmAdminRegistryKey(Registry.LocalMachine, SPUtilityInternal.VKEY_FPSEFarmCredentials))
			{
			}
		}
	}

	public SPPersistedObject GetObject(Guid id)
	{
		return GetObject(id, checkInMemoryCache: true, checkFileSystemCache: true);
	}

	private void InitializeObjectCaches(SPPersistedObject obj, Guid id)
	{
		ObjectCache[id] = obj;
		s_ObjectCacheProvider.IncrementMemoryUpdateCounter();
		if (obj != null)
		{
			QualifiedObjectName key = new QualifiedObjectName(obj);
			if (NameCache[key] != obj.Id)
			{
				NameCache[key] = obj.Id;
				s_NameCacheProvider.IncrementMemoryUpdateCounter();
			}
		}
	}

	internal SPPersistedObject GetObject(Guid id, bool checkInMemoryCache, bool checkFileSystemCache)
	{
		return GetObject(id, checkInMemoryCache, checkFileSystemCache, checkDatabase: true);
	}

	internal SPPersistedObject GetObject(Guid id, bool checkInMemoryCache, bool checkFileSystemCache, bool checkDatabase)
	{
		SPPersistedObject sPPersistedObject = null;
		SPCacheSLAAnalyzer sPCacheSLAAnalyzer = new SPCacheSLAAnalyzer(SPCacheSLAAnalyzer.SLAType.Read);
		s_ObjectCacheProvider.IncrementMemoryCacheCounter();
		sPCacheSLAAnalyzer.Enter(s_ObjectCacheProvider);
		SPPersistedObject retval = null;
		if (ObjectCache.TryGetValue(id, out retval) && checkInMemoryCache)
		{
			sPPersistedObject = retval;
			sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
			return sPPersistedObject;
		}
		if (checkFileSystemCache && ((ISPFileSystemCache)FileCache).Initialized && (sPPersistedObject = FileCache[id]) != null)
		{
			s_ObjectCacheProvider.IncrementFileCacheCounter();
			if (retval == null || sPPersistedObject.Version > retval.Version || (sPPersistedObject.Version == retval.Version && !SPSecurity.AdministrationAllowedInCurrentProcess))
			{
				InitializeObjectCaches(sPPersistedObject, id);
				sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
				return sPPersistedObject;
			}
		}
		if (checkDatabase)
		{
			s_ObjectCacheProvider.IncrementDBReadCounter();
			sPPersistedObject = FetchObject(id);
			if (sPPersistedObject == null)
			{
				ULS.SendTraceTag(1647929398u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "The configuration database was queried for a non-existent object with the id {0}. Most commonly, this is caused by removing an SPFeatureDefinition without writing upgrade code to remove references to the feature from each site.", id.ToString());
			}
			InitializeObjectCaches(sPPersistedObject, id);
		}
		sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
		return sPPersistedObject;
	}

	internal static void GetPerfCounters(out long configobjectMemoryReadCount, out long configobjectFileReadCount, out long configobjectDBReadCount, out long configcollectionMemoryReadCount, out long configcollectionFileReadCount, out long configcollectionDBReadCount, out long confignameMemoryReadCount, out long confignameFileReadCount, out long confignameDBReadCount, out long configobjectClearCount, out long configcollectionClearCount, out long configobjectMemoryUpdateCount, out long configobjectFileUpdateCount, out long configobjectDBUpdateCount, out long configcollectionMemoryUpdateCount, out long configcollectionFileUpdateCount, out long confignameMemoryUpdateCount, out long totalReadOperationCount, out long totalReadSLAOperationCount, out long totalWriteOperationCount, out long totalWriteSLAOperationCount)
	{
		configobjectMemoryReadCount = (configobjectFileReadCount = (configobjectDBReadCount = (configobjectClearCount = 0L)));
		configobjectMemoryUpdateCount = (configobjectFileUpdateCount = (configobjectDBUpdateCount = 0L));
		totalReadOperationCount = (totalReadSLAOperationCount = 0L);
		totalWriteOperationCount = (totalWriteSLAOperationCount = 0L);
		if (s_ObjectCacheProvider != null)
		{
			configobjectMemoryReadCount = s_ObjectCacheProvider.GetMemoryCacheCounter();
			configobjectFileReadCount = s_ObjectCacheProvider.GetFileCacheCounter();
			configobjectDBReadCount = s_ObjectCacheProvider.GetDBReadCounter();
			configobjectClearCount = s_ObjectCacheProvider.GetCacheClearCounter();
			configobjectMemoryUpdateCount = s_ObjectCacheProvider.GetMemoryUpdateCounter();
			configobjectFileUpdateCount = s_ObjectCacheProvider.GetFileUpdateCounter();
			configobjectDBUpdateCount = s_ObjectCacheProvider.GetDBUpdateCounter();
			totalReadOperationCount = s_ObjectCacheProvider.GetTotalReadOperationCounter();
			totalReadSLAOperationCount = s_ObjectCacheProvider.GetTotalSLAReadOperationCounter();
			totalWriteOperationCount = s_ObjectCacheProvider.GetTotalWriteOperationCounter();
			totalWriteSLAOperationCount = s_ObjectCacheProvider.GetTotalSLAWriteOperationCounter();
		}
		confignameMemoryReadCount = (confignameFileReadCount = (confignameDBReadCount = (confignameMemoryUpdateCount = 0L)));
		if (s_NameCacheProvider != null)
		{
			confignameMemoryReadCount = s_NameCacheProvider.GetMemoryCacheCounter();
			confignameFileReadCount = s_NameCacheProvider.GetFileCacheCounter();
			confignameDBReadCount = s_NameCacheProvider.GetDBReadCounter();
			confignameMemoryUpdateCount = s_NameCacheProvider.GetMemoryUpdateCounter();
		}
		SPPersistedObjectCollectionCache.GetPerfCounters(out configcollectionMemoryReadCount, out configcollectionFileReadCount, out configcollectionDBReadCount, out configcollectionClearCount, out configcollectionMemoryUpdateCount, out configcollectionFileUpdateCount);
	}

	internal static void IncrementCacheClearCount()
	{
		s_ObjectCacheProvider.IncrementCacheClearCounter();
	}

	public SPPersistedObject GetObject(string name, Guid parentId, Type type)
	{
		Guid empty = Guid.Empty;
		QualifiedObjectName qualifiedObjectName = default(QualifiedObjectName);
		qualifiedObjectName.Parent = parentId;
		qualifiedObjectName.Class = type;
		qualifiedObjectName.Name = name;
		s_NameCacheProvider.IncrementMemoryCacheCounter();
		if ((empty = NameCache[qualifiedObjectName]) != Guid.Empty)
		{
			if (empty == s_nullGuid)
			{
				return null;
			}
			SPPersistedObject sPPersistedObject = GetObject(empty);
			if (sPPersistedObject != null)
			{
				return sPPersistedObject;
			}
		}
		s_NameCacheProvider.IncrementDBReadCounter();
		if ((empty = FetchId(qualifiedObjectName)) != Guid.Empty)
		{
			NameCache[qualifiedObjectName] = empty;
			s_NameCacheProvider.IncrementMemoryUpdateCounter();
			return GetObject(empty);
		}
		if (!SPFarm.IsBeingCreated)
		{
			NameCache[qualifiedObjectName] = s_nullGuid;
			s_NameCacheProvider.IncrementMemoryUpdateCounter();
		}
		return null;
	}

	internal long PutObject(SPPersistedObject obj, bool ensure)
	{
		AssertNoUpdate();
		return StoreObject(obj, storeClassIfNecessary: true, ensure);
	}

	public void DeleteObject(SPPersistedObject obj)
	{
		AssertNoUpdate();
		int countOfChildObjectsAffected = 0;
		SPMonitoredScope scope;
		using (scope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "DeleteObject: Deleting object [{0}].", new object[1] { obj.Id }), TraceSeverity.Medium, new SPCPUCycleCounter()))
		{
			countOfChildObjectsAffected = ((obj.DependencyIds != null) ? obj.DependencyIds.Count : 0);
			DeleteObject(obj.Id);
		}
		SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(obj.Id, obj.GetType().GUID.ToString(), obj.Name, SPPersistedObjectOperation.DeleteObject, countOfChildObjectsAffected, scope);
	}

	private void AssertNoUpdate()
	{
		if (NoUpdate)
		{
			throw new InvalidOperationException();
		}
	}

	internal void FlushCache()
	{
		long newestObjectVersion = SPConstants.InvalidRowVersion;
		List<SPPersistedObject> newObjects = null;
		List<Guid> deletedObjects = null;
		DirectoryInfo directoryInfo = new DirectoryInfo(CachePath);
		if (!directoryInfo.Exists)
		{
			return;
		}
		FileInfo[] files = directoryInfo.GetFiles("*.xml");
		foreach (FileInfo fileInfo in files)
		{
			try
			{
				if (fileInfo.Exists)
				{
					fileInfo.Delete();
				}
			}
			catch
			{
			}
		}
		IncrementCacheClearCount();
		RefreshCache(0L, ref newObjects, ref deletedObjects, ref newestObjectVersion);
		SPPersistedObjectCollectionCache.Clear();
	}

	internal bool RefreshAllConfigCache()
	{
		long newestObjectVersion = SPConstants.InvalidRowVersion;
		List<SPPersistedObject> newObjects = null;
		List<Guid> deletedObjects = null;
		bool result = RefreshCache(0L, ref newObjects, ref deletedObjects, ref newestObjectVersion);
		SPPersistedObjectCollectionCache.Clear();
		return result;
	}

	internal static void InvalidateLocalConfigCache()
	{
		Guid registryId = RegistryId;
		if (registryId == Guid.Empty)
		{
			ULS.SendTraceTag(1681416504u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "The configuration database Id does not exist under registry of current version of sharepoint. Checking the registry of previous version.");
			registryId = SPConfigurationDatabase3.RegistryId;
		}
		if (registryId != Guid.Empty)
		{
			string text = SPAdministrationServiceUtilities.ConfigurationCacheDirectoryPath + registryId.ToString() + "\\";
			DirectoryInfo directoryInfo = new DirectoryInfo(text);
			if (directoryInfo.Exists)
			{
				ULS.SendTraceTag(1681416505u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Removing local config cache [{0}].", text);
				bool flag = false;
				try
				{
					SPServer.DeleteFileOrDirectory(directoryInfo);
					flag = true;
				}
				catch (IOException ex)
				{
					ULS.SendTraceTag(6693147u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Failed to remove local config cache [{0}]: {1}", text, ex);
				}
				if (!flag)
				{
					try
					{
						SPServer.EmptyFileOrDirectory(directoryInfo);
					}
					catch (IOException ex2)
					{
						ULS.SendTraceTag(6693148u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Failed to empty local config cache [{0}]: {1}", text, ex2);
						throw;
					}
				}
				SPServer.CreateDirectory(text, SPAclGroupAccessLevel.WSSWPG_ReadExecute);
				ULS.SendTraceTag(6693149u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Removed local config cache [{0}].", text);
			}
			else
			{
				ULS.SendTraceTag(1681416545u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Local config cache [{0}] does not exist.", text);
			}
		}
		else
		{
			ULS.SendTraceTag(1681416546u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Can't find configuration database Id in the registry. SharePoint is not installed on this server. Can't remove local config cache.");
		}
	}

	internal void InvalidateConfigCache(bool enableCaching)
	{
		InvalidateConfigCache(enableCaching, invalidateFileCache: true);
	}

	internal void InvalidateConfigCache(bool enableCaching, bool invalidateFileCache)
	{
		if (invalidateFileCache)
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(CachePath);
			if (directoryInfo.Exists)
			{
				ULS.SendTraceTag(1681416547u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Removing local config cache [{0}] and clearing the object caches.", CachePath);
				SetCacheState(enabled: false);
				int num = 0;
				FileInfo[] files = directoryInfo.GetFiles();
				foreach (FileInfo fileInfo in files)
				{
					fileInfo.Delete();
					num++;
				}
				ULS.SendTraceTag(6693150u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Removed local config cache [{0}] and cleared {1} object caches.", CachePath, num);
			}
			else
			{
				SPServer.CreateDirectory(CachePath, SPAclGroupAccessLevel.WSSWPG_ReadExecute);
			}
		}
		IncrementCacheClearCount();
		FileCache.Initialize(this);
		ObjectCache.Clear();
		NameCache.Clear();
		m_LastCacheRefresh = 0L;
		SetCacheState(enableCaching);
	}

	internal void RefreshObjectCacheFromDisk()
	{
		ICollection<Guid> keys = ObjectCache.Keys;
		foreach (Guid item in keys)
		{
			GetObject(item, checkInMemoryCache: false, checkFileSystemCache: true);
		}
	}

	internal void InvalidateSiteLookupCache()
	{
		ULS.SendTraceTag(6304776u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Entering InvalidateSiteLookupCache.");
		SPSiteFileSystemCache sPSiteFileSystemCache = new SPSiteFileSystemCache();
		sPSiteFileSystemCache.Initialize();
		sPSiteFileSystemCache.InvalidateCache();
		ULS.SendTraceTag(6304777u, ULSCat.msoulscat_WSS_SiteCache, ULSTraceLevel.Medium, "Finished InvalidateSiteLookupCache.");
	}

	public bool RefreshCache()
	{
		long newestObjectVersion = SPConstants.InvalidRowVersion;
		List<SPPersistedObject> newObjects = null;
		List<Guid> deletedObjects = null;
		return RefreshCache(SPConstants.InvalidRowVersion, ref newObjects, ref deletedObjects, ref newestObjectVersion);
	}

	internal bool RefreshCache(long currentVersionOverride, ref List<SPPersistedObject> newObjects, ref List<Guid> deletedObjects, ref long newestObjectVersion)
	{
		if (!ObjectCache.Enabled && !NameCache.Enabled && !FileCache.Enabled)
		{
			ULS.SendTraceTag(4286113u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Config caches disabled.  Skipping cache refresh.", CachePath);
			return false;
		}
		if (SPThreadContext.Get(s_RecursionTestString) != null)
		{
			ULS.SendTraceTag(4286114u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Skipping recursive call to SPConfigurationDatabase.RefreshCache.", CachePath);
			return false;
		}
		try
		{
			int num = 0;
			int num2 = 0;
			int num3 = 0;
			int i = 0;
			SPMonitoredScope scope;
			using (scope = new SPMonitoredScope("RefreshCache: Refreshing the cache", TraceSeverity.Medium, new SPCPUCycleCounter()))
			{
				SPThreadContext.Set(s_RecursionTestString, new object());
				newestObjectVersion = SPConstants.InvalidRowVersion;
				bool flag = currentVersionOverride == 0;
				for (; i < SPConstants.MaxFileAccessAttempts; i++)
				{
					try
					{
						using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
						{
							FileInfo fileInfo = new FileInfo(CachePath + s_CacheIniFile);
							using FileStream fileStream = fileInfo.Open(FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
							long num4 = 0L;
							using StreamReader streamReader = new StreamReader(fileStream);
							string text = streamReader.ReadLine();
							if (text != null)
							{
								try
								{
									num4 = long.Parse(text, NumberFormatInfo.InvariantInfo);
								}
								catch (OverflowException)
								{
									ULS.SendTraceTag(4286115u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Corrupt cache.ini detected.  Dumping the config cache.");
									num4 = 0L;
								}
								catch (FormatException)
								{
									ULS.SendTraceTag(4286144u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Corrupt cache.ini detected.  Dumping the config cache.");
									num4 = 0L;
								}
							}
							m_LastCacheRefresh = num4;
							if (currentVersionOverride != SPConstants.InvalidRowVersion)
							{
								num4 = currentVersionOverride;
							}
							SqlParameter returnValue;
							using (SqlDataReader sqlDataReader = FetchNewObjectsFromDatabase(num4, out returnValue))
							{
								if (!sqlDataReader.HasRows)
								{
									sqlDataReader.Close();
									if ((int)returnValue.Value == 1)
									{
										ULS.SendTraceTag(846035300u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "The configuration cache on the local machine is newer than the object store in the database.  This may occur when the configuration database has been restored to the previous version.  To resolve this, the configuration filesystem cache will be flushed and rebuilt.");
										fileStream.Close();
										return RefreshAllConfigCache();
									}
									return false;
								}
								byte[] array = new byte[8];
								sqlDataReader.Read();
								sqlDataReader.GetBytes(0, 0L, array, 0, 8);
								byte[] array2 = array;
								foreach (byte b in array2)
								{
									newestObjectVersion = (newestObjectVersion << 8) | b;
								}
								if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
								{
									while (sqlDataReader.Read())
									{
										SPPersistedObject sPPersistedObject = GetObject(sqlDataReader);
										if (sPPersistedObject != null)
										{
											if (flag || sPPersistedObject.Version > m_LastCacheRefresh)
											{
												FileCache[sPPersistedObject.Id] = sPPersistedObject;
												s_ObjectCacheProvider.IncrementFileUpdateCounter();
												ObjectCache.Invalidate(sPPersistedObject.Id, "Object Changed During Refresh");
												QualifiedObjectName key = new QualifiedObjectName(sPPersistedObject);
												NameCache[key] = sPPersistedObject.Id;
												s_NameCacheProvider.IncrementMemoryUpdateCounter();
											}
											if (newObjects != null)
											{
												newObjects.Add(sPPersistedObject);
											}
											num++;
										}
									}
								}
								if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
								{
									while (sqlDataReader.Read())
									{
										Guid guid = sqlDataReader.GetGuid(0);
										ObjectCache.Invalidate(guid, "Dependant Object Changed");
										FileCache.Invalidate(guid, "Dependant Object Changed");
										num2++;
									}
								}
								if (sqlDataReader.NextResult() && sqlDataReader.HasRows)
								{
									while (sqlDataReader.Read())
									{
										Guid guid2 = sqlDataReader.GetGuid(0);
										long num5 = 0L;
										if (num4 < m_LastCacheRefresh)
										{
											byte[] array3 = new byte[8];
											sqlDataReader.GetBytes(1, 0L, array3, 0, 8);
											byte[] array4 = array3;
											foreach (byte b2 in array4)
											{
												num5 = (num5 << 8) | b2;
											}
										}
										if (flag || num5 == 0 || num5 > m_LastCacheRefresh)
										{
											FileCache.Remove(guid2);
											ObjectCache.Remove(guid2);
										}
										if (deletedObjects != null)
										{
											deletedObjects.Add(guid2);
										}
										num3++;
									}
								}
							}
							if (newestObjectVersion == num4)
							{
								break;
							}
							if (newestObjectVersion != m_LastCacheRefresh)
							{
								fileStream.Position = 0L;
								using (StreamWriter streamWriter = new StreamWriter(fileStream))
								{
									streamWriter.WriteLine(newestObjectVersion.ToString(NumberFormatInfo.InvariantInfo));
									streamWriter.Flush();
								}
								m_LastCacheRefresh = newestObjectVersion;
							}
							int num6 = num + num2 + num3;
							if (num6 > 0)
							{
								SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(Guid.Empty, Guid.Empty.ToString(), string.Empty, SPPersistedObjectOperation.RefreshCache, num6, scope);
							}
							ULS.SendTraceTag(7873374u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "RefreshCache - Number of objects updated {0}.", new object[1] { num6 }));
							return true;
						}
					}
					catch (IOException ex3)
					{
						ULS.SendTraceTag(947417463u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "IOException in RefreshCache. Try # {0}. Retrying. Exception message :{1}", i, ex3.Message);
						Thread.Sleep(SPServer.GetDelay(i));
						continue;
					}
					catch (Exception ex4)
					{
						ULS.SendTraceTag(947417464u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Exception in RefreshCache. Exception message :{0}", ex4.Message);
						throw;
					}
				}
			}
			if (i >= SPConstants.MaxFileAccessAttempts)
			{
				ULS.SendTraceTag(8183836u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "Too many IOExceptions [{0}] in RefreshCache -- flushing in-memory config caches.", i);
				InvalidateConfigCache(enableCaching: true, invalidateFileCache: false);
				SPPersistedObjectCollectionCache.Clear(invalidateFileCache: false);
			}
		}
		finally
		{
			SPThreadContext.Set(s_RecursionTestString, null);
		}
		return false;
	}

	internal void InvalidateNameCache(SPPersistedObject obj)
	{
		NameCache.Invalidate(new QualifiedObjectName(obj));
	}

	internal bool InvalidateCache(Guid id)
	{
		return ObjectCache.Invalidate(id, "None");
	}

	internal void InvalidateFarmCache()
	{
		m_Farm = null;
	}

	public SPSiteLookupInfo LookupSite(SPWebApplication application, string sitePath)
	{
		return SiteLookupProvider.LookupSite(application, sitePath);
	}

	public SPSiteLookupInfo LookupSite(Guid siteId)
	{
		return SiteLookupProvider.LookupSite(siteId);
	}

	public SPSiteMultiUrlLookupInfo LookupHostHeaderSiteInfo(string hostHeaderSiteName)
	{
		return SiteLookupProvider.LookupHostHeaderSiteInfo(hostHeaderSiteName);
	}

	internal SPSiteMultiUrlLookupInfo LookUpHostHeaderSiteIdAndZone(string hostHeaderAndPath, SPHostHeaderSiteUriScheme scheme)
	{
		return SiteLookupProviderMultiUrl.LookupHostHeaderSiteIdAndZone(hostHeaderAndPath, scheme);
	}

	public SPSiteMultiUrlLookupInfo LookupAppSiteDomainPrefixSiteIdAndZone(string appSiteDomainPrefix, SPHostHeaderSiteUriScheme scheme)
	{
		return SiteLookupProvider.LookupAppSiteDomainPrefixSiteIdAndZone(appSiteDomainPrefix, scheme);
	}

	internal ArrayList GetDeletedSites(SPWebApplication application, string sitePath, int rowLimit)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.LookupDeletedSites(application, sitePath, rowLimit);
		}
		return null;
	}

	internal ArrayList GetDeletedSites(SPWebApplication application, Guid subscriptionId, string strPathLike, DateTime deletionTimeFrom, DateTime deletionTimeTo, Guid siteId, int rowLimit)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.LookupDeletedSitesByQuery(application, subscriptionId, strPathLike, deletionTimeFrom, deletionTimeTo, siteId, rowLimit);
		}
		return null;
	}

	internal ArrayList GetDeletedSites(SPWebApplication application, Guid siteId, int rowLimit)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.LookupDeletedSitesBySiteId(application, siteId, rowLimit);
		}
		return null;
	}

	internal SPDeletedSiteLookupInfo GetDeletedSite(SPContentDatabase db, Guid siteId)
	{
		return GetDeletedSite(db, siteId, null);
	}

	internal SPDeletedSiteLookupInfo GetDeletedSite(SPContentDatabase db, Guid siteId, SPDatabase sitemapProviderDb)
	{
		if (GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.LookupDeletedSite(db.WebApplication, db.Id, siteId);
		}
		return null;
	}

	internal Guid CreateSite(SPWebApplication application, SPContentDatabase database, string path, bool useHostHeaderAsSiteName)
	{
		return CreateSite(application, database, path, useHostHeaderAsSiteName, Guid.NewGuid());
	}

	internal Guid CreateSite(SPWebApplication application, SPContentDatabase database, string path, bool useHostHeaderAsSiteName, Guid id)
	{
		SPDatabase sitemapProviderDb = null;
		if (application is SPAdministrationWebApplication)
		{
			sitemapProviderDb = this;
		}
		return CreateSite(application, database, path, id, Guid.Empty, useHostHeaderAsSiteName, bDeleted: false, DateTime.MinValue, null, null, null, bResyncMode: false, sitemapProviderDb);
	}

	internal Guid CreateSite(SPWebApplication application, SPContentDatabase database, string originalPath, Guid requestedSiteId, Guid siteSubscriptionId, bool useHostHeaderAsSiteName, bool bDeleted, DateTime deletionTime, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls, bool bResyncMode, SPDatabase sitemapProviderDb)
	{
		SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme = SPHostHeaderSiteUriScheme.Http;
		string path;
		if (!useHostHeaderAsSiteName)
		{
			if (originalPath[0] != '/')
			{
				throw Microsoft.SharePoint.Utilities.SPUtility.CreateArgumentExceptionWithInnerSPException(SPResource.GetString("ServerRelativeUrlRequired", originalPath));
			}
			path = application.Prefixes.FindSiteRoot(originalPath);
		}
		else
		{
			Uri uri = new Uri(originalPath);
			path = SPSite.GetHostHeaderLookupKey(uri, Farm);
			hostHeaderSiteUriScheme = SPHostHeaderSiteUri.SchemeFromUri(uri);
		}
		if (database.MaximumSiteCount <= database.CurrentSiteCount)
		{
			string text = SPResource.GetString("ContentDatabaseMaxQuota", database.Name);
			if (!m_LoggedDatabaseCapacityError)
			{
				ULSEvent.eventULS6592.Send(text);
				m_LoggedDatabaseCapacityError = true;
			}
			throw Microsoft.SharePoint.Utilities.SPUtility.CreateArgumentExceptionWithInnerSPException(text);
		}
		if (database.WarningSiteCount <= database.CurrentSiteCount && !m_LoggedDatabaseCapacityWarning)
		{
			ULSEvent.eventULS6593.Send(SPResource.GetString("ContentDatabaseWarnQuota", database.Name));
			m_LoggedDatabaseCapacityWarning = true;
		}
		if (!bDeleted && !bResyncMode)
		{
			if (!useHostHeaderAsSiteName)
			{
				SPSite sPSite = application.Sites[originalPath];
				if (sPSite != null)
				{
					if (SPSite.InvalidateCacheEntry(new Uri(sPSite.Url), sPSite.SiteId))
					{
						sPSite = application.Sites[originalPath];
					}
					if (sPSite != null)
					{
						throw Microsoft.SharePoint.Utilities.SPUtility.CreateArgumentExceptionWithInnerSPException(SPResource.GetString("SiteNameInUse", sPSite.Url));
					}
				}
			}
			else
			{
				Uri uri2 = new Uri(originalPath);
				ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri2, Farm);
				if (iSPSiteLookupInfo != null)
				{
					if (SPSiteCache.InvalidateCacheEntry(uri2, iSPSiteLookupInfo.SiteId))
					{
						iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri2, Farm);
					}
					if (iSPSiteLookupInfo != null)
					{
						throw Microsoft.SharePoint.Utilities.SPUtility.CreateArgumentExceptionWithInnerSPException(SPResource.GetString("SiteNameInUse", originalPath));
					}
				}
			}
		}
		if (useHostHeaderAsSiteName)
		{
			SPAlternateUrl sPAlternateUrl = SPAlternateUrl.Lookup(SPAlternateUrl.Canonicalize(new Uri(originalPath)));
			if (sPAlternateUrl != null)
			{
				throw Microsoft.SharePoint.Utilities.SPUtility.CreateArgumentExceptionWithInnerSPException(SPResource.GetString("AAMAndSiteUriConflict", originalPath));
			}
		}
		try
		{
			if (bDeleted)
			{
				return AddDeletedSite(application, database, requestedSiteId, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, deletionTime, subscriptionName, appSiteDomainId, siteUrls, sitemapProviderDb);
			}
			return AddSite(application, database, requestedSiteId, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, subscriptionName, appSiteDomainId, siteUrls, bResyncMode, sitemapProviderDb);
		}
		catch (SPDatabaseException ex)
		{
			ULS.SendTraceTag(2461957u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "A SPDatabaseException was caught: {0}. Error code is {1}", ex.ToString(), ex.ErrorCode);
			if (ex.ErrorCode != 1356)
			{
				throw;
			}
			return RetryAddSiteOnDuplicateAppSiteDomainId(application, database, requestedSiteId, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, deletionTime, subscriptionName, appSiteDomainId, siteUrls, bDeleted, bResyncMode, sitemapProviderDb);
		}
	}

	internal Guid RetryAddSiteOnDuplicateAppSiteDomainId(SPWebApplication application, SPContentDatabase database, Guid id, Guid siteSubscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, DateTime deletionTime, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls, bool isDeleted, bool isResyncMode)
	{
		return RetryAddSiteOnDuplicateAppSiteDomainId(application, database, id, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, deletionTime, subscriptionName, appSiteDomainId, siteUrls, isDeleted, isResyncMode, null);
	}

	internal Guid RetryAddSiteOnDuplicateAppSiteDomainId(SPWebApplication application, SPContentDatabase database, Guid id, Guid siteSubscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, DateTime deletionTime, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls, bool isDeleted, bool isResyncMode, SPDatabase sitemapProviderDb)
	{
		Guid empty = Guid.Empty;
		int num = 1;
		string appSiteDomainId2 = null;
		string text = null;
		string allAppSiteDomainIdsCsv = null;
		if (string.IsNullOrEmpty(appSiteDomainId) || string.IsNullOrEmpty(subscriptionName))
		{
			ULS.SendTraceTag(2461958u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Unexpected, "RetryAddSiteOnDuplicateAppSiteDomainId should only be called when a SPDatabaseException was thrown with error code ERROR_DOMAIN_EXISTS and the subscription name and app site domain id are null. This error code should only be thrown when the subscription name and app site domain name are used.");
			throw new InvalidOperationException();
		}
		if (siteUrls != null && siteUrls.Count != 0)
		{
			num += siteUrls.Count;
		}
		text = SPSiteUrl.AppSiteDomainIdsToCsv(appSiteDomainId, siteUrls);
		ULS.SendTraceTag(2461959u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "The site trying to be added to the configdb has a duplicate app site domain id or one of the site urls has a duplicate app site domain id. Site id is {0} Site path is {1} Subscription name is {2} old AppSiteDomainId(s) are {3}.", id.ToString(), path, subscriptionName, text);
		CreateNewAppSiteDomainIds(subscriptionName, num, out allAppSiteDomainIdsCsv, out appSiteDomainId2, ref siteUrls, sitemapProviderDb);
		ULS.SendTraceTag(2461960u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Attempting to add the site to the config db again with new app site domain ids. Site id is {0} Site path is {1} Subscription name is {2} new AppSiteDomainId(s) are {3}.", id.ToString(), path, subscriptionName, allAppSiteDomainIdsCsv);
		empty = ((!isDeleted) ? AddSite(application, database, id, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, subscriptionName, appSiteDomainId2, siteUrls, isResyncMode, sitemapProviderDb) : AddDeletedSite(application, database, id, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, deletionTime, subscriptionName, appSiteDomainId2, siteUrls, sitemapProviderDb));
		ULS.SendTraceTag(2461961u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Successfully added the site to the config db. Site id is {0} Site path is {1} Subscription name is {2} new AppSiteDomainId(s) are {3}. The content db will contain outdated AppSiteDomainId(s) until the next app installation.", id.ToString(), path, subscriptionName, allAppSiteDomainIdsCsv);
		return empty;
	}

	internal Guid AddSite(SPWebApplication application, SPContentDatabase database, Guid id, Guid siteSubscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrlsLst, bool bResyncMode)
	{
		return AddSite(application, database, id, siteSubscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, subscriptionName, appSiteDomainId, siteUrlsLst, bResyncMode, null);
	}

	internal Guid AddSite(SPWebApplication application, SPContentDatabase database, Guid id, Guid siteSubscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrlsLst, bool bResyncMode, SPDatabase sitemapProviderDb)
	{
		SPSiteLookupInfo sPSiteLookupInfo = new SPSiteLookupInfo();
		sPSiteLookupInfo.ApplicationId = application.Id;
		sPSiteLookupInfo.DatabaseId = database.Id;
		sPSiteLookupInfo.SiteId = id;
		sPSiteLookupInfo.SiteSubscriptionId = siteSubscriptionId;
		sPSiteLookupInfo.Path = path;
		sPSiteLookupInfo.HostHeaderIsSiteName = useHostHeaderAsSiteName;
		((ISPSiteLookupInfo)sPSiteLookupInfo).HostHeaderSiteUriScheme = hostHeaderSiteUriScheme;
		((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName = subscriptionName;
		((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId = appSiteDomainId;
		((ISPSiteLookupInfo)sPSiteLookupInfo).SiteUrls = siteUrlsLst;
		int newValue = AddSiteCore(sPSiteLookupInfo, bResyncMode, sitemapProviderDb);
		database.UpdateSiteCount(newValue);
		return id;
	}

	internal int AddSiteCore(SPSiteLookupInfo info, bool bResyncMode)
	{
		return AddSiteCore(info, bResyncMode, null);
	}

	internal int AddSiteCore(SPSiteLookupInfo info, bool bResyncMode, SPDatabase sitemapProviderDb)
	{
		if (!(GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProvider15 iSPSiteLookupProvider))
		{
			throw new NotSupportedException();
		}
		return iSPSiteLookupProvider.AddSite(info, bResyncMode);
	}

	internal List<Guid> GetSiteInfoDatabases(SPWebApplication wa, string strPathLike, Guid? siteSubscriptionId, bool? bHostHeader, SPHostHeaderSiteUriScheme? uriScheme, Guid dbIdStart, Guid siteIdStart)
	{
		if (!(SiteLookupProvider is ISPSiteLookupProvider16 iSPSiteLookupProvider))
		{
			throw new NotSupportedException();
		}
		return iSPSiteLookupProvider.GetSiteInfoDatabases(wa, strPathLike, siteSubscriptionId, bHostHeader, uriScheme, dbIdStart, siteIdStart);
	}

	internal List<Guid> GetDiskUsedDatabases(Guid? webAppId, Guid? dbId, Guid? siteSubscriptionId)
	{
		if (!(SiteLookupProvider is ISPSiteLookupProvider16 iSPSiteLookupProvider))
		{
			throw new NotSupportedException();
		}
		return iSPSiteLookupProvider.GetDiskUsedDatabases(webAppId, dbId, siteSubscriptionId);
	}

	public int AddSite(SPSiteLookupInfo info)
	{
		return AddSiteCore(info, bResyncMode: false);
	}

	internal void EnsureAppSiteDomainPrefix(Guid id, string subscriptionName, bool overwrite, string appSiteDomainIdToUse, out string newAppSiteDomainId, out List<SPSiteUrl> siteUrls)
	{
		newAppSiteDomainId = null;
		siteUrls = null;
		if (string.IsNullOrEmpty(subscriptionName))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461963u, ULSCat.msoulscat_WSS_AppDeployment, "subscriptionName", typeof(ArgumentNullException));
		}
		ULS.SendTraceTag(2461964u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to set app site domain prefix in config db. Site Id {0}. SubscriptionName is {1}.", id, subscriptionName);
		if (SiteLookupProvider is ISPSiteLookupProviderAppSiteDomain iSPSiteLookupProviderAppSiteDomain)
		{
			siteUrls = iSPSiteLookupProviderAppSiteDomain.SetAppSiteDomainPrefix(id, subscriptionName, overwrite, appSiteDomainIdToUse, out newAppSiteDomainId);
		}
	}

	internal void CreateNewAppSiteDomainIds(string subscriptionName, int count, out string allAppSiteDomainIdsCsv, out string appSiteDomainId, ref List<SPSiteUrl> siteUrls)
	{
		CreateNewAppSiteDomainIds(subscriptionName, count, out allAppSiteDomainIdsCsv, out appSiteDomainId, ref siteUrls, null);
	}

	internal void CreateNewAppSiteDomainIds(string subscriptionName, int count, out string allAppSiteDomainIdsCsv, out string appSiteDomainId, ref List<SPSiteUrl> siteUrls, SPDatabase sitemapProviderDb)
	{
		ULS.SendTraceTag(2461968u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Getting {0} new app site domain ids for subscription {1} from the config db.", count, subscriptionName);
		string text = null;
		if (GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProviderAppSiteDomain iSPSiteLookupProviderAppSiteDomain)
		{
			text = iSPSiteLookupProviderAppSiteDomain.CreateNewAppSiteDomainIds(count, subscriptionName);
			string[] array = text.Split(',');
			if (array == null || array.Length == 0)
			{
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461972u, ULSCat.msoulscat_WSS_Database, "appSiteDomainIdsFlat", typeof(ArgumentNullException));
			}
			int num = array.Length;
			int num2 = 0;
			if (siteUrls != null && siteUrls.Count != 0)
			{
				num2 = siteUrls.Count;
			}
			appSiteDomainId = array[0];
			num--;
			if (num != num2)
			{
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2461973u, ULSCat.msoulscat_WSS_Database, "appSiteDomainIdsFlat", typeof(ArgumentNullException));
			}
			if (num2 != 0)
			{
				int num3 = 1;
				foreach (SPSiteUrl siteUrl in siteUrls)
				{
					siteUrl.AppSiteDomainId = array[num3];
					num3++;
				}
			}
			allAppSiteDomainIdsCsv = text;
		}
		else
		{
			allAppSiteDomainIdsCsv = null;
			appSiteDomainId = null;
		}
	}

	internal Guid AddDeletedSite(SPWebApplication application, SPContentDatabase database, Guid siteId, Guid subscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, DateTime deletionTime, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls)
	{
		return AddDeletedSite(application, database, siteId, subscriptionId, useHostHeaderAsSiteName, hostHeaderSiteUriScheme, path, deletionTime, subscriptionName, appSiteDomainId, siteUrls, null);
	}

	internal Guid AddDeletedSite(SPWebApplication application, SPContentDatabase database, Guid siteId, Guid subscriptionId, bool useHostHeaderAsSiteName, SPHostHeaderSiteUriScheme hostHeaderSiteUriScheme, string path, DateTime deletionTime, string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls, SPDatabase sitemapProviderDb)
	{
		if (GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			SPDeletedSiteLookupInfo sPDeletedSiteLookupInfo = new SPDeletedSiteLookupInfo();
			sPDeletedSiteLookupInfo.ApplicationId = application.Id;
			sPDeletedSiteLookupInfo.DatabaseId = database.Id;
			sPDeletedSiteLookupInfo.SiteId = siteId;
			sPDeletedSiteLookupInfo.SiteSubscriptionId = subscriptionId;
			sPDeletedSiteLookupInfo.Path = path;
			sPDeletedSiteLookupInfo.HostHeaderIsSiteName = useHostHeaderAsSiteName;
			sPDeletedSiteLookupInfo.DeletionTime = deletionTime;
			sPDeletedSiteLookupInfo.HostHeaderSiteUriScheme = hostHeaderSiteUriScheme;
			sPDeletedSiteLookupInfo.SubscriptionName = subscriptionName;
			sPDeletedSiteLookupInfo.AppSiteDomainId = appSiteDomainId;
			sPDeletedSiteLookupInfo.SiteUrls = siteUrls;
			if (!iSPSiteLookupProviderRecycleBin.AddDeletedSite(sPDeletedSiteLookupInfo))
			{
				throw new InvalidOperationException();
			}
			return siteId;
		}
		throw new NotSupportedException();
	}

	public bool SiteExists(Guid id)
	{
		return SiteLookupProvider.SiteExists(id);
	}

	public void RenameHostHeaderSite(Guid siteId, Uri newHostHeaderSiteUri)
	{
		SiteLookupProvider.RenameHostHeaderSite(siteId, newHostHeaderSiteUri);
	}

	public void RenamePathBasedSite(Guid siteId, Uri newUri)
	{
		SiteLookupProvider.RenamePathBasedSite(siteId, newUri);
	}

	internal void AddUrlToHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, string appSiteDomainId, out string newAppSiteDomainId)
	{
		SiteLookupProviderMultiUrl.AddUrlToHostHeaderSite(siteId, hostHeaderSiteUri, zone, appSiteDomainId, out newAppSiteDomainId);
	}

	internal void SetZoneForHostHeaderSiteUrl(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone)
	{
		SiteLookupProviderMultiUrl.SetZoneForHostHeaderSiteUrl(siteId, hostHeaderSiteUri, zone);
	}

	internal void RemoveUrlFromHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri)
	{
		SiteLookupProviderMultiUrl.RemoveUrlFromHostHeaderSite(siteId, hostHeaderSiteUri);
	}

	internal List<SPSiteUrl> GetUrlsForHostHeaderSite(Guid siteId)
	{
		return SiteLookupProviderMultiUrl.GetUrlsForHostHeaderSite(siteId);
	}

	internal void AddUrlToDeletedHostHeaderSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, string appSiteDomainId, Guid databaseId)
	{
		SiteLookupProviderMultiUrl.AddUrlToDeletedHostHeaderSite(siteId, hostHeaderSiteUri, zone, appSiteDomainId, databaseId);
	}

	internal void SetUrlZoneForDeletedSite(Guid siteId, Uri hostHeaderSiteUri, SPUrlZone zone, Guid databaseId)
	{
		SiteLookupProviderMultiUrl.SetUrlZoneForDeletedSite(siteId, hostHeaderSiteUri, zone, databaseId);
	}

	internal List<SPSiteLookupInfo> LookupManagedPathSitesByRootHostHeader(string rootHostHeader, SPHostHeaderSiteUriScheme uriScheme)
	{
		return SiteLookupProviderMultiUrl.LookupManagedPathSitesByRootHostHeader(rootHostHeader, uriScheme);
	}

	internal List<SPSiteLookupInfo> LookupManagedPathSitesByRootHostHeader(Uri rootUri)
	{
		string hostHeaderLookupKey = SPSite.GetHostHeaderLookupKey(rootUri, Farm);
		SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(rootUri);
		return LookupManagedPathSitesByRootHostHeader(hostHeaderLookupKey, uriScheme);
	}

	internal bool ChangeDatabaseHostForSites(Guid[] siteIds, SPContentDatabase srcContentDb, SPContentDatabase destContentDb)
	{
		if (!(SiteLookupProvider is ISPSiteLookupProvider16 iSPSiteLookupProvider))
		{
			throw new NotSupportedException();
		}
		return iSPSiteLookupProvider.ChangeDatabaseHostForSites(siteIds, srcContentDb, destContentDb);
	}

	public bool RemoveSite(Guid siteId)
	{
		return SiteLookupProvider.RemoveSite(siteId);
	}

	internal bool RemoveSite(Guid siteId, Guid databaseId)
	{
		return RemoveSite(siteId, databaseId, null);
	}

	internal bool RemoveSite(Guid siteId, Guid databaseId, SPDatabase sitemapProviderDb)
	{
		if (GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.RemoveSite(siteId, databaseId);
		}
		return SiteLookupProvider.RemoveSite(siteId);
	}

	internal bool RecycleSite(Guid siteId, Guid databaseId)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.RecycleSite(siteId, databaseId);
		}
		return SiteLookupProvider.RemoveSite(siteId);
	}

	internal bool RestoreSite(Guid siteId, Guid databaseId)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderRecycleBin iSPSiteLookupProviderRecycleBin && iSPSiteLookupProviderRecycleBin.IsRecycleBinEnabled())
		{
			return iSPSiteLookupProviderRecycleBin.RestoreSite(siteId, databaseId);
		}
		throw new NotSupportedException();
	}

	public void SetSiteSubscription(Guid siteId, Guid siteSubscriptionId)
	{
		if (siteId == Guid.Empty)
		{
			throw new ArgumentException(SPResource.GetString("InvalidSiteId", siteId), "siteId");
		}
		if (siteSubscriptionId == Guid.Empty)
		{
			throw new ArgumentException(SPResource.GetString("InvalidSubscriptionId", siteSubscriptionId), "siteSubscriptionId");
		}
		SiteLookupProvider.SetSiteSubscription(siteId, siteSubscriptionId);
	}

	private SPPersistedObject FetchObject(Guid id)
	{
		SPPersistedObject sPPersistedObject = null;
		if (id == Guid.Empty)
		{
			throw new ArgumentException(SPResource.GetString("GuidNotValid"));
		}
		ULS.SendTraceTag(7612189u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Fetching object {0} from Config DB", id);
		SPMonitoredScope scope;
		using (scope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "FetchObject: Fetching object [{0}].", new object[1] { id }), TraceSeverity.Medium, new SPCPUCycleCounter()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getObject(id);
			Guid guid = Guid.Empty;
			Guid parentId = Guid.Empty;
			Guid type = Guid.Empty;
			string name = null;
			SPObjectStatus status = SPObjectStatus.Offline;
			byte[] array = null;
			string xml = null;
			using (SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
			{
				if (sqlDataReader.Read())
				{
					guid = sqlDataReader.GetGuid(0);
					parentId = sqlDataReader.GetGuid(1);
					type = sqlDataReader.GetGuid(2);
					name = sqlDataReader.GetString(3);
					status = (SPObjectStatus)sqlDataReader.GetInt32(4);
					array = new byte[8];
					sqlDataReader.GetBytes(5, 0L, array, 0, 8);
					xml = sqlDataReader.GetString(6);
				}
			}
			if (guid != Guid.Empty)
			{
				sPPersistedObject = GetObject(guid, parentId, type, name, status, array, xml);
			}
		}
		if (sPPersistedObject != null)
		{
			SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(sPPersistedObject.Id, sPPersistedObject.GetType().GUID.ToString(), sPPersistedObject.Name, SPPersistedObjectOperation.FetchObject, 0, scope);
		}
		return sPPersistedObject;
	}

	private SqlDataReader FetchNewObjectsFromDatabase(long lastRefreshed, out SqlParameter returnValue)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getNewObjects(lastRefreshed);
		returnValue = sPSqlCommand.ReturnValueParam;
		return base.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
	}

	private SPPersistedObject GetObject(SqlDataReader dr)
	{
		Guid guid = dr.GetGuid(0);
		Guid guid2 = dr.GetGuid(1);
		Guid guid3 = dr.GetGuid(2);
		string name = dr.GetString(3);
		SPObjectStatus @int = (SPObjectStatus)dr.GetInt32(4);
		byte[] array = new byte[8];
		dr.GetBytes(5, 0L, array, 0, 8);
		string xml = dr.GetString(6);
		return GetObject(guid, guid2, guid3, name, @int, array, xml);
	}

	private SPPersistedObject GetObject(Guid id, Guid parentId, Guid type, string name, SPObjectStatus status, byte[] versionBuffer, string xml)
	{
		long num = 0L;
		foreach (byte b in versionBuffer)
		{
			num = (num << 8) | b;
		}
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml(xml);
		SPPersistedObject sPPersistedObject = (SPPersistedObject)SPPersistedObject.GetInstance(xmlDocument.DocumentElement, type, AutoResolveMissingTypes);
		if (sPPersistedObject == null)
		{
			string value = xmlDocument.DocumentElement.Attributes[SPConstants.SerializedFieldType].Value;
			ULS.SendTraceTag(929640565u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "{0}", SPResource.GetString("UnsupportedDeserializationTypeOnBox", value));
		}
		else
		{
			sPPersistedObject.Initialize(this, id, parentId, name, status, num, xmlDocument);
		}
		return sPPersistedObject;
	}

	private long StoreObject(SPPersistedObject obj, bool storeClassIfNecessary, bool ensure)
	{
		long num = 0L;
		bool flag = false;
		if (obj.Name.Length > SPConstants.PersistedObjectNameMaxLength)
		{
			throw new ArgumentOutOfRangeException("Name", SPResource.GetString("NameTooLong", obj.Name, SPConstants.PersistedObjectNameMaxLength));
		}
		ULS.SendTraceTag(7612190u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Store object {0} into Config DB", obj.Name);
		SPCacheSLAAnalyzer sPCacheSLAAnalyzer = new SPCacheSLAAnalyzer(SPCacheSLAAnalyzer.SLAType.Write);
		sPCacheSLAAnalyzer.Enter(s_ObjectCacheProvider);
		SPMonitoredScope scope;
		using (scope = new SPMonitoredScope(string.Format(CultureInfo.InvariantCulture, "StoreObject: Storing object [{0}].", new object[1] { obj.Id }), TraceSeverity.Medium, new SPCPUCycleCounter()))
		{
			lock (obj)
			{
				LastUpdateInfo lastUpdateInfo = default(LastUpdateInfo);
				lastUpdateInfo.Initialize();
				obj.LastUpdateInfo = lastUpdateInfo;
				string innerXml = obj.GetStateXml().InnerXml;
				if (innerXml.Length > 80000)
				{
					flag = true;
				}
				List<Guid> dependencyIds = obj.DependencyIds;
				Guid? id = obj.Id;
				Guid? parentId = obj.ParentId;
				Guid? classId = obj.GetType().GUID;
				string name = obj.Name;
				int? status = (int)obj.Status;
				long? version = ((obj.Version == SPConstants.InvalidRowVersion) ? ((long?)null) : new long?(obj.Version));
				bool? autoResolveMissingTypes = AutoResolveMissingTypes;
				Guid? dependantId = ((dependencyIds.Count > 0) ? new Guid?(obj.Id) : ((Guid?)null));
				SPStoredProceduresConfig.tvpArrayOfGuids DependencyIdData;
				SqlParameter ExistingObject;
				SqlParameter NewVersion;
				SqlParameter PutObjectReturnValue;
				SqlParameter PutDepReturnValue;
				using (SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_putObjectTVP(id, parentId, classId, name, status, version, innerXml, autoResolveMissingTypes, out DependencyIdData, dependantId, out ExistingObject, out NewVersion, out PutObjectReturnValue, out PutDepReturnValue))
				{
					for (int i = 0; i < dependencyIds.Count; i++)
					{
						DependencyIdData.Add(dependencyIds[i]);
					}
					try
					{
						base.SqlSession.ExecuteNonQuery(sPSqlCommand);
					}
					catch (SqlException ex)
					{
						if (ex.Number == 547)
						{
							throw new ArgumentException(SPResource.GetString("AdminObjectDependencyDoesNotExist", obj.ToString()), ex);
						}
						throw;
					}
					switch ((int)PutObjectReturnValue.Value)
					{
					case 0:
						num = (long)NewVersion.Value;
						if (num >= m_LastCacheRefresh)
						{
							if (obj.Version == SPConstants.InvalidRowVersion)
							{
								NameCache.Invalidate(new QualifiedObjectName(obj));
							}
							RefreshCache();
							GetObject(obj.Id, checkInMemoryCache: false, checkFileSystemCache: false);
						}
						break;
					case 1:
						ObjectCache.Invalidate(obj.Id);
						sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
						throw new SPDeletedConcurrencyException(obj);
					case 2:
						if (storeClassIfNecessary)
						{
							StoreClassMetadata(obj.GetType());
							sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
							return StoreObject(obj, storeClassIfNecessary: false, ensure);
						}
						ObjectCache.Invalidate(obj.Id, "Object Class Not Found");
						throw new InvalidOperationException(SPResource.GetString("PersistedClassNotStored", obj.Name, obj.GetType().ToString()));
					case 4:
					{
						long version2 = obj.Version;
						try
						{
							ObjectCache.Invalidate(obj.Id, "Update Concurrency Exception");
							FileCache.Invalidate(obj.Id, "Update Concurrency Exception");
						}
						catch
						{
						}
						RefreshCache();
						SPPersistedObject sPPersistedObject3 = GetObject(obj.Id, checkInMemoryCache: false, checkFileSystemCache: false);
						LastUpdateInfo previousUpdate;
						long num2;
						if (sPPersistedObject3 != null)
						{
							previousUpdate = sPPersistedObject3.LastUpdateInfo;
							num2 = sPPersistedObject3.Version;
						}
						else
						{
							num2 = -1L;
							previousUpdate = default(LastUpdateInfo);
							previousUpdate.InitializeAsInvalid();
						}
						SPUpdatedConcurrencyException ex2 = new SPUpdatedConcurrencyException(obj, previousUpdate, lastUpdateInfo);
						ULS.SendTraceTag(926245476u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "{0}", ex2.TraceMessage);
						ULS.SendTraceTag(947417465u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "ConcurrencyException: Old Version : {0} New Version : {1}", version2, num2);
						throw ex2;
					}
					case 8:
					{
						if (ensure)
						{
							obj.Initialize(GetObject((Guid)ExistingObject.Value));
							num = obj.Version;
							break;
						}
						NameCache.Invalidate(new QualifiedObjectName(obj));
						ObjectCache.Invalidate(obj.Id, "Duplicate Object Saved");
						SPPersistedObject sPPersistedObject2 = null;
						try
						{
							sPPersistedObject2 = GetObject(obj.Name, obj.ParentId, obj.GetType());
						}
						catch
						{
						}
						if (sPPersistedObject2 == null)
						{
							sPPersistedObject2 = obj;
						}
						throw new SPDuplicateObjectException(sPPersistedObject2);
					}
					case 9:
					{
						if (ensure)
						{
							obj.Initialize(GetObject(obj.Id));
							num = obj.Version;
							break;
						}
						ObjectCache.Invalidate(obj.Id, "Duplicate Object");
						SPPersistedObject sPPersistedObject = GetObject(obj.Id);
						throw new ArgumentException(SPResource.GetString("AdminObjectIdInUse", sPPersistedObject.GetType().ToString(), sPPersistedObject.Name, obj.GetType().ToString(), obj.Name, obj.Id));
					}
					default:
						ObjectCache.Invalidate(obj.Id, "Missing Return Value");
						throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_putObject", (int)PutObjectReturnValue.Value));
					}
				}
				if (flag)
				{
					GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced);
				}
				s_ObjectCacheProvider.IncrementDBUpdateCounter();
				try
				{
					using SPRequest sPRequest = SPFarm.Request;
					sPRequest.InvalidateConfigCache();
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(1651388532u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Monitorable, "Unable to invalidate the native configuration caches {0}.", ex3.ToString());
				}
			}
			int countOfChildObjectsAffected = ((obj.DependencyIds != null) ? obj.DependencyIds.Count : 0);
			SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(obj.Id, obj.GetType().GUID.ToString(), obj.Name, SPPersistedObjectOperation.StoreObject, countOfChildObjectsAffected, scope);
			sPCacheSLAAnalyzer.Exit(s_ObjectCacheProvider);
			return num;
		}
	}

	internal void DeleteClass(Guid classId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_dropClass(classId);
		try
		{
			using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				if (sqlDataReader.IsDBNull(0) || sqlDataReader.IsDBNull(1) || sqlDataReader.IsDBNull(2))
				{
					ULS.SendTraceTag(5269277u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Dropping classes [{0}] returned invalid data.", classId);
					return;
				}
				int @int = sqlDataReader.GetInt32(0);
				int int2 = sqlDataReader.GetInt32(1);
				int int3 = sqlDataReader.GetInt32(2);
				ULS.SendTraceTag(1651388533u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Dropping classes [{0}] finished successfully. [{1}] classes and [{2}] objects deleted", classId, @int, int2 - int3);
			}
		}
		catch (SqlException ex)
		{
			if (ex.Number == 547)
			{
				ULS.SendTraceTag(1651388534u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "One or more object that is of type [{0}] or its base type could not be deleted because other objects depend on it", classId);
			}
			throw;
		}
	}

	private void DeleteObject(Guid id)
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_dropObject(id))
		{
			try
			{
				base.SqlSession.ExecuteNonQuery(sPSqlCommand);
			}
			catch (SqlException ex)
			{
				if (ex.Number == 547)
				{
					ULS.SendTraceTag(943208548u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "The object with id, {0}, could not be deleted because other objects depend on it", id.ToString());
					ObjectCache.Invalidate(id, "Object Deleted");
					SPPersistedObject sPPersistedObject = GetObject(id);
					if (sPPersistedObject != null)
					{
						SPPersistedDependencyCollection<SPPersistedObject> sPPersistedDependencyCollection = new SPPersistedDependencyCollection<SPPersistedObject>(sPPersistedObject);
						StringBuilder stringBuilder = new StringBuilder();
						stringBuilder.AppendLine();
						foreach (SPPersistedObject item in sPPersistedDependencyCollection)
						{
							stringBuilder.AppendLine(item.CreateDiagnosticString());
						}
						throw new InvalidOperationException(SPResource.GetString("AdminObjectCannotDeleteDependency", sPPersistedObject.ToString(), stringBuilder.ToString()));
					}
					ULS.SendTraceTag(943208549u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0}", "Could not open a persisted object that was the subject of a dependency concurrency violation.");
					throw;
				}
			}
			int num = 0;
			if (sPSqlCommand.ReturnValueParam != null)
			{
				num = sPSqlCommand.ReturnValue;
			}
			switch (num)
			{
			case 1:
				ULS.SendTraceTag(1651979383u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0}", SPResource.GetString("AdminObjectNotFound", id));
				break;
			case 0:
				break;
			}
		}
		s_ObjectCacheProvider.IncrementDBUpdateCounter();
		RefreshCache();
	}

	public void StoreClassMetadata(Type type)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_putClass(type.GUID, GetBaseType(type).GUID, type.AssemblyQualifiedName);
		try
		{
			base.SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2627)
			{
				ULS.SendTraceTag(2404634u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Class metadata for the type {0} with id {1} already exists.", type.Name, type.GUID.ToString());
				return;
			}
			throw;
		}
		switch (sPSqlCommand.ReturnValue)
		{
		case 1:
			StoreClassMetadata(GetBaseType(type));
			StoreClassMetadata(type);
			break;
		default:
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_putClass", sPSqlCommand.ReturnValue));
		case 0:
			break;
		}
	}

	private Guid FetchId(QualifiedObjectName qName)
	{
		Guid result = Guid.Empty;
		ULS.SendTraceTag(8439709u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Querying the DB for Name:[{0}] of {1} with type:{2}", qName.Name, qName.Parent, qName.Class);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getObjectsByClass(qName.Class.GUID, (qName.Parent == Guid.Empty) ? ((Guid?)null) : new Guid?(qName.Parent), qName.Name);
		using (SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			if (sqlDataReader.Read())
			{
				result = sqlDataReader.GetGuid(0);
			}
		}
		return result;
	}

	internal void FlushTimerJobInfo()
	{
		using SPSqlCommand sPSqlCommand = new SPSqlCommand();
		sPSqlCommand.SetQuery("\r\nDECLARE @exist int\r\n\r\nSELECT name, type FROM sys.objects WHERE type= N'U' AND name=N'TimerLocks'\r\nSET @exist = @@RowCount\r\nif (@exist = 1) DELETE [TimerLocks]\r\n\r\nSELECT name, type FROM sys.objects WHERE type= N'U' AND name=N'TimerRunningJobs'\r\nSET @exist = @@RowCount\r\nif (@exist = 1) DELETE [TimerRunningJobs] WHERE Status=" + 1.ToString(CultureInfo.InvariantCulture) + "\r\n");
		base.SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	public SPConfigurationDatabase()
	{
	}

	public static void Provision(SqlConnectionStringBuilder connectionString)
	{
		s_InDatabaseProvision = true;
		ULS.SendTraceTag(926245478u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "{0}", "Provisioning the configuration database.");
		Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(1);
		dictionary.Add(DatabaseOptions.AutoClose, value: false);
		SPDatabase.Provision(null, connectionString, SqlFile.ConfigurationDatabase, dictionary);
		s_InDatabaseProvision = false;
	}

	internal void CreateContentSafeStoredProcedureRole()
	{
		ULS.SendTraceTag(959734583u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Ensuring that the sql role, {0}, exists in the configuration database.", SPConstants.ContentApplicationSqlRole);
		if (!SPDatabase.ExistsRole(SPConstants.ContentApplicationSqlRole, base.SqlSession))
		{
			SPDatabase.AddRole(SPConstants.ContentApplicationSqlRole, base.SqlSession);
		}
		ULS.SendTraceTag(959734585u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Granting the sql role, {0}, permission to access some stored procedures in the configuration database.", SPConstants.ContentApplicationSqlRole);
		string[] array = s_AdminSprocsUsedByContentApplications;
		foreach (string storedProcedure in array)
		{
			SPDatabase.GrantStoredProcedureAccess(SPConstants.ContentApplicationSqlRole, storedProcedure, base.SqlSession);
		}
		string[] array2 = s_AdminTablesUsedByContentApplications;
		foreach (string table in array2)
		{
			SPDatabase.GrantTableSelectAccess(SPConstants.ContentApplicationSqlRole, table, base.SqlSession);
		}
		string[] array3 = s_AdminTvpsUsedByContentApplications;
		foreach (string tvp in array3)
		{
			SPDatabase.GrantTableValuedParameterAccess(SPConstants.ContentApplicationSqlRole, tvp, base.SqlSession);
		}
	}

	internal SPConfigurationDatabase(string name, SPDatabaseServiceInstance svcInst)
		: base(name, svcInst)
	{
	}

	[FileIOPermission(SecurityAction.Assert, AllLocalFiles = FileIOPermissionAccess.AllAccess)]
	internal void Initialize(SqlConnectionStringBuilder connectionString, bool enableCaching, bool checkCompatibility)
	{
		Initialize(connectionString, enableCaching, checkCompatibility, bindRequestGuid: true);
	}

	private void ValidateMainProcessModule()
	{
		if (!s_mainProcessModuleValidated.HasValue)
		{
			Microsoft.SharePoint.Utilities.SecurityContext.RunAsProcess(delegate
			{
				Process currentProcess = Process.GetCurrentProcess();
				ProcessModule mainModule = currentProcess.MainModule;
				s_mainProcessModuleValidated = !mainModule.FileName.EndsWith("14\\Bin\\psconfig.exe", StringComparison.OrdinalIgnoreCase) && !mainModule.FileName.EndsWith("14\\Bin\\psconfigui.exe", StringComparison.OrdinalIgnoreCase);
			});
		}
		if (s_mainProcessModuleValidated == false)
		{
			ULS.SendTraceTag(1717907578u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Rejecting connection to config db from the previous version of setup configuration wizard.");
			throw new InvalidOperationException(SPResource.GetString("RejectConnectionFromPreviousVersionPsconfig"));
		}
	}

	internal void Initialize(SqlConnectionStringBuilder connectionString, bool enableCaching, bool checkCompatibility, bool bindRequestGuid)
	{
		ULS.SendTraceTag(846035301u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "Initializing the configuration database.");
		ValidateMainProcessModule();
		ConfigurationDatabaseBootstrap(new SafeSqlConnectionStringBuilder(connectionString));
		base.SqlSession.BindRequestGuid = bindRequestGuid;
		if (!enableCaching)
		{
			SetCacheState(enabled: false);
		}
		if (checkCompatibility)
		{
			Invalidate();
			ValidateBackwardsCompatibility();
		}
		base.SqlSession.BindRequestGuid = bindRequestGuid;
		SPConfigurationDatabase sPConfigurationDatabase = null;
		int num = 1;
		do
		{
			try
			{
				if (base.Id != Guid.Empty)
				{
					if (base.Id != Guid.Empty)
					{
						FileCache.Initialize(this);
					}
					sPConfigurationDatabase = (SPConfigurationDatabase)GetObject(base.Id);
					if (sPConfigurationDatabase != null)
					{
						Initialize(sPConfigurationDatabase);
					}
				}
				else
				{
					sPConfigurationDatabase = (SPConfigurationDatabase)GetObject(null, Guid.Empty, typeof(SPConfigurationDatabase));
					if (sPConfigurationDatabase != null)
					{
						Initialize(sPConfigurationDatabase);
						InvalidateConnectionString();
					}
					if (base.Id != Guid.Empty)
					{
						FileCache.Initialize(this);
					}
				}
				num = 0;
			}
			catch (SqlException)
			{
				Thread.Sleep(3000);
				if (num == 0)
				{
					throw;
				}
			}
		}
		while (num-- > 0);
		DomainUnloadHelper.EnsureDomainUnloadHandlerAttached();
		if (enableCaching)
		{
			InvalidateSiteLookupCache();
			SetCacheState(sPConfigurationDatabase != null);
			InvalidateConfigCache(enableCaching: true, invalidateFileCache: true);
			SetCacheState(enabled: true);
		}
	}

	internal void SetCacheState(bool enabled)
	{
		ULS.SendTraceTag(846035302u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0} the configuration filesystem and memory caches.", enabled ? "Enabling" : "Disabling");
		SPFileSystemCache fileCache = FileCache;
		bool enabled2 = (ObjectCacheEnabled = (NameCache.Enabled = enabled));
		fileCache.Enabled = enabled2;
		ULS.SendTraceTag(6686720u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0} the object collection filesystem and memory caches.", enabled ? "Enabling" : "Disabling");
		CollectionFileCacheEnabled = enabled;
		ULS.SendTraceTag(6304778u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "{0} the site lookup filesystem and memory caches.", enabled ? "Enabling" : "Disabling");
		SiteCacheEnabled = enabled;
		if (enabled)
		{
			EnableExtensionMapCacheWatcher();
		}
	}

	public static void CleanRegistryKey()
	{
		try
		{
			ULS.SendTraceTag(929445240u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Cleaning up the configuration database registry key.");
			using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
			{
				Registry.LocalMachine.DeleteSubKey(SPUtilityInternal.VKEY_FPSEConfigDb, throwOnMissingSubKey: false);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929445241u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "The following error was encountered while attempting to clean up the configuration database registry key: {0}", ex.ToString());
		}
		ULS.SendTraceTag(9246157u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "The farm or config db were updated. Dropping the SPConfigurationDatabase cache root.");
		SPConfigurationDatabase sPConfigurationDatabase = null;
		using (SPInitializeOnceLock.AcquireWriterLock())
		{
			sPConfigurationDatabase = Interlocked.Exchange(ref s_Local, null);
		}
		if (sPConfigurationDatabase != null)
		{
			sPConfigurationDatabase.Dispose();
		}
	}

	internal static void InvalidateLocal()
	{
		ULS.SendTraceTag(6381768u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.High, "The farm or config db were updated.  Properties were updated in memory.  The cache is not being flushed.");
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		try
		{
			if (!string.IsNullOrEmpty(RegistryConnectionString))
			{
				InvalidateConnectionString();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1634154342u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "Could not invalidate the configuration database connection string. {0}", ex.ToString());
		}
	}

	internal void EnsureRegistryConnectionStringMatchesObjectModel()
	{
		string registryConnectionString = RegistryConnectionString;
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(registryConnectionString);
		SafeSqlConnectionStringBuilder connectionString = base.ConnectionString;
		string applicationName = connectionString.ApplicationName;
		string applicationName2 = sqlConnectionStringBuilder.ApplicationName;
		if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(applicationName, applicationName2))
		{
			ULS.SendTraceTag(17052872u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "Ignore ApplicationName difference between OM {0} and registry {1}", applicationName, applicationName2);
			connectionString.ApplicationName = applicationName2;
		}
		string text = connectionString.ToString();
		if (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(registryConnectionString, text))
		{
			return;
		}
		ULS.SendTraceTag(17052873u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Changing registry connection {0} to match object model connection {1}", registryConnectionString, text);
		try
		{
			RegistryConnectionString = text;
			SPRegistryUpdateJobDefinition sPRegistryUpdateJobDefinition = new SPRegistryUpdateJobDefinition(SPUtilityInternal.VKEY_FPSEConfigDb, SPConstants.ConfigDbDsnValueName, text, SPFarm.Local.TimerService);
			sPRegistryUpdateJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
			sPRegistryUpdateJobDefinition.SkipOriginatingServer = false;
			SPTimerService timerService = Farm.TimerService;
			if (null != timerService)
			{
				SPRegistryUpdateJobDefinition value = timerService.JobDefinitions.GetValue<SPRegistryUpdateJobDefinition>(sPRegistryUpdateJobDefinition.Name);
				if (null != value)
				{
					value.Delete();
				}
			}
			sPRegistryUpdateJobDefinition.Update();
			ULS.SendTraceTag(17052874u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "After timer job updates registry, user needs to restart anything using the old connection string.");
		}
		catch (IdentityNotMappedException ex)
		{
			ULS.SendTraceTag(17052875u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "InvalidateConnectionString defaulting to base behavior before permissions are set: {0}", ex.Message);
		}
	}

	private void ValidateSecondaryRegistryConnectionStringProperties()
	{
		string registryConnectionString = RegistryConnectionString;
		if (string.IsNullOrEmpty(registryConnectionString))
		{
			return;
		}
		SafeSqlConnectionStringBuilder safeSqlConnectionStringBuilder = new SafeSqlConnectionStringBuilder(registryConnectionString);
		StringComparer invariantCultureIgnoreCase = StringComparer.InvariantCultureIgnoreCase;
		if (!invariantCultureIgnoreCase.Equals(safeSqlConnectionStringBuilder.InitialCatalog, base.ConnectionString.InitialCatalog) || !invariantCultureIgnoreCase.Equals(safeSqlConnectionStringBuilder.FailoverPartner, base.ConnectionString.FailoverPartner) || !invariantCultureIgnoreCase.Equals(safeSqlConnectionStringBuilder.UserID, base.ConnectionString.UserID) || !invariantCultureIgnoreCase.Equals(safeSqlConnectionStringBuilder.Password, base.ConnectionString.Password) || !invariantCultureIgnoreCase.Equals(safeSqlConnectionStringBuilder.NetworkLibrary, base.ConnectionString.NetworkLibrary) || safeSqlConnectionStringBuilder.MinPoolSize != base.ConnectionString.MinPoolSize || safeSqlConnectionStringBuilder.MaxPoolSize != base.ConnectionString.MaxPoolSize || safeSqlConnectionStringBuilder.MultiSubnetFailover != base.ConnectionString.MultiSubnetFailover || safeSqlConnectionStringBuilder.Pooling != base.ConnectionString.Pooling || safeSqlConnectionStringBuilder.Replication != base.ConnectionString.Replication || safeSqlConnectionStringBuilder.IntegratedSecurity != base.ConnectionString.IntegratedSecurity)
		{
			try
			{
				RegistryConnectionString = base.DatabaseConnectionString;
			}
			catch (SecurityException)
			{
			}
		}
	}

	internal void AddShellAccessRoleAdminDB(string user)
	{
		try
		{
			AddUserToShellAccessRole(user);
			SyncShellAccessRoleToAdminContent(user);
		}
		catch (Exception)
		{
		}
	}

	public override void Update()
	{
		if (base.Status == SPObjectStatus.Online)
		{
			string text = Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium);
			ULS.SendTraceTag(6345034u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Update to online SPConfigurationDatabase object will cause brief perf degradation. Callstack: {0}", text);
			ULSEvent.eventSPConfigurationDatabaseUpdate.Send(SPSecurity.ProcessName, Process.GetCurrentProcess().Id, text);
		}
		base.Update();
	}

	private static Type GetBaseType(Type type)
	{
		if (type.BaseType == null)
		{
			return type;
		}
		if (type.BaseType.IsGenericType)
		{
			return GetBaseType(type.BaseType);
		}
		return type.BaseType;
	}

	public void Dispose()
	{
		ULS.SendTraceTag(846278763u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Disposing of an SPConfigurationDatabase reference from: {0}", Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High));
		try
		{
			if (m_ObjectCacheWatcher != null)
			{
				m_ObjectCacheWatcher.EnableRaisingEvents = false;
				m_ObjectCacheWatcher.Dispose();
				m_ObjectCacheWatcher = null;
			}
			if (m_SiteCacheWatcher != null)
			{
				m_SiteCacheWatcher.EnableRaisingEvents = false;
				m_SiteCacheWatcher.Dispose();
				m_SiteCacheWatcher = null;
			}
			if (m_ExtensionMapCacheWatcher != null)
			{
				m_ExtensionMapCacheWatcher.EnableRaisingEvents = false;
				m_ExtensionMapCacheWatcher.Dispose();
				m_ExtensionMapCacheWatcher = null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(929445242u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "The following error was encountered while attempting to stop the filesystem cache watcher: {0}", ex.ToString());
		}
	}

	private SPSiteLookupProvider GetSiteLookupProvider(SPDatabase sitemapProviderDb)
	{
		SPSiteLookupProvider sPSiteLookupProvider = SiteLookupProvider;
		if (sitemapProviderDb != null)
		{
			if (sitemapProviderDb is SPSiteMapDatabase)
			{
				sPSiteLookupProvider = new SPSiteMapDatabaseSiteLookupProvider(sitemapProviderDb as SPSiteMapDatabase);
			}
			else if (sitemapProviderDb is SPConfigurationDatabase)
			{
				sPSiteLookupProvider = new SPConfigurationDatabaseSiteLookupProvider(sitemapProviderDb as SPConfigurationDatabase);
			}
		}
		ULS.SendTraceTag(4249030u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "GetSiteLookupProvider - return sitemap lookup provider: {0}.", sPSiteLookupProvider.ToString());
		return sPSiteLookupProvider;
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPDescription", SPResource.GetString("ConfigurationDatabaseDescription"));
	}

	public override bool OnPrepareBackup(object sender, SPBackupInformation info)
	{
		bool flag = base.OnPrepareBackup(sender, info);
		if (flag)
		{
			info.SetParameter("FarmId", Farm.Id);
		}
		return flag;
	}

	private bool RestoreConfigDbOnly(object sender, SPRestoreInformation info)
	{
		bool flag = true;
		SPRestore sPRestore = (SPRestore)info.BackupRestore;
		SPRestoreSettings restoreSettings = sPRestore.RestoreSettings;
		string parameter = info.GetParameter("ServerId");
		string parameter2 = info.GetParameter("InstanceId");
		string parameter3 = info.GetParameter("FarmId");
		if (!restoreSettings.RestoreConfigurationDatabaseOnly || string.IsNullOrEmpty(parameter) || string.IsNullOrEmpty(parameter2) || string.IsNullOrEmpty(parameter3))
		{
			throw new SPException(SPResource.GetString("RestoreConfigurationDatabaseValidationFailed"));
		}
		_ = base.Name;
		SPSqlConnectionString.SplitServerAndInstance(base.SqlBackupRestoreHelper.Server, out var _, out var _);
		SqlConnection.ClearAllPools();
		flag = base.SqlBackupRestoreHelper.Run(info);
		if (!VerifyRestoreStatus(info))
		{
			SPSqlRestoreHelper sPSqlRestoreHelper = base.SqlBackupRestoreHelper as SPSqlRestoreHelper;
			sPSqlRestoreHelper.RemoveSingleUserMode();
		}
		VerifyRestoreStatus(info);
		string text = base.SqlBackupRestoreHelper.Server;
		if (base.SqlBackupRestoreHelper.HasNewServer)
		{
			text = base.SqlBackupRestoreHelper.NewServer;
		}
		if (info.RestoreMethod == SPRestoreMethodType.New)
		{
			info.Rename();
		}
		SPSqlConnectionString.SplitServerAndInstance(text, out var server2, out var instance2);
		((SPRestore)info.BackupRestore).ConnectionConfigDatabase = new SPSqlConnectionString(server2, instance2, base.Name, base.Username, base.Password);
		SPSqlBackupRestoreConnection sPSqlBackupRestoreConnection = new SPSqlBackupRestoreConnection(text, base.Name, base.Username, base.Password);
		using SqlCommand sqlCommand = SPSqlHelper.RenameConfigDatabase(base.Name);
		info.Log(sqlCommand);
		SqlDataReader sqlDataReader = null;
		try
		{
			info.Log(DeploymentLogSeverity.Verbose, sPSqlBackupRestoreConnection.ConnectionString);
			sPSqlBackupRestoreConnection.Connect();
			sqlCommand.Connection = sPSqlBackupRestoreConnection.Connection;
			sqlDataReader = sqlCommand.ExecuteReader(CommandBehavior.CloseConnection);
			if (sqlDataReader.HasRows && sqlDataReader.Read())
			{
				int @int = sqlDataReader.GetInt32(0);
				if (@int != 2)
				{
					throw new SPException("Rename failed");
				}
				return flag;
			}
			throw new SPException("Read failed");
		}
		finally
		{
			if (sqlDataReader != null)
			{
				sqlDataReader.Close();
				sqlDataReader.Dispose();
			}
		}
	}

	public override bool OnRestore(object sender, SPRestoreInformation info)
	{
		bool result = true;
		SPRestoreSettings sPRestoreSettings = info.BackupRestore.Settings as SPRestoreSettings;
		if (sPRestoreSettings != null && sPRestoreSettings.RestoreConfigurationDatabaseOnly)
		{
			SqlConnection.ClearAllPools();
			RestoreConfigDbOnly(sender, info);
			if (!VerifyRestoreStatus(info))
			{
				SPSqlRestoreHelper sPSqlRestoreHelper = base.SqlBackupRestoreHelper as SPSqlRestoreHelper;
				sPSqlRestoreHelper.RemoveSingleUserMode();
			}
		}
		else if (sPRestoreSettings == null || !sPRestoreSettings.RestoreEntireFarm)
		{
			throw new SPException(SPResource.GetString("NotRestoringConfigurationDatabase"));
		}
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905490u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			SPServer.SetLocalServerRole(SPServerRole.WebFrontEnd);
		}
		return result;
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation info)
	{
		bool result = true;
		if (info.BackupRestore.Settings is SPRestoreSettings { RestoreConfigurationDatabaseOnly: not false })
		{
			result = base.OnPostRestore(sender, info);
			if (!VerifyRestoreStatus(info))
			{
				throw new SPException("Cannot verify configuration database has been restored succesfully");
			}
		}
		return result;
	}

	internal void AddUpgradeConvertedType(string typeName, Type typeTo)
	{
		typeName = typeName.ToUpper(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(1702441331u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Caching type name [{0}] and it has been renamed to type [{1}] during upgrade.", typeName, typeTo);
		if (m_dictUpgradeConvertedType == null)
		{
			m_dictUpgradeConvertedType = new Dictionary<string, Type>();
		}
		m_dictUpgradeConvertedType[typeName] = typeTo;
	}

	internal Type FindUpgradeConvertedType(string typeName)
	{
		typeName = typeName.ToUpper(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(1702441332u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Searching for any type which type name [{0}] might have been renamed into during upgrade.", typeName);
		if (m_dictUpgradeConvertedType != null && m_dictUpgradeConvertedType.ContainsKey(typeName))
		{
			Type type = m_dictUpgradeConvertedType[typeName];
			ULS.SendTraceTag(1702441333u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Found type [{1}] which type name [{0}] might have been renamed into during upgrade.", typeName, type);
			return type;
		}
		return null;
	}

	internal void ResolveObjectAndClassVersions(SPLog log)
	{
		bool autoResolveMissingTypes = AutoResolveMissingTypes;
		try
		{
			log.DebugTag(2491361u, "Update classes and persisted objects so that the assembly qualified names in the serialized XML are referencing to the latest version found in the farm.");
			AutoResolveMissingTypes = true;
			StringBuilder stringBuilder = new StringBuilder();
			List<Guid> list = new List<Guid>();
			List<Guid> list2 = new List<Guid>();
			List<Guid> list3 = new List<Guid>();
			int num = 0;
			int num2 = 0;
			using (SqlCommand command = new SqlCommand("SELECT Id, FullName FROM Classes"))
			{
				using SqlDataReader sqlDataReader = base.SqlSession.ExecuteReader(command);
				while (sqlDataReader.Read())
				{
					Guid guid = sqlDataReader.GetGuid(0);
					string text = sqlDataReader.GetString(1);
					Type type = SPTypeSerializer.DeserializeType(text, guid, bResolveMissingTypes: true);
					if (type != null)
					{
						if (string.Compare(text, type.AssemblyQualifiedName, StringComparison.Ordinal) != 0)
						{
							log.DebugTag(2491362u, string.Format(CultureInfo.InvariantCulture, "Converting type (id = {0}) from {1} to {2}.", new object[3] { guid, text, type.AssemblyQualifiedName }));
							stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "UPDATE Classes SET FullName = '{0}' WHERE Id = '{1}';", new object[2] { type.AssemblyQualifiedName, guid }));
							list.Add(guid);
							AddUpgradeConvertedType(text, type);
						}
						else
						{
							log.DebugTag(2491363u, string.Format(CultureInfo.InvariantCulture, "Type {0} not changed (id = {1}).", new object[2] { text, guid }));
							list2.Add(guid);
						}
					}
					else
					{
						log.DebugTag(2491392u, string.Format(CultureInfo.InvariantCulture, "Cannot deserialize type {0} (id = {1}).", new object[2] { text, guid }));
						list3.Add(guid);
					}
				}
			}
			SPCredentialManager.FallBackToV3RegKey = true;
			List<SPProcessIdentity> list4 = new List<SPProcessIdentity>();
			List<SPEncryptedString> list5 = new List<SPEncryptedString>();
			log.DebugTag(2491393u, string.Format(CultureInfo.InvariantCulture, "Updating objects table with new type names."));
			using (SqlCommand command2 = new SqlCommand("            \r\n                DECLARE @ObjectLevelTbl TABLE (Id uniqueidentifier PRIMARY KEY, ClassId uniqueidentifier, Level int)\r\n                INSERT INTO @ObjectLevelTbl SELECT Id, ClassId, NULL FROM Objects\r\n\r\n                UPDATE \r\n                    @ObjectLevelTbl \r\n                SET \r\n                    Level=0 \r\n                FROM \r\n                    @ObjectLevelTbl AS O\r\n                LEFT OUTER JOIN\r\n                    Dependencies AS D\r\n                ON\r\n                    O.Id = D.ObjectId\r\n                WHERE\r\n                    D.ObjectId IS NULL\r\n\r\n                DECLARE @Level int\r\n                SET @Level = 0\r\n                WHILE EXISTS(\r\n                    SELECT TOP 1 Id FROM @ObjectLevelTbl WHERE Level IS NULL)\r\n                BEGIN\r\n                    UPDATE\r\n                        @ObjectLevelTbl\r\n                    SET\r\n                        Level = @Level + 1\r\n                    WHERE\r\n                        Id IN (\r\n                            SELECT \r\n                                OL.Id\r\n                            FROM\r\n                                @ObjectLevelTbl AS OL\r\n                            JOIN\r\n                                Dependencies AS D\r\n                            ON\r\n                                OL.Id = D.ObjectId\r\n                            JOIN\r\n                                @ObjectLevelTbl AS OD\r\n                            ON\r\n                                OD.Id = D.DependantId\r\n                            WHERE\r\n                                OD.Level = @Level\r\n                            )\r\n                    SET @Level = @Level + 1\r\n                END                \r\n                SELECT Id, ClassId FROM @ObjectLevelTbl ORDER BY Level DESC\r\n                "))
			{
				using SqlDataReader sqlDataReader2 = base.SqlSession.ExecuteReader(command2);
				while (sqlDataReader2.Read())
				{
					Guid guid2 = sqlDataReader2.GetGuid(0);
					Guid guid3 = sqlDataReader2.GetGuid(1);
					if (list.Contains(guid3))
					{
						num++;
						log.DebugTag(2491394u, string.Format(CultureInfo.InvariantCulture, "Retrieving and updating object {0} because its class id {1} is also being updated.", new object[2] { guid2, guid3 }));
						SPPersistedObject sPPersistedObject = GetObject(guid2);
						if (sPPersistedObject == null)
						{
							if (guid3 != new Guid("49CD1407-C4CD-44a0-8E45-3E355107F9C9"))
							{
								log.WarningTag(2491395u, string.Format(CultureInfo.InvariantCulture, "Object with Id {0} and class id {1} could not be deserialized. Most likely its type is no longer a sub class of SPPersistedObject.", new object[2] { guid2, guid3 }));
							}
							continue;
						}
						if (sPPersistedObject is SPTimerService)
						{
							sPPersistedObject.Name = SPConstants.TimerServiceName;
						}
						else if (sPPersistedObject is SPAdministrationService)
						{
							sPPersistedObject.Name = SPConstants.AdminServiceName;
						}
						else if (sPPersistedObject is SPWriterService)
						{
							sPPersistedObject.Name = SPConstants.VssWriterServiceName;
						}
						SPProcessIdentity sPProcessIdentity = sPPersistedObject as SPProcessIdentity;
						if (null != sPProcessIdentity)
						{
							SPPersistedObject sPPersistedObject2 = null;
							try
							{
								sPPersistedObject2 = sPProcessIdentity.Parent;
							}
							catch (InvalidOperationException)
							{
							}
							if (sPPersistedObject2 != null)
							{
								list4.Add(sPProcessIdentity);
								continue;
							}
							log.DebugTag(2491396u, string.Format(CultureInfo.InvariantCulture, "SPProcessIdentity object {0} is not updated because its parent's type cannot be resolved yet.", new object[2] { guid2, guid3 }));
						}
						else if (!(sPPersistedObject is SPConfigurationDatabase))
						{
							SPEncryptedString sPEncryptedString = sPPersistedObject as SPEncryptedString;
							if (null != sPEncryptedString)
							{
								list5.Add(sPEncryptedString);
							}
							else
							{
								sPPersistedObject.BaseUpdate();
							}
						}
					}
					else
					{
						num2++;
						log.DebugTag(2491397u, string.Format(CultureInfo.InvariantCulture, "Object {0} is not updated because its class id {1} is not being updated either.", new object[2] { guid2, guid3 }));
					}
				}
			}
			log.DebugTag(2491398u, string.Format(CultureInfo.InvariantCulture, "[{0}] objects are updated, and [{1}] objects are skipped.", new object[2] { num, num2 }));
			log.DebugTag(2491399u, string.Format(CultureInfo.InvariantCulture, "[{0}] SPProcessIdentify objects needs to be updated.", new object[1] { list4.Count }));
			foreach (SPEncryptedString item in list5)
			{
				item.UpgradeToV4Encryption();
				item.BaseUpdate();
			}
			foreach (SPProcessIdentity item2 in list4)
			{
				log.DebugTag(2491400u, string.Format(CultureInfo.InvariantCulture, "Upgrading SPProcessIdentity Object id = [{0}]", new object[1] { item2.Id }));
				item2.UpgradeToV4ManagedAccount();
				item2.BaseUpdate();
			}
			if (list.Count > 0)
			{
				using (SqlCommand command3 = new SqlCommand(stringBuilder.ToString()))
				{
					log.DebugTag(2491401u, string.Format(CultureInfo.InvariantCulture, "Updating Classes table with {0} new type names.", new object[1] { list.Count }));
					base.SqlSession.ExecuteNonQuery(command3);
					return;
				}
			}
		}
		finally
		{
			SPCredentialManager.FallBackToV3RegKey = false;
			AutoResolveMissingTypes = autoResolveMissingTypes;
		}
	}

	SPPersistedObject ISPPersistedStoreProvider.GetParent(SPPersistedObject persistedObject)
	{
		SPPersistedObject sPPersistedObject = GetObject(persistedObject.ParentId);
		if (sPPersistedObject == null && persistedObject.GetType() != typeof(SPFarm))
		{
			throw new InvalidOperationException();
		}
		return sPPersistedObject;
	}

	SPPersistedObject ISPPersistedStoreProvider.GetObject(Guid id)
	{
		return GetObject(id);
	}

	SPPersistedObject ISPPersistedStoreProvider.GetObject(string name, Guid parentId, Type type)
	{
		return GetObject(name, parentId, type);
	}

	long ISPPersistedStoreProvider.PutObject(SPPersistedObject persistedObject, bool ensure)
	{
		return PutObject(persistedObject, ensure);
	}

	object ISPPersistedStoreProvider.CloneObject(SPPersistedObject persistedObject)
	{
		string text = persistedObject.Id.ToString();
		ULS.SendTraceTag(9319323u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "Cloning object {0}", text);
		SPPersistedObject sPPersistedObject = GetObject(persistedObject.Id, checkInMemoryCache: false, checkFileSystemCache: true);
		if (sPPersistedObject == null)
		{
			ULS.SendTraceTag(9319324u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Monitorable, "CloneObject returned null for object {0}", text);
			int num = 1;
			while (num <= 3)
			{
				Thread.Sleep(SPServer.GetDelay(num));
				num++;
				sPPersistedObject = GetObject(persistedObject.Id, checkInMemoryCache: false, checkFileSystemCache: true);
				if (sPPersistedObject != null)
				{
					ULS.SendTraceTag(9319325u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Medium, "CloneObject returned a good result after {0} tries", num);
					return sPPersistedObject;
				}
			}
		}
		return sPPersistedObject;
	}

	void ISPPersistedStoreProvider.DeleteObject(SPPersistedObject persistedObject)
	{
		DeleteObject(persistedObject);
	}

	void ISPPersistedStoreProvider.InvalidateCache(SPPersistedObject persistedObject)
	{
		InvalidateNameCache(persistedObject);
		InvalidateCache(persistedObject.Id);
		SPPersistedObjectCollectionCache.InvalidateCache(persistedObject, updateFileCache: false);
	}

	void ISPPersistedStoreProvider.InvalidateCollectionCache(Guid objectId, Type objectType, SPPersistedObjectChangeEvent changeType)
	{
		SPPersistedObjectCollectionCache.InvalidateCache(this, objectId, objectType, changeType, updateFileCache: true);
	}

	ICollection<Guid> ISPPersistedStoreProvider.GetBackingList<U>(SPPersistedObjectCollection<U> persistedCollection)
	{
		return SPPersistedObjectCollectionCache.Get(persistedCollection);
	}

	bool ISPPersistedStoreProvider.DoesCurrentUserHaveWritePermission(SPPersistedObject persistedObject)
	{
		if (!SPSecurity.AdministrationAllowedInCurrentProcess)
		{
			return false;
		}
		SPFarm sPFarm = ((persistedObject is SPFarm) ? (persistedObject as SPFarm) : Farm);
		if (!(null == sPFarm))
		{
			return sPFarm.CurrentUserIsAdministrator();
		}
		return SPFarm.CurrentUserIsBoxAdministrator();
	}

	internal void SetSourceSiteId(Guid siteId, Guid sourceSiteId)
	{
		SetSourceSiteId(siteId, sourceSiteId, null);
	}

	internal void SetSourceSiteId(Guid siteId, Guid sourceSiteId, SPDatabase sitemapProviderDb)
	{
		if (GetSiteLookupProvider(sitemapProviderDb) is ISPSiteLookupProviderEvalSites iSPSiteLookupProviderEvalSites)
		{
			iSPSiteLookupProviderEvalSites.SetSourceSiteId(siteId, sourceSiteId);
			return;
		}
		throw new NotSupportedException(string.Format(CultureInfo.InvariantCulture, "SiteLookupProvider [{0}] does not implement ISPSiteLookupProvider interface", new object[1] { SiteLookupProvider.GetType().Name }));
	}

	public ArrayList LookupEvalSites(SPWebApplication application, Guid siteSubscriptionId)
	{
		if (SiteLookupProvider is ISPSiteLookupProviderEvalSites iSPSiteLookupProviderEvalSites)
		{
			return iSPSiteLookupProviderEvalSites.LookupEvalSites(application, siteSubscriptionId);
		}
		throw new NotSupportedException(string.Format(CultureInfo.InvariantCulture, "SiteLookupProvider [{0}] does not implement ISPSiteLookupProviderEvalSites interface", new object[1] { SiteLookupProvider.GetType().Name }));
	}
}
