using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.DistributedCaching.Utilities;

[Guid("BA2AA1D3-52C9-4D7B-88A7-B40C62281E8E")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDistributedCacheClusterInfoManager : SPPersistedObject, IDisposable
{
	internal const int FeedCacheClientTimeout = 3000;

	internal const string _lookupKey = "ObjSPDistributedCacheClusterManagerKey";

	private SPDistributedCacheClusterInfoCollection _cacheClustersInfo;

	[Persisted]
	private ConcurrentDictionary<SPDistributedCacheContainerType, SPDistributedCacheClientConfigurationSettings> _dataCacheFactorySettings = new ConcurrentDictionary<SPDistributedCacheContainerType, SPDistributedCacheClientConfigurationSettings>();

	public static SPDistributedCacheClusterInfoManager Local
	{
		get
		{
			SPFarm local = SPFarm.Local;
			if (null == local)
			{
				throw new InvalidOperationException(SPResource.GetString(CultureInfo.InvariantCulture, "NoFarmObject"));
			}
			SPDistributedCacheClusterInfoManager sPDistributedCacheClusterInfoManager = local.GetObject("ObjSPDistributedCacheClusterManagerKey", local.Id, typeof(SPDistributedCacheClusterInfoManager)) as SPDistributedCacheClusterInfoManager;
			if (null == sPDistributedCacheClusterInfoManager)
			{
				sPDistributedCacheClusterInfoManager = new SPDistributedCacheClusterInfoManager(local);
				sPDistributedCacheClusterInfoManager.Update();
			}
			return sPDistributedCacheClusterInfoManager;
		}
	}

	internal List<SPDistributedCacheClientConfigurationSettings> DataCacheFactorySettings => new List<SPDistributedCacheClientConfigurationSettings>(_dataCacheFactorySettings.Values);

	internal SPDistributedCacheClusterInfoCollection CacheClusterInfoCollection
	{
		get
		{
			if (_cacheClustersInfo == null)
			{
				ULS.SendTraceTag(1951629u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.VerboseEx, "Creating new SPDistributedCacheClusterInfoCollection");
				_cacheClustersInfo = new SPDistributedCacheClusterInfoCollection(this);
			}
			return _cacheClustersInfo;
		}
		set
		{
			_cacheClustersInfo = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SPDistributedCacheClusterInfoManager()
	{
	}

	public SPDistributedCacheClusterInfoManager(SPFarm parent)
		: base("ObjSPDistributedCacheClusterManagerKey", parent)
	{
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedAccessCache, new SPDistributedCacheClientConfigurationSettings());
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedBouncerCache, new SPDistributedCacheClientConfigurationSettings());
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedFileLockThrottlerCache, new SPDistributedCacheClientConfigurationSettings());
		SPDistributedCacheClientConfigurationSettings value = new SPDistributedCacheClientConfigurationSettings
		{
			RequestTimeout = TimeSpan.FromMilliseconds(500.0),
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(20.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedLogonTokenCache, value);
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedSearchCache, new SPDistributedCacheClientConfigurationSettings());
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedSecurityTrimmingCache, new SPDistributedCacheClientConfigurationSettings());
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedServerToAppServerAccessTokenCache, new SPDistributedCacheClientConfigurationSettings());
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedDefaultCache, new SPDistributedCacheClientConfigurationSettings());
		SPDistributedCacheClientConfigurationSettings value2 = new SPDistributedCacheClientConfigurationSettings
		{
			RequestTimeout = TimeSpan.FromMilliseconds(3000.0),
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(3000.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedActivityFeedCache, value2);
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedActivityFeedLMTCache, value2);
		SPDistributedCacheClientConfigurationSettings value3 = new SPDistributedCacheClientConfigurationSettings
		{
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(20.0),
			RequestTimeout = TimeSpan.FromMilliseconds(20.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedViewStateCache, value3);
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedSharedWithUserCache, new SPDistributedCacheClientConfigurationSettings());
		SPDistributedCacheClientConfigurationSettings value4 = new SPDistributedCacheClientConfigurationSettings
		{
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(100.0),
			RequestTimeout = TimeSpan.FromMilliseconds(500.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedUnifiedGroupsCache, value4);
		SPDistributedCacheClientConfigurationSettings value5 = new SPDistributedCacheClientConfigurationSettings
		{
			RequestTimeout = TimeSpan.FromMilliseconds(500.0),
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(20.0),
			ChannelInitializationTimeout = TimeSpan.FromMilliseconds(20.0),
			ReceiveTimeout = TimeSpan.FromMilliseconds(60000.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedResourceTallyCache, value5);
		SPDistributedCacheClientConfigurationSettings value6 = new SPDistributedCacheClientConfigurationSettings
		{
			RequestTimeout = TimeSpan.FromMilliseconds(500.0),
			ChannelOpenTimeOut = TimeSpan.FromMilliseconds(20.0),
			ChannelInitializationTimeout = TimeSpan.FromMilliseconds(20.0),
			ReceiveTimeout = TimeSpan.FromMilliseconds(60000.0)
		};
		_dataCacheFactorySettings.TryAdd(SPDistributedCacheContainerType.DistributedHealthScoreCache, value6);
	}

	public SPDistributedCacheClientConfigurationSettings GetSPDistributedCacheClientConfigurationSettings(SPDistributedCacheContainerType type)
	{
		return _dataCacheFactorySettings[type];
	}

	internal void UpdateSPDistributedCacheClusterInfo(SPDistributedCacheClusterInfo cacheClusterInfo)
	{
		CacheClusterInfoCollection.Ensure(cacheClusterInfo);
	}

	public SPDistributedCacheClusterInfo GetSPDistributedCacheClusterInfo(string clusterName)
	{
		return CacheClusterInfoCollection[clusterName];
	}

	internal bool IsSPDistributedCacheClusterInitialized(SPDistributedCacheClusterConfigStorageLocation clusterConfigStorageLocation)
	{
		try
		{
			return SPDistributedCacheClusterConfigHelper.IsCacheClusterInitialized(clusterConfigStorageLocation);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83339u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected Error occurred in IsSPDistributedCacheClusterInitialized - Exception {0}.", ex.ToString());
			throw;
		}
	}

	internal void EnsureSPDistributedCacheClusterInfo(string clusterName, SqlConnectionStringBuilder spconfigDBConnectionString, string provider)
	{
		try
		{
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(spconfigDBConnectionString.ToString());
			SPDistributedCacheClusterConfigHelper.EnsureCustomProviderSettingsToRegistry();
			SPDistributedCacheClusterConfigHelper.UpdateRegistryKeyPermissions();
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = CacheClusterInfoCollection[clusterName];
			if (sPDistributedCacheClusterInfo == null)
			{
				SPDistributedCacheClusterConfigStorageLocation cacheConfigStorageLocation = new SPDistributedCacheClusterConfigStorageLocation(provider, sqlConnectionStringBuilder.ToString());
				sPDistributedCacheClusterInfo = new SPDistributedCacheClusterInfo(clusterName, cacheConfigStorageLocation, "medium", this);
				CacheClusterInfoCollection.Add(sPDistributedCacheClusterInfo);
				EnsureSPDistributedCacheCryptoInfo(sPDistributedCacheClusterInfo);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(83340u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected Error occurred in EnsureSPDistributedCacheClusterInfo - Exception {0}.", ex.ToString());
			throw;
		}
	}

	internal void EnsureSPDistributedCacheClusterInfoInConfigDB(string clusterName, string spconfigDBConnectionString, string provider)
	{
		try
		{
			SPDistributedCacheClusterConfigHelper.EnsureCustomProviderSettingsToRegistry();
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = CacheClusterInfoCollection[clusterName];
			if (sPDistributedCacheClusterInfo == null)
			{
				SPDistributedCacheClusterConfigStorageLocation cacheConfigStorageLocation = new SPDistributedCacheClusterConfigStorageLocation(provider, spconfigDBConnectionString.ToString());
				sPDistributedCacheClusterInfo = new SPDistributedCacheClusterInfo(clusterName, cacheConfigStorageLocation, "medium", this);
				CacheClusterInfoCollection.Add(sPDistributedCacheClusterInfo);
				EnsureSPDistributedCacheCryptoInfo(sPDistributedCacheClusterInfo);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1442076u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected Error occurred in EnsureSPDistributedCacheClusterInfo - Exception {0}.", ex.ToString());
			throw;
		}
	}

	internal void EnsureSPDistributedCacheCryptoInfo(SPDistributedCacheClusterInfo cacheClusterInfo)
	{
		try
		{
			SPDistributedCacheCryptoInfo sPDistributedCacheCryptoInfo = SPDistributedCacheCryptoInfo.Get(cacheClusterInfo);
			if (sPDistributedCacheCryptoInfo != null)
			{
				ULS.SendTraceTag(6410769u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.High, "Successfully created SPDistributedCacheCryptoInfo");
			}
			else
			{
				ULS.SendTraceTag(6410770u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.High, "Could not create SPDistributedCacheCryptoInfo");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6410771u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected Error occurred in EnsureSPDistributedCacheCryptoInfo - Exception {0}.", ex.ToString());
			throw;
		}
	}

	public void Dispose()
	{
	}
}
