using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.ApplicationServer.Caching;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.DistributedCaching.Utilities;

namespace Microsoft.Office.Server.DistributedCaching;

internal sealed class SPDistributedCachePointerWrapper : IDisposable
{
	private DataCacheFactory _dcf;

	private DataCache _dc;

	private SPDistributedCacheContainerType _containerType;

	private SPDistributedCacheClientConfigurationSettings _settings;

	internal DataCache DataCachePointer => _dc;

	internal SPDistributedCacheClientConfigurationSettings CacheClientSettings => _settings;

	internal SPDistributedCachePointerWrapper(SPDistributedCacheContainerType containerType)
	{
		_containerType = containerType;
		InitializeDataCacheFactory();
	}

	private void InitializeDataCacheFactory()
	{
		try
		{
			using (Microsoft.Office.Server.Security.SecurityContext.RevertToSelf())
			{
				SPDistributedCacheClusterInfoManager local = SPDistributedCacheClusterInfoManager.Local;
				if (local == null)
				{
					ULS.SendTraceTag(1951630u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "SPDistributedCachePointerWrapper::InitializeDataCacheFactory - SPDistributedCacheClusterInfoManager is null.");
					throw new InvalidOperationException("SPDistributedCachePointerWrapper::InitializeDataCacheFactory - SPDistributedCacheClusterInfoManager is null.");
				}
				SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = local.GetSPDistributedCacheClusterInfo(SPDistributedCacheClusterConfigHelper.SPDistributedCacheClusterName);
				if (sPDistributedCacheClusterInfo == null)
				{
					ULS.SendTraceTag(1951631u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "SPDistributedCacheClientFactory::InitializeDataCacheFactory - SPDistributedCacheClusterInfo is null.");
					throw new InvalidOperationException("SPDistributedCachePointerWrapper::InitializeDataCacheFactory - SPDistributedCacheClusterInfo is null.");
				}
				_settings = local.GetSPDistributedCacheClientConfigurationSettings(_containerType);
				SPDistributedCacheHostInfoCollection cacheHostsInfoCollection = sPDistributedCacheClusterInfo.CacheHostsInfoCollection;
				if (cacheHostsInfoCollection == null || cacheHostsInfoCollection.Count == 0)
				{
					ULS.SendTraceTag(1951632u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "SPDistributedCachePointerWrapper::InitializeDataCacheFactory - No cache hosts are present in the farm.");
					throw new InvalidOperationException("SPDistributedCachePointerWrapper::InitializeDataCacheFactory - No cache hosts present in the farm.");
				}
				List<DataCacheServerEndpoint> list = new List<DataCacheServerEndpoint>();
				foreach (SPDistributedCacheHostInfo item in cacheHostsInfoCollection)
				{
					ULS.SendTraceTag(1951633u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "cache host Name: '{0}' Running status '{1}'", item.HostName, item.CacheHostStatus);
					if (item.CacheHostStatus == SPDistributedCacheHostStatus.UP)
					{
						list.Add(new DataCacheServerEndpoint(item.HostName, item.CachePort));
						ULS.SendTraceTag(554434u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheClient is currently using cache host '{0}'", item.HostName);
					}
				}
				if (list.Count == 0)
				{
					ULS.SendTraceTag(7905424u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "SPDistributedCachePointerWrapper::InitializeDataCacheFactory - No cache hosts are present or running in the farm.");
					throw new InvalidOperationException("SPDistributedCachePointerWrapper::InitializeDataCacheFactory - No cache hosts are present or running in the farm.");
				}
				DataCacheFactoryConfiguration dataCacheFactoryConfiguration = new DataCacheFactoryConfiguration();
				if (SPServer.LocalServerRole == SPServerRole.SingleServer)
				{
					ULS.SendTraceTag(7905425u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
					dataCacheFactoryConfiguration.DataCacheServiceAccountType = DataCacheServiceAccountType.SystemAccount;
				}
				else
				{
					dataCacheFactoryConfiguration.DataCacheServiceAccountType = DataCacheServiceAccountType.DomainAccount;
				}
				dataCacheFactoryConfiguration.Servers = list;
				dataCacheFactoryConfiguration.ChannelOpenTimeout = _settings.ChannelOpenTimeOut;
				ULS.SendTraceTag(1951634u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheClient ChannelOpenTimeout '{0}'.", dataCacheFactoryConfiguration.ChannelOpenTimeout);
				dataCacheFactoryConfiguration.RequestTimeout = _settings.RequestTimeout;
				ULS.SendTraceTag(1951635u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheClient RequestTimeout '{0}'.", dataCacheFactoryConfiguration.RequestTimeout);
				dataCacheFactoryConfiguration.MaxConnectionsToServer = _settings.MaxConnectionsToServer;
				ULS.SendTraceTag(1951636u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheClient MaxConnectionsToServer '{0}'.", dataCacheFactoryConfiguration.MaxConnectionsToServer);
				dataCacheFactoryConfiguration.TransportProperties.ChannelInitializationTimeout = _settings.ChannelInitializationTimeout;
				dataCacheFactoryConfiguration.TransportProperties.ConnectionBufferSize = _settings.ConnectionBufferSize;
				dataCacheFactoryConfiguration.TransportProperties.MaxBufferPoolSize = _settings.MaxBufferPoolSize;
				dataCacheFactoryConfiguration.TransportProperties.MaxBufferSize = _settings.MaxBufferSize;
				dataCacheFactoryConfiguration.TransportProperties.MaxOutputDelay = _settings.MaxOutputDelay;
				dataCacheFactoryConfiguration.TransportProperties.ReceiveTimeout = _settings.ReceiveTimeout;
				ULS.SendTraceTag(1951637u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "DistributedCacheClient TransportProperties- ChannelInitializationTimeout '{0}', ConnectionBufferSize '{1}', \r\n                                MaxBufferPoolSize '{2}', MaxBufferSize '{3}', MaxOutputDelay '{4}',ReceiveTimeout '{5}'.", dataCacheFactoryConfiguration.TransportProperties.ChannelInitializationTimeout, dataCacheFactoryConfiguration.TransportProperties.ConnectionBufferSize, dataCacheFactoryConfiguration.TransportProperties.MaxBufferPoolSize, dataCacheFactoryConfiguration.TransportProperties.MaxBufferSize, dataCacheFactoryConfiguration.TransportProperties.MaxOutputDelay, dataCacheFactoryConfiguration.TransportProperties.ReceiveTimeout);
				ULS.SendTraceTag(7905426u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "IsDataCacheSecurityEnabled '{0}'.", sPDistributedCacheClusterInfo.IsDataCacheSecurityEnabled);
				DataCacheSecurity securityProperties = new DataCacheSecurity(sPDistributedCacheClusterInfo.IsDataCacheSecurityEnabled ? DataCacheSecurityMode.Transport : DataCacheSecurityMode.None, sPDistributedCacheClusterInfo.IsDataCacheSecurityEnabled ? DataCacheProtectionLevel.EncryptAndSign : DataCacheProtectionLevel.None);
				dataCacheFactoryConfiguration.SecurityProperties = securityProperties;
				dataCacheFactoryConfiguration.LocalCacheProperties = new DataCacheLocalCacheProperties();
				dataCacheFactoryConfiguration.NotificationProperties = new DataCacheNotificationProperties(10000L, TimeSpan.FromSeconds(5.0));
				_dcf = new DataCacheFactory(dataCacheFactoryConfiguration);
				_dc = _dcf.GetCache(string.Format(CultureInfo.InvariantCulture, "{0}_{1}", new object[2]
				{
					_containerType.ToString(),
					SPFarm.Local.Id.ToString()
				}));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1951638u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "Unexpected Exception in SPDistributedCachePointerWrapper::InitializeDataCacheFactory for usage '{0}' - Exception '{1}'.", _containerType, ex.ToString());
			throw;
		}
	}

	private void Dispose(bool disposing)
	{
		if (disposing)
		{
			_dcf.Dispose();
			_dcf = null;
		}
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}
}
