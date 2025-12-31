using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint.DistributedCaching.Utilities;

[Guid("30EFB1A4-9647-48FE-B47F-FA74ECF48B05")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDistributedCacheServiceInstance : SPWindowsServiceInstance
{
	[Persisted]
	private string m_HostName;

	[Persisted]
	private uint _previousTotalEvictedObjects;

	internal string HostName => m_HostName;

	public override string TypeName => SPResource.GetString("DistributedCacheServiceInstanceTypeName");

	public override string DisplayName => SPResource.GetString("DistributedCacheServiceInstanceDisplayName");

	public override string Description => SPResource.GetString("DistributedCacheServiceInstanceDescription");

	internal uint PreviousTotalEvictedObjects
	{
		get
		{
			return _previousTotalEvictedObjects;
		}
		set
		{
			_previousTotalEvictedObjects = value;
		}
	}

	public SPDistributedCacheServiceInstance()
	{
	}

	public SPDistributedCacheServiceInstance(string hostName, string name, SPServer server, SPDistributedCacheService service)
		: base(name, server, service)
	{
		m_HostName = hostName;
	}

	private bool ShouldStopSPDistributedCacheService(SPDistributedCacheClusterInfo cacheClusterInfo)
	{
		SPDistributedCacheClusterConfigStorageLocation cacheConfigStorageLocation = cacheClusterInfo.CacheConfigStorageLocation;
		int countOfRunningCacheHosts = SPVelocityPowerShellWrapper.GetCountOfRunningCacheHosts(cacheConfigStorageLocation.Provider, cacheConfigStorageLocation.ConnectionString);
		if (cacheClusterInfo.HAEnabled)
		{
			if (countOfRunningCacheHosts > 3)
			{
				return true;
			}
			return false;
		}
		if (countOfRunningCacheHosts > 1)
		{
			return true;
		}
		return false;
	}

	internal void EnsureCacheHost()
	{
		SPDistributedCacheService sPDistributedCacheService = (SPDistributedCacheService)base.Service;
		if (sPDistributedCacheService != null)
		{
			sPDistributedCacheService.EnsureSPDistributedCacheHost();
		}
		else
		{
			ULS.SendTraceTag(263000u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred in SPDistributedCacheServiceInstance::EnsureCacheHost. SPDistributedCacheService is null");
		}
	}

	internal void RemoveSPDistributedCacheHost(bool bForce)
	{
		ULS.SendTraceTag(528738u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.High, "Removing sharepoint distributed cache host instance '{0}'.", m_HostName);
		try
		{
			SPDistributedCacheService sPDistributedCacheService = (SPDistributedCacheService)base.Service;
			SPDistributedCacheClusterInfoManager sPDistributedCacheClusterInfoManager = sPDistributedCacheService.SPDistributedCacheClusterInfoManager;
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = sPDistributedCacheClusterInfoManager.GetSPDistributedCacheClusterInfo(SPDistributedCacheClusterConfigHelper.SPDistributedCacheClusterName);
			if (sPDistributedCacheClusterInfo != null)
			{
				bool bRemoveLocalServer = false;
				if (string.Equals(SPServer.Local.Name, m_HostName, StringComparison.OrdinalIgnoreCase))
				{
					bRemoveLocalServer = true;
				}
				sPDistributedCacheClusterInfo.RemoveSPDistributedCacheHost(m_HostName, bForce, bRemoveLocalServer);
				ULS.SendTraceTag(528739u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.High, "Successfully Removed sharepoint distributed cache host instance'{0}'.", m_HostName);
			}
			else
			{
				ULS.SendTraceTag(528768u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred while removing a sharepoint distributed cache host instance. cacheClusterInfo is Null");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(528769u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred while removing a sharepoint distributed cache host instance '{0}' , Exception '{1}'", m_HostName, ex.ToString());
		}
	}

	internal void SetCredentials()
	{
		(base.Service as SPWindowsService).ProcessIdentity.Provision();
	}

	internal static bool ShouldRegisterAsDistributedCacheHost(bool skipRegisterAsDistributedCacheHost, SPServerRole? serverRole)
	{
		if (SPServerRoleManager.IsMinRoleFeatureEnabled())
		{
			if (serverRole == SPServerRole.DistributedCache || serverRole == SPServerRole.SingleServerFarm)
			{
				return true;
			}
			if (serverRole == SPServerRole.Custom || !serverRole.HasValue)
			{
				return !skipRegisterAsDistributedCacheHost;
			}
			return false;
		}
		return !skipRegisterAsDistributedCacheHost;
	}

	public override void Provision()
	{
		try
		{
			ULS.SendTraceTag(263001u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Start Provisioning SPDistributedCacheServiceInstance...");
			SPDistributedCacheService sPDistributedCacheService = (SPDistributedCacheService)base.Service;
			if (sPDistributedCacheService == null)
			{
				ULS.SendTraceTag(262991u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred in SPDistributedCacheServiceInstance::Provision. SPDistributedCacheService is null.");
			}
			SPDistributedCacheClusterInfoManager local = SPDistributedCacheClusterInfoManager.Local;
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = local.GetSPDistributedCacheClusterInfo(SPDistributedCacheClusterConfigHelper.SPDistributedCacheClusterName);
			SPDistributedCacheHostInfo sPDistributedCacheHostInfo = sPDistributedCacheClusterInfo.GetSPDistributedCacheHostInfo(m_HostName);
			if (sPDistributedCacheHostInfo == null)
			{
				ULS.SendTraceTag(1442128u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred in SPDistributedCacheServiceInstance::Provision. cacheHostInfo is null for host '{0}'.", m_HostName);
				throw new InvalidOperationException("cacheHostInfo is null");
			}
			if (sPDistributedCacheHostInfo.CacheHostStatus == SPDistributedCacheHostStatus.UP)
			{
				return;
			}
			if (!SPKernel32.TotalAvailablePhysicalMemory(out var availableRam))
			{
				ULS.SendTraceTag(1442129u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred SPDistributedCacheServiceInstance::Provision() ,The system doesn't have enough available memory");
			}
			else
			{
				SPWindowsServiceInstance.Enable(SPConstants.CacheServiceName, autoStart: true);
				availableRam /= 1048576;
				if (availableRam <= sPDistributedCacheHostInfo.CacheSizeInMB + 100)
				{
					ULS.SendTraceTag(1442130u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred SPDistributedCacheServiceInstance::Provision() Available memory is '{0}' MB, needed memory'{1}' MB", availableRam, sPDistributedCacheHostInfo.CacheSizeInMB + 100);
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "A failure occurred SPDistributedCacheServiceInstance::Provision() Available memory is '{0}' MB, needed memory'{1}' MB", new object[2]
					{
						availableRam,
						sPDistributedCacheHostInfo.CacheSizeInMB + 100
					}));
				}
				base.Provision();
				sPDistributedCacheHostInfo.CacheHostStatus = SPDistributedCacheHostStatus.UP;
				sPDistributedCacheHostInfo.Update();
			}
			ULS.SendTraceTag(263002u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "End Provisioning SPDistributedCacheServiceInstance...");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1094981u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred SPDistributedCacheServiceInstance::Provision() , Exception '{0}'", ex.ToString());
			throw;
		}
	}

	public override void Unprovision()
	{
		try
		{
			ULS.SendTraceTag(263003u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Start UnProvisioning SPDistributedCacheServiceInstance...");
			UnProvisionInternal(isGraceFulShutDown: false);
			ULS.SendTraceTag(263004u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "End UnProvisioning SPDistributedCacheServiceInstance...");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1094982u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred SPDistributedCacheServiceInstance::UnProvision() , Exception '{0}'", ex.ToString());
			throw;
		}
	}

	internal void UnProvisionInternal(bool isGraceFulShutDown)
	{
		try
		{
			ULS.SendTraceTag(2376594u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "Start SPDistributedCacheServiceInstance UnprovisionInternal... isGraceFulShutDown '{0}'", isGraceFulShutDown);
			SPDistributedCacheService sPDistributedCacheService = (SPDistributedCacheService)base.Service;
			if (sPDistributedCacheService == null)
			{
				ULS.SendTraceTag(2376595u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred in SPDistributedCacheServiceInstance::UnprovisionInternal. SPDistributedCacheService is null.");
				throw new InvalidOperationException("SPDistributedCacheService is null");
			}
			SPDistributedCacheClusterInfoManager local = SPDistributedCacheClusterInfoManager.Local;
			SPDistributedCacheClusterInfo sPDistributedCacheClusterInfo = local.GetSPDistributedCacheClusterInfo(SPDistributedCacheClusterConfigHelper.SPDistributedCacheClusterName);
			SPDistributedCacheHostInfo sPDistributedCacheHostInfo = sPDistributedCacheClusterInfo.GetSPDistributedCacheHostInfo(m_HostName);
			if (sPDistributedCacheHostInfo == null)
			{
				ULS.SendTraceTag(2376596u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred in SPDistributedCacheServiceInstance::UnprovisionInternal. cacheHostInfo is null for host '{0}'.", m_HostName);
				throw new InvalidOperationException("cacheHostInfo is null");
			}
			if (sPDistributedCacheHostInfo.CacheHostStatus == SPDistributedCacheHostStatus.DOWN)
			{
				return;
			}
			if (isGraceFulShutDown)
			{
				if (!SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
				{
					throw new SPException("This operation requires machine Administrator permissions on the server.");
				}
				SPVelocityPowerShellWrapper.StopCacheHost(sPDistributedCacheClusterInfo.CacheConfigStorageLocation.Provider, sPDistributedCacheClusterInfo.CacheConfigStorageLocation.ConnectionString, sPDistributedCacheHostInfo.HostName, sPDistributedCacheHostInfo.CachePort);
				ULS.SendTraceTag(2376597u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "SPDistributedCacheServiceInstance::UnprovisionInternal() is doing Graceful shutdown.");
			}
			else
			{
				Stop();
				ULS.SendTraceTag(2376598u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "SPDistributedCacheServiceInstance::UnprovisionInternal() is doing NON Graceful shutdown...");
			}
			base.Unprovision();
			sPDistributedCacheHostInfo.CacheHostStatus = SPDistributedCacheHostStatus.DOWN;
			sPDistributedCacheHostInfo.Update();
			ULS.SendTraceTag(2376599u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Verbose, "End SPDistributedCacheServiceInstance::UnprovisionInternal()... isGraceFulShutDown '{0}'", isGraceFulShutDown);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2376600u, ULSCat.msoulscat_WSS_DistributedCache, ULSTraceLevel.Unexpected, "A failure occurred SPDistributedCacheServiceInstance::UnprovisionInternal()... isGraceFulShutDown '{0}' , isGraceFulShutDown, Exception '{1}'", isGraceFulShutDown, ex.ToString());
			throw;
		}
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.DistributedCache == serverRole;
		}
		return true;
	}
}
