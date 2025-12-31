using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;

namespace Microsoft.SharePoint.BusinessData.SharedService;

internal class BdcServiceApplicationProxyState
{
	private const int EstimatedTenantCount = 100;

	private BdcServiceApplicationProxy bdcServiceApplicationProxy;

	internal CacheInvalidationStateTracker cacheInvalidationStateTracker;

	private ReaderWriterLock rwLock = new ReaderWriterLock();

	private int LockTimeout = 100000;

	private IDictionary<Guid, Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog>> catalogsByPartitionId = new Dictionary<Guid, Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog>>(100);

	public BdcServiceApplicationProxyState(BdcServiceApplicationProxy app)
	{
		bdcServiceApplicationProxy = app;
	}

	public void RemoveCatalogPair(Guid partitionId)
	{
		rwLock.AcquireWriterLock(LockTimeout);
		try
		{
			if (catalogsByPartitionId.ContainsKey(partitionId))
			{
				catalogsByPartitionId.Remove(partitionId);
			}
		}
		finally
		{
			rwLock.ReleaseWriterLock();
		}
	}

	public bool DoesCatalogPairExist(Guid partitionId)
	{
		rwLock.AcquireReaderLock(LockTimeout);
		try
		{
			return catalogsByPartitionId.ContainsKey(partitionId);
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}

	public Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog> GetCatalogPair(Guid partitionId)
	{
		rwLock.AcquireReaderLock(LockTimeout);
		try
		{
			Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog> value = default(Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog>);
			catalogsByPartitionId.TryGetValue(partitionId, out value);
			if (value == default(Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog>))
			{
				AdministrationMetadataCatalog t = bdcServiceApplicationProxy.CreateAdminCatalogWithoutCanary(partitionId);
				DatabaseBackedMetadataCatalog t2 = new DatabaseBackedMetadataCatalog(partitionId, bdcServiceApplicationProxy);
				value = new Pair<DatabaseBackedMetadataCatalog, AdministrationMetadataCatalog>(t2, t);
				LockCookie lockCookie = rwLock.UpgradeToWriterLock(LockTimeout);
				try
				{
					catalogsByPartitionId[partitionId] = value;
				}
				finally
				{
					rwLock.DowngradeFromWriterLock(ref lockCookie);
				}
				if (cacheInvalidationStateTracker == null)
				{
					cacheInvalidationStateTracker = new CacheInvalidationStateTracker(bdcServiceApplicationProxy);
				}
			}
			return value;
		}
		finally
		{
			rwLock.ReleaseReaderLock();
		}
	}
}
