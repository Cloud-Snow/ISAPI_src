using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

internal abstract class TaxonomyDatabaseMapperBase
{
	private ITaxonomyDatabaseMapperContext databaseMapperContext;

	protected ITaxonomyDatabaseMapperContext DatabaseMapperContext => databaseMapperContext;

	public TaxonomyDatabaseAdapter LegacyDatabaseAdapter => GetAdapterForServiceDatabase();

	public TaxonomyDatabaseMapperBase(ITaxonomyDatabaseMapperContext databaseMapperContext)
	{
		this.databaseMapperContext = databaseMapperContext;
	}

	protected TaxonomyDatabaseAdapter GetAdapterForPartition(Guid resolvedPartitionId)
	{
		if (DatabaseMapperContext.UseServiceDataMap)
		{
			List<SPContentDatabase> serviceDataDsn = SPServiceDataMap.GetServiceDataDsn(resolvedPartitionId, ServiceExtensionType.Taxonomy);
			if (serviceDataDsn.Count > 1)
			{
				ULS.SendTraceTag(6821520u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Invalid configuration: Multiple content databases were found with taxonomy extensions for partition ID {0}", resolvedPartitionId);
				throw new TermStoreOperationException(Resources.GetString("DatabaseMapperTooManyMappedDatabases"));
			}
			if (serviceDataDsn.Count == 1)
			{
				SPContentDatabase contentDatabase = serviceDataDsn[0];
				return GetAdapterForContentDatabase(contentDatabase);
			}
			if (DatabaseMapperContext.Database == null)
			{
				ULS.SendTraceTag(6821521u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Invalid configuration: No content database extension was mapped for partition {0}, and there is no service database to fall back to", resolvedPartitionId);
				throw new TermStoreOperationException(Resources.GetString("DatabaseMapperNoServiceDatabase"));
			}
		}
		return GetAdapterForServiceDatabase();
	}

	internal TaxonomyDatabaseAdapter GetAdapterForServiceDatabase()
	{
		if (DatabaseMapperContext.Database == null)
		{
			ULS.SendTraceTag(6821522u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Configuration problem:  The taxonomy service database is missing");
			throw new TermStoreOperationException(Resources.GetString("DatabaseMapperNoServiceDatabase"));
		}
		return GetAdapterForServiceDatabase(DatabaseMapperContext.Database);
	}

	internal static TaxonomyDatabaseAdapter GetAdapterForServiceDatabase(MetadataWebServiceDatabase database)
	{
		CommonUtilities.ConfirmNotNull(database, "database");
		TaxonomyDatabaseConnectionInfo connectionInfo = new TaxonomyDatabaseConnectionInfo(database);
		return new TaxonomyDatabaseAdapter(connectionInfo);
	}

	internal TaxonomyDatabaseAdapter GetAdapterForDatabase(Guid contentDatabaseId)
	{
		if (contentDatabaseId == Guid.Empty)
		{
			return GetAdapterForServiceDatabase();
		}
		SPContentDatabase contentDatabase = SPServiceDsnObjectProvider.GetContentDatabase(contentDatabaseId);
		if (contentDatabase == null)
		{
			ULS.SendTraceTag(6821523u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "TaxonomyDatabaseMapper failed to find a content database with ID={0}", contentDatabaseId);
			throw new TermStoreOperationException(Resources.GetString("DatabaseMapperContentDatabaseNotFound"), TermStoreOperationExceptionId.ContentDatabaseNotFound);
		}
		return GetAdapterForContentDatabase(contentDatabase);
	}

	internal static bool IsTaxonomyExtensionUsed(Guid contentDatabaseId)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.WexKMDisableIsTaxonomyExtensionUsed))
		{
			return true;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("IsTaxonomyExtensionUsed", TaggingUtilities.ReserveTag(8448154u), TaggingUtilities.ReserveTag(8448155u), TaggingUtilities.ReserveTag(8448156u), SPLogType.Engagement, new Dictionary<string, object> { { "ContentDatabaseId", contentDatabaseId } });
		SPContentDatabase contentDatabase = SPServiceDsnObjectProvider.GetContentDatabase(contentDatabaseId);
		List<Guid> serviceDataSubscription = SPServiceDataMap.GetServiceDataSubscription(ServiceExtensionType.Taxonomy, contentDatabase);
		sPReliabilityMonitor.Success();
		return serviceDataSubscription.Count > 0;
	}

	internal static TaxonomyDatabaseAdapter GetAdapterForContentDatabase(SPContentDatabase contentDatabase)
	{
		CommonUtilities.ConfirmNotNull(contentDatabase, "contentDatabase");
		TaxonomyDatabaseExtensionConnectionInfo connectionInfo = new TaxonomyDatabaseExtensionConnectionInfo(contentDatabase);
		return new TaxonomyDatabaseAdapter(connectionInfo);
	}
}
