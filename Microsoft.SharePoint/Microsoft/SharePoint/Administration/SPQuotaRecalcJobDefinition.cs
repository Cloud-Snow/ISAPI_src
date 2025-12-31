using System;
using System.Data.Common;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPQuotaRecalcJobDefinition : SPContentDatabaseJobDefinition
{
	internal const string DefaultName = "job-quota-storageRecalc";

	public override string DisplayName => SPResource.GetString("StorageRecalcJobTitle");

	public override string Description => SPResource.GetString("StorageRecalcJobDescription");

	public SPQuotaRecalcJobDefinition()
	{
	}

	public SPQuotaRecalcJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
	}

	public override void Execute(SPContentDatabase db, SPJobState jobState)
	{
		EnsureCacheResetTimerJob(base.WebApplication);
		SPSiteSubscriptionCollection siteSubscriptions = db.SiteSubscriptions;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("CheckSubscriptionStorageOnDatabase", TaggingUtilities.ReserveTag(6666113u), TaggingUtilities.ReserveTag(6666114u), TaggingUtilities.ReserveTag(6666115u), SPLogType.Diagnostic);
		foreach (SPSiteSubscription item in siteSubscriptions)
		{
			using SPTenantStore sPTenantStore = SPTenantStore.TryLoadFromSiteSubscriptionId(item.Id.Id);
			if (sPTenantStore == null)
			{
				ULS.SendTraceTag(7434885u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Fun site missing for subscription {0}", item.Id.Id);
				continue;
			}
			if (db.SupportsStorageAutomaticMode)
			{
				FixUpQuotaLevels(db, item.Id.Id, item.IsAutoStorageLimitEnabled, sPTenantStore);
			}
			CalcAndSaveDbStorageInfo(db, item, sPTenantStore);
			SPQuotaJobHelper.CleanUpDatabaseCache(sPTenantStore);
		}
		sPReliabilityMonitor.Success();
	}

	private static void EnsureCacheResetTimerJob(SPWebApplication webApplication)
	{
		if (webApplication.JobDefinitions.GetValue(typeof(SPQuotaCacheResetJobDefinition), "job-quota-cachereset") == null)
		{
			SPQuotaCacheResetJobDefinition sPQuotaCacheResetJobDefinition = new SPQuotaCacheResetJobDefinition("job-quota-cachereset", webApplication);
			sPQuotaCacheResetJobDefinition.Schedule = SPSchedule.FromString("every 1 minutes");
			sPQuotaCacheResetJobDefinition.Update();
		}
	}

	private void FixUpQuotaLevels(SPContentDatabase db, Guid subscriptionId, bool isAutoStorageLimitEnabled, SPTenantStore store)
	{
		SPListItem sPListItem = SPQuotaJobHelper.CreateOrGetStorageDatabaseRecord(db, store);
		if (sPListItem == null)
		{
			return;
		}
		bool autoStorageStatus = SPQuotaJobHelper.GetAutoStorageStatus(sPListItem);
		if (autoStorageStatus == isAutoStorageLimitEnabled)
		{
			ULS.SendTraceTag(7434886u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Storage managment mode for subscription {0} is already up to date on db {1} and set as {2}", subscriptionId, db.Id, isAutoStorageLimitEnabled);
			return;
		}
		if (!isAutoStorageLimitEnabled)
		{
			SPQuotaJobHelper.SetAutoStorageStatus(sPListItem, isAutomaticEnabled: false);
			ULS.SendTraceTag(7434887u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Turning off auto for subscription {0} in db {1}", subscriptionId, db.Id);
			return;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("FixDiskQuotaLevels", TaggingUtilities.ReserveTag(7434888u), TaggingUtilities.ReserveTag(7434889u), TaggingUtilities.ReserveTag(7434890u), SPLogType.Diagnostic);
		try
		{
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_UpdateQuotaForAutomatic(subscriptionId, 1099511627776L, 1072668082176L))
			{
				db.SqlSession.ExecuteScalar(sPSqlCommand);
				ULS.SendTraceTag(7434891u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Updated to auto disk quota for subscription {1} on db {2}", subscriptionId, db.Id);
			}
			SPQuotaJobHelper.SetAutoStorageStatus(sPListItem, isAutomaticEnabled: true);
		}
		catch (DbException ex)
		{
			ULS.SendTraceTag(7434892u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Error when updating disk quota on subscription {0} on db {1}. Message: {2}", subscriptionId, db.Id, ex.Message);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7434893u), ex);
			return;
		}
		sPReliabilityMonitor.Success();
	}

	private static void CalcAndSaveDbStorageInfo(SPContentDatabase db, SPSiteSubscription subscription, SPTenantStore tenantStore, bool ignoreTimeout = false)
	{
		SPListItem sPListItem = SPQuotaJobHelper.CreateOrGetStorageDatabaseRecord(db, tenantStore);
		if (sPListItem == null)
		{
			ULS.SendTraceTag(7434894u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Record missing in subscription {0} and database {1} pair!", subscription.Id, db.DatabaseId);
			return;
		}
		DateTime lastUpdateTime = SPQuotaJobHelper.GetLastUpdateTime(sPListItem);
		if (!(lastUpdateTime == SPQuotaJobHelper.SharePointMinDate) && !((DateTime.UtcNow - lastUpdateTime).TotalHours > 24.0) && !subscription.LockedDueToUsageOverage && !ignoreTimeout)
		{
			ULS.SendTraceTag(6850657u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Skipping subscription {0} and database {1} pair.", subscription.Id, db.DatabaseId);
			return;
		}
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SingleSubscriptionOnDatabase", TaggingUtilities.ReserveTag(6850653u), TaggingUtilities.ReserveTag(6850654u), TaggingUtilities.ReserveTag(6850655u), SPLogType.Diagnostic);
		try
		{
			SPSiteSubscriptionQuotaUsage subscriptionQuota = SPQuotaJobHelper.GetSubscriptionQuota(db, subscription);
			SPQuotaJobHelper.SetStorageInfo(sPListItem, subscriptionQuota);
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7952132u), ex);
			throw;
		}
	}
}
