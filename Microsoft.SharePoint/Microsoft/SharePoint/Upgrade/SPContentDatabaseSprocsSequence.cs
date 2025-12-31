using System.Runtime.InteropServices;
using System.Xml.XPath;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Upgrade;

[ActionBaseType(typeof(SPContentDatabaseActionSprocs))]
[BackwardsCompatibleSchemaVersion("4.0.0.0")]
[Guid("980ACB89-1B99-4E1F-A039-187CAD928276")]
[Phase(1)]
[TargetSchemaVersion("16.0.93.0")]
[TargetUpgradableObject(typeof(SPContentDatabase))]
internal sealed class SPContentDatabaseSprocsSequence : SPWssDatabaseSprocsSequence
{
	internal const string DocProcessJob = "16.0.8.0";

	internal const string RuntimeFeatureUpgrade = "16.0.9.0";

	internal const string StreamCheckSprocs = "16.0.10.0";

	internal const string SQLFeatureUpgrade = "16.0.12.0";

	internal const string SiteUpgradeRetry = "16.0.13.0";

	internal const string SiteUpgradeUserId = "16.0.14.0";

	internal const string DenyPermMaskGroupId = "16.0.15.0";

	internal const string HostHeaderConversion = "16.0.16.0";

	internal const string SupportsExtraETagChecks = "16.0.17.0";

	internal const string DocIdRedirect = "16.0.18.0";

	internal const string SizeAndTypeOutput = "16.0.19.0";

	internal const string ReadDeletionIsForMigration = "16.0.20.0";

	internal const string GetHashForABSDraining = "16.0.22.0";

	internal const string WorkflowDeprecation = "16.0.23.0";

	internal const string RestoreSiteAsDeleted = "16.0.24.0";

	internal const string SupportsRowIdValidation = "16.0.25.0";

	internal const string GetRunnableWorkItemsForUser = "16.0.26.0";

	internal const string GetTablesWithNonEmptyPartitionIdRows = "16.0.27.0";

	internal const string ReturnActualChangeTokenForChanges = "16.0.28.0";

	internal const string SupportsWholeDBForABSDraining = "16.0.29.0";

	internal const string DynamicClaims = "16.0.30.0";

	internal const string SupportsBITSStubFileCleanUp = "16.0.31.0";

	internal const string SupportsMitosisSproc = "16.0.32.0";

	internal const string SupportsDocVersionEvents = "16.0.33.0";

	internal const string SupportsDeleteAllSitesButV2 = "16.0.34.0";

	internal const string Supports64BitDocSizes = "16.0.35.0";

	internal const string SupportsGetOwnerForSites = "16.0.36.0";

	internal const string Use256CharLeafNames = "16.0.37.0";

	internal const string SupportsAuditSettings = "16.0.40.0";

	internal const string SupportsDocVersionEventsImportExport = "16.0.41.0";

	internal const string MaintainDocsSizeForUpgrade = "16.0.42.0";

	internal const string SupportsWebTemplateFetchDoc = "16.0.43.0";

	internal const string SupportsDocIdInPermissionsRowset = "16.0.44.0";

	internal const string SupportsAclPropagation = "16.0.45.0";

	internal const string SupportsSiteIdInWorkItemsSProc = "16.0.46.0";

	internal const string SupportsBulkUserMVLUpdates = "16.0.47.0";

	internal const string SupportsFileSortBehavior = "16.0.49.0";

	internal const string SupportsNewTVFsForSiteOrphanCheck = "16.0.50.0";

	internal const string AddMUIDataToSPWebInfo = "16.0.51.0";

	internal const string AddNextBSNAllocated = "16.0.52.0";

	internal const string SupportsSiteMasterInvalidationTimerJob = "16.0.53.0";

	internal const string SupportsDirectWriteToAzure = "16.0.54.0";

	internal const string SupportsPrefixSuffixForUniqueFileName = "16.0.55.0";

	internal const string SupportsRestoreRecycleBinItemV2 = "16.0.56.0";

	internal const string SupportsListFlagsForAppAuth = "16.0.57.0";

	internal const string SupportsPagedCopySite = "16.0.58.0";

	internal const string SupportsDeleteUserIdOutput = "16.0.59.0";

	internal const string ReturnRestoredItemList = "16.0.60.0";

	internal const string SupportsFastReadRootWebProperties = "16.0.61.0";

	internal const string SupportsAllDocsRestricted = "16.0.62.0";

	internal const string SupportsRootWebTemplateId = "16.0.63.0";

	internal const string SupportsGetOldWorkItemAndCountInTypes = "16.0.64.0";

	internal const string SupportsAllSitesFlags2 = "16.0.65.0";

	internal const string SupportOnTimeV2VUpgrade = "16.0.66.0";

	internal const string SupportsAddFilePostProcessWorkItem = "16.0.67.0";

	internal const string SupportsUpdateAllSitesDateRowAdded = "16.0.68.0";

	internal const string SupportsDeferredAclUpdates = "16.0.69.0";

	internal const string SupportsAadPassThroughPolicyId = "16.0.70.0";

	internal const string SupportsIgnoreExistingPreview = "16.0.71.0";

	internal const string SupportsGetWorkItemsWithPayload = "16.0.72.0";

	internal const string SupportsStorageAutomaticMode = "16.0.73.0";

	internal const string SupportsDelayedSiteDeletion = "16.0.74.0";

	internal const string SupportsEventCacheCount = "16.0.75.0";

	internal const string SupportsDeferSiteDeleteEvent = "16.0.76.0";

	internal const string SupportsSetQuotaWarningOnAuto = "16.0.77.0";

	internal const string SupportsRecreateMissingDefaultRoleDefinitions = "16.0.78.0";

	internal const string SupportsGetSubscriptionByAlertId = "16.0.79.0";

	internal const string SupportsProcessStorageMetricsChangesV2 = "16.0.80.0";

	internal const string SupportsItemLevelChangeLogQuery = "16.0.81.0";

	internal const string SupportsCleanupExpiredStreamsLastExpireTime = "16.0.82.0";

	internal const string HasSetStreamsToDocTVPFix = "16.0.84.0";

	internal const string SupportsOriginatorId = "16.0.85.0";

	internal const string SupportsGetSecondaryOwnerForSites = "16.0.86.0";

	internal const string SupportsSetOverrideDocumentVersion = "16.0.87.0";

	internal const string SupportsAlertImportExport = "16.0.88.0";

	internal const string SupportsRootFolderId = "16.0.89.0";

	internal const string SupportsRecycleBin3Functions = "16.0.90.0";

	internal const string SupportsNewStorageMetricsColumns = "16.0.91.0";

	internal const string SupportsAvoidVirusStatusReset = "16.0.92.0";

	internal const string SupportsProcessDelMtgWithUserId = "16.0.93.0";

	private static object s_Lock = new object();

	private static XPathDocument s_SqlXml = null;

	private static XPathDocument s_SqlAzureXml = null;

	protected override string SqlFilePath => Microsoft.SharePoint.Utilities.SPUtility.GetCurrentGenericSetupPath(SPConstant.SqlFileMapping[3]);

	protected override IXPathNavigable SqlXPathNavigable
	{
		get
		{
			InitSqlXml();
			if (base.Database.IsSqlAzure)
			{
				return s_SqlAzureXml;
			}
			return s_SqlXml;
		}
	}

	internal override bool RefreshTriggersAndViews => true;

	private static void InitSqlXml()
	{
		if (s_SqlXml != null)
		{
			return;
		}
		lock (s_Lock)
		{
			if (s_SqlXml == null)
			{
				string currentGenericSetupPath = Microsoft.SharePoint.Utilities.SPUtility.GetCurrentGenericSetupPath("Template\\sql\\store.xml");
				s_SqlXml = new XPathDocument(currentGenericSetupPath);
			}
			if (s_SqlAzureXml == null)
			{
				string currentGenericSetupPath2 = Microsoft.SharePoint.Utilities.SPUtility.GetCurrentGenericSetupPath("Template\\sql\\store_azure.xml");
				s_SqlAzureXml = new XPathDocument(currentGenericSetupPath2);
			}
		}
	}
}
