using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Upgrade;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("FCE6C9B4-ED1B-401d-9DDD-26DFC2DE6DCF")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchAnalyticsReportingDatabase : SearchDatabase
{
	protected override string FriendlyName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAnalyticsReportingDatabase_BR_TypeFmt_Text);

	protected override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAnalyticsReportingDatabase_BR_Description_Text);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationAnalyticsReportingDatabaseManager(base.SqlSession);

	protected override Guid VersionGuid => typeof(Microsoft.Office.Server.Search.Upgrade.SearchAnalyticsReportingDatabaseSequence).GUID;

	protected override string InvalidDatabaseLocalizedExceptionMessage => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidAnalyticsReportingStoreId);

	public SearchAnalyticsReportingDatabase()
	{
	}

	public SearchAnalyticsReportingDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	public static SearchAnalyticsReportingDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		return CreateInstance(farm, databaseParameters, SPDatabaseValidation.None);
	}

	public static SearchAnalyticsReportingDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		return SearchDatabase.CreateInstance<SearchAnalyticsReportingDatabase>(new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(databaseParameters), validationParameters);
	}

	internal static byte[] GenerateCompositeKey(SPPartitionOptions partitionOptions, Guid tenantId, Guid siteId)
	{
		if (partitionOptions == SPPartitionOptions.UnPartitioned)
		{
			partitionOptions = SPPartitionOptions.UniquePartitionPerSubscription;
		}
		tenantId = SPServiceApplicationUtilities.GetRawPartitionId(partitionOptions, tenantId);
		return GenerateRawCompositeKey(tenantId, siteId);
	}

	internal static byte[] GenerateRawCompositeKey(Guid tenantId, Guid siteId)
	{
		byte[] array = new byte[32];
		Buffer.BlockCopy(tenantId.ToByteArray(), 0, array, 0, 16);
		Buffer.BlockCopy(siteId.ToByteArray(), 0, array, 16, 16);
		return array;
	}

	public static SearchAnalyticsReportingDatabase CreateNew(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		SearchAnalyticsReportingDatabase searchAnalyticsReportingDatabase = CreateInstance(farm, databaseParameters);
		searchAnalyticsReportingDatabase.Provision();
		searchAnalyticsReportingDatabase.WriteInitialValues();
		return searchAnalyticsReportingDatabase;
	}

	protected override void WriteInitialValues()
	{
		base.WriteInitialValues();
		if (GetDataRange() == null)
		{
			CreateDataRange(GenerateRawCompositeKey(Guid.Empty, Guid.Empty), null);
		}
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", FriendlyName);
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Description);
	}

	public void EnsureTopologyInConfigDB(AnalyticsReportingStore ars)
	{
	}
}
