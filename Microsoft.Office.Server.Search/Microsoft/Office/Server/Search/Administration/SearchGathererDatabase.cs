using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("1903996E-5F34-4B4E-8EC1-5002D7CC63A7")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchGathererDatabase : SearchDatabase
{
	protected override string FriendlyName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchGathererDatabase_BR_TypeFmt_Text);

	protected override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchGathererDatabase_BR_Description_Text);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationGathererDatabaseManager(base.SqlSession);

	protected override Guid VersionGuid => typeof(Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseSequence).GUID;

	protected override string InvalidDatabaseLocalizedExceptionMessage => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidCrawlStoreId);

	public SearchGathererDatabase()
	{
	}

	public SearchGathererDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	internal static SearchGathererDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		return CreateInstance(farm, databaseParameters, SPDatabaseValidation.None);
	}

	internal static SearchGathererDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		return SearchDatabase.CreateInstance<SearchGathererDatabase>(new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(databaseParameters), validationParameters);
	}

	internal static SearchGathererDatabase CreateNew(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		SearchGathererDatabase searchGathererDatabase = CreateInstance(farm, databaseParameters);
		searchGathererDatabase.Provision();
		return searchGathererDatabase;
	}

	public Version GetDBVersion()
	{
		return GetVersionForId(typeof(Microsoft.Office.Server.Search.Upgrade.SearchGathererDatabaseSequence).GUID, null);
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
}
