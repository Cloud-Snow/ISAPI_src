using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchSettingsDatabase : SearchDatabase
{
	protected override string FriendlyName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettingsDatabase_BR_TypeFmt_Text);

	protected override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettingsDatabase_BR_Description_Text);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationSearchSettingsDatabaseManager(base.SqlSession);

	protected override Guid VersionGuid => typeof(Microsoft.Office.Server.Search.Upgrade.SearchSettingsDatabaseSequence).GUID;

	protected override string InvalidDatabaseLocalizedExceptionMessage => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidSearchSettingsDatabase);

	public SearchSettingsDatabase()
	{
	}

	public SearchSettingsDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	public static SearchSettingsDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		return CreateInstance(farm, databaseParameters, SPDatabaseValidation.None);
	}

	public static SearchSettingsDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		return SearchDatabase.CreateInstance<SearchSettingsDatabase>(new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(databaseParameters), validationParameters);
	}

	public static SearchSettingsDatabase CreateNew(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		SearchSettingsDatabase searchSettingsDatabase = CreateInstance(farm, databaseParameters);
		searchSettingsDatabase.Provision();
		return searchSettingsDatabase;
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

	public void EnsureTopologyInConfigDB(AdminComponent ac)
	{
	}

	public bool IsMajorVersion15OrAbove()
	{
		return true;
	}
}
