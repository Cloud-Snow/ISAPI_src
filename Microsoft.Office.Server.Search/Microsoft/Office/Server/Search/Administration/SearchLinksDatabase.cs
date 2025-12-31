using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Search.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("93F41446-20ED-44c1-B4BC-D44E87770220")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchLinksDatabase : SearchDatabase
{
	protected override string FriendlyName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchLinksDatabase_BR_TypeFmt_Text);

	protected override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchLinksDatabase_BR_Description_Text);

	internal override Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager => new Microsoft.Office.Server.Search.Administration.ApplicationLinksDatabaseManager(base.SqlSession);

	protected override Guid VersionGuid => typeof(Microsoft.Office.Server.Search.Upgrade.SearchLinksDatabaseSequence).GUID;

	protected override string InvalidDatabaseLocalizedExceptionMessage => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InvalidSearchLinksDatabase);

	public SearchLinksDatabase()
	{
	}

	public SearchLinksDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	public static SearchLinksDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		return CreateInstance(farm, databaseParameters, SPDatabaseValidation.None);
	}

	public static SearchLinksDatabase CreateInstance(SPFarm farm, SPDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		return SearchDatabase.CreateInstance<SearchLinksDatabase>(new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(databaseParameters), validationParameters);
	}

	public static SearchLinksDatabase CreateNew(SPFarm farm, SPDatabaseParameters databaseParameters)
	{
		SearchLinksDatabase searchLinksDatabase = CreateInstance(farm, databaseParameters);
		searchLinksDatabase.Provision();
		return searchLinksDatabase;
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

	public void EnsureTopologyInConfigDB(LinksStore lnk)
	{
	}
}
