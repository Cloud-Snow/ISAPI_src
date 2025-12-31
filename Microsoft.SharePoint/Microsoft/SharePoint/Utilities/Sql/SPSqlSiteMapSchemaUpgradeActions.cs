using System.Data;

namespace Microsoft.SharePoint.Utilities.Sql;

internal static class SPSqlSiteMapSchemaUpgradeActions
{
	public static AddTableUpgradeAction AddExtensionMapTable()
	{
		Table table = new Table("ExtensionMap", PartitionOptions.None, LargeValueTypesOffRowOption.NotApplicable, null, new Column[6]
		{
			new Column("SiteSubscriptionId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("DatabaseId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("PartitionId", SqlDbType.NVarChar, 64, nullable: true),
			new Column("MapValue", SqlDbType.Int, nullable: false),
			new Column("Mode", SqlDbType.Int, nullable: true),
			new Column("Timestamp", SqlDbType.DateTime, nullable: true)
		});
		Index index = new Index("PK_ExtensionMap", table, IndexType.ClusteredPrimaryKey, new string[2] { "SiteSubscriptionId", "DatabaseId" });
		table.Indicies.Add(index.Name, index);
		return new AddTableUpgradeAction(table);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_SiteMap_Id_Visible()
	{
		return new UpdateTVFLockHintsUpgradeAction("SiteMap", "TVF_SiteMap_Id_Visible", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_SiteMap_Path()
	{
		return new UpdateTVFLockHintsUpgradeAction("SiteMap", "TVF_SiteMap_Path", TVF.LockHint.NoLock);
	}

	public static AddColumnsToTableUpgradeAction AddVersionColumn()
	{
		Column[] columns = new Column[1]
		{
			new Column("Version", SqlDbType.Timestamp, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("ExtensionMap", columns);
	}
}
