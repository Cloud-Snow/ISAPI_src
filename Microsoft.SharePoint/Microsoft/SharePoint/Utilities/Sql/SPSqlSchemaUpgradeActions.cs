using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;

namespace Microsoft.SharePoint.Utilities.Sql;

internal static class SPSqlSchemaUpgradeActions
{
	public static AddColumnsToTableUpgradeAction AddDocsHash()
	{
		Column[] columns = new Column[1]
		{
			new Column("StreamHash", SqlDbType.VarBinary, 1024, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllDocs", columns);
	}

	public static AddTableUpgradeAction AddSiteMastersTable()
	{
		Table table = CreateSiteMastersTable();
		return new AddTableUpgradeAction(table);
	}

	public static AddColumnsToTableUpgradeAction AddDenyPermMaskTenantSyncColumnToAllSites()
	{
		Column[] columns = new Column[1]
		{
			new Column("DenyPermMaskTenantSync", SqlDbType.DateTime, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static AddColumnsToTableUpgradeAction AddSubSettingsCacheColumnsToAllSites()
	{
		Column[] columns = new Column[2]
		{
			new Column("SubSettingsCacheFlags", SqlDbType.BigInt, nullable: true),
			new Column("SubSettingsCacheRefresh", SqlDbType.DateTime, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_Sites_IdGEQ()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllSites", "TVF_Sites_IdGEQ", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_Sites_IdGT()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllSites", "TVF_Sites_IdGT", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_Sites_SubscriptionId()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllSites", "TVF_Sites_SubscriptionId", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_Sites_SubscriptionIdNotNull()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllSites", "TVF_Sites_SubscriptionIdNotNull", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_AllLinks_Site()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllLinks", "TVF_AllLinks_Site", TVF.LockHint.NoLock);
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_AllDocs_ALL()
	{
		return new UpdateTVFLockHintsUpgradeAction("AllDocs", "TVF_AllDocs_ALL", TVF.LockHint.NoLock);
	}

	public static AddTVFUpgradeAction AddTVF_AllDocVersions_ALL()
	{
		return new AddTVFUpgradeAction("AllDocVersions", "AllDocVersions_PK", "TVF_AllDocVersions_ALL", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ConstantAllRestriction());
	}

	public static AddTVFUpgradeAction ADDTVF_Docs_PIdGTDocId()
	{
		return new AddTVFUpgradeAction("AllDocs", "AllDocs_ParentId", "TVF_Docs_PId_GTDId", TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ConstantRestriction("DeleteTransactionId", "0x"), new ParameterRestriction("ParentId"), new ParameterGTRestriction("Id"));
	}

	public static AddTVFUpgradeAction ADDTVF_DocVersions_SiteDocVerGT()
	{
		return new AddTVFUpgradeAction("AllDocVersions", "AllDocVersions_PK", "TVF_DocVersions_SiteDocVerGT", TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ParameterRestriction("Id"), new ConstantRestriction("DeleteTransactionId", "0x"), new ParameterGTRestriction("UIVersion"));
	}

	public static AddPagedTVFUpgradeAction ADDTVF_AllDocs_ParentIdPaged()
	{
		return new AddPagedTVFUpgradeAction("AllDocs", "AllDocs_ParentId", "TVF_AllDocs_ParentIdPaged_ForSite", new ParameterRestriction("SiteId"), new ParameterPagingRestriction("DeleteTransactionId"), new ParameterPagingRestriction("ParentId"), new ParameterPagingRestriction("Id"), new ParameterPagingRestriction("Level"));
	}

	public static AddPagedTVFUpgradeAction ADDTVF_AllDocVersions_PKPaged()
	{
		return new AddPagedTVFUpgradeAction("AllDocVersions", "AllDocVersions_PK", "TVF_AllDocVersions_PKPaged_ForSite", new ParameterRestriction("SiteId"), new ParameterPagingRestriction("Id"), new ParameterPagingRestriction("UIVersion"));
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_DocsToStreams_SiteDocHistVerLvlPart()
	{
		return new UpdateTVFLockHintsUpgradeAction("DocsToStreams", "TVF_DocsToStreams_SiteDocHistVerLvlPart", TVF.LockHint.NoLock);
	}

	public static AddTVFUpgradeAction AddTVF_AllSites_All()
	{
		return new AddTVFUpgradeAction("AllSites", "Sites_Id", "TVF_AllSites_ALL", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ConstantAllRestriction());
	}

	public static AddTVFUpgradeAction AddTVF_AllWebParts_SiteIsCur()
	{
		return new AddTVFUpgradeAction("AllWebParts", "PageUrlID_FK", "TVF_AllWebParts_SiteIsCur", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("tp_SiteId"), new ParameterRestriction("tp_IsCurrentVersion"));
	}

	public static AddColumnsToTableUpgradeAction AddEventCacheCols()
	{
		Column[] columns = new Column[2]
		{
			new Column("Guid1", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("TinyInt0", SqlDbType.TinyInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("EventCache", columns);
	}

	public static AddColumnsToTableUpgradeAction AddDateRowAddedCol()
	{
		Column[] columns = new Column[1]
		{
			new Column("DateRowAdded", SqlDbType.DateTime, nullable: true, "GETUTCDATE()")
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static AddTableUpgradeAction AddEventCacheExTable()
	{
		Table table = new Table("EventCacheEx", PartitionOptions.None, LargeValueTypesOffRowOption.NotApplicable, "SiteId", new Column[6]
		{
			new Column("Id", SqlDbType.BigInt, nullable: false),
			new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("Guid0", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("Guid1", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("TinyInt0", SqlDbType.TinyInt, nullable: true),
			new Column("Int0", SqlDbType.Int, nullable: true)
		});
		Index index = new Index("EventCacheEx_CI", table, IndexType.ClusteredNonUnique, FillFactor.Full, new string[2] { "Id", "SiteId" });
		table.Indicies.Add(index.Name, index);
		Index index2 = new Index("EventCacheEx_SiteNCI", table, IndexType.NonClusteredNonUnique, FillFactor.Full, new string[1] { "SiteId" });
		table.Indicies.Add(index2.Name, index2);
		table.TVFs.Add("TVF_EventCacheEx_ALL", new TVF("ALL", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ConstantAllRestriction()));
		table.TVFs.Add("TVF_EventCacheEx_EId", new TVF("EId", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("Id")));
		table.TVFs.Add("TVF_EventCacheEx_EIdLT", new TVF("EIdLT", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterLTRestriction("Id")));
		table.TVFs.Add("TVF_EventCacheEx_Site", new TVF("Site", index2, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId")));
		return new AddTableUpgradeAction(table);
	}

	public static AddColumnsToTableUpgradeAction AddPriorityColumnToSiteUpgradeSessions()
	{
		Column[] columns = new Column[1]
		{
			new Column("Priority", SqlDbType.TinyInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("SiteUpgradeSessions", columns);
	}

	public static AddColumnsToTableUpgradeAction AddDynamicClaimCacheToUserInfo()
	{
		Column[] columns = new Column[3]
		{
			new Column("tp_DynamicClaims", SqlDbType.VarBinary, -1, nullable: true),
			new Column("tp_DynamicClaimsLastUpdated", SqlDbType.DateTime, nullable: true),
			new Column("tp_ClaimMapVersionAtLastUpdate", SqlDbType.BigInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("UserInfo", columns);
	}

	private static Table CreateSiteMastersTable()
	{
		string name = "SiteMasters";
		Column[] columns = new Column[7]
		{
			new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("TemplateName", SqlDbType.NVarChar, 127, nullable: false),
			new Column("Language", SqlDbType.Int, nullable: false),
			new Column("CompatibilityLevel", SqlDbType.Int, nullable: false),
			new Column("FeatureDefHash", SqlDbType.Int, nullable: false),
			new Column("LastValidation", SqlDbType.DateTime, nullable: false),
			new Column("FeaturesToActivateOnCopy", SqlDbType.NVarChar, -1, nullable: true)
		};
		Table table = new Table(name, PartitionOptions.AlwaysBackupRestoreAndMigrate, LargeValueTypesOffRowOption.Off, "SiteId", columns);
		string[] columns2 = new string[1] { "SiteId" };
		Index index = new Index("SiteMasters_PK", table, IndexType.ClusteredPrimaryKey, columns2);
		table.Indicies.Add(index.Name, index);
		string[] columns3 = new string[4] { "TemplateName", "Language", "CompatibilityLevel", "SiteId" };
		Index index2 = new Index("SiteMasters_NCI", table, IndexType.NonClusteredUnique, columns3);
		table.Indicies.Add(index2.Name, index2);
		Restriction[] restrictions = new Restriction[1]
		{
			new ConstantAllRestriction()
		};
		table.TVFs.Add("TVF_SiteMasters_ALL", new TVF("ALL", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, restrictions));
		Restriction[] restrictions2 = new Restriction[1]
		{
			new ParameterRestriction("SiteId")
		};
		table.TVFs.Add("TVF_SiteMasters_PK", new TVF("PK", index, TVF.LockHint.UpdHoldLock, ForceSeekOptions.IndexAndColumnHint, restrictions2));
		Restriction[] restrictions3 = new Restriction[3]
		{
			new ParameterRestriction("TemplateName"),
			new ParameterRestriction("Language"),
			new ParameterRestriction("CompatibilityLevel")
		};
		table.TVFs.Add("TVF_SiteMasters_NCI", new TVF("NCI", index2, TVF.LockHint.UpdHoldLock, ForceSeekOptions.IndexAndColumnHint, restrictions3));
		return table;
	}

	public static AddColumnsToTableUpgradeAction AddLastAccessedDateStorageStateCols()
	{
		Column[] columns = new Column[2]
		{
			new Column("LastAccessedDate", SqlDbType.Date, nullable: true, "GETUTCDATE()", "AppDatabaseMetadata_LastAccessedDate_Default"),
			new Column("StorageState", SqlDbType.Int, nullable: true, "2", "AppDatabaseMetadata_StorageState_Default")
		};
		return new AddColumnsToTableUpgradeAction("AppDatabaseMetadata", columns);
	}

	public static AddColumnsToTableUpgradeAction AddABSSupportForDocStreamsAddColumn()
	{
		Column[] columns = new Column[2]
		{
			new Column("ABSId", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("ABSInfo", SqlDbType.VarBinary, 1000, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("DocStreams", columns);
	}

	public static AddIndexToTableUpgradeAction AddABSSupportForDocStreamsAddIndex()
	{
		return new AddIndexToTableUpgradeAction("DocStreams", "DocStreams_AbsId", IndexType.NonClusteredNonUnique, FillFactor.Full, new string[1] { "ABSId" }, null, null, "ABSId IS NOT NULL");
	}

	public static AddTVFUpgradeAction AddTVF_DocStreams_SiteIdABSId()
	{
		return new AddTVFUpgradeAction("DocStreams", "DocStreams_AbsId", "TVF_DocStreams_ABSId", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ConstantIsNotNullRestriction("ABSId"), new ParameterRestriction("SiteId"), new ParameterRestriction("ABSId"));
	}

	public static AddTableUpgradeAction AddDeletedABSBlobTable()
	{
		Table table = new Table("DeletedABSBlob", PartitionOptions.None, LargeValueTypesOffRowOption.NotApplicable, "SiteId", new Column[6]
		{
			new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("DocId", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("ABSId", SqlDbType.UniqueIdentifier, nullable: true),
			new Column("ABSInfo", SqlDbType.VarBinary, 1000, nullable: true),
			new Column("DeletedDate", SqlDbType.DateTime, nullable: false),
			new Column("CorrelationId", SqlDbType.UniqueIdentifier, nullable: true)
		});
		Index index = new Index("DeletedABSBlob_NCI", table, IndexType.NonClusteredNonUnique, FillFactor.Full, new string[2] { "SiteId", "ABSId" });
		table.Indicies.Add(index.Name, index);
		Index index2 = new Index("DeletedABSBlob_DeletedDateCI", table, IndexType.ClusteredNonUnique, FillFactor.Full, new string[2] { "DeletedDate", "SiteId" });
		table.Indicies.Add(index2.Name, index2);
		table.TVFs.Add("TVF_DeletedABSBlob_Site", new TVF("Site", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId")));
		table.TVFs.Add("TVF_DeletedABSBlob_SiteIdABSId", new TVF("SiteIdABSId", index, TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ParameterRestriction("ABSId")));
		table.TVFs.Add("TVF_DeletedABSBlob_DeletedDateLT", new TVF("DeletedDateLT", index2, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterLTRestriction("DeletedDate")));
		return new AddTableUpgradeAction(table);
	}

	public static AddTableValuedTypeUpgradeAction AddDocStreamsContentTVP()
	{
		TableValuedParameter tvp = new TableValuedParameter("tvpABSStreamData", new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false), new Column("DocId", SqlDbType.UniqueIdentifier, nullable: false), new Column("BSN", SqlDbType.BigInt, nullable: false), new Column("Partition", SqlDbType.TinyInt, nullable: false), new Column("ABSId", SqlDbType.UniqueIdentifier, nullable: false), new Column("ABSInfo", SqlDbType.VarBinary, 1000, nullable: false));
		return new AddTableValuedTypeUpgradeAction(tvp);
	}

	public static AddTableValuedTypeUpgradeAction AddTwoStringColumnsTVP()
	{
		TableValuedParameter tvp = new TableValuedParameter("tvpTwoStringColumnsTable", new Column("String1", SqlDbType.NVarChar, 4000, nullable: false), new Column("String2", SqlDbType.NVarChar, 4000, nullable: false));
		return new AddTableValuedTypeUpgradeAction(tvp);
	}

	public static AddColumnsToTableUpgradeAction AddUserIdColumnToSiteUpgradeSessions()
	{
		Column[] columns = new Column[1]
		{
			new Column("UserId", SqlDbType.Int, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("SiteUpgradeSessions", columns);
	}

	public static AddColumnsToTableUpgradeAction AddDenyPermMaskGroupIdColumnToAllSites()
	{
		Column[] columns = new Column[1]
		{
			new Column("DenyPermMaskGroupId", SqlDbType.NVarChar, 32, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static AddColumnsToTableUpgradeAction AddFlags2ToAllLists()
	{
		Column[] columns = new Column[1]
		{
			new Column("tp_Flags2", SqlDbType.BigInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllLists", columns);
	}

	public static UpdateComputedColumnUpgradeAction ChangeDocsETagVersion()
	{
		return new UpdateComputedColumnUpgradeAction("AllDocs", "ETagVersion", string.Format(CultureInfo.InvariantCulture, "\r\nCASE\r\n    WHEN InternalVersion IS NULL\r\n        THEN {0}\r\n    ELSE\r\n        ((InternalVersion + (BumpVersion * {0})) / {0})\r\nEND", new object[1] { 256 }));
	}

	public static UpdateComputedColumnUpgradeAction ChangeDocsEffectiveVersion()
	{
		return new UpdateComputedColumnUpgradeAction("AllDocs", "EffectiveVersion", string.Format(CultureInfo.InvariantCulture, "\r\nCASE\r\n    WHEN InternalVersion IS NULL\r\n        THEN {0}\r\n    ELSE\r\n        InternalVersion + (BumpVersion * {0})\r\nEND", new object[1] { 256 }));
	}

	public static AddTVFUpgradeAction ADDTVFDocsIdGT()
	{
		return new AddTVFUpgradeAction("AllDocs", "Docs_IdLevelUnique", "TVF_Docs_IdGT", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ConstantRestriction("DeleteTransactionId", "0x"), new ParameterGTRestriction("Id"));
	}

	public static AddTVFUpgradeAction AddTVFScheduledWorkItemsOnTypeLEQDate()
	{
		return new AddTVFUpgradeAction("ScheduledWorkItems", "ScheduledWorkItems_OnDateType", "TVF_ScheduledWorkItems_OnTypeLEQDate", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("Type"), new ParameterLEQRestriction("DeliveryDate"));
	}

	public static AddPagedTVFUpgradeAction AddTVFDSPagedForDrain()
	{
		return new AddPagedTVFUpgradeAction("DocStreams", "DocStreams_CI", "TVF_DocStreams_CIPagedForDrain", TVF.LockHint.ReadPast, new ParameterPagingRestriction("SiteId"), new ParameterPagingRestriction("DocId"), new ParameterPagingRestriction("Partition"), new ParameterPagingRestriction("BSN"));
	}

	public static AddColumnsToTableUpgradeAction AddSizeColumnToDeletedABSBlob()
	{
		Column[] columns = new Column[1]
		{
			new Column("Size", SqlDbType.BigInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("DeletedABSBlob", columns);
	}

	public static AddTableUpgradeAction AddDocVersionEventsTable()
	{
		List<Column> list = new List<Column>();
		list.Add(new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false));
		list.Add(new Column("DocId", SqlDbType.UniqueIdentifier, nullable: false));
		list.Add(new Column("UIVersion", SqlDbType.Int, nullable: false));
		list.Add(new Column("Id", SqlDbType.Int, nullable: false));
		list.Add(new Column("Type", SqlDbType.SmallInt, nullable: false));
		list.Add(new Column("Time", SqlDbType.DateTime, nullable: false));
		list.Add(new Column("UserId", SqlDbType.Int, nullable: false));
		Table table = new Table("DocVersionEvents", PartitionOptions.AlwaysBackupRestoreAndMigrate, LargeValueTypesOffRowOption.NotApplicable, "SiteId", list.ToArray());
		Index index = new Index("DocVersionEvents_CI", table, IndexType.ClusteredUnique, FillFactor.Full, new string[4] { "SiteId", "DocId", "UIVersion", "Id" });
		table.Indicies.Add(index.Name, index);
		Restriction restriction = new ParameterRestriction("SiteId");
		Restriction restriction2 = new ParameterRestriction("DocId");
		Restriction restriction3 = new ParameterRestriction("UIVersion");
		table.TVFs.Add("TVF_DocVersionEvents_SiteDocId", new TVF("SiteDocId", index, TVF.LockHint.UpdHoldLock, ForceSeekOptions.IndexAndColumnHint, restriction, restriction2));
		table.TVFs.Add("TVF_DocVersionEvents_SiteDocIdUIVersion", new TVF("SiteDocIdUIVersion", index, TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, restriction, restriction2, restriction3));
		return new AddTableUpgradeAction(table);
	}

	public static AddColumnsToTableUpgradeAction AddDocVersionsSizeWrite()
	{
		Column[] columns = new Column[2]
		{
			new Column("SizeWrite", SqlDbType.BigInt, nullable: true),
			new ComputedColumn("SizeRead", "COALESCE([SizeWrite], CAST([Size] AS bigint))")
		};
		return new AddColumnsToTableUpgradeAction("AllDocVersions", columns);
	}

	public static AddColumnsToTableUpgradeAction AddDocsSizeWrite()
	{
		Column[] columns = new Column[2]
		{
			new Column("SizeWrite", SqlDbType.BigInt, nullable: true),
			new ComputedColumn("SizeRead", "COALESCE([SizeWrite], CAST([Size] AS bigint))")
		};
		return new AddColumnsToTableUpgradeAction("AllDocs", columns);
	}

	public static UpdateColumnSizeUpgradeAction WidenAllDocsLeafName256()
	{
		return new UpdateColumnSizeUpgradeAction("AllDocs", "LeafName", 260);
	}

	public static UpdateColumnSizeUpgradeAction WidenBuildDependenciesLeafName256()
	{
		return new UpdateColumnSizeUpgradeAction("BuildDependencies", "LeafName", 260);
	}

	public static UpdateColumnSizeUpgradeAction WidenBuildDependenciesTargetLeafName256()
	{
		return new UpdateColumnSizeUpgradeAction("BuildDependencies", "TargetLeafName", 260);
	}

	public static UpdateColumnSizeUpgradeAction WidenAllLinksTargetLeafName256()
	{
		return new UpdateColumnSizeUpgradeAction("AllLinks", "TargetLeafName", 260);
	}

	public static UpdateColumnSizeUpgradeAction WidenRecycleBinLeafName256()
	{
		return new UpdateColumnSizeUpgradeAction("RecycleBin", "LeafName", 260);
	}

	public static AddTableValuedTypeUpgradeAction AddLinkData256LeafTVP()
	{
		TableValuedParameter tvp = new TableValuedParameter("tvpLinkData256Leaf", new Column("LinkNumber", SqlDbType.Int, nullable: true), new Column("TargetDirName", SqlDbType.NVarChar, 256, nullable: true), new Column("TargetLeafName", SqlDbType.NVarChar, 260, nullable: true), new Column("Type", SqlDbType.TinyInt, nullable: true), new Column("Security", SqlDbType.TinyInt, nullable: true), new Column("Dynamic", SqlDbType.TinyInt, nullable: true), new Column("ServerRel", SqlDbType.Bit, nullable: true), new Column("Search", SqlDbType.NVarChar, -1, nullable: true), new Column("WebPartId", SqlDbType.UniqueIdentifier, nullable: true), new Column("FieldId", SqlDbType.UniqueIdentifier, nullable: true));
		return new AddTableValuedTypeUpgradeAction(tvp);
	}

	public static AddTableValuedTypeUpgradeAction AddLastItemModified256LeafTVP()
	{
		TableValuedParameter tvp = new TableValuedParameter("tvpLastItemModified256Leaf", new Column("ArrayIndex", SqlDbType.Int, nullable: false), new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false), new Column("DirName", SqlDbType.NVarChar, 256, nullable: false), new Column("LeafName", SqlDbType.NVarChar, 260, nullable: false));
		return new AddTableValuedTypeUpgradeAction(tvp);
	}

	public static AddPagedTVFUpgradeAction AddTVF_AllWebs_SiteIdPaged()
	{
		return new AddPagedTVFUpgradeAction("AllWebs", "Webs_PK", "TVF_AllWebs_SiteIdPaged", TVF.LockHint.NoLock, new ParameterPagingRestriction("SiteId"), new ParameterPagingRestriction("Id"));
	}

	public static UpdateTVFLockHintsUpgradeAction UpdateTVF_WebsPlus_WebId()
	{
		return new UpdateTVFLockHintsUpgradeAction("WebsPlus", "TVF_WebsPlus_WebId", TVF.LockHint.NoLock | TVF.LockHint.UpdLock);
	}

	public static AddColumnsToTableUpgradeAction AddNextBSNAllocated()
	{
		Column[] columns = new Column[1]
		{
			new Column("NextBSNAllocated", SqlDbType.BigInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllDocs", columns);
	}

	public static AddColumnsToTableUpgradeAction AddAllDocsRestrictedColumn()
	{
		Column[] columns = new Column[1]
		{
			new Column("Restricted", SqlDbType.Bit, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllDocs", columns);
	}

	public static AddTableValuedTypeUpgradeAction AddDirectWriteToAzureStreamData()
	{
		TableValuedParameter tvp = new TableValuedParameter("tvpStreamData2", new Column("BSN", SqlDbType.BigInt, nullable: true), new Column("Data", SqlDbType.VarBinary, -1, nullable: true), new Column("Offset", SqlDbType.BigInt, nullable: true), new Column("Length", SqlDbType.BigInt, nullable: true), new Column("RbsId", SqlDbType.VarBinary, 64, nullable: true), new Column("ABSId", SqlDbType.UniqueIdentifier, nullable: true), new Column("ABSInfo", SqlDbType.VarBinary, 1000, nullable: true));
		return new AddTableValuedTypeUpgradeAction(tvp);
	}

	public static AddColumnsToTableUpgradeAction AddAllSitesFlags2Column()
	{
		Column[] columns = new Column[1]
		{
			new Column("Flags2", SqlDbType.BigInt, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static AddColumnsToTableUpgradeAction AddEventCacheCols2()
	{
		Column[] columns = new Column[2]
		{
			new Column("Text0", SqlDbType.NVarChar, 255, nullable: true),
			new Column("OriginatorId", SqlDbType.UniqueIdentifier, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("EventCache", columns);
	}

	public static AddColumnsToTableUpgradeAction AddEventCacheExCols()
	{
		Column[] columns = new Column[1]
		{
			new Column("Text0", SqlDbType.NVarChar, 255, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("EventCacheEx", columns);
	}

	public static AddColumnsToTableUpgradeAction AddSiteDeletionDeferSiteDeleteEventCol()
	{
		Column[] columns = new Column[1]
		{
			new Column("DeferSiteDeleteEvent", SqlDbType.Bit, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("SiteDeletion", columns);
	}

	public static AddIndexToTableUpgradeAction AddDocStreamsAddNonDrainedIndex()
	{
		return new AddIndexToTableUpgradeAction("DocStreams", "DocStreams_NotDrainedCI", IndexType.NonClusteredUnique, FillFactor.Full, new string[4] { "SiteId", "DocId", "Partition", "BSN" }, null, null, "ABSId IS NULL");
	}

	public static AddPagedTVFUpgradeAction AddTVF_DocStreams_NotDrainedCIForDrain()
	{
		return new AddPagedTVFUpgradeAction("DocStreams", "DocStreams_NotDrainedCI", "TVF_DocStreams_NotDrainedCIForDrain", TVF.LockHint.ReadPast, new ParameterPagingRestriction("SiteId"), new ParameterPagingRestriction("DocId"), new ParameterPagingRestriction("Partition"), new ParameterPagingRestriction("BSN"));
	}

	public static AddTVFUpgradeAction AddTVF_EventCache_ListGEQIdLTId()
	{
		return new AddTVFUpgradeAction("EventCache", "EventCache_ListId", "TVF_EventCache_ListGEQIdLTId", TVF.LockHint.NoLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ParameterRestriction("ListId"), new ParameterGEQRestriction("Id"), new ParameterLTRestriction("Id"));
	}

	public static AddColumnsToTableUpgradeAction AddAllSitesAadPassThroughPolicyIdColumn()
	{
		Column[] columns = new Column[1]
		{
			new Column("AadPassThroughPolicyId", SqlDbType.UniqueIdentifier, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllSites", columns);
	}

	public static AddTableUpgradeAction AddDeferredPermUpdatesTable()
	{
		Table table = new Table("DeferredPermUpdates", PartitionOptions.None, LargeValueTypesOffRowOption.NotApplicable, "SiteId", new Column[4]
		{
			new Column("SiteId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("ScopeId", SqlDbType.UniqueIdentifier, nullable: false),
			new Column("UpdateTime", SqlDbType.DateTime, nullable: false),
			new Column("UpdateCount", SqlDbType.SmallInt, nullable: false)
		});
		Index index = new Index("DeferredPermUpdates_CI", table, IndexType.ClusteredUnique, FillFactor.Full, new string[2] { "SiteId", "ScopeId" });
		table.Indicies.Add(index.Name, index);
		Index index2 = new Index("DeferredPermUpdates_UpdateTime", table, IndexType.NonClusteredUnique, FillFactor.Full, new string[3] { "UpdateTime", "SiteId", "ScopeId" });
		table.Indicies.Add(index2.Name, index2);
		table.TVFs.Add("TVF_DeferredPermUpdates_CI", new TVF("CI", index, TVF.LockHint.UpdHoldLock, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ParameterRestriction("ScopeId")));
		table.TVFs.Add("TVF_DeferredPermUpdates_ByUpdateTime", new TVF("ByUpdateTime", index2, TVF.LockHint.ReadPast, ForceSeekOptions.IndexAndColumnHint, new ConstantAllRestriction()));
		return new AddTableUpgradeAction(table);
	}

	public static AddPagedTVFUpgradeAction AddTVF_StorageMetricsChanges_GT_SiteIdDocId()
	{
		return new AddPagedTVFUpgradeAction("StorageMetricsChanges", "StorageMetricsChanges_DocId", "TVF_StorageMetricsChanges_GT_SiteIdDocId", TVF.LockHint.None, new ParameterPagingRestriction("SiteId"), new ParameterPagingRestriction("DocId"));
	}

	public static AddTVFUpgradeAction AddTVF_StorageMetricsChanges_SiteIdGTDocIdNull()
	{
		return new AddTVFUpgradeAction("StorageMetricsChanges", "StorageMetricsChanges_DocId", "TVF_StorageMetricsChanges_SiteIdGTDocIdNull", TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterGTRestriction("SiteId"), new ConstantRestriction("DocId", string.Format(CultureInfo.InvariantCulture, "'{0}'", new object[1] { Guid.Empty.ToString() })));
	}

	public static AddColumnsToTableUpgradeAction AddOriginatorIdColumn()
	{
		Column[] columns = new Column[1]
		{
			new Column("OriginatorId", SqlDbType.UniqueIdentifier, nullable: true)
		};
		return new AddColumnsToTableUpgradeAction("AllDocs", columns);
	}

	public static CompositeSchemaUpgradeAction UpdateRecycleBin3TVFs()
	{
		List<Restriction> list = new List<Restriction>();
		list.Add(new ParameterRestriction("SiteId"));
		ConstantOrConstantRestriction constantOrConstantRestriction = new ConstantOrConstantRestriction("BinId", "1", "2", "3");
		constantOrConstantRestriction.ShouldUseInIndexSeek = true;
		list.Add(constantOrConstantRestriction);
		list.Add(new ParameterRestriction("WebId"));
		UpdateTVFRestrictionsUpgradeAction updateTVFRestrictionsUpgradeAction = new UpdateTVFRestrictionsUpgradeAction("RecycleBin", "TVF_RecycleBin_SiteWeb", list);
		AddTVFUpgradeAction addTVFUpgradeAction = new AddTVFUpgradeAction("RecycleBin", "RecycleBin_SiteBinWebUser", "TVF_RecycleBin_RestorableBinsSite", TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ConstantOrConstantRestriction("BinId", "1", "2")
		{
			ShouldUseInIndexSeek = true
		});
		AddTVFUpgradeAction addTVFUpgradeAction2 = new AddTVFUpgradeAction("RecycleBin", "RecycleBin_SiteBinWebUser", "TVF_RecycleBin_RestorableBinsSiteWeb", TVF.LockHint.None, ForceSeekOptions.IndexAndColumnHint, new ParameterRestriction("SiteId"), new ConstantOrConstantRestriction("BinId", "1", "2")
		{
			ShouldUseInIndexSeek = true
		}, new ParameterRestriction("WebId"));
		return new CompositeSchemaUpgradeAction(updateTVFRestrictionsUpgradeAction, addTVFUpgradeAction, addTVFUpgradeAction2);
	}

	public static CompositeSchemaUpgradeAction AddNewStorageMetricsColumns()
	{
		Column[] columns = new Column[2]
		{
			new Column("DocSize", SqlDbType.BigInt, nullable: true),
			new Column("DocCount", SqlDbType.BigInt, nullable: true)
		};
		return new CompositeSchemaUpgradeAction(new AddColumnsToTableUpgradeAction("StorageMetrics", columns), new AddColumnsToTableUpgradeAction("StorageMetricsChanges", columns), new AddColumnsToTableUpgradeAction("SiteQuota", columns));
	}
}
