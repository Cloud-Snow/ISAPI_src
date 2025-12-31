using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Upgrade;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Utilities.Sql;

namespace Microsoft.Office.Server.UserProfiles;

public sealed class ProfileDatabaseExtension : SPContentDatabaseExtension
{
	internal const string SchemaName = "upa";

	public override Type MainSequenceType => typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionSequence);

	public override Version RestoredDatabaseVersion => new Version(16, 0, 1, 0);

	public override IEnumerable<SqlSchema> SchemasForVersion => new SqlSchema[0];

	public override string SiteDeletionStoredProcedureName => null;

	public override string SiteSubscriptionDeletionStoredProcedureName => "[upa].[proc_Admin_DeleteTenantData2]";

	internal static string SqlScriptFilePath => SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\SPS\\ProfileEXT.sql");

	public override IEnumerable<SPContentDatabaseTestResult> ValidatePreMount(SPContentDatabase database, SPLog log)
	{
		return new SPContentDatabaseTestResult[0];
	}

	public override void ProvisionLatestSchema(SPContentDatabase database)
	{
		ULS.SendTraceTag(7878215u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileDatabaseExtension.ProvisionLatestSchema called");
		ProvisionSchema(database);
	}

	public override void ProvisionRestoredDatabaseCompatibleSchema(SPContentDatabase database)
	{
		ULS.SendTraceTag(7878216u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileDatabaseExtension.ProvisionRestoredDatabaseCompatibleSchema called");
		ProvisionSchema(database);
	}

	public override void PreDatabaseDelete(SPContentDatabase database)
	{
	}

	public override void PostDatabaseMount(SPContentDatabase database)
	{
	}

	public override void PostDatabaseCreate(SPContentDatabase database)
	{
	}

	public override void PostSiteRestore(SPSite site)
	{
	}

	public override void PreSiteCopy(Guid originalSiteId)
	{
	}

	public override void PostSiteCopy(Guid originalSiteId, Guid newSiteId, PostOperationResult result)
	{
	}

	public override void PreSiteMove(Guid originalSiteId)
	{
	}

	public override void PostSiteMove(Guid originalSiteId, Guid newSiteId, PostOperationResult result)
	{
	}

	public override void PreSiteDelete(Guid siteId, Guid databaseId, Guid webAppId, bool gradualDelete, bool deleteForMigration)
	{
	}

	public override void PreDatabaseMigrate(SPDatabase sourceDatabase, SPContentDatabase destinationDatabase, Guid partitionId, SPDatabaseMigrationOptions migrationOptions)
	{
	}

	public override void PostDatabaseMigrate(SPDatabase sourceDatabase, SPContentDatabase destinationDatabase, Guid partitionId)
	{
	}

	internal static void ProvisionSchema(SPContentDatabase database)
	{
		ULS.SendTraceTag(7878217u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileDatabaseExtension.ProvisionSchema() called");
		SqlSession sqlSession = new SqlSession(database.DatabaseConnectionString);
		sqlSession.ExecuteScript(SqlScriptFilePath);
		ULS.SendTraceTag(7878218u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileDatabaseExtension.ProvisionSchema() completed successfully");
	}
}
