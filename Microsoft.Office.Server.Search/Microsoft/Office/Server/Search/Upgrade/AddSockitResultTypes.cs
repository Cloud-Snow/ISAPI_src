using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Search.Upgrade;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.153.0")]
internal class AddSockitResultTypes : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Adds Sockit result types";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457609u, string.Format(CultureInfo.InvariantCulture, "Adding sockit result types in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		ExecuteSql(Microsoft.Search.Upgrade.QueryPipelineSqlScripts.ProvisionOOBResultTypes);
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("WebTemplate");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommunityMembersCount");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommunityTopicsCount");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommunityRepliesCount");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DiscussionBestAnswerID");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DiscussionPost");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DiscussionCategory");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DiscussionLikesCount");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "Community_MembersCount");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "Community_TopicsCount");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "Community_RepliesCount");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_BestAnswerId");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_Body");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_CategoriesLookup");
		oOTBSchemaDefinitionOSS.InsertCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_DescendantLikesCount");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("CommunityMembersCount");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("CommunityTopicsCount");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("CommunityRepliesCount");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("DiscussionBestAnswerID");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("DiscussionPost");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("DiscussionCategory");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("DiscussionLikesCount");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("ReplyCount");
	}
}
