using System;
using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.164.0")]
internal class UpdateConversationsSchema : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Updates the OOTB schema for changes regarding the conversations items";

	public override void Upgrade()
	{
		base.Log.DebugTag(2457620u, string.Format(CultureInfo.InvariantCulture, "Updates some properties and mappings in the OOTB conversations schema in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.DeleteManagedProperty(687);
		oOTBSchemaDefinitionOSS.DeleteCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_RefReply");
		oOTBSchemaDefinitionOSS.DeleteCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_RefRoot");
		oOTBSchemaDefinitionOSS.DeleteCrawledProperty(new Guid("00130329-0000-0130-C000-000000131346"), "ows_SearchTitle");
		oOTBSchemaDefinitionOSS.UpgradeMappingsForManagedProperty("Title");
	}
}
