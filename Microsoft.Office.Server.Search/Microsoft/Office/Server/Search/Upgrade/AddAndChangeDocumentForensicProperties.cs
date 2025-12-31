using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.228.0")]
internal class AddAndChangeDocumentForensicProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Making managed properties DetectedLanguageRanking, FallbackLanguage and IsPartiallyProcessed retrievable. Adding encoding and languageHint as retrievable managed properties. Also making IsPartiallyProcessed explicit in OOTB Schema.";

	public override void Upgrade()
	{
		base.Log.DebugTag(2762453u, string.Format(CultureInfo.InvariantCulture, "{0}. On database '{1}'.", new object[2]
		{
			Description,
			base.DatabaseSequence.SearchDatabase.FullName
		}));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DetectedLanguageRanking");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("IsPartiallyProcessed");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("FallbackLanguage");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("encoding");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("languageHint");
	}
}
