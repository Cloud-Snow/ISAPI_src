using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.15.0")]
internal class IntroduceLowLatencyProperties : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Introduces low latency properties.";

	public override void Upgrade()
	{
		base.Log.DebugTag(4583616u, string.Format(CultureInfo.InvariantCulture, "Introduces low latency properties in the topology database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ViewCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("LikeCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CommentCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("ShareCountLifetime");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("DocumentPreviewMetadata");
	}
}
