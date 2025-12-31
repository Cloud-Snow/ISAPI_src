using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.20.0")]
internal class UpgradeDocumentPreviewMetadataProperty : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Create DocumentPreviewMetadata managed property";

	public override void Upgrade()
	{
		base.Log.DebugTag(4794595u, string.Format(CultureInfo.InvariantCulture, "Create DocumentPreviewMetadata using own updategroup in the topology database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		string friendlyName = "DocumentPreviewMetadata";
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty(friendlyName);
	}
}
