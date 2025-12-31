using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("16.0.40.0")]
internal class MakeLatentRefinablePropertiesLatent : Microsoft.Office.Server.Search.Upgrade.SearchAdminDatabaseAction
{
	public override string Description => "Set latent refinable managed properties to actually be latent";

	public override void Upgrade()
	{
		base.Log.DebugTag(5903702u, string.Format(CultureInfo.InvariantCulture, "Set latent refinable managed properties to actually be latent in database '{0}'.", new object[1] { base.DatabaseSequence.SearchDatabase.FullName }));
		using Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS oOTBSchemaDefinitionOSS = new Microsoft.Office.Server.Search.Administration.OOTBSchemaDefinitionOSS(SqlSession);
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("HostingPartition");
		oOTBSchemaDefinitionOSS.UpgradeManagedProperty("CombinedUserProfileNames");
	}
}
