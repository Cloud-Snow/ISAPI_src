using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("15.0.1.0")]
internal class DummyUpgrader2 : Microsoft.Office.Server.Search.Upgrade.SearchService2Action
{
	public override string Description => "Dummy upgrade action.";

	public override void Upgrade()
	{
		base.Log.InfoTag(2474256u, "Finished dummy upgrader");
	}
}
