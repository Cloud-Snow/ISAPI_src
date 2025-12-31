using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class ServerAction : SPAction
{
	protected SearchServiceInstance SearchServiceInstance => (base.SPSequence as Microsoft.Office.Server.Search.Upgrade.ServerSequence).SearchServiceInstance;

	protected SPServer Server => (base.SPSequence as Microsoft.Office.Server.Search.Upgrade.ServerSequence).Server;

	public override void Commit()
	{
	}

	public override void Rollback()
	{
	}
}
