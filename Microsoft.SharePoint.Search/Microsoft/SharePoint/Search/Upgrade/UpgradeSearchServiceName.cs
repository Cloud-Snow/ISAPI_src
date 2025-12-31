using System;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.1.0")]
internal class UpgradeSearchServiceName : SPSearchServiceAction
{
	public override string Description => "Upgrade the WSS search service name";

	public override void Upgrade()
	{
		if (!string.Equals(base.SearchService.Name, "SPSearch4", StringComparison.OrdinalIgnoreCase))
		{
			base.SearchService.Name = "SPSearch4";
			base.SearchService.Update();
		}
	}
}
