using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Search.Upgrade;

[TargetSchemaVersion("4.0.2.0")]
internal class ProvisionSearchService : SPServerAction
{
	public override string Description => "Provision Search";

	public override void Upgrade()
	{
		try
		{
			base.Log.DebugTag(2474501u, "Started ProvisionSearchService.Upgrade");
			SPSearchServiceInstance searchServiceInstance = base.SearchServiceInstance;
			if (searchServiceInstance == null)
			{
				base.Log.DebugTag(2474502u, "No SPSearchServiceInstance on this server. ProvisionSearchService action is skipped.");
				return;
			}
			base.Log.DebugTag(2474503u, string.Format(CultureInfo.InvariantCulture, "SPSearchServiceInstance.Status='{0}'", new object[1] { searchServiceInstance.Status }));
			if (searchServiceInstance.Status != SPObjectStatus.Online)
			{
				base.Log.DebugTag(2474504u, "SPSearchServiceInstance is not Online. ProvisionSearchService action is skipped.");
				return;
			}
			base.Log.DebugTag(2474505u, "(Re)Provisioning SharePoint Search.");
			searchServiceInstance.Provision();
			base.Log.DebugTag(2474506u, "Successfully provisioned SharePoint Search.");
		}
		finally
		{
			base.Log.DebugTag(2474507u, "Finished ProvisionSearchService.Upgrade");
		}
	}
}
