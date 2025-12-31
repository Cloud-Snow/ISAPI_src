using System.Globalization;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("13.0.1.0")]
internal class ProvisionSearchService : Microsoft.Office.Server.Search.Upgrade.ServerAction
{
	public override string Description => "Provision Microsoft Search Server.";

	public override void Upgrade()
	{
		try
		{
			base.Log.DebugTag(2474304u, "Started ProvisionSearchService.Upgrade");
			SearchServiceInstance searchServiceInstance = base.SearchServiceInstance;
			if (searchServiceInstance == null)
			{
				base.Log.DebugTag(2474305u, "No SearchServiceInstance on this server. ProvisionSearchService action is skipped.");
				return;
			}
			base.Log.DebugTag(2474306u, string.Format(CultureInfo.InvariantCulture, "searchServiceInstance.Status='{0}'", new object[1] { searchServiceInstance.Status }));
			if (searchServiceInstance.Status != SPObjectStatus.Online)
			{
				base.Log.DebugTag(2474307u, "SearchServiceInstance is not Online. ProvisionSearchService action is skipped.");
				return;
			}
			base.Log.DebugTag(2474308u, "(Re)Provisioning Microsoft Search Server.");
			searchServiceInstance.Provision();
			base.Log.DebugTag(2474309u, "Successfully provisioned Microsoft Search Server.");
		}
		finally
		{
			base.Log.DebugTag(2474310u, "Finished ProvisionSearchService.Upgrade");
		}
	}
}
