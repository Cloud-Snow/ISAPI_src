using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

[TargetSchemaVersion("13.0.3.0")]
internal class ProvisionWebServices : Microsoft.Office.Server.Search.Upgrade.ServerAction
{
	public override string Description => "Provision SearchQueryAndSiteSettingsService and SearchAdminWebService";

	public override void Upgrade()
	{
		SearchServiceInstance searchServiceInstance = base.SearchServiceInstance;
		if (searchServiceInstance == null)
		{
			base.Log.DebugTag(2474314u, "No SearchServiceInstance on this server. ProvisionWebServices action is skipped.");
			return;
		}
		if (searchServiceInstance.Role == Role.IndexQuery || searchServiceInstance.Role == Role.Query)
		{
			SearchQueryAndSiteSettingsServiceInstance child = base.Server.GetChild<SearchQueryAndSiteSettingsServiceInstance>();
			if (child == null)
			{
				base.Log.DebugTag(2474315u, "No SearchQueryAndSiteSettingsServiceInstance on this server.");
			}
			else if (child.Status != SPObjectStatus.Online)
			{
				SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(child, provision: true);
				sPServiceInstanceJobDefinition.Update(ensure: true);
			}
		}
		if (searchServiceInstance.Role == Role.IndexQuery || searchServiceInstance.Role == Role.Index)
		{
			SearchAdminWebServiceInstance value = base.Server.ServiceInstances.GetValue<SearchAdminWebServiceInstance>();
			if (value == null)
			{
				base.Log.DebugTag(2474316u, "No SearchAdminWebServiceInstance on this server.");
			}
			else if (value.Status != SPObjectStatus.Online)
			{
				SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition2 = new SPServiceInstanceJobDefinition(value, provision: true);
				sPServiceInstanceJobDefinition2.Update(ensure: true);
			}
		}
	}
}
