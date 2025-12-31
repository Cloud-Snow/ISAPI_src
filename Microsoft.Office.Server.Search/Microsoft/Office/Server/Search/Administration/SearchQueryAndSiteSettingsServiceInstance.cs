using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("230C09FC-930A-4867-8C2F-8D971D345977")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchQueryAndSiteSettingsServiceInstance : SPIisWebServiceInstance
{
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchWebServiceManagerServiceInstance_TypeName);

	public SearchQueryAndSiteSettingsServiceInstance()
	{
	}

	internal SearchQueryAndSiteSettingsServiceInstance(string name, SPServer server, SearchQueryAndSiteSettingsService service)
		: base(server, service)
	{
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole)
		{
			return SPServerRole.Search == serverRole;
		}
		return true;
	}
}
