using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("971D598E-A535-4d91-AF38-28DA1247EA01")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchAdminWebServiceInstance : SPIisWebServiceInstance
{
	public SearchAdminWebServiceInstance()
	{
	}

	internal SearchAdminWebServiceInstance(string name, SPServer server, Microsoft.Office.Server.Search.Administration.SearchAdminWebService service)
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
