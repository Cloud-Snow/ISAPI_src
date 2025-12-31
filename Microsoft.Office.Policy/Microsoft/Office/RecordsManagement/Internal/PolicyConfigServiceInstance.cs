using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.RecordsManagement.Internal;

[Guid("983FB1FA-0DBD-4987-889E-04B54238907B")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class PolicyConfigServiceInstance : SPServiceInstance
{
	public override bool Hidden => base.Service.Hidden;

	public override string DisplayName => base.Service.DisplayName;

	public PolicyConfigServiceInstance()
	{
	}

	public PolicyConfigServiceInstance(string name, SPServer server, PolicyConfigService service)
		: base(name, server, service)
	{
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (SPServerRole.SingleServerFarm != serverRole && SPServerRole.Application != serverRole)
		{
			return SPServerRole.WebFrontEnd == serverRole;
		}
		return true;
	}
}
