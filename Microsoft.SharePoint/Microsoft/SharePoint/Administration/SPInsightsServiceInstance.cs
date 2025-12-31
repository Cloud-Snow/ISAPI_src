using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("6FC3A3F3-2A04-31FA-BC8C-0660C9A5C4B3")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPInsightsServiceInstance : SPWindowsServiceInstance
{
	public override string Description => SPResource.GetString("SPODLWindowsServiceDescription");

	public override string TypeName => SPResource.GetString("SPODLWindowsServiceTypeName");

	public override string DisplayName => SPResource.GetString("SPODLWindowsServiceDisplayName");

	public SPInsightsServiceInstance()
	{
	}

	public SPInsightsServiceInstance(string name, SPServer server, SPInsightsService service)
		: base(name, server, service)
	{
	}

	public override bool ShouldProvision(SPServerRole serverRole)
	{
		if (serverRole == SPServerRole.Invalid)
		{
			return false;
		}
		return true;
	}

	public override void Provision()
	{
		SPOdlConfiguration instance = SPOdlConfiguration.GetInstance();
		instance.GenerateAndSaveConfigFile(base.Service.Name);
		instance.CopyCertificate();
		base.Provision();
	}
}
