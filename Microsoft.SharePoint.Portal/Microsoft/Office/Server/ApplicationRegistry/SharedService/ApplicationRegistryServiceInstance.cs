using System;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.Office.Server.ApplicationRegistry.SharedService;

[Guid("B8AF6F63-A906-42b5-AD17-5799C251F279")]
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
internal sealed class ApplicationRegistryServiceInstance : SPServiceInstance
{
	public override string TypeName => StringResourceManager.GetString(LocStringId.ApplicationRegistry_SharedService_ServiceApplicationTypeName);

	public ApplicationRegistryServiceInstance()
	{
	}

	public ApplicationRegistryServiceInstance(SPServer server, ApplicationRegistryService service)
		: this(string.Empty, server, service)
	{
	}

	internal ApplicationRegistryServiceInstance(string name, SPServer server, ApplicationRegistryService service)
		: base(name, server, service)
	{
	}

	public override void Provision()
	{
		base.Provision();
		base.Status = SPObjectStatus.Online;
	}

	public override void Unprovision()
	{
		base.Status = SPObjectStatus.Offline;
		base.Unprovision();
	}
}
